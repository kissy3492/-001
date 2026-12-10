# -*- coding: utf-8 -*-
"""
Career Compass ― 出世コース分析ツール（単一ファイル版）

使い方
  このファイル（.pyw）をダブルクリック → Edge のアプリウィンドウで開きます。
  ウィンドウ右上の × で閉じると、ツール（裏で動く小さなサーバー）も自動で停止します。

仕組み
  - Python 標準ライブラリのみ（追加インストール不要）
  - 127.0.0.1 の空きポートでだけ待ち受け（外部通信なし・他PCから接続不可）
  - データは TSV で、Windows ユーザーごとのフォルダ（%LOCALAPPDATA%\\CareerCompass）に保存
    ※このファイルと同じ場所に「career_data」フォルダを作ると、そこに保存（持ち運び用）
  - 停止の仕組み：①Edge プロセスの終了 ②ウィンドウを閉じた通知 ③生存確認の途絶（45秒）
    のいずれかで停止し、自分で起動した Edge も確実に終了させます。

起動オプション（任意）
  --no-browser   ブラウザを開かずにサーバーだけ起動（URL をログに出力）
  --no-watchdog  生存確認による自動停止を無効化（検証用）
"""
import json
import logging
import os
import re
import secrets
import shutil
import subprocess
import sys
import threading
import time
import urllib.parse
import urllib.request
import uuid
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
from pathlib import Path

APP_ID = "career-compass/1"
APP_TITLE = "Career Compass"
HEARTBEAT_TIMEOUT = 45.0      # 秒：生存確認がこれだけ途絶えたら停止
BYE_GRACE = 6.0               # 秒：ウィンドウを閉じた通知から停止までの猶予（再読込対策）
FIRST_CONTACT_TIMEOUT = 120.0  # 秒：起動後に画面から一度も接続が無ければ停止
HANDOFF_SECONDS = 5.0         # Edge が即終了したら既存プロセスへの引き渡しとみなす

# --------------------------------------------------------------------------------------
# データフォルダ
# --------------------------------------------------------------------------------------
SCRIPT_DIR = Path(__file__).resolve().parent


def resolve_data_dir() -> Path:
    env = os.environ.get("CC_DATA_DIR")
    if env:
        return Path(env)
    portable = SCRIPT_DIR / "career_data"
    if portable.is_dir():
        return portable
    if os.name == "nt":
        base = os.environ.get("LOCALAPPDATA") or os.path.expanduser("~")
        return Path(base) / "CareerCompass"
    return Path.home() / ".career_compass"


DATA_DIR = resolve_data_dir()
PROFILE_DIR = DATA_DIR / "profiles"
EDGE_PROFILE_DIR = DATA_DIR / "edge_profile"
INSTANCE_FILE = DATA_DIR / "instance.json"
SETTINGS_FILE = DATA_DIR / "settings.json"
for d in (DATA_DIR, PROFILE_DIR):
    d.mkdir(parents=True, exist_ok=True)

logging.basicConfig(
    filename=str(DATA_DIR / "app.log"), level=logging.INFO, encoding="utf-8",
    format="%(asctime)s %(levelname)s %(message)s",
)
log = logging.getLogger("cc")

# --------------------------------------------------------------------------------------
# TSV 保存形式
#   1行目: #CareerCompass<TAB>1
#   @meta<TAB>key<TAB>value
#   @rec<TAB>year<TAB>org<TAB>place<TAB>dept<TAB>deptText<TAB>role<TAB>memo
# --------------------------------------------------------------------------------------
META_KEYS = ("name", "track", "ki", "haizoku", "system", "bureau", "goal", "note")
REC_KEYS = ("year", "org", "place", "dept", "deptText", "role", "memo")
ID_RE = re.compile(r"^[a-f0-9]{8,40}$")


def esc(v) -> str:
    s = "" if v is None else str(v)
    return s.replace("\\", "\\\\").replace("\t", "\\t").replace("\r", "").replace("\n", "\\n")


def unesc(s: str) -> str:
    out, i = [], 0
    while i < len(s):
        c = s[i]
        if c == "\\" and i + 1 < len(s):
            n = s[i + 1]
            out.append({"t": "\t", "n": "\n", "\\": "\\"}.get(n, n))
            i += 2
        else:
            out.append(c)
            i += 1
    return "".join(out)


def clean_str(v, limit=200) -> str:
    s = "" if v is None else str(v)
    s = "".join(ch for ch in s if ch >= " " or ch in "\t")
    return s[:limit]


def to_tsv(meta: dict, records: list) -> str:
    lines = ["#CareerCompass\t1"]
    for k in META_KEYS:
        lines.append("@meta\t" + esc(k) + "\t" + esc(meta.get(k, "")))
    for r in records:
        lines.append("@rec\t" + "\t".join(esc(r.get(k, "")) for k in REC_KEYS))
    return "\n".join(lines) + "\n"


def from_tsv(text: str):
    text = text.lstrip("\ufeff")
    rows = text.splitlines()
    if not rows or not rows[0].startswith("#CareerCompass"):
        raise ValueError("Career Compass の TSV ではありません")
    meta, records = {}, []
    for line in rows[1:]:
        if not line.strip():
            continue
        parts = line.split("\t")
        if parts[0] == "@meta" and len(parts) >= 3:
            k = unesc(parts[1])
            if k in META_KEYS:
                meta[k] = unesc(parts[2])
        elif parts[0] == "@rec":
            vals = [unesc(x) for x in parts[1:]] + [""] * len(REC_KEYS)
            records.append({k: vals[i] for i, k in enumerate(REC_KEYS)})
    return sanitize(meta, records)


def sanitize(meta: dict, records: list):
    m = {k: clean_str(meta.get(k, "")) for k in META_KEYS}
    for k in ("ki", "haizoku"):
        try:
            m[k] = int(m[k]) if str(m[k]).strip() else ""
        except ValueError:
            m[k] = ""
    recs = []
    for r in (records or [])[:400]:
        if not isinstance(r, dict):
            continue
        rr = {k: clean_str(r.get(k, "")) for k in REC_KEYS}
        try:
            rr["year"] = int(rr["year"]) if rr["year"] else ""
        except ValueError:
            rr["year"] = ""
        recs.append(rr)
    return m, recs


def profile_path(pid: str) -> Path:
    if not ID_RE.match(pid or ""):
        raise ValueError("不正なIDです")
    return PROFILE_DIR / (pid + ".tsv")


def write_atomic(path: Path, text: str):
    tmp = path.with_suffix(path.suffix + ".tmp")
    tmp.write_text(text, encoding="utf-8", newline="\n")
    os.replace(tmp, path)


def list_profiles():
    out = []
    for p in sorted(PROFILE_DIR.glob("*.tsv")):
        try:
            meta, recs = from_tsv(p.read_text(encoding="utf-8"))
        except Exception as e:  # 壊れたファイルは飛ばす
            log.warning("skip %s: %s", p.name, e)
            continue
        ki = ""
        if meta.get("ki"):
            ki = ("普" if meta.get("track") == "ippan" else "専" if meta.get("track") == "senka" else "") + str(meta["ki"]) + "期"
        out.append({"id": p.stem, "name": meta.get("name") or "無題", "ki": ki,
                    "records": len(recs), "updated": int(p.stat().st_mtime)})
    out.sort(key=lambda x: -x["updated"])
    return out


def read_settings() -> dict:
    try:
        return json.loads(SETTINGS_FILE.read_text(encoding="utf-8"))
    except Exception:
        return {}


def write_settings(d: dict):
    try:
        write_atomic(SETTINGS_FILE, json.dumps(d, ensure_ascii=False))
    except Exception as e:
        log.warning("settings write failed: %s", e)


# --------------------------------------------------------------------------------------
# 停止制御
# --------------------------------------------------------------------------------------
class Life:
    def __init__(self):
        self.lock = threading.Lock()
        self.started = time.monotonic()
        self.last_ping = None
        self.bye_at = None
        self.stopping = False
        self.server = None
        self.edge_proc = None
        self.watchdog = True

    def ping(self):
        with self.lock:
            self.last_ping = time.monotonic()
            self.bye_at = None

    def bye(self):
        with self.lock:
            self.bye_at = time.monotonic() + BYE_GRACE

    def stop(self, reason: str):
        with self.lock:
            if self.stopping:
                return
            self.stopping = True
        log.info("stopping: %s", reason)
        threading.Thread(target=self._shutdown, daemon=True).start()

    def _shutdown(self):
        try:
            if self.server:
                self.server.shutdown()
        except Exception as e:
            log.warning("server shutdown: %s", e)


LIFE = Life()


def watchdog_loop():
    last_tick = time.monotonic()
    while not LIFE.stopping:
        time.sleep(1.0)
        now = time.monotonic()
        gap = now - last_tick
        last_tick = now
        with LIFE.lock:
            if gap > 20:  # スリープ復帰：猶予を与える
                if LIFE.last_ping is not None:
                    LIFE.last_ping = now
                LIFE.bye_at = None
                log.info("resume detected (gap %.0fs)", gap)
                continue
            last_ping, bye_at = LIFE.last_ping, LIFE.bye_at
        if bye_at is not None and now >= bye_at:
            LIFE.stop("window closed")
            return
        if not LIFE.watchdog:
            continue
        if last_ping is None and now - LIFE.started > FIRST_CONTACT_TIMEOUT:
            LIFE.stop("no window contact")
            return
        if last_ping is not None and now - last_ping > HEARTBEAT_TIMEOUT:
            LIFE.stop("heartbeat lost")
            return


# --------------------------------------------------------------------------------------
# Edge 起動
# --------------------------------------------------------------------------------------
def find_edge():
    cands = []
    if os.name == "nt":
        try:
            import winreg
            for root in (winreg.HKEY_CURRENT_USER, winreg.HKEY_LOCAL_MACHINE):
                try:
                    with winreg.OpenKey(root, r"SOFTWARE\Microsoft\Windows\CurrentVersion\App Paths\msedge.exe") as k:
                        v, _ = winreg.QueryValueEx(k, "")
                        if v:
                            cands.append(v)
                except OSError:
                    pass
        except ImportError:
            pass
        for env in ("ProgramFiles(x86)", "ProgramFiles", "LOCALAPPDATA"):
            base = os.environ.get(env)
            if base:
                cands.append(os.path.join(base, "Microsoft", "Edge", "Application", "msedge.exe"))
    w = shutil.which("msedge") or shutil.which("microsoft-edge")
    if w:
        cands.append(w)
    for c in cands:
        if c and os.path.isfile(c):
            return c
    return None


def launch_window(url: str):
    edge = find_edge()
    if not edge:
        log.warning("Edge not found; using default browser")
        import webbrowser
        webbrowser.open(url)
        return None
    EDGE_PROFILE_DIR.mkdir(parents=True, exist_ok=True)
    args = [
        edge, "--app=" + url, "--user-data-dir=" + str(EDGE_PROFILE_DIR),
        "--no-first-run", "--no-default-browser-check", "--disable-sync",
        "--disable-background-networking", "--disable-component-update", "--no-pings",
        "--disable-features=Translate,msEdgeStartupBoost", "--window-size=1440,940",
    ]
    flags = 0
    if os.name == "nt":
        flags = getattr(subprocess, "CREATE_NEW_PROCESS_GROUP", 0)
    proc = subprocess.Popen(args, creationflags=flags, stdin=subprocess.DEVNULL,
                            stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL)
    log.info("edge launched pid=%s", proc.pid)
    t0 = time.monotonic()

    def watch():
        proc.wait()
        if time.monotonic() - t0 < HANDOFF_SECONDS:
            log.info("edge exited quickly (handoff?) — relying on heartbeat")
            return
        LIFE.stop("edge process exited")
    threading.Thread(target=watch, daemon=True).start()
    return proc


def kill_edge(proc):
    if not proc or proc.poll() is not None:
        return
    try:
        if os.name == "nt":
            subprocess.run(["taskkill", "/PID", str(proc.pid), "/T", "/F"],
                           stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL,
                           creationflags=getattr(subprocess, "CREATE_NO_WINDOW", 0), timeout=10)
        else:
            proc.terminate()
            proc.wait(timeout=5)
    except Exception as e:
        log.warning("kill edge: %s", e)


# --------------------------------------------------------------------------------------
# HTTP
# --------------------------------------------------------------------------------------
TOKEN = secrets.token_urlsafe(24)
CSP = ("default-src 'none'; script-src 'self'; worker-src 'self'; style-src 'self'; img-src 'self' data:; "
       "connect-src 'self'; font-src 'self'; base-uri 'none'; form-action 'none'; frame-ancestors 'none'")


class Handler(BaseHTTPRequestHandler):
    server_version = "CareerCompass"
    protocol_version = "HTTP/1.1"

    def log_message(self, fmt, *args):
        log.debug("%s - %s", self.address_string(), fmt % args)

    # ---- helpers
    def _host_ok(self):
        host = (self.headers.get("Host") or "").split(":")[0]
        return host in ("127.0.0.1", "localhost")

    def _token_ok(self, q):
        t = self.headers.get("X-CC-Token") or (q.get("t", [""])[0])
        return secrets.compare_digest(t or "", TOKEN)

    def _send(self, code, body: bytes, ctype, extra=None):
        self.send_response(code)
        self.send_header("Content-Type", ctype)
        self.send_header("Content-Length", str(len(body)))
        self.send_header("Cache-Control", "no-store")
        self.send_header("X-Content-Type-Options", "nosniff")
        self.send_header("Referrer-Policy", "no-referrer")
        self.send_header("Content-Security-Policy", CSP)
        for k, v in (extra or {}).items():
            self.send_header(k, v)
        self.end_headers()
        if self.command != "HEAD":
            self.wfile.write(body)

    def _json(self, obj, code=200):
        self._send(code, json.dumps(obj, ensure_ascii=False).encode("utf-8"), "application/json; charset=utf-8")

    def _err(self, msg, code=400):
        self._json({"ok": False, "error": msg}, code)

    def _body(self):
        n = int(self.headers.get("Content-Length") or 0)
        if n > 2_000_000:
            raise ValueError("データが大きすぎます")
        raw = self.rfile.read(n) if n else b""
        if not raw:
            return {}
        try:
            return json.loads(raw.decode("utf-8"))
        except Exception:
            return {}

    # ---- routes
    def do_GET(self):
        u = urllib.parse.urlparse(self.path)
        q = urllib.parse.parse_qs(u.query)
        if not self._host_ok():
            return self._err("forbidden", 403)
        if u.path == "/favicon.ico":
            return self._send(204, b"", "image/x-icon")
        if u.path == "/api/hello":
            return self._json({"ok": True, "app": APP_ID}) if self._token_ok(q) else self._err("forbidden", 403)
        if not self._token_ok(q):
            return self._send(403, "アクセスできません（ツールを起動し直してください）".encode("utf-8"), "text/plain; charset=utf-8")
        if u.path in ("/", "/index.html"):
            return self._send(200, INDEX_HTML.replace("__TOKEN__", TOKEN).encode("utf-8"), "text/html; charset=utf-8")
        if u.path == "/app.css":
            return self._send(200, APP_CSS.encode("utf-8"), "text/css; charset=utf-8")
        if u.path == "/app.js":
            return self._send(200, APP_JS.encode("utf-8"), "text/javascript; charset=utf-8")
        if u.path == "/hb.js":
            return self._send(200, HB_JS.encode("utf-8"), "text/javascript; charset=utf-8")
        try:
            if u.path == "/api/profiles":
                st = read_settings()
                return self._json({"ok": True, "profiles": list_profiles(), "last": st.get("last"), "dataDir": str(DATA_DIR)})
            if u.path == "/api/profile":
                pid = q.get("id", [""])[0]
                meta, recs = from_tsv(profile_path(pid).read_text(encoding="utf-8"))
                return self._json({"ok": True, "id": pid, "meta": meta, "records": recs})
            if u.path == "/api/export":
                pid = q.get("id", [""])[0]
                p = profile_path(pid)
                meta, _ = from_tsv(p.read_text(encoding="utf-8"))
                fname = "career_" + re.sub(r'[\\/:*?"<>|\s]+', "_", meta.get("name") or "profile") + ".tsv"
                body = p.read_bytes()
                disp = "attachment; filename=\"career.tsv\"; filename*=UTF-8''" + urllib.parse.quote(fname)
                return self._send(200, body, "text/tab-separated-values; charset=utf-8", {"Content-Disposition": disp})
        except FileNotFoundError:
            return self._err("見つかりません", 404)
        except Exception as e:
            log.exception("GET %s", u.path)
            return self._err(str(e))
        return self._err("not found", 404)

    def do_POST(self):
        u = urllib.parse.urlparse(self.path)
        q = urllib.parse.parse_qs(u.query)
        if not self._host_ok() or not self._token_ok(q):
            return self._err("forbidden", 403)
        try:
            if u.path == "/api/ping":
                LIFE.ping()
                return self._json({"ok": True})
            if u.path == "/api/bye":
                self._body()
                LIFE.bye()
                return self._json({"ok": True})
            if u.path == "/api/quit":
                self._json({"ok": True})
                LIFE.stop("quit button")
                return None
            data = self._body()
            if u.path == "/api/save":
                pid = data.get("id") or uuid.uuid4().hex
                path = profile_path(pid)
                meta, recs = sanitize(data.get("meta") or {}, data.get("records") or [])
                write_atomic(path, to_tsv(meta, recs))
                st = read_settings()
                st["last"] = pid
                write_settings(st)
                return self._json({"ok": True, "id": pid})
            if u.path == "/api/last":
                st = read_settings()
                st["last"] = clean_str(data.get("id"), 60)
                write_settings(st)
                return self._json({"ok": True})
            if u.path == "/api/delete":
                p = profile_path(data.get("id") or "")
                if p.exists():
                    trash = DATA_DIR / "trash"
                    trash.mkdir(exist_ok=True)
                    os.replace(p, trash / (p.stem + "_" + time.strftime("%Y%m%d%H%M%S") + ".tsv"))
                return self._json({"ok": True})
            if u.path == "/api/import":
                meta, recs = from_tsv(str(data.get("text") or ""))
                pid = uuid.uuid4().hex
                write_atomic(profile_path(pid), to_tsv(meta, recs))
                return self._json({"ok": True, "id": pid})
        except Exception as e:
            log.exception("POST %s", u.path)
            return self._err(str(e))
        return self._err("not found", 404)


# --------------------------------------------------------------------------------------
# 二重起動の扱い：既に動いていればそのウィンドウを開くだけ
# --------------------------------------------------------------------------------------
def existing_instance():
    try:
        info = json.loads(INSTANCE_FILE.read_text(encoding="utf-8"))
        url = "http://127.0.0.1:%d/api/hello?t=%s" % (int(info["port"]), urllib.parse.quote(info["token"]))
        with urllib.request.urlopen(url, timeout=1.5) as r:
            if json.loads(r.read().decode("utf-8")).get("app") == APP_ID:
                return "http://127.0.0.1:%d/?t=%s" % (int(info["port"]), urllib.parse.quote(info["token"]))
    except Exception:
        pass
    return None


def main():
    args = set(sys.argv[1:])
    no_browser = "--no-browser" in args
    LIFE.watchdog = "--no-watchdog" not in args

    if not no_browser:
        url = existing_instance()
        if url:
            log.info("already running; opening another window")
            # 既存サーバーに相乗り：既存の Edge プロファイルへ渡すだけ（この起動は終了）
            edge = find_edge()
            if edge:
                subprocess.Popen([edge, "--app=" + url, "--user-data-dir=" + str(EDGE_PROFILE_DIR)],
                                 stdin=subprocess.DEVNULL, stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL)
            else:
                import webbrowser
                webbrowser.open(url)
            return

    server = ThreadingHTTPServer(("127.0.0.1", int(os.environ.get("CC_PORT", "0"))), Handler)
    server.daemon_threads = True
    LIFE.server = server
    port = server.server_address[1]
    url = "http://127.0.0.1:%d/?t=%s" % (port, urllib.parse.quote(TOKEN))
    try:
        write_atomic(INSTANCE_FILE, json.dumps({"port": port, "token": TOKEN, "pid": os.getpid()}))
    except Exception as e:
        log.warning("instance file: %s", e)
    log.info("listening %s (data: %s)", url, DATA_DIR)
    if no_browser:
        print(url, flush=True)

    threading.Thread(target=watchdog_loop, daemon=True).start()
    if not no_browser:
        LIFE.edge_proc = launch_window(url)
    try:
        server.serve_forever(poll_interval=0.5)
    finally:
        try:
            server.server_close()
        except Exception:
            pass
        kill_edge(LIFE.edge_proc)
        try:
            info = json.loads(INSTANCE_FILE.read_text(encoding="utf-8"))
            if info.get("pid") == os.getpid():
                INSTANCE_FILE.unlink()
        except Exception:
            pass
        log.info("stopped")
        logging.shutdown()
        os._exit(0)


# --------------------------------------------------------------------------------------
# 画面（HTML / CSS / JS）― 外部ファイル不要
# --------------------------------------------------------------------------------------
INDEX_HTML = r'''<!DOCTYPE html>
<html lang="ja">
<head>
<meta charset="utf-8">
<meta name="viewport" content="width=device-width, initial-scale=1">
<meta name="cc-token" content="__TOKEN__">
<title>Career Compass ― 出世コース分析</title>
<link rel="stylesheet" href="/app.css?t=__TOKEN__">
</head>
<body>
<div id="app" class="app">
  <header class="topbar">
    <div class="brand">
      <div class="brand-mark" aria-hidden="true"></div>
      <div class="brand-text">
        <div class="brand-title">Career Compass</div>
        <div class="brand-sub">出世コース分析ツール</div>
      </div>
    </div>
    <nav class="tabs" id="tabs"></nav>
    <div class="top-actions" id="topActions"></div>
  </header>
  <main id="main" class="main"></main>
  <footer class="foot" id="foot"></footer>
</div>
<div id="toast" class="toast" role="status" aria-live="polite"></div>
<div id="overlay" class="overlay hidden"></div>
<script src="/app.js?t=__TOKEN__"></script>
</body>
</html>
'''

APP_CSS = r''':root{
  --bg0:#070b1a; --bg1:#0d1430; --bg2:#141d44;
  --card:rgba(255,255,255,.055); --card2:rgba(255,255,255,.085); --line:rgba(255,255,255,.12);
  --text:#eef2ff; --sub:#a9b4d6; --dim:#7581a8;
  --gold:#f5c451; --gold2:#ffdf8a; --teal:#3dd6c6; --blue:#6aa8ff; --pink:#ff6b9a; --violet:#a78bfa;
  --good:#38d996; --warn:#ffb547; --bad:#ff6470;
  --s-top:#f5c451; --s-q25:#38d996; --s-med:#6aa8ff; --s-q75:#a78bfa; --s-late:#ff6470;
  --radius:16px;
  --shadow:0 10px 30px rgba(0,0,0,.35), inset 0 1px 0 rgba(255,255,255,.06);
  --font:"Yu Gothic UI","Meiryo UI","Hiragino Sans","Noto Sans JP",system-ui,sans-serif;
}
*{box-sizing:border-box}
html{background:#0d1430}
html,body{margin:0;min-height:100%}
body{
  font-family:var(--font); color:var(--text); font-size:14px; line-height:1.6;
  background:
    radial-gradient(1200px 600px at 10% -10%, rgba(106,168,255,.20), transparent 60%),
    radial-gradient(900px 500px at 100% 0%, rgba(245,196,81,.14), transparent 55%),
    radial-gradient(900px 700px at 50% 120%, rgba(167,139,250,.16), transparent 60%),
    linear-gradient(160deg, var(--bg0), var(--bg1) 45%, var(--bg2));
  background-attachment:fixed;
}
.app{min-height:100%;display:flex;flex-direction:column}
.hidden{display:none !important}

/* ---------- top bar ---------- */
.topbar{
  position:sticky;top:0;z-index:20;display:flex;align-items:center;gap:18px;
  padding:10px 22px;background:rgba(7,11,26,.72);backdrop-filter:blur(14px);
  border-bottom:1px solid var(--line);
}
.brand{display:flex;align-items:center;gap:12px;flex:none}
.brand-mark{
  width:38px;height:38px;border-radius:12px;position:relative;
  background:conic-gradient(from 210deg, var(--gold), var(--pink), var(--violet), var(--teal), var(--gold));
  box-shadow:0 0 22px rgba(245,196,81,.45);
}
.brand-mark::after{content:"";position:absolute;inset:5px;border-radius:9px;background:var(--bg1)}
.brand-mark::before{
  content:"";position:absolute;z-index:1;left:50%;top:50%;width:4px;height:20px;margin:-10px 0 0 -2px;border-radius:2px;
  background:linear-gradient(var(--gold2) 50%, var(--pink) 50%);transform:rotate(38deg)
}
.brand-title{font-weight:800;letter-spacing:.06em;font-size:17px;
  background:linear-gradient(90deg,var(--gold2),var(--gold),#fff);-webkit-background-clip:text;background-clip:text;color:transparent}
.brand-sub{font-size:11px;color:var(--sub);letter-spacing:.2em}
.tabs{display:flex;gap:2px;flex:1;flex-wrap:nowrap;overflow-x:auto;scrollbar-width:none}
.tab{
  border:0;background:transparent;color:var(--sub);font:inherit;font-weight:700;
  padding:8px 12px;border-radius:999px;cursor:pointer;transition:.2s;white-space:nowrap;flex:none
}
.tab:hover{color:var(--text);background:rgba(255,255,255,.06)}
.tab.active{color:#1a1203;background:linear-gradient(135deg,var(--gold2),var(--gold));box-shadow:0 4px 16px rgba(245,196,81,.35)}
.top-actions{display:flex;gap:8px;align-items:center;flex:none}
.top-actions select{max-width:200px}

/* ---------- generic ---------- */
.main{flex:1;padding:22px;max-width:1500px;width:100%;margin:0 auto}
.foot{padding:10px 22px 18px;color:var(--dim);font-size:11.5px;text-align:center}
.grid{display:grid;gap:18px}
.g2{grid-template-columns:repeat(2,minmax(0,1fr))}
.g3{grid-template-columns:repeat(3,minmax(0,1fr))}
.g4{grid-template-columns:repeat(4,minmax(0,1fr))}
.g-dash{grid-template-columns:minmax(0,1.15fr) minmax(0,1fr)}
@media (max-width:1100px){.g-dash,.g3,.g4{grid-template-columns:repeat(2,minmax(0,1fr))}}
@media (max-width:760px){.g2,.g3,.g4,.g-dash{grid-template-columns:1fr}}
.card{
  background:linear-gradient(180deg,var(--card2),var(--card));border:1px solid var(--line);
  border-radius:var(--radius);padding:18px 20px;box-shadow:var(--shadow);position:relative;overflow:hidden
}
.card h2,.card h3{margin:0 0 12px;font-size:15px;letter-spacing:.04em;display:flex;align-items:center;gap:8px}
.card h2::before,.card h3::before{content:"";width:4px;height:16px;border-radius:2px;background:linear-gradient(var(--gold),var(--pink))}
.card .hint{color:var(--sub);font-size:12.5px}
.sec-title{font-size:20px;font-weight:800;margin:4px 0 14px;letter-spacing:.04em}
.sec-title small{font-size:12px;color:var(--sub);font-weight:500;margin-left:10px}
.muted{color:var(--sub)}
.dim{color:var(--dim)}
.row{display:flex;gap:10px;align-items:center;flex-wrap:wrap}
.spacer{flex:1}

.btn{
  border:1px solid var(--line);background:rgba(255,255,255,.06);color:var(--text);
  font:inherit;font-weight:700;padding:8px 14px;border-radius:10px;cursor:pointer;transition:.15s;white-space:nowrap
}
.btn:hover{background:rgba(255,255,255,.12);transform:translateY(-1px)}
.btn.primary{border:0;color:#1a1203;background:linear-gradient(135deg,var(--gold2),var(--gold));box-shadow:0 6px 18px rgba(245,196,81,.3)}
.btn.teal{border:0;color:#04201d;background:linear-gradient(135deg,#8ff3e8,var(--teal))}
.btn.danger{border-color:rgba(255,100,112,.45);color:#ffc1c6}
.btn.danger:hover{background:rgba(255,100,112,.15)}
.btn.small{padding:5px 10px;font-size:12px;border-radius:8px}
.btn.icon{padding:6px 9px}

label.fld{display:flex;flex-direction:column;gap:4px;font-size:12px;color:var(--sub);font-weight:700}
input,select,textarea{
  font:inherit;color:var(--text);background:rgba(5,9,24,.6);border:1px solid var(--line);
  border-radius:9px;padding:7px 9px;outline:none;min-width:0
}
input:focus,select:focus,textarea:focus{border-color:var(--gold);box-shadow:0 0 0 3px rgba(245,196,81,.18)}
select option{background:#101833;color:var(--text)}

/* ---------- hero / dashboard ---------- */
.hero{display:flex;gap:22px;align-items:center}
.hero-info{flex:1;min-width:0}
.hero-name{font-size:24px;font-weight:800;letter-spacing:.03em}
.hero-tags{display:flex;gap:6px;flex-wrap:wrap;margin:8px 0}
.tag{font-size:11.5px;font-weight:700;padding:3px 10px;border-radius:999px;border:1px solid var(--line);background:rgba(255,255,255,.06);color:var(--sub)}
.tag.gold{color:#2a1d00;background:linear-gradient(135deg,var(--gold2),var(--gold));border:0}
.tag.teal{color:#04201d;background:var(--teal);border:0}
.tag.pink{color:#2a0612;background:var(--pink);border:0}
.verdict{font-size:30px;font-weight:900;letter-spacing:.06em;line-height:1.2}
.verdict-sub{color:var(--sub);font-size:12.5px}
.gauge{width:190px;height:190px;flex:none}
.gauge text{font-family:var(--font)}

.kpis{display:grid;grid-template-columns:repeat(4,minmax(0,1fr));gap:12px}
@media (max-width:1100px){.kpis{grid-template-columns:repeat(2,minmax(0,1fr))}}
.kpi{padding:14px 16px;border-radius:14px;background:rgba(255,255,255,.05);border:1px solid var(--line)}
.kpi .k{font-size:11.5px;color:var(--sub);font-weight:700;letter-spacing:.05em}
.kpi .v{font-size:20px;font-weight:900;margin-top:2px;line-height:1.35;word-break:keep-all}
.kpi .s{font-size:11.5px;color:var(--dim)}
.kpi.accent{background:linear-gradient(135deg,rgba(245,196,81,.18),rgba(255,107,154,.10))}

.insights{display:flex;flex-direction:column;gap:10px}
.ins{display:flex;gap:12px;padding:12px 14px;border-radius:12px;background:rgba(255,255,255,.04);border:1px solid var(--line)}
.ins .dot{width:10px;height:10px;border-radius:50%;margin-top:6px;flex:none}
.ins.good .dot{background:var(--good);box-shadow:0 0 10px var(--good)}
.ins.warn .dot{background:var(--warn);box-shadow:0 0 10px var(--warn)}
.ins.bad .dot{background:var(--bad);box-shadow:0 0 10px var(--bad)}
.ins.info .dot{background:var(--blue);box-shadow:0 0 10px var(--blue)}
.ins .t{font-weight:800}
.ins .d{color:var(--sub);font-size:12.5px}

.chips{display:flex;flex-wrap:wrap;gap:6px}
.chip{font-size:11.5px;padding:4px 9px;border-radius:8px;background:rgba(255,255,255,.06);border:1px solid var(--line)}
.chip b{color:var(--gold2)}

/* ---------- status pills ---------- */
.pill{display:inline-flex;align-items:center;gap:6px;font-size:12px;font-weight:800;padding:3px 10px;border-radius:999px;white-space:nowrap}
.pill::before{content:"";width:7px;height:7px;border-radius:50%;background:currentColor}
.st-top{color:var(--s-top);background:rgba(245,196,81,.14)}
.st-q25{color:var(--s-q25);background:rgba(56,217,150,.14)}
.st-med{color:var(--s-med);background:rgba(106,168,255,.14)}
.st-q75{color:var(--s-q75);background:rgba(167,139,250,.16)}
.st-late{color:var(--s-late);background:rgba(255,100,112,.15)}
.st-wait{color:var(--sub);background:rgba(255,255,255,.07)}

/* ---------- milestones ---------- */
.ms-grid{display:grid;grid-template-columns:repeat(2,minmax(0,1fr));gap:14px}
@media (max-width:980px){.ms-grid{grid-template-columns:1fr}}
.ms{padding:14px 16px;border-radius:14px;background:rgba(255,255,255,.045);border:1px solid var(--line)}
.ms-head{display:flex;align-items:center;gap:10px;margin-bottom:6px}
.ms-title{font-weight:800;font-size:14.5px;flex:1}
.ms-desc{color:var(--sub);font-size:12px;margin-bottom:6px}
.ms svg{width:100%;height:auto;display:block}
.ms-foot{display:flex;justify-content:space-between;color:var(--dim);font-size:11.5px;margin-top:2px}

/* ---------- table ---------- */
.tbl-wrap{overflow:auto;border-radius:12px;border:1px solid var(--line)}
table.tbl{border-collapse:separate;border-spacing:0;width:100%;font-size:12.8px}
.tbl th{position:sticky;top:0;z-index:2;background:#121a3c;color:var(--gold2);font-weight:800;text-align:left;padding:9px 10px;border-bottom:1px solid var(--line);white-space:nowrap}
.tbl td{padding:7px 10px;border-bottom:1px solid rgba(255,255,255,.06);vertical-align:middle}
.tbl tr:hover td{background:rgba(255,255,255,.03)}
.tbl td input,.tbl td select{width:100%}
.tbl .yr{white-space:nowrap;font-weight:800}
.tbl .yr small{display:block;color:var(--dim);font-weight:500}
.tbl tr.now td{background:rgba(245,196,81,.10)}
.tbl tr.now td:first-child{box-shadow:inset 4px 0 0 var(--gold)}
.tbl tr.past td{opacity:.95}
.tbl tr.future td{color:var(--sub)}
.phase{font-weight:800;font-size:11.5px;padding:2px 8px;border-radius:6px;white-space:nowrap}
.ph0{background:rgba(106,168,255,.15);color:#a9c9ff}
.ph1{background:rgba(61,214,198,.15);color:#8ff3e8}
.ph2{background:rgba(56,217,150,.15);color:#8ef0c3}
.ph3{background:rgba(245,196,81,.15);color:var(--gold2)}
.ph4{background:rgba(255,181,71,.17);color:#ffd08a}
.ph5{background:rgba(255,107,154,.15);color:#ffb3c9}
.ph6{background:rgba(167,139,250,.18);color:#d4c5ff}
.ph7{background:linear-gradient(135deg,rgba(245,196,81,.35),rgba(255,107,154,.3));color:#fff}

/* ---------- chart ---------- */
.chart-box svg{width:100%;height:auto;display:block}
.legend{display:flex;gap:14px;flex-wrap:wrap;font-size:12px;color:var(--sub);margin-top:8px}
.legend span{display:inline-flex;align-items:center;gap:6px}
.legend i{display:inline-block;width:18px;height:4px;border-radius:2px}

/* ---------- editor ---------- */
.prof-grid{display:grid;grid-template-columns:repeat(6,minmax(0,1fr));gap:12px}
@media (max-width:1100px){.prof-grid{grid-template-columns:repeat(3,minmax(0,1fr))}}
.prof-grid .w2{grid-column:span 2}
.empty{padding:40px;text-align:center;color:var(--sub)}
.empty .big{font-size:22px;font-weight:800;color:var(--text);margin-bottom:6px}

/* ---------- welcome ---------- */
.welcome{max-width:880px;margin:30px auto}
.welcome .lead{font-size:28px;font-weight:900;line-height:1.35;margin:0 0 10px;
  background:linear-gradient(90deg,#fff,var(--gold2),var(--pink));-webkit-background-clip:text;background-clip:text;color:transparent}
.steps{display:grid;grid-template-columns:repeat(3,minmax(0,1fr));gap:14px;margin:20px 0}
@media (max-width:760px){.steps{grid-template-columns:1fr}}
.step{padding:16px;border-radius:14px;background:rgba(255,255,255,.05);border:1px solid var(--line)}
.step .n{width:28px;height:28px;border-radius:50%;display:grid;place-items:center;font-weight:900;color:#1a1203;background:var(--gold);margin-bottom:8px}

/* ---------- toast / overlay ---------- */
.toast{position:fixed;right:22px;bottom:22px;z-index:50;padding:10px 16px;border-radius:12px;
  background:rgba(16,24,51,.95);border:1px solid var(--line);box-shadow:var(--shadow);font-weight:700;
  opacity:0;transform:translateY(10px);transition:.25s;pointer-events:none}
.toast.show{opacity:1;transform:none}
.toast.ok{border-color:rgba(56,217,150,.5)}
.toast.err{border-color:rgba(255,100,112,.6)}
.overlay{position:fixed;inset:0;z-index:60;display:grid;place-items:center;background:rgba(3,6,16,.78);backdrop-filter:blur(6px)}
.overlay .box{max-width:520px;padding:26px 28px;border-radius:18px;background:#101833;border:1px solid var(--line);box-shadow:var(--shadow);text-align:center}
.overlay .box h3{margin:0 0 8px;font-size:18px}

.save-ind{font-size:12px;color:var(--dim);min-width:84px;text-align:right}
.save-ind.saving{color:var(--warn)}
.save-ind.saved{color:var(--good)}

.notes{color:var(--sub);font-size:12.5px}
.notes li{margin:4px 0}
kbd{font-family:inherit;font-size:11px;padding:1px 6px;border-radius:5px;border:1px solid var(--line);background:rgba(255,255,255,.06)}

/* ---------- print ---------- */
@media print{
  body{background:#fff;color:#111}
  .topbar,.foot,.no-print,.toast{display:none !important}
  .card,.kpi,.ms,.ins,.step{background:#fff !important;border-color:#ccc !important;box-shadow:none !important;color:#111}
  .muted,.hint,.ins .d,.ms-desc,.kpi .k,.kpi .s{color:#444 !important}
  .main{padding:0;max-width:none}
  .card{break-inside:avoid}
  .tbl th{background:#eee;color:#111}
}

/* ===== 異動評価 ===== */
.mvb{display:inline-flex;align-items:center;gap:5px;font-size:11.5px;font-weight:800;padding:3px 9px;border-radius:999px;white-space:nowrap;border:1px solid transparent}
.mvb .mvs{letter-spacing:-1px}
.mvb.mv3{color:#1b1400;background:linear-gradient(135deg,#ffe9a3,#f5c451 55%,#ffb86b);box-shadow:0 0 14px rgba(245,196,81,.55)}
.mvb.mv2{color:#38d996;background:rgba(56,217,150,.14);border-color:rgba(56,217,150,.35)}
.mvb.mv1{color:#9fb6e8;background:rgba(106,168,255,.10)}
.mv-list{display:flex;flex-direction:column;gap:10px}
.mv{display:flex;gap:14px;padding:12px 14px;border-radius:14px;background:rgba(255,255,255,.03);border:1px solid var(--line)}
.mv-when{flex:none;width:64px;display:flex;flex-direction:column;align-items:center;justify-content:center;border-right:1px solid var(--line);padding-right:10px}
.mv-when b{font-size:16px;color:var(--gold2)}
.mv-when span{font-size:11px;color:var(--sub)}
.mv-body{flex:1;min-width:0}
.mv-head{display:flex;align-items:center;gap:10px;flex-wrap:wrap}
.mv-title{font-weight:800}
.mv-tags{display:flex;flex-wrap:wrap;gap:6px;margin-top:6px}
.mv-plain{color:var(--sub);font-size:12px;margin-top:4px}
.mv-praise{margin-top:6px;font-weight:800}
.mv-why{margin:4px 0 0 18px;padding:0;color:var(--sub);font-size:12.5px}
.mv.mv2.hi{background:linear-gradient(90deg,rgba(56,217,150,.10),rgba(255,255,255,.02));border-color:rgba(56,217,150,.35)}
.mv.mv2.hi .mv-praise{color:#7ef0bd}
.mv.mv3.hi{background:linear-gradient(90deg,rgba(245,196,81,.18),rgba(255,107,154,.06) 70%,rgba(255,255,255,.02));border-color:rgba(245,196,81,.6);box-shadow:0 0 24px rgba(245,196,81,.15)}
.mv.mv3.hi .mv-praise{color:#ffd76e;font-size:15px}
.mv.mv0 .mv-title,.mv.mv1 .mv-title{font-weight:600;color:#d5dbef}
.mv-headline{font-size:18px;font-weight:900;line-height:1.5}
.ins.gold .dot{background:#f5c451;box-shadow:0 0 12px #f5c451}
@media print{.mv,.mv.hi{background:#fff !important;border-color:#ccc !important;box-shadow:none !important}.mv-praise,.mv-headline{color:#111 !important}.mvb.mv3{box-shadow:none}}
'''

APP_JS = r''''use strict';
/* Career Compass ― 出世コース分析ツール
 * 外部通信なし・innerHTML 不使用（DOM API のみ）
 */
(function () {

  /* =====================================================================
   * 1. 基準データ（人事DB「組織・データ解説」を年次換算）
   *    [最速(上位5%), 速い(上位25%), 中央値, 遅め(上位75%)]  単位：年次（配属年=1年目）
   * ===================================================================== */
  const STAGES = [
    { key: 's0', label: '事務官', short: '事務官' },
    { key: 's1', label: '調査官・徴収官', short: '調査官' },
    { key: 's2', label: '上席・局主任', short: '上席・主任' },
    { key: 's3', label: '局係長・総括上席', short: '係長・総括' },
    { key: 's4', label: '統括・局主査', short: '統括・主査' },
    { key: 's5', label: '局課長補佐・署特官', short: '補佐・特官' },
    { key: 's6', label: '副署長', short: '副署長' },
    { key: 's7', label: '署長・局課長', short: '署長・課長' },
  ];

  const BENCH = {
    sendai: {
      label: '仙台局',
      ippan: { 1: [7, 8, 8, 9], 2: [9, 19, 20, 21], 3: [19, 19, 20, 22], 4: [21, 24, 27, 30], 5: [27, 28, 28, 29], 6: [32, 33, 35, 36], 7: [35, 35, 38, 38] },
      senka: { 1: [5, 5, 5, 6], 2: [8, 14, 15, 16], 3: [14, 15, 16, 17], 4: [18, 18, 21, 23], 5: [23, 24, 25, 25], 6: [26, 28, 30, 31], 7: [32, 32, 34, 35] },
    },
    zenkoku: {
      label: '全国',
      ippan: { 1: [7, 8, 8, 9], 2: [9, 19, 20, 22], 3: [17, 19, 20, 24], 4: [22, 25, 28, 32], 5: [27, 28, 28, 29], 6: [31, 31, 33, 35], 7: [35, 36, 37, 38] },
      senka: { 1: [5, 5, 5, 6], 2: [8, 14, 15, 17], 3: [13, 15, 16, 17], 4: [18, 19, 22, 26], 5: [22, 23, 24, 25], 6: [26, 27, 29, 31], 7: [31, 32, 33, 35] },
    },
  };
  // 経験系マイルストーン（実例からの推定）
  const EXP_BENCH = {
    kyoku: { ippan: [7, 8, 10, 13], senka: [5, 6, 8, 11] }, // 局（センター除く）在籍率 普78@8年目30%・普77@9年目37%・普75@11年目38%
    kanri: { ippan: [9, 12, 16, 20], senka: [7, 9, 13, 17] },
  };
  const PACES = [
    { key: 'top', idx: 0, label: '最速（上位5%）', cls: 'st-top', color: '#f5c451' },
    { key: 'q25', idx: 1, label: '速い（上位25%）', cls: 'st-q25', color: '#38d996' },
    { key: 'med', idx: 2, label: '標準（中央値）', cls: 'st-med', color: '#6aa8ff' },
    { key: 'q75', idx: 3, label: '遅め（上位75%）', cls: 'st-q75', color: '#a78bfa' },
  ];

  /* =====================================================================
   * 2. 入力の選択肢
   * ===================================================================== */
  const TRACKS = [
    { v: 'ippan', label: '普通科', base: 1941 },   // 普N期 → 配属 1941+N 年
    { v: 'senka', label: '専科（国税専門官）', base: 1970 }, // 専N期 → 配属 1970+N 年
    { v: 'other', label: '社会人・その他（専科基準で比較）', base: null },
  ];
  const SYSTEMS = {
    shisan: { label: '資産', dept: '資産（産1・産2・資産）', kyokuA: '局 資料調査課・資産課税課', kyokuB: '局 資産課税課', expert: '局 資料調査課／資産課税課／資産評価官', top: '局 資料調査課長・資産課税課長' },
    kojin: { label: '個人', dept: '個人課税', kyokuA: '局 資料調査課・個人課税課', kyokuB: '局 個人課税課', expert: '局 資料調査課／個人課税課', top: '局 個人課税課長' },
    hojin: { label: '法人', dept: '法人課税', kyokuA: '局 調査査察部・法人課税課', kyokuB: '局 法人課税課・調査部', expert: '局 調査部（調査・査察）／法人課税課', top: '局 調査部門の課長' },
    choshu: { label: '徴収', dept: '徴収・管理運営', kyokuA: '局 徴収部（特別整理）', kyokuB: '局 徴収課・管理運営課', expert: '局 徴収部（特別整理・徴収課）', top: '局 徴収部の課長' },
  };
  const ORGS = [
    { v: 'sho', label: '税務署' },
    { v: 'kyoku', label: '国税局' },
    { v: 'cho', label: '国税庁' },
    { v: 'takyoku', label: '他局' },
    { v: 'shinpan', label: '審判所' },
    { v: 'zeidai', label: '税務大学校' },
    { v: 'shukko', label: '出向（他省庁等）' },
  ];
  const DEPTS = [
    { v: 'shisan', label: '資産（相続・譲渡）', sys: 'shisan' },
    { v: 'kojin', label: '個人課税', sys: 'kojin' },
    { v: 'hojin', label: '法人課税', sys: 'hojin' },
    { v: 'choshu', label: '徴収・管理運営', sys: 'choshu' },
    { v: 'somu', label: '総務（署）' },
    { v: 'tokkan', label: '総特（総合特官付）' },
    { v: 'tokkan2', label: '特官付（産特・個特・法特・開特等）' },
    { v: 'shinri', label: '審理・評価・国際' },
    { v: 'k_shiryo', label: '局 資料調査課', kyoku: true, expert: true },
    { v: 'k_shisan', label: '局 資産課税課・資産評価官', kyoku: true, expert: true, sys: 'shisan' },
    { v: 'k_kazei', label: '局 課税部（個人・法人課税課・課税総括等）', kyoku: true, expert: true },
    { v: 'k_chosa', label: '局 調査部（大規模法人・国際）', kyoku: true, expert: true },
    { v: 'k_satsu', label: '局 査察部', kyoku: true, expert: true },
    { v: 'k_choshu', label: '局 徴収部（特別整理・徴収課等）', kyoku: true, expert: true },
    { v: 'k_shinri', label: '局 審理課・訟務・国際', kyoku: true, expert: true },
    { v: 'k_jinji', label: '局 人事課（人事第一・第二）', kyoku: true, kanri: true },
    { v: 'k_kanri', label: '局 総務部（総務・企画・会計等）', kyoku: true, kanri: true },
    { v: 'k_kansatsu', label: '局 監察官・監督評価官', kyoku: true },
    { v: 'center', label: '局 業務センター' },
    { v: 'k_other', label: '局 その他（広報・相談・厚生等）', kyoku: true },
    { v: 'chosei', label: '庁・審判所・税大・出向先の部署' },
    { v: 'kensyu', label: '研修（税大 本科等の受講）' },
    { v: 'other', label: 'その他' },
  ];
  const ROLES = [
    { v: 'jimukan', label: '事務官（役職なし）', stage: 0 },
    { v: 'kakaricho_s', label: '係長（署）', stage: 1 },
    { v: 'chokan', label: '調査官・徴収官・実査官・査察官', stage: 1 },
    { v: 'shunin', label: '主任（局）', stage: 2 },
    { v: 'joseki', label: '上席（署・局）', stage: 2 },
    { v: 'sokatsu', label: '総括上席（署）', stage: 3 },
    { v: 'kakaricho_k', label: '係長・主管・チーフ（局）', stage: 3 },
    { v: 'hosa_s', label: '総務課長補佐・調整官（署）', stage: 3 },
    { v: 'shusa', label: '主査（局）', stage: 4 },
    { v: 'toukatsu', label: '統括（署）', stage: 4 },
    { v: 'senmon', label: '専門官（審専・評専・国専・人専等）', stage: 4 },
    { v: 'sokatsu_k', label: '総括（局）・主任相談官', stage: 4 },
    { v: 'hosa_k', label: '課長補佐（局）・連絡調整官', stage: 5 },
    { v: 'tokkan', label: '特官・総合特官（署）', stage: 5 },
    { v: 'somukacho', label: '総務課長（署）', stage: 5 },
    { v: 'k_toukatsu', label: '統括・特官（局）', stage: 6 },
    { v: 'fukusho', label: '副署長', stage: 6 },
    { v: 'kacho', label: '課長・室長（局）', stage: 7 },
    { v: 'shocho', label: '署長', stage: 7 },
    { v: 'bucho', label: '部長・次長以上', stage: 7 },
    { v: 'none', label: '休職・研修・その他', stage: -1 },
  ];
  const ROLE = Object.fromEntries(ROLES.map(r => [r.v, r]));
  const DEPT = Object.fromEntries(DEPTS.map(d => [d.v, d]));
  const ORG = Object.fromEntries(ORGS.map(o => [o.v, o]));

  /* =====================================================================
   * 3. DOM ヘルパー（innerHTML を使わない）
   * ===================================================================== */
  const PROP_KEYS = new Set(['value', 'checked', 'selected', 'disabled', 'readOnly', 'type', 'min', 'max', 'step', 'placeholder', 'title', 'htmlFor', 'colSpan', 'rowSpan', 'tabIndex', 'id', 'name', 'accept']);
  function apply(el, p) {
    if (!p) return el;
    for (const k of Object.keys(p)) {
      const v = p[k];
      if (v === null || v === undefined || v === false) continue;
      if (k === 'class') el.className = v;
      else if (k === 'text') el.textContent = String(v);
      else if (k === 'style') Object.assign(el.style, v);
      else if (k === 'dataset') Object.assign(el.dataset, v);
      else if (k.startsWith('on') && typeof v === 'function') el.addEventListener(k.slice(2), v);
      else if (PROP_KEYS.has(k)) el[k] = v;
      else el.setAttribute(k, v === true ? '' : String(v));
    }
    return el;
  }
  function add(el, kids) {
    for (const c of kids) {
      if (c === null || c === undefined || c === false) continue;
      if (Array.isArray(c)) add(el, c);
      else if (c instanceof Node) el.appendChild(c);
      else el.appendChild(document.createTextNode(String(c)));
    }
    return el;
  }
  function h(tag, props, ...kids) { return add(apply(document.createElement(tag), props), kids); }
  const SVGNS = 'http://www.w3.org/2000/svg';
  function s(tag, attrs, ...kids) {
    const el = document.createElementNS(SVGNS, tag);
    if (attrs) for (const k of Object.keys(attrs)) {
      const v = attrs[k];
      if (v === null || v === undefined || v === false) continue;
      if (k === 'text') el.textContent = String(v);
      else if (k.startsWith('on') && typeof v === 'function') el.addEventListener(k.slice(2), v);
      else el.setAttribute(k, String(v));
    }
    return add(el, kids);
  }
  function clear(el) { while (el.firstChild) el.removeChild(el.firstChild); return el; }
  function opt(v, label, sel) { return h('option', { value: v, selected: sel === v, text: label }); }
  const $ = (id) => document.getElementById(id);

  /* =====================================================================
   * 4. 通信
   * ===================================================================== */
  const TOKEN = document.querySelector('meta[name="cc-token"]').getAttribute('content');
  let serverDead = false;
  async function api(path, body) {
    const init = { method: body === undefined ? 'GET' : 'POST', headers: { 'X-CC-Token': TOKEN } };
    if (body !== undefined) { init.headers['Content-Type'] = 'application/json'; init.body = JSON.stringify(body); }
    const res = await fetch(path, init);
    const data = await res.json().catch(() => ({}));
    if (!res.ok || data.ok === false) throw new Error(data.error || ('HTTP ' + res.status));
    return data;
  }

  /* ハートビート（Worker 優先：最小化時のタイマー間引き対策） */
  function startHeartbeat() {
    const onBeat = (ok) => { if (!ok) markDead(); };
    let worker = null;
    try {
      worker = new Worker('/hb.js?t=' + encodeURIComponent(TOKEN));
      worker.onmessage = (e) => { if (e.data === 'ok') missCount = 0; onBeat(e.data === 'ok'); };
      worker.onerror = () => { worker = null; fallback(); };
    } catch (e) { fallback(); }
    function fallback() {
      const beat = () => fetch('/api/ping', { method: 'POST', headers: { 'X-CC-Token': TOKEN } })
        .then(r => { if (r.ok) missCount = 0; onBeat(r.ok); }).catch(() => onBeat(false));
      beat(); setInterval(beat, 3000);
    }
    const bye = () => { try { navigator.sendBeacon('/api/bye?t=' + encodeURIComponent(TOKEN), new Blob(['bye'])); } catch (e) { /* noop */ } };
    window.addEventListener('pagehide', bye);
    window.addEventListener('beforeunload', bye);
  }
  let missCount = 0;
  function markDead() {
    missCount++;
    if (missCount < 3 || serverDead) return;
    serverDead = true;
    const ov = $('overlay');
    clear(ov);
    ov.appendChild(h('div', { class: 'box' },
      h('h3', { text: 'ツールは停止しています' }),
      h('div', { class: 'muted', text: 'このウィンドウを閉じ、もう一度 .pyw ファイルから起動してください。' })));
    ov.classList.remove('hidden');
  }

  /* =====================================================================
   * 5. 状態
   * ===================================================================== */
  const state = {
    profiles: [],
    cur: null,        // {id, meta:{}, records:[]}
    tab: 'dash',
    dirty: false,
    saveTimer: null,
  };
  const TABS = [
    { k: 'dash', label: 'ダッシュボード' },
    { k: 'edit', label: '職歴入力' },
    { k: 'future', label: '将来予測' },
    { k: 'moves', label: '異動評価' },
    { k: 'mile', label: 'マイルストーン' },
    { k: 'chart', label: 'チャート' },
    { k: 'route', label: '出世ルート' },
    { k: 'bench', label: '基準データ' },
  ];

  /* =====================================================================
   * 6. 年・和暦
   * ===================================================================== */
  function wareki(y) {
    if (y >= 2019) return 'R' + (y - 2018);
    if (y >= 1989) return 'H' + (y - 1988);
    return 'S' + (y - 1925);
  }
  function warekiLong(y) {
    if (y >= 2019) return '令和' + (y - 2018 === 1 ? '元' : (y - 2018)) + '年度';
    if (y >= 1989) return '平成' + (y - 1988 === 1 ? '元' : (y - 1988)) + '年度';
    return '昭和' + (y - 1925) + '年度';
  }
  function currentFY() { // 定期異動（7月）基準の年度
    const d = new Date();
    let y = d.getFullYear();
    const m = d.getMonth() + 1;
    if (m < 7 || (m === 7 && d.getDate() < 10)) y -= 1;
    return y;
  }
  function haizokuFromKi(track, ki) {
    const t = TRACKS.find(x => x.v === track);
    if (!t || !t.base || !ki) return null;
    return t.base + Number(ki);
  }

  /* =====================================================================
   * 7. 分析エンジン
   * ===================================================================== */
  function trackKey(meta) { return meta.track === 'ippan' ? 'ippan' : 'senka'; }
  function benchFor(meta) { return (BENCH[meta.bureau] || BENCH.sendai)[trackKey(meta)]; }

  function analyze(cur) {
    const meta = cur.meta;
    const base = Number(meta.haizoku) || null;
    const recs = (cur.records || []).filter(r => r.year).slice().sort((a, b) => a.year - b.year);
    const fy = currentFY();
    const c = base ? fy - base + 1 : null;
    const tk = trackKey(meta);
    const B = benchFor(meta);
    const sys = SYSTEMS[meta.system] || SYSTEMS.shisan;
    const nen = (y) => (base ? y - base + 1 : null);

    // 各記録に年次・ステージ
    const rows = recs.map(r => {
      const role = ROLE[r.role] || ROLE.jimukan;
      const dept = DEPT[r.dept] || DEPT.other;
      const isKyoku = ['kyoku', 'cho', 'takyoku'].includes(r.org) && r.dept !== 'center';
      return {
        ...r, nenji: nen(r.year), stage: role.stage, roleLabel: role.label, deptLabel: dept.label,
        isKyoku,
        isKanri: r.org === 'cho' || r.org === 'shukko' || !!dept.kanri,
        isOutside: ['cho', 'takyoku', 'shukko'].includes(r.org),
        isExpert: !!dept.expert && isKyoku,
        isSomu: r.org === 'sho' && r.dept === 'somu',
        isTokkanFu: r.dept === 'tokkan',
        ownSys: dept.sys === meta.system,
      };
    });
    const pastRows = rows.filter(r => r.year <= fy);
    let curStage = 0;
    for (const r of pastRows) if (r.stage > curStage) curStage = r.stage;

    // ステージ別の初到達
    const firstAt = {};
    for (let st = 1; st <= 7; st++) {
      const hit = pastRows.find(r => r.stage >= st);
      firstAt[st] = hit ? hit.nenji : null;
    }
    const firstFlag = (pred) => { const hit = pastRows.find(pred); return hit ? hit.nenji : null; };
    const expFirst = {
      kyoku: firstFlag(r => r.isKyoku),
      kanri: firstFlag(r => r.isKanri),
      outside: firstFlag(r => r.isOutside),
      expert: firstFlag(r => r.isExpert),
    };

    // マイルストーン評価
    const ms = [];
    for (let st = 1; st <= 7; st++) {
      ms.push(evalMilestone({
        key: 's' + st, kind: 'stage', stage: st, title: STAGES[st].label + 'に昇任', short: STAGES[st].short,
        band: B[st], at: firstAt[st], c, base, isNext: st === curStage + 1,
      }));
    }
    ms.push(evalMilestone({
      key: 'kyoku', kind: 'exp', short: '局入り', title: '国税局（庁・他局含む）へ初配属', band: EXP_BENCH.kyoku[tk], at: expFirst.kyoku, c, base,
      note: '業務センターは除く。総務系以外は調査官昇任後に上がるのが通例。',
      estimate: true,
    }));
    ms.push(evalMilestone({
      key: 'kanri', kind: 'exp', short: '管理部門', title: '管理部門（局 人事・総務・企画／国税庁）を経験', band: EXP_BENCH.kanri[tk], at: expFirst.kanri, c, base,
      note: '統括に早く上がる人の共通項。', estimate: true,
    }));

    // 総合スコア
    const counted = ms.filter(m => m.counted);
    let score = null;
    if (counted.length) {
      const wsum = counted.reduce((a, m) => a + m.weight, 0);
      score = Math.round(counted.reduce((a, m) => a + m.score * m.weight, 0) / wsum);
    }
    const verdict = { ...verdictOf(score) };

    // ペース別の期待ステージ
    const paceStage = (n, idx) => { let st = 0; for (let k = 1; k <= 7; k++) if (B[k][idx] <= n) st = k; return st; };
    let position = null;
    if (c) {
      const exp = PACES.map(p => paceStage(c, p.idx));
      position = { expected: exp, label: positionLabel(curStage, exp) };
    }

    const projected = counted.length > 0 && counted.every(m => !m.at);
    if (projected && score !== null) verdict.sub += '（来年度の見込み）';

    return { meta, base, fy, c, tk, B, sys, rows, pastRows, curStage, firstAt, expFirst, ms, score, verdict, position, paceStage };
  }

  // 年次 → スコア（最速=100, 上位25%=80, 中央値=60, 上位75%=40, 以降は減衰）
  function scoreAt(n, b) {
    const pts = [[b[0], 100], [b[1], 80], [b[2], 60], [b[3], 40], [b[3] + 4, 10]];
    if (n <= pts[0][0]) return 100;
    for (let i = 0; i < pts.length - 1; i++) {
      const [x0, y0] = pts[i], [x1, y1] = pts[i + 1];
      if (n <= x1) { if (x1 === x0) return y1; return y0 + (y1 - y0) * (n - x0) / (x1 - x0); }
    }
    return 5;
  }
  function gradeOf(n, b) {
    if (n <= b[0]) return { label: '最速圏', cls: 'st-top' };
    if (n <= b[1]) return { label: '先行', cls: 'st-q25' };
    if (n <= b[2]) return { label: '順調', cls: 'st-med' };
    if (n <= b[3]) return { label: '標準', cls: 'st-q75' };
    return { label: '遅れ', cls: 'st-late' };
  }
  function evalMilestone(m) {
    const b = m.band;
    const out = { ...m, counted: false, score: null, weight: m.kind === 'stage' ? 1 : 0.8 };
    if (m.at) {
      const g = gradeOf(m.at, b);
      out.status = g.label; out.cls = g.cls; out.score = scoreAt(m.at, b); out.counted = true;
      out.detail = m.at + '年目で達成';
    } else if (!m.c) {
      out.status = '未設定'; out.cls = 'st-wait'; out.detail = '配属年を入力してください';
    } else {
      const nx = m.c + 1; // 最短で来年度
      if ((m.c < b[1] - 1 && !m.isNext) || nx < b[0]) {
        out.status = 'これから'; out.cls = 'st-wait';
        out.detail = '目安 ' + (b[1] === b[2] ? b[1] + '年目' : b[1] + '〜' + b[2] + '年目') + '（あと' + Math.max(0, b[1] - m.c) + '年）';
      } else if (nx <= b[1]) {
        out.status = '射程内'; out.cls = 'st-q25'; out.score = scoreAt(nx, b); out.counted = m.isNext || m.c >= b[0];
        out.detail = '来年度達成なら「' + gradeOf(nx, b).label + '」';
      } else if (nx <= b[2]) {
        out.status = '勝負どき'; out.cls = 'st-med'; out.score = scoreAt(nx, b); out.counted = true;
        out.detail = '来年度達成で「' + gradeOf(nx, b).label + '」';
      } else if (nx <= b[3]) {
        out.status = '要注意'; out.cls = 'st-q75'; out.score = scoreAt(nx, b); out.counted = true;
        out.detail = '標準ラインの終盤（' + b[3] + '年目まで）';
      } else {
        out.status = '遅れ'; out.cls = 'st-late'; out.score = scoreAt(nx, b); out.counted = true;
        out.detail = '上位75%ライン（' + b[3] + '年目）を超過';
      }
      if (m.kind === 'stage' && !m.isNext && out.status !== 'これから' && out.status !== '遅れ' && out.status !== '要注意') {
        // 次の次以降は「これから」扱い
        out.status = 'これから'; out.cls = 'st-wait'; out.counted = false; out.score = null;
        out.detail = '目安 ' + (b[1] === b[2] ? b[1] + '年目' : b[1] + '〜' + b[2] + '年目');
      }
    }
    return out;
  }
  function verdictOf(score) {
    if (score === null) return { label: '判定前', sub: '職歴を入力すると判定します', cls: 'st-wait', color: '#a9b4d6' };
    if (score >= 90) return { label: '最速圏', sub: '上位5%水準のペース', cls: 'st-top', color: '#f5c451' };
    if (score >= 72) return { label: '先行', sub: '上位25%水準のペース', cls: 'st-q25', color: '#38d996' };
    if (score >= 57) return { label: '順調', sub: '中央値より速いペース', cls: 'st-med', color: '#6aa8ff' };
    if (score >= 42) return { label: '標準', sub: '中央値〜上位75%のペース', cls: 'st-q75', color: '#a78bfa' };
    return { label: '要巻き返し', sub: '標準ラインより遅れ', cls: 'st-late', color: '#ff6470' };
  }
  function positionLabel(st, exp) {
    if (st >= exp[0] && exp[0] > exp[1]) return '最速ペースと同位置';
    if (st >= exp[1]) return '速いペース以上の位置';
    if (st >= exp[2]) return '標準ペースの位置';
    if (st >= exp[3]) return '遅めペースの位置';
    return '遅めペースより後ろ';
  }


  /* =====================================================================
   * 異動評価：他の職員と比べて「凄い」異動だけを称賛し、それ以外は淡々と記録する
   *  tier 3 = 特筆（同期でも一握り） / 2 = 好異動（評価されている配置） / 1 = 着実 / 0 = 通常
   *  目安年次は普通科基準。専科は3年前倒しで判定（到達年数の差に合わせる）。
   * ===================================================================== */
  const TIERS = [
    { t: 0, label: '通常', star: '', cls: 'mv0' },
    { t: 1, label: '着実', star: '★', cls: 'mv1' },
    { t: 2, label: '好異動', star: '★★', cls: 'mv2' },
    { t: 3, label: '特筆', star: '★★★', cls: 'mv3' },
  ];
  // 配置先の評価基準（e = その年次以内なら特筆 / g = その年次以内なら好異動 / 以降 base）
  // 人事DB（H19〜R8）で実測した仙台局の実例。share は同期内の割合（cohort 実測）
  const DEST_RULES = {
    shukko: { name: '財務省・他省庁への出向', e: 99, g: 99, base: 3, why: '出向は局・庁の推薦で決まる選抜人事',
      stats: { desc: '普70（仙台局32名）は9年目で財務省主税局・主計局へ計2名（6%）が出向。2人とも5年目は普通の署配属（福島署 管運、釜石署 個人）で、出向後は主税局係長・国税庁参事官へ' } },
    cho: { name: '国税庁', e: 10, g: 99, base: 2, why: '国税庁勤務は各局から選ばれた職員のみ。早い年次ほど将来の幹部候補として扱われる',
      stats: { desc: '普70（仙台局32名）は9年目で国税庁1名・出向2名（計10%）が既に本庁・本省側にいて、16年目でも国税庁2名・出向1名。普75は11年目で0名。選ばれるのは9年目前後' } },
    k_jinji: { name: '局 人事課', e: 13, g: 99, base: 2, why: '人事課は局の人事を担う中枢で、各期の上位層から選ばれる。統括・課長補佐・署長への近道',
      stats: { n: 14, min: 10, med: 11, max: 16, what: '仙台局 人事課に係員・主任で入った実例', note: '係長での着任は19〜21年目',
        desc: '普75（仙台局37名）は11年目時点で4名（11%）が人事課主任' } },
    k_kanri: { name: '局 総務部（総務・企画・会計等）', e: 0, g: 9, base: 1, why: '局の管理部門は調査実績とは別軸の選抜',
      stats: { desc: '普77（仙台局68名）は9年目時点で総務部（総務・会計・厚生・営繕・システム）に8名（13%）、普75は11年目で総務課・システム2名。人事課以外の総務部は珍しくない' } },
    takyoku: { name: '他局（広域人事）', e: 0, g: 99, base: 2, why: '他局勤務は局の推薦による広域交流',
      stats: { desc: '普73（仙台局9名）は13年目で東京局 情報システムに1名、普70（32名）は16年目で熊本局に1名。同期の3〜10%程度で、情報システム・厚生など管理系の枠が多い' } },
    shinpan: { name: '国税不服審判所', e: 0, g: 99, base: 2, why: '審判所は法令解釈と事務の両面で選ばれる配置',
      stats: { desc: '仙台審判所の若手枠は管理課に毎年0〜1名で、R5〜R8は普76・普77・普79がいずれも7年目で着任（同期の1〜2%）。管理係長は14〜18年目、審査官は20年目以降のベテラン' } },
    zeidai: { name: '税務大学校（教育官・研修所）', e: 14, g: 99, base: 2, why: '教育官・研修所勤務は指名制。専門知識と人物の両面で評価されている',
      stats: { desc: '普77（仙台局68名）は9年目時点で税大仙台研修所が1名（1%）' } },
    k_shiryo: { name: '局 資料調査課', e: 9, g: 11, base: 1, why: '料調は資産・個人系統の調査の最高峰。若手で呼ばれるのは調査能力が抜けている証拠',
      stats: { min: 9, med: 11, desc: '仙台局 料調の実査官はR6〜R8の最年少が普通科9年目。普77（68名）は9年目時点で課税一部・二部の料調に計2名（3%）、普75（37名）は11年目で1名（3%）' } },
    k_satsu: { name: '局 査察部', e: 9, g: 11, base: 1, why: '査察は選抜色が強い部署。若手での配置は調査能力の評価が高い',
      stats: { desc: '普77（仙台局68名）は9年目時点で査察3名（4%）、普75は11年目で1名（3%）' } },
    k_chosa: { name: '局 調査部', e: 9, g: 11, base: 1, why: '大規模法人・国際の調査部門。若手での配置は法人系統の選抜',
      stats: { desc: '普75（仙台局37名）は11年目時点で調査部が2名（5%）' } },
    k_shisan: { name: '局 資産課税課・資産評価官', e: 0, g: 10, base: 1, why: '資産系統の主管課。若手での配置は企画・指導側の人材として見られている',
      stats: { desc: '普77の資産系統（仙台局3名）は9年目で2名が資産課税課の実査官、普78の資産系統（8名）は8年目で資産評価官1名（13%）。資産系統では9年目前後の主管課入りは標準的なルート' } },
    k_kazei: { name: '局 課税部の主管課', e: 9, g: 13, base: 1, why: '主管課は系統の企画・指導を担う。若手で入るのは将来の局幹部候補',
      stats: { desc: '普75（仙台局37名）は11年目時点で課税総括の実査官が1名（3%）、普70は16年目で局の実査官6名（19%）' } },
    k_shinri: { name: '局 審理課・訟務', e: 9, g: 13, base: 1, why: '審理・訟務は法令解釈の要。若手での配置は理論面の評価が高い',
      stats: { n: 17, min: 8, med: 15, max: 20, what: '仙台局 審理課の実査官に着任した実例（H24〜R8）', note: '専科は普通科換算',
        desc: '最年少はR8の普78（8年目）、次いで普70（9年目・のち訟務）' } },
    k_choshu: { name: '局 徴収部', e: 8, g: 11, base: 1, why: '特別整理・徴収課は徴収系統の選抜部署',
      stats: { desc: '普75（仙台局37名）は11年目時点で徴収部が3名（8%）' } },
    k_kansatsu: { name: '局 監察・監督評価', e: 0, g: 0, base: 1, why: '' },
    k_other: { name: '局 その他の課', e: 0, g: 0, base: 1, why: '' },
    tokkan: { name: '署 総特（総合特官付）', e: 6, g: 11, base: 1, why: '総特は署の大口・困難事案を扱う精鋭部署。上席・調整官のベテランが中心で、若手の席は署に1〜2しかない',
      stats: { n: 13, min: 6, med: 11, max: 17, what: '仙台局の総特（仙台中・盛岡・青森・山形署）に調査官以下で入った実例', note: '専科は普通科換算（+3年）',
        desc: '普77（仙台局68名）は9年目時点で総特が1名（1%）。ただし普70で9年目に総特だった1名は16年目も署の調査官で、総特に入った後の次の異動（局・料調）が本当の勝負' } },
    somu: { name: '署 総務課', e: 0, g: 0, base: 1, why: '',
      stats: { desc: '普70は5年目で16%、9年目で33%が署総務を経験（普79資産は7年目で4名中2名）。珍しくはないが、普70で5年目に署総務だった5名のうち3名がのちに局（人事課主任・実査官）へ上がっており、管理系への入口にはなっている' } },
    tokkan2: { name: '署 特官付（産特・個特・法特等）', e: 0, g: 0, base: 1, why: '',
      stats: { desc: '普70は5年目で4名（13%）が個特・法特・産特に在籍。その後局へ上がったのは1名で、総特ほどの選抜色はない' } },
    center: { name: '局 業務センター', e: 0, g: 0, base: 0, why: '',
      stats: { desc: '普77（仙台局68名）は9年目で13名（19%）、普75（37名）は11年目で10名（27%）がセンター。最も多い配置の一つ' } },
  };
  // 実際の異動の追跡（普70・仙台局32名を H27=5年目 → R1=9年目 → R8=16年目で追跡）
  const TRACKING = [
    ['5年目に局（消費税・料調）', '2名', '→ 9年目は署の調査官 → 16年目に署統括（最速）・料調主査', '最も強いサイン'],
    ['5年目は普通の署配属 → 9年目に国税庁・財務省', '3名', '→ 16年目も国税庁（会計課・参事官）・主税局係長', '本庁・本省組は9年目前後で選ばれ、それ以前の配置からは予測できない'],
    ['5年目に署総務', '5名', '→ 16年目に人事課主任1・局実査官2・センター1・署調査官1', '管理系への入口'],
    ['5年目に個特・法特・産特', '4名', '→ 16年目は局実査官1・署調査官3', '選抜色は弱い'],
    ['9年目に署総務主任', '10名（33%）', '→ 16年目に局実査官4・人事課主任1・署調査官3・係長1', '9年目の署総務は普通のローテーション'],
    ['9年目に仙台中署 総特 調査官', '1名', '→ 16年目は署調査官', '9年目での総特は出世を約束しない'],
    ['9年目に局（調査部・徴収部・総務部）', '5名', '→ 16年目は局実査官3・署調査官1・他局1', '局と署を行き来'],
  ];
  // 同期の配置分布（実測・仙台局）
  const COHORT_SNAPSHOTS = [
    { label: '普73（H26配属）R8＝13年目', total: 9, rows: [['業務センター', 2], ['署の調査官', 2], ['局 人事課 主任', 1], ['局 会計課 主任', 1], ['局 徴収部', 1], ['署 総務係長', 1], ['東京局（情報システム）', 1]] },
    { label: '普70（H23配属）R8＝16年目', total: 32, rows: [['署の調査官・徴収官', 12], ['局の実査官（課税総括・訟務・消費税・徴収管理）', 6], ['業務センター', 3], ['国税庁', 2], ['財務省 出向', 1], ['局 人事課 主任', 1], ['局 資料調査課 主査', 1], ['署 統括（最速クラス）', 1], ['署 総務係長', 1], ['その他・不明', 4]] },
    { label: '仙台審判所・局審理課の若手（H24〜R8）', total: 0, rows: [], note: '審判所 管理課：普76・普77・普79がいずれも7年目で着任（毎年0〜1名）。審理課 実査官：17例・8〜20年目（中央15）' },
    { label: '普78（R1配属）R8＝8年目', total: 64, rows: [['署の調査官・徴収官', 13], ['業務センター', 12], ['署 総務（主任・事務官）', 9], ['局 総務部（総務・会計・厚生）', 6], ['局 課税部の実査官（課税総括・個人・法人・消費税・評価）', 6], ['局 調査部', 2], ['局 徴収部', 2], ['局 審理課', 1], ['局 資料調査課（法人）', 1], ['局 査察', 1], ['署の事務官（調査部門）', 8], ['その他・不明', 3]] },
    { label: '普77（H30配属）R8＝9年目', total: 68, rows: [['署の調査官・徴収官', 22], ['業務センター', 13], ['局 総務部（総務・会計・厚生・営繕・システム）', 8], ['局 査察', 3], ['局 徴収部', 3], ['局 資産課税課 実査官', 2], ['局 個人課税課 実査官', 2], ['局 資料調査課（課税一部・二部）', 2], ['局 調査部・消費税・酒税', 3], ['署 総務 主任', 2], ['署 総特 調査官', 1], ['税大 仙台研修所', 1], ['その他・不明', 6]] },
    { label: '普75（H28配属）R8＝11年目', total: 37, rows: [['署の調査官・徴収官', 10], ['業務センター', 10], ['局 人事課 主任', 4], ['局 徴収部', 3], ['署 総務係長', 3], ['局 調査部', 2], ['局 総務課・システム 主任', 2], ['局 課税総括 実査官', 1], ['局 資料調査課（法人）', 1], ['局 査察', 1]] },
    { label: '普79 資産（R2配属）R8＝7年目', total: 4, rows: [['署 総務', 2], ['業務センター', 1], ['署 資産（産2）', 1]] },
  ];
  function moveTiming(n, tk) { return tk === 'ippan' ? n : n + 3; } // 専科は普通科換算で3年遅い扱い（＝基準を3年前倒し）

  function evalMoves(A) {
    const out = [];
    if (!A.base) return out;
    const tk = A.tk;
    let prev = null, maxStage = 0, kyokuSeen = false, kanriSeen = false;
    for (const r of A.pastRows) {
      const changed = !prev || prev.org !== r.org || (prev.place || '') !== (r.place || '') || prev.dept !== r.dept || (prev.deptText || '') !== (r.deptText || '') || prev.role !== r.role;
      const n = r.nenji;
      const nn = moveTiming(n, tk);
      const cands = [];
      // 1) 昇任の早さ
      if (r.stage > maxStage) {
        for (let st = maxStage + 1; st <= r.stage; st++) {
          const b = A.B[st];
          if (n <= b[0] && b[0] < b[2]) cands.push({ tier: 3, kind: '昇任', head: STAGES[st].label + 'に' + n + '年目で昇任', msg: '最速組と同じタイミング。同期の上位数%しかいない早さだ' });
          else if (n < b[2] && n <= b[1]) cands.push({ tier: 2, kind: '昇任', head: STAGES[st].label + 'に' + n + '年目で昇任', msg: '同期の中央値（' + b[2] + '年目）より早い。上位25%の昇任ペース' });
          else cands.push({ tier: n <= b[2] ? 1 : 0, kind: '昇任', head: STAGES[st].label + 'に昇任', msg: n <= b[2] ? '標準どおりのタイミング' : '' });
        }
        maxStage = r.stage;
      }
      // 2) 配置先の希少性
      if (changed) {
        let key = null;
        if (r.org === 'shukko') key = 'shukko';
        else if (r.org === 'cho') key = 'cho';
        else if (r.org === 'shinpan') key = 'shinpan';
        else if (r.org === 'zeidai' && r.dept !== 'kensyu') key = 'zeidai';
        else if (r.org === 'takyoku') key = DEST_RULES[r.dept] && r.dept.startsWith('k_') ? r.dept : 'takyoku';
        else if (DEST_RULES[r.dept]) key = r.dept;
        const sameDest = prev && prev.org === r.org && prev.dept === r.dept && (prev.place || '') === (r.place || '');
        if (key && !sameDest) {
          const R = DEST_RULES[key];
          let tier = R.base;
          if (R.e && nn <= R.e) tier = 3; else if (R.g && nn <= R.g) tier = Math.max(tier, 2);
          if (key === 'somu' && r.stage > 1) tier = 0; // 役付の署総務は通常ローテーション
          if (key === 'tokkan' && r.stage >= 2) tier = 1; // 上席以上での特官付は通常の配置
          let msg = tier >= 2 ? R.why : '';
          if (R.stats && tier >= 2 && !R.stats.n) msg = R.stats.desc + '。' + R.why;
          if (R.stats && R.stats.n && tier >= 2) {
            const S = R.stats, lab = tk === 'ippan' ? n + '年目' : n + '年目（普通科換算' + nn + '年目）';
            let cmp;
            if (nn < S.min) cmp = '実例の最速（' + S.min + '年目）より' + (S.min - nn) + '年早い。過去20年で前例のない早さ';
            else if (nn === S.min) cmp = '実例の最速（' + S.min + '年目）に並ぶ';
            else cmp = '実例の中央（' + S.med + '年目）より早い';
            msg = S.what + 'は' + S.n + '例、' + S.min + '〜' + S.max + '年目（中央' + S.med + '年目）。' + lab + 'は' + cmp + '。' + (S.desc ? S.desc + '。' : '') + R.why;
          }
          cands.push({ tier, kind: '配置', head: R.name + 'へ', msg, record: R.stats && nn < R.stats.min });
        }
        // 3) 局への初配属の早さ
        if (r.isKyoku && !kyokuSeen) {
          const b = EXP_BENCH.kyoku[tk];
          if (nn <= 5) cands.push({ tier: 3, kind: '局入り', head: n + '年目で局へ初配属', msg: '普70（仙台局32名）で5年目に局にいたのは2名（6%）だけで、その2名は16年目に署統括（最速）と料調主査になっている。最も強い出世のサイン' });
          else if (n <= b[0]) cands.push({ tier: 3, kind: '局入り', head: n + '年目で局へ初配属', msg: '局入りの最速組（' + b[0] + '年目）と同じ。署の調査で結果を出して早々に引き上げられた形だ' });
          else if (n < b[2]) cands.push({ tier: 2, kind: '局入り', head: n + '年目で局へ初配属', msg: '局入りの標準（' + b[2] + '年目前後）より早い' });
          else cands.push({ tier: 1, kind: '局入り', head: '局へ初配属', msg: '' });
        }
        // 4) 局内で続けて登用（課をまたいだ局→局）
        if (prev && prev.isKyoku && r.isKyoku && prev.dept !== r.dept && nn <= 14 && r.dept !== 'center') {
          cands.push({ tier: 2, kind: '局内登用', head: '局内で別の課へ', msg: '署に戻さず局で続けて使われるのは、局が手放したくない人材という評価' });
        }
        // 5) 管理部門の初経験
        if (r.isKanri && !kanriSeen) {
          const b = EXP_BENCH.kanri[tk];
          if (n <= b[1]) cands.push({ tier: 2, kind: '管理部門', head: n + '年目で管理部門を経験', msg: '管理部門経験の早い層（' + b[1] + '年目以内）。統括・補佐への昇任が早い人の共通項' });
        }
      }
      if (r.isKyoku) kyokuSeen = true;
      if (r.isKanri) kanriSeen = true;
      if (!changed && !cands.length) { prev = r; continue; }
      const best = cands.reduce((a, c) => (!a || c.tier > a.tier ? c : a), null);
      const tier = best ? best.tier : 0;
      const praises = cands.filter(c => c.tier >= 2 && c.msg);
      out.push({
        year: r.year, n, row: r, tier, T: TIERS[tier],
        title: describeDest(r),
        heads: cands.filter(c => c.tier >= 1).map(c => c.head),
        praise: praises.length ? praiseLine(tier, praises) : '',
        reasons: praises.map(c => c.msg),
        first: !prev,
      });
      prev = r;
    }
    return out;
  }
  function describeDest(r) {
    const org = ORG[r.org]?.label || '';
    const place = r.place || (r.org === 'sho' ? '' : org);
    return [place, r.deptText || (DEPT[r.dept]?.label || '').replace(/^局 /, ''), r.stage >= 0 ? STAGES[r.stage].short : ''].filter(Boolean).join(' ');
  }
  // 称賛の言い回し（同じ表現の繰り返しを避ける）
  function praiseLine(tier, list) {
    const top = list.filter(c => c.tier === tier).map(c => c.kind);
    if (tier >= 3) {
      if (list.some(c => c.record)) return 'これは凄い。過去20年の実例を塗り替える抜擢だ。';
      if (top.includes('配置')) return 'これは凄い異動だ。同期でもこの配置を経験できる人は限られる。';
      if (top.includes('昇任')) return '見事。この昇任の早さは同期の中でも際立っている。';
      return 'これは凄い。局への引き上げが最速クラスだ。';
    }
    const kinds = top;
    if (kinds.includes('昇任')) return '順調以上の昇任。きちんと評価されている。';
    if (kinds.includes('局内登用')) return '局での仕事ぶりが認められた異動だ。';
    return '良い異動だ。周りより一歩前に出ている。';
  }

  /* ---------- 気付き（ルールベース） ---------- */
  function buildInsights(x) {
    const out = [];
    const { meta, pastRows, c, fy, curStage, firstAt, expFirst, B, tk, sys, base } = x;
    if (!base) { out.push({ lv: 'info', t: '配属年（または期）を入力してください', d: '年次の計算と全ての判定の起点になります。' }); return out; }
    if (!pastRows.length) { out.push({ lv: 'info', t: '職歴を入力してください', d: '「職歴入力」タブの「配属から一括作成」で年度の行がまとめて作れます。' }); return out; }
    const yearOf = (n) => base + n - 1;

    // 次のステージ
    const nx = curStage + 1;
    if (nx <= 7) {
      const b = B[nx];
      if (c < b[1]) out.push({ lv: 'info', t: '次の目標：' + STAGES[nx].label, d: b[1] === b[2] ? ('速い人も標準の人も ' + b[1] + '年目（' + warekiLong(yearOf(b[1])) + '）。上位75%でも ' + b[3] + '年目までに到達します。') : ('速いペースは ' + b[1] + '年目（' + warekiLong(yearOf(b[1])) + '）、標準は ' + b[2] + '年目（' + warekiLong(yearOf(b[2])) + '）。') });
      else if (c < b[3]) out.push({ lv: 'warn', t: STAGES[nx].label + 'は勝負の時期', d: '中央値 ' + b[2] + '年目・上位75% ' + b[3] + '年目。来年度の昇任が分かれ目です。' });
      else out.push({ lv: 'bad', t: STAGES[nx].label + 'が標準ラインを超過', d: '上位75%ラインは ' + b[3] + '年目。評価・配置の見直し（局・管理部門経験）で巻き返しを。' });
    }

    // 局
    const kb = EXP_BENCH.kyoku[tk];
    if (expFirst.kyoku) {
      const g = gradeOf(expFirst.kyoku, kb);
      out.push({ lv: g.label === '遅れ' ? 'warn' : 'good', t: '局経験あり（' + expFirst.kyoku + '年目・' + g.label + '）', d: '局と署を交互に回るのが速い人の共通パターンです。' });
    } else if (c < kb[1] - 1) {
      out.push({ lv: 'info', t: '局入りの適期は ' + kb[1] + '〜' + kb[2] + '年目', d: warekiLong(yearOf(kb[1])) + '前後。総務系以外は調査官昇任後に上がるのが通例です。' });
    } else if (c <= kb[3]) {
      out.push({ lv: 'warn', t: '今が局入りの勝負年', d: '目安は ' + kb[1] + '〜' + kb[3] + '年目。自己申告で ' + sys.kyokuA + ' を第1希望に。調査官昇任と同時の局入り例が多いです。' });
    } else {
      out.push({ lv: 'bad', t: '局未経験のまま ' + c + '年目', d: '若手枠は外れつつあります。主査期（' + Math.max(c + 1, B[4][1] - 3) + '年目頃）に局へ入り直すルートに切り替えを。' });
    }

    // 管理部門
    const mb = EXP_BENCH.kanri[tk];
    if (expFirst.kanri) out.push({ lv: 'good', t: '管理部門の経験あり（' + expFirst.kanri + '年目）', d: '局の人事・総務・企画や国税庁の経験は、統括・補佐への近道です。' });
    else if (c >= mb[1] - 2) out.push({ lv: c > mb[3] ? 'warn' : 'info', t: '管理部門（人事・総務・企画／国税庁）が未経験', d: '速い人は ' + mb[1] + '〜' + mb[2] + '年目に1度経験しています。自己申告で「総務・人事も可」と書くと入口が広がります。' });

    // 総特・特官付の早期配置
    const moves = pastRows.filter(r => r.org !== 'zeidai');
    const firstPlace = moves.length ? moves[0].place : null;
    const firstMoveIdx = moves.findIndex(r => r.place !== firstPlace);
    if (firstMoveIdx >= 0 && moves.slice(firstMoveIdx, firstMoveIdx + 2).some(r => r.isTokkanFu)) {
      out.push({ lv: 'good', t: '初回異動で特官付（総特等）に配置', d: '若手の特官付は、局の資料調査課・査察へ上がる前段として使われる例があります（実例ベースの推定）。' });
    }

    // 外部経験
    if (expFirst.outside) out.push({ lv: 'good', t: '局外（国税庁・他局・出向）の経験あり', d: '局課長クラス以上に上がる前の加点要素とみられます。' });

    // 専門部署
    if (expFirst.expert) out.push({ lv: 'good', t: '局の専門部署を経験（' + expFirst.expert + '年目）', d: '資料調査課・課税部・調査部などの経験は、主査・総括として戻る足掛かりになります。' });

    // 同一所属の長期滞留
    let run = 1, maxRun = 1, runPlace = null;
    for (let i = 1; i < pastRows.length; i++) {
      if (pastRows[i].place && pastRows[i].place === pastRows[i - 1].place && pastRows[i].year === pastRows[i - 1].year + 1) { run++; if (run > maxRun) { maxRun = run; runPlace = pastRows[i].place; } } else run = 1;
    }
    if (maxRun >= 5) out.push({ lv: 'warn', t: runPlace + ' に ' + maxRun + '年連続', d: '同一所属の長期在籍は、配置の幅の面で不利になりやすいです。' });

    // 系統一致率
    const shoYears = pastRows.filter(r => r.org === 'sho' && DEPT[r.dept] && DEPT[r.dept].sys);
    if (shoYears.length >= 3) {
      const own = shoYears.filter(r => r.ownSys).length / shoYears.length;
      if (own < 0.5) out.push({ lv: 'info', t: '署での' + sys.label + '系統の在籍率 ' + Math.round(own * 100) + '%', d: '系統を跨ぐ経験は幅になりますが、専門性の評価では' + sys.label + 'の実績が軸になります。' });
    }
    // 先行マイルストーン
    const fast = x.ms.filter(m => m.at && (m.status === '最速圏' || m.status === '先行'));
    if (fast.length) out.push({ lv: 'good', t: fast.map(m => m.short).join('・') + 'で先行', d: '上位25%以内のペースで達成しています。' });
    return out;
  }

  /* ---------- 出世ルート生成 ---------- */
  function suggest(stage, k, sys, pace) {
    if (pace === 'fast') {
      switch (stage) {
        case 0: return k < 4 ? '署 ' + sys.dept + '（事務官）' : '署 ' + sys.dept + '／特官付・総務（初回異動）';
        case 1: return k < 3 ? sys.kyokuA + '（実査官）' : (k < 5 ? '局 総務部（人事・企画）主任／国税庁' : '大規模署 ' + sys.dept + '（調査官）');
        case 2: return k < 2 ? '大規模署 ' + sys.dept + ' 上席' : sys.kyokuB + ' 主任・上席';
        case 3: return k < 1 ? sys.kyokuB + ' 係長' : '大規模署 総括上席／' + sys.kyokuB + ' 係長';
        case 4: return k < 2 ? '大規模署 ' + sys.label + 'ナンバー統括' : (k < 4 ? sys.kyokuB + '・資料調査課 主査' : '大規模署 ' + sys.label + ' 筆頭統括');
        case 5: return k < 2 ? '局 課長補佐・総括' : '大規模署 特官／総合特官';
        case 6: return k < 2 ? '中規模署 副署長' : '大規模署 副署長';
        default: return k < 2 ? sys.top + '（局課長）' : '署長';
      }
    }
    switch (stage) {
      case 0: return '署 ' + sys.dept + '（事務官）';
      case 1: return '署 ' + sys.dept + '（調査官）';
      case 2: return '署 ' + sys.dept + ' 上席';
      case 3: return '署 総括上席／局 係長';
      case 4: return '中小規模署 ' + sys.label + ' 統括';
      case 5: return '署 特官';
      case 6: return '副署長';
      default: return '署長';
    }
  }
  function buildRoute(A) {
    if (!A.base) return [];
    const B = A.B;
    const maxN = Math.max(38, (A.c || 0) + 3);
    const rows = [];
    const stageStart = (idx) => { const m = {}; for (let k = 0; k <= 7; k++) m[k] = k === 0 ? 1 : B[k][idx]; return m; };
    const fastStart = stageStart(1), stdStart = stageStart(2);
    const recByYear = {};
    for (const r of A.rows) recByYear[r.year] = recByYear[r.year] || r;
    for (let n = 1; n <= maxN; n++) {
      const y = A.base + n - 1;
      const st = PACES.map(p => A.paceStage(n, p.idx));
      const fs = st[1], ss = st[2];
      const rec = recByYear[y] || null;
      let judge = null;
      if (rec && rec.stage >= 0 && y <= A.fy) {
        const u = maxStageUntil(A.rows, y);
        if (u >= st[0] && st[0] > st[1]) judge = { label: '最速圏', cls: 'st-top' };
        else if (u >= st[1]) judge = { label: u > st[2] ? '先行' : '順調', cls: u > st[2] ? 'st-q25' : 'st-med' };
        else if (u >= st[2]) judge = { label: '標準', cls: 'st-med' };
        else if (u >= st[3]) judge = { label: '遅め', cls: 'st-q75' };
        else judge = { label: '遅れ', cls: 'st-late' };
      }
      rows.push({
        n, y, st, fastStage: fs, stdStage: ss,
        fastPlace: suggest(fs, n - fastStart[fs], A.sys, 'fast'),
        stdPlace: suggest(ss, n - stdStart[ss], A.sys, 'std'),
        rec, judge, isNow: y === A.fy, isPast: y < A.fy,
      });
    }
    return rows;
  }
  function maxStageUntil(rows, y) { let m = 0; for (const r of rows) if (r.year <= y && r.stage > m) m = r.stage; return m; }

  /* =====================================================================
   * 8. 共通 UI
   * ===================================================================== */
  function toast(msg, kind) {
    const t = $('toast');
    t.textContent = msg; t.className = 'toast show ' + (kind || '');
    clearTimeout(toast._t); toast._t = setTimeout(() => { t.className = 'toast'; }, 2200);
  }
  function rng(a, b) { return a === b ? a + '年目' : a + '〜' + b + '年目'; }
  function pill(label, cls) { return h('span', { class: 'pill ' + cls, text: label }); }
  function card(title, ...kids) { return h('section', { class: 'card' }, title ? h('h2', { text: title }) : null, ...kids); }

  function renderTabs() {
    const nav = clear($('tabs'));
    for (const t of TABS) {
      nav.appendChild(h('button', {
        class: 'tab' + (state.tab === t.k ? ' active' : ''), text: t.label, type: 'button',
        onclick: () => { state.tab = t.k; render(); },
      }));
    }
  }
  function renderTopActions() {
    const box = clear($('topActions'));
    const sel = h('select', { title: 'プロファイル切替', onchange: (e) => { if (e.target.value === '__new') newProfile(); else loadProfile(e.target.value); } });
    if (!state.profiles.length) sel.appendChild(opt('', '（プロファイルなし）', ''));
    for (const p of state.profiles) sel.appendChild(opt(p.id, (p.name || '無題') + (p.ki ? '（' + p.ki + '）' : ''), state.cur && state.cur.id));
    sel.appendChild(opt('__new', '＋ 新規プロファイル', null));
    box.appendChild(sel);
    box.appendChild(h('span', { class: 'save-ind', id: 'saveInd' }));
    box.appendChild(h('button', { class: 'btn small', type: 'button', text: '印刷', title: 'レポートを印刷／PDF保存', onclick: () => window.print() }));
    box.appendChild(h('button', { class: 'btn small danger', type: 'button', text: '終了', title: 'ツールを終了', onclick: quitApp }));
  }
  async function quitApp() {
    if (state.dirty) await saveNow();
    try { await api('/api/quit', {}); } catch (e) { /* noop */ }
    serverDead = true;
    const ov = $('overlay'); clear(ov);
    ov.appendChild(h('div', { class: 'box' }, h('h3', { text: '終了しました' }), h('div', { class: 'muted', text: 'このウィンドウは自動で閉じます。閉じない場合は右上の × で閉じてください。' })));
    ov.classList.remove('hidden');
    setTimeout(() => window.close(), 400);
  }
  function setSaveInd(kind) {
    const el = $('saveInd'); if (!el) return;
    el.className = 'save-ind ' + kind;
    el.textContent = kind === 'saving' ? '保存中…' : kind === 'saved' ? '✓ 保存済み' : kind === 'dirty' ? '未保存' : '';
  }

  function render() {
    renderTabs(); renderTopActions();
    const main = clear($('main'));
    $('foot').textContent = '基準：人事DB（H19〜R8）を集計・年次換算した目安です。人事評価・定員・家庭事情は反映していません。データは このPC 内（' + (window.__dataDir || 'ローカル') + '）にだけ保存されます。';
    if (!state.cur) { main.appendChild(viewWelcome()); return; }
    const A = analyze(state.cur);
    const views = { dash: viewDash, edit: viewEdit, future: viewFuture, moves: viewMoves, mile: viewMile, chart: viewChart, route: viewRoute, bench: viewBench };
    main.appendChild((views[state.tab] || viewDash)(A));
  }

  /* =====================================================================
   * 9. 画面：ようこそ
   * ===================================================================== */
  function viewWelcome() {
    return h('div', { class: 'welcome' },
      h('div', { class: 'card' },
        h('p', { class: 'lead', text: '自分の異動を入れるだけで、出世ペースが「順調かどうか」分かる。' }),
        h('div', { class: 'muted', text: '人事DB（H19〜R8）の到達年数・実例をもとに、配属から署長までのルートと、いまの位置を判定します。データは外部へ送信されません。' }),
        h('div', { class: 'steps' },
          step(1, 'プロファイル作成', '採用区分・期・系統を入れると配属年が自動で決まります。'),
          step(2, '職歴を入力', '「配属から一括作成」で年度の行ができます。各年の所属・部門・役職を選ぶだけ。'),
          step(3, '判定とルート', 'ダッシュボード・マイルストーン・出世ルートで現在地と次の一手を確認。')),
        h('div', { class: 'row' },
          h('button', { class: 'btn primary', type: 'button', text: '新しいプロファイルを作る', onclick: newProfile }),
          h('button', { class: 'btn', type: 'button', text: 'サンプルで試す', onclick: loadSample }),
          h('label', { class: 'btn', text: 'TSVを読み込む' }, h('input', { type: 'file', accept: '.tsv,.txt', class: 'hidden', onchange: importTsv })))));
    function step(n, t, d) { return h('div', { class: 'step' }, h('div', { class: 'n', text: n }), h('div', { style: { fontWeight: 800 }, text: t }), h('div', { class: 'muted', text: d })); }
  }

  /* =====================================================================
   * 10. 画面：ダッシュボード
   * ===================================================================== */
  function viewDash(A) {
    const m = A.meta;
    const tr = TRACKS.find(t => t.v === m.track);
    const wrap = h('div', { class: 'grid' });
    const v = A.verdict;
    const hero = card(null,
      h('div', { class: 'hero' },
        gauge(A.score, v),
        h('div', { class: 'hero-info' },
          h('div', { class: 'muted', text: '出世ペース判定' }),
          h('div', { class: 'verdict', style: { color: v.color }, text: v.label }),
          h('div', { class: 'verdict-sub', text: v.sub + (A.score !== null ? '（順調度 ' + A.score + '）' : '') }),
          h('div', { class: 'hero-tags' },
            h('span', { class: 'tag gold', text: (m.name || '無題') }),
            h('span', { class: 'tag', text: tr ? tr.label.replace(/（.*/, '') + (m.ki ? m.ki + '期' : '') : '' }),
            h('span', { class: 'tag teal', text: (SYSTEMS[m.system] || SYSTEMS.shisan).label + '系統' }),
            h('span', { class: 'tag', text: '比較基準：' + (BENCH[m.bureau] || BENCH.sendai).label }),
            m.goal ? h('span', { class: 'tag pink', text: '目標：' + m.goal }) : null),
          A.position ? h('div', { class: 'muted', text: '現在位置：' + A.position.label }) : null)));
    const nextMs = A.ms.find(x => x.kind === 'stage' && x.isNext);
    const kpis = h('div', { class: 'kpis' },
      kpi('現在の年次', A.c ? A.c + '年目' : '—', A.base ? warekiLong(A.fy) + '（配属 ' + wareki(A.base) + '）' : '配属年未設定', true),
      kpi('現在のステージ', STAGES[A.curStage].label, '入力済みの最高役職'),
      kpi('次の目標', nextMs ? STAGES[nextMs.stage].short : '到達済み', nextMs ? ('目安 ' + rng(nextMs.band[1], nextMs.band[2]) + '（' + warekiLong(A.base + nextMs.band[1] - 1) + '〜）') : ''),
      kpi('局・管理部門の経験', (A.expFirst.kyoku ? '局✓' : '局−') + ' ' + (A.expFirst.kanri ? '管理✓' : '管理−'), (A.expFirst.kyoku ? '局初配属 ' + A.expFirst.kyoku + '年目' : '局は未経験') + (A.expFirst.kanri ? '／管理 ' + A.expFirst.kanri + '年目' : '')));
    wrap.appendChild(h('div', { class: 'grid g-dash' }, hero, card('サマリー', kpis, h('div', { style: { height: '12px' } }), miniHistory(A))));
    const ins = buildInsights({ ...A });
    wrap.appendChild(h('div', { class: 'grid g2' },
      card('気付き・次の一手', h('div', { class: 'insights' }, ins.map(i => h('div', { class: 'ins ' + i.lv }, h('span', { class: 'dot' }), h('div', null, h('div', { class: 't', text: i.t }), h('div', { class: 'd', text: i.d })))))),
      card('マイルストーン概況', msSummary(A))));
    const mvs = evalMoves(A).filter(x => x.tier >= 2).sort((a, b) => b.tier - a.tier || b.year - a.year);
    wrap.appendChild(card('異動ハイライト', mvs.length ? h('div', { class: 'mv-list' }, mvs.slice(0, 3).map(x => moveCard(x, A))) :
      h('div', { class: 'muted', text: A.pastRows.length ? '特筆・好異動に当たる異動はまだない。各異動の評価は「異動評価」タブ。' : '職歴を入力すると異動ごとに評価します。' })));
    wrap.appendChild(card('キャリアチャート（概観）', chartSvg(A, true), chartLegend()));
    return wrap;
  }
  function kpi(k, v, sub, accent) { return h('div', { class: 'kpi' + (accent ? ' accent' : '') }, h('div', { class: 'k', text: k }), h('div', { class: 'v', text: v }), h('div', { class: 's', text: sub || '' })); }
  function miniHistory(A) {
    if (!A.pastRows.length) return h('div', { class: 'muted', text: '職歴が未入力です。' });
    return h('div', { class: 'chips' }, A.pastRows.slice(-10).map(r =>
      h('span', { class: 'chip' }, h('b', { text: wareki(r.year) }), ' ' + (r.place || ORG[r.org]?.label || '') + ' ' + (r.deptText || '') + ' ' + (r.stage >= 0 ? STAGES[r.stage].short : ''))));
  }
  function msSummary(A) {
    const t = h('table', { class: 'tbl' },
      h('thead', null, h('tr', null, h('th', { text: 'マイルストーン' }), h('th', { text: '目安（速い〜標準）' }), h('th', { text: '状況' }), h('th', { text: '判定' }))));
    const tb = h('tbody');
    for (const m of A.ms) {
      tb.appendChild(h('tr', null,
        h('td', { text: m.title }),
        h('td', { text: rng(m.band[1], m.band[2]) + (m.estimate ? '（推定）' : '') }),
        h('td', { class: 'muted', text: m.detail || '' }),
        h('td', null, pill(m.status, m.cls))));
    }
    t.appendChild(tb);
    return h('div', { class: 'tbl-wrap' }, t);
  }
  function gauge(score, v) {
    const R = 78, C = 2 * Math.PI * R, val = score === null ? 0 : Math.max(0, Math.min(100, score));
    const gid = 'gg' + Math.random().toString(36).slice(2, 7);
    return s('svg', { class: 'gauge', viewBox: '0 0 200 200', role: 'img', 'aria-label': '順調度' },
      s('defs', null, s('linearGradient', { id: gid, x1: '0', y1: '0', x2: '1', y2: '1' },
        s('stop', { offset: '0%', 'stop-color': '#ffdf8a' }), s('stop', { offset: '55%', 'stop-color': v.color }), s('stop', { offset: '100%', 'stop-color': '#ff6b9a' }))),
      s('circle', { cx: 100, cy: 100, r: R, fill: 'none', stroke: 'rgba(255,255,255,.08)', 'stroke-width': 16 }),
      s('circle', { cx: 100, cy: 100, r: R, fill: 'none', stroke: 'url(#' + gid + ')', 'stroke-width': 16, 'stroke-linecap': 'round', 'stroke-dasharray': (C * val / 100) + ' ' + C, transform: 'rotate(-90 100 100)' }),
      s('text', { x: 100, y: 98, 'text-anchor': 'middle', 'font-size': 44, 'font-weight': 900, fill: '#fff', text: score === null ? '—' : score }),
      s('text', { x: 100, y: 124, 'text-anchor': 'middle', 'font-size': 12, fill: '#a9b4d6', text: '順調度' }));
  }

  /* =====================================================================
   * 11. 画面：職歴入力
   * ===================================================================== */
  function viewEdit(A) {
    const cur = state.cur, m = cur.meta;
    const wrap = h('div', { class: 'grid' });
    // プロファイル
    const onMeta = (k, conv) => (e) => {
      const val = conv ? conv(e.target.value) : e.target.value;
      m[k] = val;
      if ((k === 'track' || k === 'ki') && m.track !== 'other') {
        const hz = haizokuFromKi(m.track, m.ki);
        if (hz) m.haizoku = hz;
      }
      markDirty(); render();
    };
    const yearOpts = [];
    for (let y = currentFY(); y >= 1975; y--) yearOpts.push(opt(String(y), wareki(y) + '（' + y + '）', String(m.haizoku || '')));
    const prof = card('プロファイル',
      h('div', { class: 'prof-grid' },
        h('label', { class: 'fld w2' }, '表示名', h('input', { value: m.name || '', placeholder: '例：自分', onchange: onMeta('name') })),
        h('label', { class: 'fld' }, '採用区分', sel(TRACKS.map(t => [t.v, t.label]), m.track, onMeta('track'))),
        h('label', { class: 'fld' }, '期', h('input', { type: 'number', min: 1, max: 120, value: m.ki || '', placeholder: '例：79', onchange: onMeta('ki', v => v ? Number(v) : '') })),
        h('label', { class: 'fld' }, '配属年（1年目）', h('select', { onchange: onMeta('haizoku', v => Number(v)) }, opt('', '選択', String(m.haizoku || '')), yearOpts)),
        h('label', { class: 'fld' }, '系統', sel(Object.entries(SYSTEMS).map(([k, v]) => [k, v.label]), m.system, onMeta('system'))),
        h('label', { class: 'fld' }, '比較基準', sel([['sendai', '仙台局'], ['zenkoku', '全国']], m.bureau, onMeta('bureau'))),
        h('label', { class: 'fld' }, '配属時の年齢', h('input', { type: 'number', min: 15, max: 60, value: m.age0 || '', placeholder: m.track === 'ippan' ? '19' : '23', onchange: onMeta('age0', v => v ? Number(v) : '') })),
        h('label', { class: 'fld w2' }, '目標ポスト（任意）', h('input', { value: m.goal || '', placeholder: '例：局 資料調査課', onchange: onMeta('goal') })),
        h('label', { class: 'fld w2' }, 'メモ（任意）', h('input', { value: m.note || '', onchange: onMeta('note') }))),
      h('div', { class: 'hint', style: { marginTop: '8px' }, text: '配属年は「税務署に初めて配属された年度」＝1年目です（普通科N期＝' + '1941+N年、専科N期＝1970+N年で自動入力）。' }));
    wrap.appendChild(prof);

    // 職歴テーブル
    const recs = cur.records;
    recs.sort((a, b) => (a.year || 0) - (b.year || 0));
    const tb = h('tbody');
    const mvMap = new Map(evalMoves(A).map(x => [x.year, x]));
    recs.forEach((r, i) => tb.appendChild(editRow(r, i, A, mvMap.get(r.year))));
    const t = h('table', { class: 'tbl' },
      h('thead', null, h('tr', null,
        h('th', { text: '年度' }), h('th', { text: '年次' }), h('th', { text: '機関' }), h('th', { text: '所属（署名等）' }),
        h('th', { text: '部門分類' }), h('th', { text: '部門（原文）' }), h('th', { text: '役職' }), h('th', { text: '評価' }), h('th', { text: 'メモ' }), h('th', { text: '' }))),
      tb);
    const tools = h('div', { class: 'row no-print', style: { marginBottom: '10px' } },
      h('button', { class: 'btn primary', type: 'button', text: '配属から一括作成', title: '配属年〜今年度までの空き年度に行を作ります', onclick: bulkCreate }),
      h('button', { class: 'btn teal', type: 'button', text: '＋ 次年度を追加', onclick: addNextYear }),
      h('span', { class: 'spacer' }),
      h('button', { class: 'btn small', type: 'button', text: 'TSV書き出し', onclick: exportTsv }),
      h('label', { class: 'btn small', text: 'TSV読み込み' }, h('input', { type: 'file', accept: '.tsv,.txt', class: 'hidden', onchange: importTsv })),
      h('button', { class: 'btn small danger', type: 'button', text: 'このプロファイルを削除', onclick: deleteProfile }));
    wrap.appendChild(card('職歴（毎年7月の異動後の配置）', tools,
      recs.length ? h('div', { class: 'tbl-wrap' }, t) : h('div', { class: 'empty' }, h('div', { class: 'big', text: 'まだ職歴がありません' }), h('div', { text: '「配属から一括作成」で年度の行をまとめて作れます。' })),
      h('div', { class: 'hint', style: { marginTop: '10px' }, text: '入力のコツ：変わらない年は同じ内容のままでOK（行をコピーするには「＋ 次年度を追加」）。局の業務センターは「局 業務センター」を選ぶと局経験に数えません。' })));
    return wrap;
  }
  function sel(pairs, value, onchange) { return h('select', { onchange }, pairs.map(([v, l]) => opt(v, l, value))); }
  // 部門（原文）から部門分類を推定（入力時のみ）
  function guessDept(org, t) {
    t = (t || '').trim(); if (!t) return null;
    if (['kyoku', 'takyoku'].includes(org)) {
      const rules = [[/監察|監督評価/, 'k_kansatsu'], [/人[12一二]|総人|人事/, 'k_jinji'], [/料/, 'k_shiryo'], [/査察|調察|察[0-9０-９一-九]/, 'k_satsu'],
        [/資産課税|課資|資評|資産評価/, 'k_shisan'], [/審理|訟|課審/, 'k_shinri'], [/特整|徴/, 'k_choshu'], [/セ|センター/, 'center'],
        [/総総|総企|企画|会計|総務/, 'k_kanri'], [/調査部|調[一二三1-3]|調国|調管/, 'k_chosa'], [/課[個法]|課総|課一|課二/, 'k_kazei']];
      for (const [re, v] of rules) if (re.test(t)) return v;
      return null;
    }
    if (org === 'sho') {
      const rules = [[/総特|総合特/, 'tokkan'], [/産特|個特|法特|開特|源特|徴特|特官|特[0-9０-９]?$/, 'tokkan2'], [/^総|総務/, 'somu'], [/審|評価|国際/, 'shinri'],
        [/産|資産|譲/, 'shisan'], [/個/, 'kojin'], [/法/, 'hojin'], [/徴|管運|管理/, 'choshu']];
      for (const [re, v] of rules) if (re.test(t)) return v;
    }
    return null;
  }
  function editRow(r, i, A, mv) {
    const upd = (k, conv) => (e) => {
      r[k] = conv ? conv(e.target.value) : e.target.value;
      if (k === 'deptText') { const g = guessDept(r.org, r.deptText); if (g && g !== r.dept) { r.dept = g; toast('部門分類を「' + DEPT[g].label + '」にしました', 'ok'); render(); } }
      markDirty(); if (k === 'year' || k === 'role' || k === 'org' || k === 'dept') render();
    };
    const n = A.base && r.year ? r.year - A.base + 1 : null;
    const yOpts = [];
    const from = (A.base || currentFY()) - 2, to = currentFY() + 2;
    for (let y = to; y >= from; y--) yOpts.push(opt(String(y), wareki(y) + '（' + y + '）', String(r.year || '')));
    return h('tr', { class: r.year === A.fy ? 'now' : '' },
      h('td', null, h('select', { onchange: upd('year', Number), style: { minWidth: '112px' } }, yOpts)),
      h('td', { class: 'yr', text: n ? n + '年目' : '—' }),
      h('td', null, sel(ORGS.map(o => [o.v, o.label]), r.org, upd('org'))),
      h('td', null, h('input', { value: r.place || '', placeholder: '例：盛岡署', onchange: upd('place'), style: { minWidth: '110px' } })),
      h('td', null, sel(DEPTS.map(d => [d.v, d.label]), r.dept, upd('dept'))),
      h('td', null, h('input', { value: r.deptText || '', placeholder: '例：産2', onchange: upd('deptText'), style: { minWidth: '70px' } })),
      h('td', null, sel(ROLES.map(x => [x.v, x.label]), r.role, upd('role'))),
      h('td', null, mv && mv.tier >= 2 ? mvBadge(mv, true) : h('span', { class: 'muted', text: mv ? (mv.tier === 1 ? '着実' : '—') : '' })),
      h('td', null, h('input', { value: r.memo || '', onchange: upd('memo'), style: { minWidth: '120px' } })),
      h('td', null, h('button', { class: 'btn small icon danger', type: 'button', title: 'この行を削除', text: '✕', onclick: () => { state.cur.records.splice(state.cur.records.indexOf(r), 1); markDirty(); render(); } })));
  }
  function blankRec(year, prev) {
    return prev ? { year, org: prev.org, place: prev.place, dept: prev.dept, deptText: prev.deptText, role: prev.role, memo: '' }
      : { year, org: 'sho', place: '', dept: state.cur.meta.system || 'shisan', deptText: '', role: 'jimukan', memo: '' };
  }
  function bulkCreate() {
    const m = state.cur.meta;
    if (!m.haizoku) { toast('先に配属年（または期）を入力してください', 'err'); return; }
    const have = new Set(state.cur.records.map(r => r.year));
    let prev = null, added = 0;
    for (let y = m.haizoku; y <= currentFY(); y++) {
      const ex = state.cur.records.find(r => r.year === y);
      if (ex) { prev = ex; continue; }
      if (!have.has(y)) { const r = blankRec(y, prev); state.cur.records.push(r); prev = r; added++; }
    }
    markDirty(); render(); toast(added ? added + '年分の行を作成しました' : '追加する年度はありません', 'ok');
  }
  function addNextYear() {
    const recs = state.cur.records.slice().sort((a, b) => a.year - b.year);
    const last = recs[recs.length - 1];
    const y = last ? last.year + 1 : (state.cur.meta.haizoku || currentFY());
    state.cur.records.push(blankRec(y, last));
    markDirty(); render();
  }


  /* =====================================================================
   * 異動評価 画面
   * ===================================================================== */
  function mvBadge(mv, withTitle) {
    return h('span', { class: 'mvb ' + mv.T.cls, title: withTitle ? (mv.praise + ' ' + mv.reasons.join(' ／ ')).trim() : null },
      h('span', { class: 'mvs', text: mv.T.star }), mv.T.label);
  }
  function moveCard(mv, A) {
    const r = mv.row;
    const big = mv.tier >= 2;
    return h('div', { class: 'mv ' + mv.T.cls + (big ? ' hi' : '') },
      h('div', { class: 'mv-when' }, h('b', { text: wareki(mv.year) }), h('span', { text: mv.n + '年目' })),
      h('div', { class: 'mv-body' },
        h('div', { class: 'mv-head' },
          h('span', { class: 'mv-title', text: (mv.first ? '初任　' : '') + mv.title }),
          mv.tier >= 1 ? mvBadge(mv) : null),
        mv.heads.length ? h('div', { class: 'mv-tags' }, mv.heads.map(t => h('span', { class: 'chip', text: t }))) : null,
        mv.praise ? h('div', { class: 'mv-praise', text: mv.praise }) : null,
        mv.reasons.length ? h('ul', { class: 'mv-why' }, mv.reasons.map(t => h('li', { text: t }))) : null,
        !big ? h('div', { class: 'mv-plain', text: mv.first ? '採用後の初任地' : (mv.tier === 1 ? '定期異動（順当）' : '定期異動') }) : null));
  }
  function viewMoves(A) {
    const wrap = h('div', { class: 'grid' });
    const mvs = evalMoves(A);
    wrap.appendChild(h('div', { class: 'sec-title' }, '異動評価', h('small', { text: '同期・同系統の一般的な異動と比べて、目立つ異動だけを評価します' })));
    if (!A.base || !mvs.length) { wrap.appendChild(card(null, h('div', { class: 'empty' }, h('div', { class: 'big', text: '職歴が未入力です' }), h('div', { text: '「職歴入力」で配属からの異動を入れると、1件ずつ評価します。' })))); return wrap; }
    const cnt = [0, 0, 0, 0]; mvs.forEach(m => cnt[m.tier]++);
    const best = mvs.filter(m => m.tier >= 2).sort((a, b) => b.tier - a.tier || a.year - b.year);
    const summary = h('div', { class: 'kpis' },
      kpi('特筆（★★★）', cnt[3] + '件', '同期でも一握りの異動', cnt[3] > 0),
      kpi('好異動（★★）', cnt[2] + '件', '評価されている配置'),
      kpi('着実（★）', cnt[1] + '件', '標準どおりの節目'),
      kpi('通常', cnt[0] + '件', '定期異動・所属継続'));
    let headline;
    if (cnt[3] >= 2) headline = '特筆すべき異動が' + cnt[3] + '件。明らかに選抜ルートに乗っている。';
    else if (cnt[3] === 1) headline = '特筆すべき異動が1件ある。ここが経歴の強みだ。';
    else if (cnt[2] >= 1) headline = '評価されている配置が' + cnt[2] + '件。堅実に前へ出ている。';
    else headline = '現時点で目立つ異動はない。標準的な歩みで、次の配置が分かれ目になる。';
    wrap.appendChild(h('div', { class: 'grid g-dash' },
      card('総評', h('div', { class: 'mv-headline', text: headline }), h('div', { style: { height: '10px' } }), summary),
      card('ハイライト', best.length ? h('div', { class: 'insights' }, best.slice(0, 4).map(m => h('div', { class: 'ins ' + (m.tier >= 3 ? 'gold' : 'good') }, h('span', { class: 'dot' }),
        h('div', null, h('div', { class: 't', text: wareki(m.year) + '（' + m.n + '年目）' + m.title }), h('div', { class: 'd', text: m.praise }))))) :
        h('div', { class: 'muted', text: 'まだ特筆・好異動に当たる異動はない。' }))));
    wrap.appendChild(card('異動の履歴（新しい順）', h('div', { class: 'mv-list' }, mvs.slice().reverse().map(m => moveCard(m, A)))));
    wrap.appendChild(card('評価の考え方', h('div', { class: 'muted', text: '★★★特筆＝同期の上位数%程度しか経験しない異動（最速の昇任、若手での国税庁・人事課・出向、最速クラスの局入り等）。★★好異動＝上位25%程度の昇任や、若手での料調・査察・主管課・審判所・税大教育官・特官付など評価されている配置。★着実＝標準どおりの節目。それ以外は通常の定期異動として淡々と扱う。昇任の基準は人事DBの到達年数、配置先の基準は実例からの推定（専科は3年前倒しで判定）。基準の一覧は「基準データ」タブ。' })));
    return wrap;
  }
  function destRuleTable() {
    const t = h('table', { class: 'tbl' }, h('thead', null, h('tr', null, h('th', { text: '配置先' }), h('th', { text: '★★★特筆' }), h('th', { text: '★★好異動' }), h('th', { text: 'それ以降' }), h('th', { text: '人事DBの実例' }), h('th', { text: '理由' }))));
    const tb = h('tbody');
    const yr = (v) => v >= 99 ? '年次問わず' : (v ? v + '年目まで' : '—');
    for (const R of Object.values(DEST_RULES)) {
      tb.appendChild(h('tr', null, h('td', { style: { fontWeight: 800 }, text: R.name }),
        h('td', { text: R.e ? yr(R.e) : '—' }), h('td', { text: R.g && (!R.e || R.g > R.e) ? (R.e ? (R.e + 1) + '〜' : '') + yr(R.g) : '—' }),
        h('td', { text: TIERS[R.base].label }),
        h('td', { text: R.stats ? ((R.stats.n ? R.stats.n + '例・' + R.stats.min + '〜' + R.stats.max + '年目（中央' + R.stats.med + '）。' : '') + (R.stats.desc || '') + (R.stats.note ? '／' + R.stats.note : '')) : '未実測（推定）' }),
        h('td', { class: 'muted', text: R.why || '' })));
    }
    t.appendChild(tb);
    return h('div', { class: 'tbl-wrap' }, t);
  }


  /* =====================================================================
   * 将来予測：役職ごとの到達年度・年齢を、本人のペースで投影する
   * ===================================================================== */
  // 系統別の典型ポスト（仙台局の実例から）
  const STAGE_POSTS = {
    shisan: ['署 資産部門 事務官', '署 資産 調査官／局 資産課税課・料調の実査官', '署 資産 上席／局 料調・資産課税課 主任', '署 総括上席／局 料調・資産課税課 係長', '署 資産 統括／局 料調 主査・総括', '署 産特 特官／局 資産課税課・料調 課長補佐', '副署長', '署長／局 資産課税課長・料調課長'],
    kojin: ['署 個人部門 事務官', '署 個人 調査官／局 個人課税課・料調 実査官', '署 個人 上席／局 主任', '署 総括上席／局 係長', '署 個人 統括／局 主査', '署 個特 特官／局 課長補佐', '副署長', '署長／局 個人課税課長'],
    hojin: ['署 法人部門 事務官', '署 法人 調査官／局 調査部 調査官', '署 法人 上席／局 調査部 主任', '署 総括上席／局 係長', '署 法人 統括／局 主査', '署 法特 特官／局 課長補佐・統括', '副署長', '署長／局 調査部の課長'],
    choshu: ['署 徴収・管理運営 事務官', '署 徴収官／局 徴収部 実査官', '署 上席徴収官／局 主任', '署 総括上席／局 係長', '署 徴収 統括／局 主査', '署 徴特 特官／局 課長補佐', '副署長', '署長／局 徴収部の課長'],
  };
  function paceIndex(score) { // 順調度→ペース位置（0=最速,1=速い,2=標準,3=遅め）
    if (score === null || score === undefined) return 2;
    const pts = [[100, 0], [80, 1], [60, 2], [40, 3], [10, 3.8]];
    if (score >= 100) return 0;
    for (let i = 0; i < pts.length - 1; i++) { const [s0, i0] = pts[i], [s1, i1] = pts[i + 1]; if (score >= s1) return i0 + (i1 - i0) * (s0 - score) / (s0 - s1); }
    return 3.8;
  }
  function bandAt(b, idx) { // 年次バンドを小数インデックスで補間（3超は遅め線から延長）
    if (idx <= 0) return b[0];
    if (idx >= 3) return b[3] + (idx - 3) * 4;
    const i = Math.floor(idx), f = idx - i; return b[i] + (b[i + 1] - b[i]) * f;
  }
  function projectFuture(A) {
    const m = A.meta, age0 = Number(m.age0) || (A.tk === 'ippan' ? 19 : 23);
    const retireAge = 65, retireN = A.base ? retireAge - age0 + 1 : null;
    const pi = paceIndex(A.score);
    const rows = [];
    let prevN = 0;
    for (let st = 1; st <= 7; st++) {
      const b = A.B[st];
      const got = A.firstAt[st];
      let mine;
      if (got) mine = got;
      else {
        mine = Math.round(bandAt(b, pi));
        if (A.c) mine = Math.max(mine, A.c + 1);
      }
      mine = Math.max(mine, prevN + 1);
      prevN = mine;
      const sc = PACES.map(p => b[p.idx]);
      rows.push({ st, got: !!got, mine, sc, inTime: retireN ? mine <= retireN : true });
    }
    const toYear = (n) => A.base ? A.base + n - 1 : null;
    const toAge = (n) => age0 + n - 1;
    const lastReach = [...rows].reverse().find(r => r.inTime);
    return { rows, pi, age0, retireN, toYear, toAge, lastReach };
  }
  function viewFuture(A) {
    const wrap = h('div', { class: 'grid' });
    wrap.appendChild(h('div', { class: 'sec-title' }, '将来予測', h('small', { text: '役職ごとに、いつ・何歳で到達するかをペース別に投影（人事DBの到達年数をもとに推計）' })));
    if (!A.base) { wrap.appendChild(card(null, h('div', { class: 'empty' }, h('div', { class: 'big', text: '配属年を入力してください' })))); return wrap; }
    const F = projectFuture(A);
    const sys = A.meta.system || 'shisan';
    const posts = STAGE_POSTS[sys] || STAGE_POSTS.shisan;
    const paceName = F.pi <= 0.5 ? '最速' : F.pi <= 1.5 ? '速い' : F.pi <= 2.5 ? '標準' : '遅め';
    // 要約
    const nextRow = F.rows.find(r => !r.got);
    const top = F.lastReach;
    wrap.appendChild(h('div', { class: 'grid g-dash' },
      card('あなたのペースでの到達見込み', h('div', { class: 'kpis' },
        kpi('現在', STAGES[A.curStage].label, (A.c ? A.c + '年目・' : '') + F.toAge(A.c || 1) + '歳', true),
        kpi('次の役職', nextRow ? STAGES[nextRow.st].short : '—', nextRow ? warekiLong(F.toYear(nextRow.mine)) + '・' + F.toAge(nextRow.mine) + '歳' : ''),
        kpi('統括・主査', F.rows[3].got ? '到達済み' : warekiLong(F.toYear(F.rows[3].mine)), F.rows[3].got ? '' : F.rows[3].mine + '年目・' + F.toAge(F.rows[3].mine) + '歳'),
        kpi('定年までの最高到達', top ? STAGES[top.st].short : '—', top ? warekiLong(F.toYear(top.mine)) + '・' + F.toAge(top.mine) + '歳（定年' + F.toAge(F.retireN) + '歳＝' + warekiLong(F.toYear(F.retireN)) + '）' : '')),
        h('div', { class: 'hint', style: { marginTop: '8px' }, text: '投影ペース：' + paceName + '（順調度' + (A.score ?? '—') + 'から算出）。到達済みの役職は実績、未到達は人事DBの到達年数をこのペースで補間。' })),
      card('前提', h('ul', { class: 'notes' },
        h('li', { text: '配属時' + F.age0 + '歳として年齢を計算（プロファイルで変更可）。定年は65歳。' }),
        h('li', { text: '到達年数は' + (BENCH[A.meta.bureau] || BENCH.sendai).label + '・' + (A.tk === 'ippan' ? '普通科' : '専科') + 'の実績（最速＝上位5%、速い＝上位25%、標準＝中央値、遅め＝上位75%）。' }),
        h('li', { text: '昇任は人事評価・定員・本人の事情に左右される。投影は「今のペースが続いた場合」の目安。' })))));
    // 表
    const t = h('table', { class: 'tbl' }, h('thead', null, h('tr', null,
      h('th', { text: '役職' }), h('th', { text: '典型ポスト（' + (SYSTEMS[sys] || SYSTEMS.shisan).label + '系統）' }), h('th', { text: 'あなたのペース' }),
      ...PACES.map(p => h('th', { text: p.label.replace(/（.*/, '') })))));
    const tb = h('tbody');
    const cell = (n) => n + '年目／' + wareki(F.toYear(n)) + '／' + F.toAge(n) + '歳';
    for (const r of F.rows) {
      tb.appendChild(h('tr', { class: r.got ? 'now' : '' },
        h('td', { style: { fontWeight: 800 }, text: STAGES[r.st].label }),
        h('td', { class: 'muted', text: posts[r.st] }),
        h('td', null, r.got ? pill('達成 ' + cell(r.mine), 'st-q25') : h('b', { text: cell(r.mine) + (r.inTime ? '' : '（定年後）') })),
        ...r.sc.map(n => h('td', { class: n > F.retireN ? 'muted' : '', text: cell(n) }))));
    }
    t.appendChild(tb);
    wrap.appendChild(card('役職別の到達見込み（年次／年度／年齢）', h('div', { class: 'tbl-wrap' }, t)));
    wrap.appendChild(card('キャリアの見取り図', futureChart(A, F)));
    // 次の一手
    const tips = [];
    const ms1 = F.rows[0];
    if (!ms1.got) tips.push(['調査官昇任', warekiLong(F.toYear(ms1.mine)) + '（' + ms1.mine + '年目）が見込み。普通科の昇任は8年目が中心で、7年目なら最速組。']);
    tips.push(['局への登用', '仙台局では局（センター除く）にいる同期は各年次で3〜4割。普70の実例では5年目に局へ呼ばれた2名が16年目に統括・料調主査になっている。調査官昇任前後の局入りが次の分かれ目。']);
    const r2 = F.rows[1];
    if (!r2.got) tips.push(['上席級を一気に前倒しする道', '上席・局主任の最速は' + r2.sc[0] + '年目、速い層は' + r2.sc[1] + '年目と10年の開きがある。差を生むのは局での「主任」発令で、署にいると上席は19〜20年目まで来ない。局（料調・資産課税課）に入って主任になれば、上席級が10年前倒しになる。']);
    if (sys === 'shisan') tips.push(['資産系統の典型', '9年目前後で局の資産課税課・資産評価官か総特 → 11年目前後で料調 → 16年目前後で料調主査・国税庁。']);
    tips.push(['管理系ルート', '人事課は11年目前後（同期の約1割）、国税庁・財務省出向は9年目前後（約1割）で選ばれる。']);
    const stU = F.rows[3];
    if (!stU.got) tips.push(['統括を早めるには', '統括の速い層（上位25%）は' + stU.sc[1] + '年目。局での係長・主査経験を挟む人が早い。今のペースだと' + stU.mine + '年目（' + warekiLong(F.toYear(stU.mine)) + '）。']);
    wrap.appendChild(card('これからの分かれ目', h('div', { class: 'insights' }, tips.map(([t1, d]) => h('div', { class: 'ins info' }, h('span', { class: 'dot' }), h('div', null, h('div', { class: 't', text: t1 }), h('div', { class: 'd', text: d })))))));
    return wrap;
  }
  function futureChart(A, F) {
    const W = 1000, H = 300, L = 120, R = 20, T = 20, Bm = 40;
    const maxN = Math.max(F.retireN || 45, 10), X = (n) => L + (W - L - R) * (n - 1) / (maxN - 1), Y = (st) => T + (H - T - Bm) * (7 - st) / 7;
    const g = s('svg', { viewBox: '0 0 ' + W + ' ' + H, class: 'chart' });
    for (let st = 0; st <= 7; st++) {
      g.appendChild(s('line', { x1: L, x2: W - R, y1: Y(st), y2: Y(st), stroke: 'rgba(255,255,255,.07)' }));
      g.appendChild(s('text', { x: L - 8, y: Y(st) + 4, 'text-anchor': 'end', 'font-size': 11, fill: '#a9b4d6', text: STAGES[st].short }));
    }
    for (let n = 1; n <= maxN; n += 5) {
      g.appendChild(s('text', { x: X(n), y: H - 18, 'text-anchor': 'middle', 'font-size': 10.5, fill: '#a9b4d6', text: n + '年目' }));
      g.appendChild(s('text', { x: X(n), y: H - 5, 'text-anchor': 'middle', 'font-size': 10, fill: '#7f8bb0', text: F.toAge(n) + '歳' }));
    }
    const step = (pts) => { let d = ''; pts.forEach(([n, st], i) => { d += (i ? ' H' + X(n) + ' V' + Y(st) : 'M' + X(n) + ' ' + Y(st)); }); return d; };
    const line = (idx) => { const pts = [[1, 0]]; let last = 0; for (const r of F.rows) if (r.sc[idx] <= maxN) { pts.push([r.sc[idx], r.st]); last = r.st; } pts.push([maxN, last]); return pts; };
    PACES.forEach((p, i) => g.appendChild(s('path', { d: step(line(i)), fill: 'none', stroke: p.color, 'stroke-width': 1.5, 'stroke-opacity': .45, 'stroke-dasharray': '4 4' })));
    const mine = [[1, 0]]; let lastM = 0; for (const r of F.rows) if (r.mine <= maxN) { mine.push([r.mine, r.st]); lastM = r.st; } mine.push([maxN, lastM]);
    g.appendChild(s('path', { d: step(mine), fill: 'none', stroke: '#ff6b9a', 'stroke-width': 3 }));
    for (const r of F.rows) if (r.mine <= maxN) g.appendChild(s('circle', { cx: X(r.mine), cy: Y(r.st), r: 5, fill: r.got ? '#ff6b9a' : '#0d1430', stroke: '#ff6b9a', 'stroke-width': 2 }));
    if (A.c) { g.appendChild(s('line', { x1: X(A.c), x2: X(A.c), y1: T, y2: H - Bm, stroke: '#f5c451', 'stroke-dasharray': '3 3' })); g.appendChild(s('text', { x: X(A.c) + 4, y: T + 10, 'font-size': 11, fill: '#f5c451', text: '現在' })); }
    if (F.retireN) { g.appendChild(s('line', { x1: X(F.retireN), x2: X(F.retireN), y1: T, y2: H - Bm, stroke: 'rgba(255,255,255,.4)' })); g.appendChild(s('text', { x: X(F.retireN) - 4, y: T + 10, 'text-anchor': 'end', 'font-size': 11, fill: '#c3cbe6', text: '定年' })); }
    return h('div', null, g, h('div', { class: 'legend' }, legendItem('#ff6b9a', 'あなたの投影（●未到達は予測）'), ...PACES.map(p => legendItem(p.color, p.label))));
  }

  /* =====================================================================
   * 12. 画面：マイルストーン
   * ===================================================================== */
  function viewMile(A) {
    const wrap = h('div', { class: 'grid' });
    wrap.appendChild(h('div', { class: 'sec-title' }, 'マイルストーン判定', h('small', { text: '各ポストへの初到達年次を、' + (BENCH[A.meta.bureau] || BENCH.sendai).label + '・' + (A.tk === 'ippan' ? '普通科' : '専科') + 'の分布と比較' })));
    const grid = h('div', { class: 'ms-grid' });
    for (const m of A.ms) grid.appendChild(msCard(m, A));
    wrap.appendChild(card(null, grid, h('div', { class: 'legend' },
      legendItem('#f5c451', '最速（上位5%）'), legendItem('#38d996', '速い（上位25%）'), legendItem('#6aa8ff', '中央値'), legendItem('#a78bfa', '遅め（上位75%）'), legendItem('#ff6b9a', 'あなた'))));
    return wrap;
  }
  function msCard(m, A) {
    const b = m.band, lo = Math.max(1, b[0] - 3), hi = b[3] + 5;
    const W = 520, H = 104, pad = 22, BY = 38, X = (n) => pad + (W - pad * 2) * (n - lo) / (hi - lo);
    const g = s('svg', { viewBox: '0 0 ' + W + ' ' + H });
    g.appendChild(s('rect', { x: pad, y: BY, width: W - pad * 2, height: 10, rx: 5, fill: 'rgba(255,255,255,.07)' }));
    const segs = [[lo, b[0], 'rgba(245,196,81,.95)'], [b[0], b[1], 'rgba(56,217,150,.85)'], [b[1], b[2], 'rgba(106,168,255,.85)'], [b[2], b[3], 'rgba(167,139,250,.85)'], [b[3], hi, 'rgba(255,100,112,.55)']];
    for (const [a, z, col] of segs) if (z > a) g.appendChild(s('rect', { x: X(a), y: BY, width: Math.max(0, X(z) - X(a)), height: 10, fill: col }));
    // 同じ年次の目盛はまとめ、近い目盛は段をずらす
    const groups = [];
    for (const [n, lab] of [[b[0], '最速'], [b[1], '上位25%'], [b[2], '中央値'], [b[3], '上位75%']]) {
      const gp = groups.find(x => x.n === n);
      if (gp) gp.labs.push(lab); else groups.push({ n, labs: [lab] });
    }
    const rowsX = [-999, -999, -999];
    for (const gp of groups) {
      const x = X(gp.n), text = gp.labs.join('・') + ' ' + gp.n + '年目';
      const wpx = text.length * 10.5 + 8;
      let row = 0; while (row < 2 && x - wpx / 2 < rowsX[row]) row++;
      rowsX[row] = x + wpx / 2;
      g.appendChild(s('line', { x1: x, y1: BY - 4, x2: x, y2: BY + 15, stroke: '#fff', 'stroke-opacity': .45 }));
      g.appendChild(s('text', { x, y: BY + 27 + row * 15, 'text-anchor': 'middle', 'font-size': 10.5, fill: '#c3cbe6', text }));
    }
    const mark = m.at || A.c;
    if (mark) {
      const x = X(Math.max(lo, Math.min(hi, mark)));
      const lx = Math.max(pad + 40, Math.min(W - pad - 40, x));
      g.appendChild(s('polygon', { points: (x - 7) + ',' + (BY - 16) + ' ' + (x + 7) + ',' + (BY - 16) + ' ' + x + ',' + (BY - 3), fill: m.at ? '#ff6b9a' : 'rgba(255,107,154,.5)' }));
      g.appendChild(s('text', { x: lx, y: BY - 21, 'text-anchor': 'middle', 'font-size': 11, 'font-weight': 800, fill: '#ffb3c9', text: m.at ? '達成 ' + m.at + '年目' : '現在 ' + A.c + '年目' }));
    }
    const toYear = (n) => A.base ? '（' + wareki(A.base + n - 1) + '）' : '';
    return h('div', { class: 'ms' },
      h('div', { class: 'ms-head' }, h('div', { class: 'ms-title', text: m.title }), pill(m.status, m.cls)),
      h('div', { class: 'ms-desc', text: (m.detail || '') + (m.note ? '　' + m.note : '') }),
      g,
      h('div', { class: 'ms-foot' }, h('span', { text: '速い ' + b[1] + '年目' + toYear(b[1]) + '　標準 ' + b[2] + '年目' + toYear(b[2]) }), h('span', { text: m.estimate ? '※実例からの推定' : '出典：人事DB 到達年数' })));
  }
  function legendItem(col, label) { return h('span', null, h('i', { style: { background: col } }), label); }

  /* =====================================================================
   * 13. 画面：キャリアチャート
   * ===================================================================== */
  function viewChart(A) {
    return h('div', { class: 'grid' },
      h('div', { class: 'sec-title' }, 'キャリアチャート', h('small', { text: '年次ごとのステージを、ペース別の標準カーブと重ねて表示' })),
      card(null, h('div', { class: 'chart-box' }, chartSvg(A, false)), chartLegend()),
      card('読み方', h('ul', { class: 'notes' },
        h('li', { text: '帯（緑〜紫）は「速い（上位25%）〜遅め（上位75%）」の範囲。帯の上側に近いほど速いペースです。' }),
        h('li', { text: 'ピンクの線があなたの実績。縦の点線が今年度です。' }),
        h('li', { text: '各カーブは「主要ポスト初到達年数（四分位）」を年次に換算した目安です。' }))));
  }
  function chartLegend() {
    return h('div', { class: 'legend' }, legendItem('#f5c451', '最速'), legendItem('#38d996', '速い（上位25%）'), legendItem('#6aa8ff', '標準（中央値）'), legendItem('#a78bfa', '遅め（上位75%）'), legendItem('#ff6b9a', 'あなた'));
  }
  function chartSvg(A, compact) {
    const W = 1000, H = compact ? 300 : 420, L = 118, R = 20, T = 18, Bm = 36;
    const maxN = Math.max(40, (A.c || 0) + 2);
    const X = (n) => L + (W - L - R) * (n - 1) / (maxN - 1);
    const Y = (st) => T + (H - T - Bm) * (7 - st) / 7;
    const g = s('svg', { viewBox: '0 0 ' + W + ' ' + H, role: 'img', 'aria-label': 'キャリアチャート' });
    const gid = 'band' + Math.random().toString(36).slice(2, 7);
    g.appendChild(s('defs', null, s('linearGradient', { id: gid, x1: '0', y1: '0', x2: '0', y2: '1' },
      s('stop', { offset: '0%', 'stop-color': '#38d996', 'stop-opacity': .32 }), s('stop', { offset: '100%', 'stop-color': '#a78bfa', 'stop-opacity': .18 }))));
    for (let st = 0; st <= 7; st++) {
      g.appendChild(s('line', { x1: L, y1: Y(st), x2: W - R, y2: Y(st), stroke: 'rgba(255,255,255,.07)' }));
      g.appendChild(s('text', { x: L - 10, y: Y(st) + 4, 'text-anchor': 'end', 'font-size': 12, fill: '#a9b4d6', text: STAGES[st].short }));
    }
    for (let n = 1; n <= maxN; n += (maxN > 40 ? 5 : 3)) {
      g.appendChild(s('text', { x: X(n), y: H - 12, 'text-anchor': 'middle', 'font-size': 11, fill: '#7581a8', text: n + '年目' }));
    }
    const curve = (idx) => { const pts = []; for (let n = 1; n <= maxN; n++) pts.push([n, A.paceStage(n, idx)]); return pts; };
    const stepPts = (pts) => { const o = []; pts.forEach(([n, st], i) => { if (i === 0) o.push([X(n), Y(st)]); else { o.push([X(n), Y(pts[i - 1][1])]); o.push([X(n), Y(st)]); } }); return o; };
    const stepPath = (pts) => stepPts(pts).map((p, i) => (i ? 'L' : 'M') + p[0].toFixed(1) + ',' + p[1].toFixed(1)).join(' ');
    const upP = stepPts(curve(1)), loP = stepPts(curve(3)).reverse();
    const band = upP.concat(loP).map((p, i) => (i ? 'L' : 'M') + p[0].toFixed(1) + ',' + p[1].toFixed(1)).join(' ') + ' Z';
    g.appendChild(s('path', { d: band, fill: 'url(#' + gid + ')', stroke: 'none' }));
    for (const p of PACES) {
      g.appendChild(s('path', { d: stepPath(curve(p.idx)), fill: 'none', stroke: p.color, 'stroke-width': p.key === 'med' ? 2.4 : 1.6, 'stroke-dasharray': p.key === 'top' ? '6 5' : (p.key === 'q75' ? '3 4' : null), opacity: .95 }));
    }
    if (A.c) {
      g.appendChild(s('line', { x1: X(A.c), y1: T - 6, x2: X(A.c), y2: H - Bm + 4, stroke: '#ffdf8a', 'stroke-dasharray': '4 4', 'stroke-opacity': .8 }));
      g.appendChild(s('text', { x: X(A.c), y: T - 6 + 2, 'text-anchor': 'middle', 'font-size': 11, 'font-weight': 800, fill: '#ffdf8a', text: '今年度' }));
    }
    // 実績
    const pts = [];
    let best = 0;
    for (const r of A.rows) { if (!r.nenji || r.stage < 0 || r.year > A.fy) continue; if (r.stage > best) best = r.stage; pts.push([r.nenji, best, r]); }
    if (pts.length) {
      let d = '';
      pts.forEach(([n, st], i) => { const x = X(n), y = Y(st); d += i === 0 ? 'M' + x + ',' + y : ' H' + x + ' V' + y; });
      g.appendChild(s('path', { d, fill: 'none', stroke: '#ff6b9a', 'stroke-width': 4, 'stroke-linejoin': 'round', 'stroke-linecap': 'round' }));
      for (const [n, st, r] of pts) {
        const c = s('circle', { cx: X(n), cy: Y(st), r: r.isKyoku ? 6 : 4.2, fill: r.isKyoku ? '#ffdf8a' : '#ff6b9a', stroke: '#0d1430', 'stroke-width': 2 });
        c.appendChild(s('title', { text: wareki(r.year) + '（' + n + '年目）' + (r.place || '') + ' ' + (r.deptText || '') + ' ／ ' + r.roleLabel + (r.isKyoku ? ' ／局' : '') }));
        g.appendChild(c);
      }
    }
    return g;
  }

  /* =====================================================================
   * 14. 画面：出世ルート
   * ===================================================================== */
  function viewRoute(A) {
    const wrap = h('div', { class: 'grid' });
    wrap.appendChild(h('div', { class: 'sec-title' }, '配属からの出世ルート', h('small', { text: (A.base ? wareki(A.base) + '配属・' : '') + (A.tk === 'ippan' ? '普通科' : '専科') + '・' + A.sys.label + '系統・' + (BENCH[A.meta.bureau] || BENCH.sendai).label + '基準' })));
    if (!A.base) { wrap.appendChild(card(null, h('div', { class: 'empty', text: '配属年を入力するとルートを作成します。' }))); return wrap; }
    const rows = buildRoute(A);
    // 分かれ目
    const cps = [
      ['調査官に昇任', A.B[1], A.firstAt[1]],
      ['局へ初配属', EXP_BENCH.kyoku[A.tk], A.expFirst.kyoku],
      ['管理部門・国税庁を経験', EXP_BENCH.kanri[A.tk], A.expFirst.kanri],
      ['上席・局主任', A.B[2], A.firstAt[2]],
      ['局係長・総括上席', A.B[3], A.firstAt[3]],
      ['統括・局主査', A.B[4], A.firstAt[4]],
      ['局課長補佐・署特官', A.B[5], A.firstAt[5]],
      ['副署長', A.B[6], A.firstAt[6]],
      ['署長・局課長', A.B[7], A.firstAt[7]],
    ];
    const cpT = h('table', { class: 'tbl' }, h('thead', null, h('tr', null, h('th', { text: '分かれ目' }), h('th', { text: '速い（目標）' }), h('th', { text: '標準' }), h('th', { text: '期限（上位75%）' }), h('th', { text: '状況' }))));
    const cpB = h('tbody');
    for (const [t, b, at] of cps) {
      let st;
      if (at) st = pill(gradeOf(at, b).label + '（' + at + '年目）', gradeOf(at, b).cls);
      else if (A.c > b[3]) st = pill('期限超過', 'st-late');
      else if (A.c >= b[1] - 1) st = pill('勝負どき', 'st-med');
      else st = pill('あと' + (b[1] - A.c) + '年', 'st-wait');
      cpB.appendChild(h('tr', null, h('td', { style: { fontWeight: 800 }, text: t }),
        h('td', { text: b[1] + '年目（' + wareki(A.base + b[1] - 1) + '）' }), h('td', { text: b[2] + '年目（' + wareki(A.base + b[2] - 1) + '）' }), h('td', { text: b[3] + '年目（' + wareki(A.base + b[3] - 1) + '）' }), h('td', null, st)));
    }
    cpT.appendChild(cpB);
    wrap.appendChild(card('分かれ目（ここを外すと2〜3年ずつ遅れる）', h('div', { class: 'tbl-wrap' }, cpT)));

    // 年次表
    const t = h('table', { class: 'tbl' }, h('thead', null, h('tr', null,
      h('th', { text: '年度' }), h('th', { text: '年次' }), h('th', { text: '速いペース（上位25%）の配置例' }), h('th', { text: '標準ペース（中央値）' }), h('th', { text: 'あなたの実績' }), h('th', { text: '判定' }))));
    const tb = h('tbody');
    for (const r of rows) {
      const rec = r.rec;
      tb.appendChild(h('tr', { class: r.isNow ? 'now' : (r.isPast ? 'past' : 'future') },
        h('td', { class: 'yr' }, wareki(r.y), h('small', { text: String(r.y) })),
        h('td', { class: 'yr', text: r.n + '年目' }),
        h('td', null, h('span', { class: 'phase ph' + r.fastStage, text: STAGES[r.fastStage].short }), ' ', r.fastPlace),
        h('td', null, h('span', { class: 'phase ph' + r.stdStage, text: STAGES[r.stdStage].short }), ' ', h('span', { class: 'muted', text: r.stdPlace })),
        h('td', { text: rec ? ((rec.place || ORG[rec.org]?.label || '') + ' ' + (rec.deptText || DEPT[rec.dept]?.label || '') + ' ／ ' + (ROLE[rec.role]?.label || '')) : (r.isPast || r.isNow ? '（未入力）' : '') }),
        h('td', null, r.judge ? pill(r.judge.label, r.judge.cls) : (r.isNow ? pill('今年度', 'st-wait') : ''))));
    }
    t.appendChild(tb);
    wrap.appendChild(card('年次別ルート表（' + wareki(A.base) + '配属 → ' + wareki(A.base + rows.length - 1) + '）', h('div', { class: 'tbl-wrap', style: { maxHeight: '620px' } }, t),
      h('div', { class: 'hint', style: { marginTop: '8px' }, text: '配置例は、統括に早く上がった人・資料調査課の若手・署長の実例の型を一般化したものです。局と署を交互に回り、若手のうちに局の専門部署、中堅で管理部門か国税庁を挟むのが速い型です。' })));
    return wrap;
  }

  /* =====================================================================
   * 15. 画面：基準データ
   * ===================================================================== */
  function viewBench(A) {
    const wrap = h('div', { class: 'grid' });
    wrap.appendChild(h('div', { class: 'sec-title' }, '基準データ', h('small', { text: '判定に使っている目安（年次＝配属年を1年目）' })));
    const tbls = [];
    for (const bk of ['sendai', 'zenkoku']) for (const tk of ['ippan', 'senka']) {
      const B = BENCH[bk][tk];
      const t = h('table', { class: 'tbl' }, h('thead', null, h('tr', null, h('th', { text: 'ステージ' }), h('th', { text: '最速' }), h('th', { text: '速い' }), h('th', { text: '中央値' }), h('th', { text: '遅め' }))));
      const tb = h('tbody');
      for (let st = 1; st <= 7; st++) tb.appendChild(h('tr', null, h('td', { style: { fontWeight: 800 }, text: STAGES[st].label }), ...B[st].map(v => h('td', { text: v + '年目' }))));
      for (const [k, lab] of [['kyoku', '局へ初配属（推定）'], ['kanri', '管理部門経験（推定）']]) tb.appendChild(h('tr', null, h('td', { class: 'muted', text: lab }), ...EXP_BENCH[k][tk].map(v => h('td', { class: 'muted', text: v + '年目' }))));
      t.appendChild(tb);
      tbls.push(card(BENCH[bk].label + '・' + (tk === 'ippan' ? '普通科' : '専科'), h('div', { class: 'tbl-wrap' }, t)));
    }
    wrap.appendChild(h('div', { class: 'grid g2' }, tbls));
    { const t = h('table', { class: 'tbl' }, h('thead', null, h('tr', null, h('th', { text: '異動のパターン' }), h('th', { text: '人数' }), h('th', { text: 'その後' }), h('th', { text: '読み方' }))));
      const tb = h('tbody'); for (const r of TRACKING) tb.appendChild(h('tr', null, r.map((x, i) => h('td', { class: i === 3 ? 'muted' : '', style: i === 0 ? { fontWeight: 800 } : null, text: x }))));
      t.appendChild(tb);
      wrap.appendChild(card('実際の異動の追跡（普70・仙台局32名：5年目→9年目→16年目）', h('div', { class: 'hint', style: { marginBottom: '8px' }, text: '同じ人の配置を3時点で突き合わせた結果。どの異動がその後の出世につながったか。' }), h('div', { class: 'tbl-wrap' }, t))); }
    wrap.appendChild(card('同期の配置分布（人事DB実測・仙台局）', h('div', { class: 'hint', style: { marginBottom: '8px' }, text: '同じ期の仙台局職員がR8時点でどこにいるか。何が「珍しい配置」かの物差し。' }),
      h('div', { class: 'grid g3' }, COHORT_SNAPSHOTS.map(c => {
        if (!c.total) return h('div', null, h('div', { style: { fontWeight: 800, margin: '4px 0 6px' }, text: c.label }), h('div', { class: 'muted', text: c.note }));
        const t = h('table', { class: 'tbl' }, h('thead', null, h('tr', null, h('th', { text: '配置' }), h('th', { text: '人数' }), h('th', { text: '割合' }))));
        const tb = h('tbody');
        for (const [k, v] of c.rows) tb.appendChild(h('tr', null, h('td', { text: k }), h('td', { text: v + '名' }), h('td', { text: Math.round(v / c.total * 100) + '%' })));
        t.appendChild(tb);
        return h('div', null, h('div', { style: { fontWeight: 800, margin: '4px 0 6px' }, text: c.label + '（' + c.total + '名）' }), h('div', { class: 'tbl-wrap' }, t));
      }))));
    wrap.appendChild(card('異動評価の基準（配置先）', h('div', { class: 'hint', style: { marginBottom: '8px' }, text: '年次は普通科基準。専科は3年前倒しで判定。昇任の評価は上の到達年数表（最速＝特筆、中央値より早い上位25%＝好異動）。' }), destRuleTable()));
    wrap.appendChild(card('出典と前提', h('ul', { class: 'notes' },
      h('li', { text: '速い・中央値・遅め：人事DB「主要ポスト初到達年数の分布（四分位）」の経過年数に1を足して年次に換算。' }),
      h('li', { text: '最速：同DB「役職水準と到達期別」の令和8年在任者の上位5%の期別から年次を算出。' }),
      h('li', { text: '調査官：期別ごとの令和8年の役職分布（普通科は7年目8%・8年目59%・9年目83%、専科は5年目97%）から設定。' }),
      h('li', { text: '局への初配属・管理部門経験：仙台局の資産系統の実例（統括に早く上がった人・資料調査課の若手）からの推定。' }),
      h('li', { text: 'H19時点で在任していた人の年次を含むため、上位のポストほど実態とずれることがあります。人事評価・定員・家庭事情は反映していません。' }),
      h('li', { text: '社会人・その他の採用区分は専科の基準で比較します。' }))));
    return wrap;
  }

  /* =====================================================================
   * 16. 保存・読込
   * ===================================================================== */
  function markDirty() {
    state.dirty = true; setSaveInd('dirty');
    clearTimeout(state.saveTimer);
    state.saveTimer = setTimeout(saveNow, 700);
  }
  async function saveNow() {
    if (!state.cur || serverDead) return;
    clearTimeout(state.saveTimer);
    setSaveInd('saving');
    try {
      const res = await api('/api/save', { id: state.cur.id, meta: state.cur.meta, records: state.cur.records });
      state.cur.id = res.id; state.dirty = false; setSaveInd('saved');
      await refreshList();
    } catch (e) { setSaveInd('dirty'); toast('保存に失敗しました：' + e.message, 'err'); }
  }
  async function refreshList() {
    const res = await api('/api/profiles');
    state.profiles = res.profiles || [];
    window.__dataDir = res.dataDir;
    const selBox = $('topActions'); if (selBox && selBox.firstChild) renderTopActions();
    setSaveInd(state.dirty ? 'dirty' : 'saved');
  }
  async function loadProfile(id) {
    if (state.dirty) await saveNow();
    const res = await api('/api/profile?id=' + encodeURIComponent(id));
    state.cur = { id: res.id, meta: res.meta, records: res.records };
    normalize(state.cur);
    await api('/api/last', { id: res.id }).catch(() => { });
    render();
  }
  function normalize(cur) {
    const m = cur.meta;
    m.track = m.track || 'ippan'; m.system = m.system || 'shisan'; m.bureau = m.bureau || 'sendai';
    m.ki = m.ki ? Number(m.ki) : ''; m.haizoku = m.haizoku ? Number(m.haizoku) : '';
    cur.records = (cur.records || []).map(r => ({ year: Number(r.year) || null, org: r.org || 'sho', place: r.place || '', dept: r.dept || 'other', deptText: r.deptText || '', role: r.role || 'jimukan', memo: r.memo || '' }));
  }
  async function newProfile() {
    if (state.dirty) await saveNow();
    state.cur = { id: null, meta: { name: '', track: 'ippan', ki: '', haizoku: '', system: 'shisan', bureau: 'sendai', goal: '', note: '' }, records: [] };
    state.tab = 'edit';
    render();
  }
  async function deleteProfile() {
    if (!state.cur) return;
    if (!window.confirm('このプロファイル「' + (state.cur.meta.name || '無題') + '」を削除します。元に戻せません。よろしいですか？')) return;
    if (state.cur.id) await api('/api/delete', { id: state.cur.id });
    state.cur = null; state.dirty = false;
    await refreshList();
    if (state.profiles.length) await loadProfile(state.profiles[0].id); else render();
    toast('削除しました', 'ok');
  }
  function exportTsv() {
    if (!state.cur || !state.cur.id) { toast('先に保存されるまでお待ちください', 'err'); return; }
    saveNow().then(() => {
      const a = h('a', { href: '/api/export?id=' + encodeURIComponent(state.cur.id) + '&t=' + encodeURIComponent(TOKEN), download: '' });
      document.body.appendChild(a); a.click(); a.remove();
    });
  }
  function importTsv(e) {
    const f = e.target.files && e.target.files[0];
    if (!f) return;
    const rd = new FileReader();
    rd.onload = async () => {
      try {
        const res = await api('/api/import', { text: String(rd.result) });
        await refreshList(); await loadProfile(res.id); toast('読み込みました', 'ok');
      } catch (err) { toast('読み込めませんでした：' + err.message, 'err'); }
    };
    rd.readAsText(f, 'utf-8');
    e.target.value = '';
  }
  async function loadSample() {
    // 架空のサンプル（実在の人物ではありません）
    const recs = [];
    const add1 = (y, org, place, dept, deptText, role) => recs.push({ year: y, org, place, dept, deptText, role, memo: '' });
    add1(2017, 'sho', '〇〇署', 'shisan', '資産', 'jimukan');
    add1(2018, 'sho', '〇〇署', 'shisan', '資産', 'jimukan');
    add1(2019, 'sho', '〇〇署', 'shisan', '資産', 'jimukan');
    add1(2020, 'sho', '△△署', 'tokkan', '総特', 'jimukan');
    add1(2021, 'sho', '△△署', 'kojin', '個1', 'jimukan');
    add1(2022, 'sho', '□□署', 'shisan', '産2', 'jimukan');
    add1(2023, 'sho', '□□署', 'shisan', '産2', 'jimukan');
    add1(2024, 'kyoku', '仙台国税局', 'k_shiryo', '課一料', 'chokan');
    add1(2025, 'kyoku', '仙台国税局', 'k_shiryo', '課一料', 'chokan');
    add1(2026, 'kyoku', '仙台国税局', 'k_jinji', '総人2', 'shunin');
    state.cur = { id: null, meta: { name: 'サンプル（架空）', track: 'ippan', ki: 76, haizoku: 2017, system: 'shisan', bureau: 'sendai', goal: '局 資料調査課', note: '架空のデータです' }, records: recs };
    state.tab = 'dash';
    markDirty(); render();
  }

  /* =====================================================================
   * 17. 起動
   * ===================================================================== */
  async function boot() {
    startHeartbeat();
    try {
      const res = await api('/api/profiles');
      state.profiles = res.profiles || [];
      window.__dataDir = res.dataDir;
      const last = res.last && state.profiles.find(p => p.id === res.last) ? res.last : (state.profiles[0] && state.profiles[0].id);
      if (last) await loadProfile(last); else render();
    } catch (e) {
      render(); toast('起動エラー：' + e.message, 'err');
    }
    document.addEventListener('keydown', (e) => { if ((e.ctrlKey || e.metaKey) && e.key === 's') { e.preventDefault(); saveNow(); } });
  }
  // テスト用公開
  window.__CC = { analyze, buildRoute, scoreAt, gradeOf, BENCH, STAGES, currentFY, evalMoves, guessDept };
  boot();
})();
'''

HB_JS = r''''use strict';
// ハートビート専用 Worker（ウィンドウ最小化時のタイマー間引きを受けにくい）
const t = new URLSearchParams(self.location.search).get('t') || '';
function beat() {
  fetch('/api/ping', { method: 'POST', headers: { 'X-CC-Token': t } })
    .then((r) => postMessage(r.ok ? 'ok' : 'ng'))
    .catch(() => postMessage('ng'));
}
beat();
setInterval(beat, 3000);
'''


if __name__ == "__main__":
    try:
        main()
    except Exception:
        log.exception("fatal")
        os._exit(1)
