"""DMS-DD Converter: double-click to open.

Converts coordinates between degrees-minutes-seconds (DMS), degrees-decimal-
minutes (DDM) and decimal degrees (DD). Paste from Excel, reports or e-mails,
or open a CSV / TXT / XLSX file. Arithmetic is exact (no floating point).

Runs offline with the Python standard library: a small server on 127.0.0.1
serves the page below, shown in a Microsoft Edge app window. Only the optional
Streets / Satellite map backgrounds load tiles from the internet.
The server stops by itself a few seconds after the last window closes.

Drop a file on this .pyw (or use "Open with") to start with that file loaded.
Settings: %APPDATA%\\DMS_DD_Converter\\settings.json
"""
import base64
import io
import json
import os
import re
import secrets
import subprocess
import sys
import threading
import time
import traceback
import zlib
import urllib.error
import urllib.request
import zipfile
import xml.etree.ElementTree as ET
from decimal import Decimal
from http.server import ThreadingHTTPServer, BaseHTTPRequestHandler
from urllib.parse import urlparse, parse_qs

APP = 'DMS-DD Converter'
BUILD = '2026-11-11.050000'
DATA_DIR = os.path.join(os.environ.get('APPDATA') or os.path.expanduser('~'), 'DMS_DD_Converter')
SETTINGS_FILE = os.path.join(DATA_DIR, 'settings.json')
LOCK_FILE = os.path.join(DATA_DIR, 'server.json')
DEFAULT_PORT = 8771
TOKEN = secrets.token_urlsafe(18)
CREATE_NO_WINDOW = 0x08000000
GRACE_S = 4            # after the last window closes
STALE_S = 15 * 60      # no ping from any window for this long -> exit
FIRST_WINDOW_S = 120   # no window ever connected -> exit

SERVER = None
PORT = 0
LOCK = threading.Lock()
PAGES = {}             # page id -> last seen
STATE = {'seen_page': False, 'last_close': None, 'file': None}


def log(msg):
    try:
        sys.stdout.write(msg + '\n')
        sys.stdout.flush()
    except Exception:
        pass


# ── settings ──────────────────────────────────────────────────────────────────
def load_settings():
    try:
        with open(SETTINGS_FILE, 'r', encoding='utf-8') as fh:
            data = json.load(fh)
            return data if isinstance(data, dict) else {}
    except Exception:
        return {}


def save_settings(patch):
    with LOCK:
        s = load_settings()
        s.update(patch)
        s['seen'] = True
        try:
            os.makedirs(DATA_DIR, exist_ok=True)
            tmp = SETTINGS_FILE + '.tmp'
            with open(tmp, 'w', encoding='utf-8') as fh:
                json.dump(s, fh, ensure_ascii=False, indent=1)
            os.replace(tmp, SETTINGS_FILE)
        except OSError:
            pass


# ── files ─────────────────────────────────────────────────────────────────────
def decode_text(data):
    if data[:2] in (b'\xff\xfe', b'\xfe\xff'):
        return data.decode('utf-16')
    try:
        return data.decode('utf-8-sig')
    except UnicodeDecodeError:
        return data.decode('cp1252', errors='replace')


def _num_text(v):
    """Excel keeps doubles; show them the way Excel does (15 significant digits)."""
    try:
        x = float(v)
    except ValueError:
        return v
    if x == int(x) and abs(x) < 1e15:
        return str(int(x))
    s = format(x, '.15g')
    if 'e' in s or 'E' in s:
        s = format(Decimal(s), 'f')
    return s


def _col_index(ref):
    n = 0
    for ch in ref:
        if ch.isalpha():
            n = n * 26 + (ord(ch.upper()) - 64)
        else:
            break
    return n - 1


def read_xlsx(data):
    """First worksheet of an .xlsx/.xlsm as tab-separated text (standard library only)."""
    M = '{http://schemas.openxmlformats.org/spreadsheetml/2006/main}'
    RID = '{http://schemas.openxmlformats.org/officeDocument/2006/relationships}id'
    try:
        z = zipfile.ZipFile(io.BytesIO(data))
    except zipfile.BadZipFile:
        raise ValueError('this is not an .xlsx workbook (it may be password-protected or an old .xls)')
    names = set(z.namelist())
    wb = ET.fromstring(z.read('xl/workbook.xml'))
    sheets = [(s.get('name'), s.get(RID)) for s in wb.iter(M + 'sheet')]
    if not sheets:
        raise ValueError('the workbook has no worksheets')
    rels = ET.fromstring(z.read('xl/_rels/workbook.xml.rels'))
    target = {r.get('Id'): r.get('Target') for r in rels}
    name, rid = sheets[0]
    path = (target.get(rid) or 'worksheets/sheet1.xml').lstrip('/')
    if not path.startswith('xl/'):
        path = 'xl/' + path
    shared = []
    if 'xl/sharedStrings.xml' in names:
        for si in ET.fromstring(z.read('xl/sharedStrings.xml')).iter(M + 'si'):
            parts = []
            for el in si:
                if el.tag == M + 't':
                    parts.append(el.text or '')
                elif el.tag == M + 'r':
                    t = el.find(M + 't')
                    parts.append((t.text or '') if t is not None else '')
            shared.append(''.join(parts))
    rows = {}
    for row in ET.fromstring(z.read(path)).iter(M + 'row'):
        r = int(row.get('r')) if row.get('r') else (max(rows) + 1 if rows else 1)
        cells, nxt = {}, 0
        for c in row.findall(M + 'c'):
            ref = c.get('r')
            col = _col_index(ref) if ref else nxt
            nxt = col + 1
            t = c.get('t', 'n')
            v = c.find(M + 'v')
            vt = v.text if v is not None and v.text is not None else ''
            if t == 's':
                val = shared[int(vt)] if vt else ''
            elif t == 'inlineStr':
                isel = c.find(M + 'is')
                val = ''.join(x.text or '' for x in isel.iter(M + 't')) if isel is not None else ''
            elif t == 'b':
                val = 'TRUE' if vt == '1' else 'FALSE'
            elif t in ('str', 'e'):
                val = vt
            else:
                val = _num_text(vt) if vt else ''
            cells[col] = re.sub(r'[\t\r\n]+', ' ', val)
        if cells:
            rows[r] = cells
    if not rows:
        return {'text': '', 'sheet': name, 'sheets': [s[0] for s in sheets]}
    lines = []
    for r in range(min(rows), max(rows) + 1):
        cells = rows.get(r, {})
        if not cells:
            lines.append('')
            continue
        width = max(cells) + 1
        lines.append('\t'.join(cells.get(i, '') for i in range(width)).rstrip('\t'))
    return {'text': '\n'.join(lines), 'sheet': name, 'sheets': [s[0] for s in sheets]}


def read_any(path):
    with open(path, 'rb') as fh:
        data = fh.read()
    low = path.lower()
    if low.endswith(('.xlsx', '.xlsm')):
        return read_xlsx(data)['text']
    if low.endswith('.xls'):
        raise ValueError('old .xls files are not supported; save it as .xlsx or CSV')
    return decode_text(data)


# ── lifecycle ─────────────────────────────────────────────────────────────────
def page_seen(pid):
    if not pid:
        return
    with LOCK:
        PAGES[pid or '?'] = time.time()
        STATE['seen_page'] = True
        STATE['last_close'] = None


def page_closed(pid):
    with LOCK:
        PAGES.pop(pid or '?', None)
        if not PAGES:
            STATE['last_close'] = time.time()


def shutdown(reason):
    log('Stopping: ' + reason)
    threading.Thread(target=SERVER.shutdown, daemon=True).start()


def watchdog():
    start = time.time()
    while True:
        time.sleep(1)
        now = time.time()
        with LOCK:
            for pid, t in list(PAGES.items()):
                if now - t > STALE_S:
                    PAGES.pop(pid, None)
                    if not PAGES:
                        STATE['last_close'] = now
            seen, closed, alive = STATE['seen_page'], STATE['last_close'], bool(PAGES)
        if not seen and now - start > FIRST_WINDOW_S:
            return shutdown('no window opened')
        if seen and not alive and closed and now - closed > GRACE_S:
            return shutdown('window closed')


# ── HTTP ──────────────────────────────────────────────────────────────────────
class Handler(BaseHTTPRequestHandler):
    server_version = 'DMSDD/1'

    def log_message(self, *args):
        pass

    def _host_ok(self):
        host = (self.headers.get('Host') or '').split(':')[0]
        return host in ('127.0.0.1', 'localhost')

    def _send(self, code, body, ctype):
        self.send_response(code)
        self.send_header('Content-Type', ctype)
        self.send_header('Content-Length', str(len(body)))
        self.send_header('Cache-Control', 'no-store')
        self.end_headers()
        self.wfile.write(body)

    def _json(self, obj, code=200):
        self._send(code, json.dumps(obj, ensure_ascii=False).encode('utf-8'), 'application/json; charset=utf-8')

    def do_GET(self):
        url = urlparse(self.path)
        if not self._host_ok():
            return self._json({'error': 'forbidden'}, 403)
        if url.path in ('/', '/index.html'):
            page = HTML_PAGE.replace('__TOKEN__', TOKEN).replace('/*__ENGINE__*/', ENGINE_JS)
            return self._send(200, page.encode('utf-8'), 'text/html; charset=utf-8')
        if url.path == '/favicon.ico':
            return self._send(204, b'', 'image/x-icon')
        if url.path == '/d/world.json':
            body = zlib.decompress(base64.b64decode(WORLD))
            self.send_response(200)
            self.send_header('Content-Type', 'application/json; charset=utf-8')
            self.send_header('Content-Length', str(len(body)))
            self.send_header('Cache-Control', 'max-age=31536000, immutable')
            self.end_headers()
            self.wfile.write(body)
            return
        if url.path.startswith('/f/') and url.path[3:] in FONTS:
            body = base64.b64decode(FONTS[url.path[3:]])
            self.send_response(200)
            self.send_header('Content-Type', 'font/woff2' if url.path.endswith('.woff2') else 'font/ttf' if url.path.endswith('.ttf') else 'font/woff')
            self.send_header('Content-Length', str(len(body)))
            self.send_header('Cache-Control', 'max-age=31536000, immutable')
            self.end_headers()
            self.wfile.write(body)
            return
        return self._json({'error': 'not found'}, 404)

    def do_POST(self):
        url = urlparse(self.path)
        if url.path == '/api/bye':
            # sendBeacon from a closing window cannot set headers: token in the query
            qs = parse_qs(url.query)
            if self._host_ok() and qs.get('t', [''])[0] == TOKEN:
                try:
                    win = {k: int(float(qs.get(k, ['0'])[0])) for k in ('w', 'h', 'x', 'y')}
                    if win['w'] > 300 and win['h'] > 200:
                        save_settings({'window': win})
                except ValueError:
                    pass
                page_closed(qs.get('page', [''])[0])
            return self._json({'ok': True})
        if not self._host_ok() or self.headers.get('X-Token') != TOKEN:
            return self._json({'error': 'forbidden'}, 403)
        n = int(self.headers.get('Content-Length') or 0)
        raw = self.rfile.read(n) if n else b''
        try:
            if url.path == '/api/xlsx':
                return self._json(read_xlsx(raw))
            body = json.loads(raw.decode('utf-8') or '{}') if raw else {}
            if url.path == '/api/init':
                page_seen(body.get('page'))
                out = {'settings': load_settings(), 'build': BUILD}
                with LOCK:
                    f, STATE['file'] = STATE['file'], None
                if f:
                    out['file'] = f
                return self._json(out)
            if url.path == '/api/ping':
                page_seen(body.get('page'))
                return self._json({'ok': True})
            if url.path == '/api/settings':
                save_settings({k: body[k] for k in ('opts', 'input', 'example') if k in body})
                return self._json({'ok': True})
            if url.path == '/api/window':
                save_settings({'window': {k: int(body.get(k, 0)) for k in ('w', 'h', 'x', 'y')}})
                return self._json({'ok': True})
            if url.path == '/api/open':
                with LOCK:
                    STATE['file'] = body.get('file')
                return self._json({'ok': True})
            if url.path == '/api/quit':
                shutdown('asked to quit')
                return self._json({'ok': True})
        except Exception as exc:
            return self._json({'error': str(exc) or exc.__class__.__name__}, 400)
        return self._json({'error': 'not found'}, 404)


# ── launch ────────────────────────────────────────────────────────────────────
def _find_browser():
    for base in (os.environ.get('ProgramFiles(x86)'), os.environ.get('ProgramFiles'), os.environ.get('LOCALAPPDATA')):
        if base:
            for rel in (('Microsoft', 'Edge', 'Application', 'msedge.exe'), ('Google', 'Chrome', 'Application', 'chrome.exe')):
                p = os.path.join(base, *rel)
                if os.path.isfile(p):
                    return p
    return None


def open_ui(url):
    exe = _find_browser()
    if exe:
        win = load_settings().get('window') or {}
        args = ['--window-size={},{}'.format(max(900, win.get('w', 1440)), max(600, win.get('h', 940)))]
        if 'x' in win and -200 < win['x'] < 10000 and -200 < win.get('y', 0) < 10000:
            args.append('--window-position={},{}'.format(win['x'], win['y']))
        try:
            subprocess.Popen([exe, '--app=' + url] + args, creationflags=CREATE_NO_WINDOW)
            return
        except OSError:
            pass
    import webbrowser
    webbrowser.open(url)


def file_arg(args):
    for a in args:
        if not a.startswith('--') and os.path.isfile(a):
            try:
                return {'name': os.path.basename(a), 'text': read_any(a)}
            except Exception as exc:
                return {'name': os.path.basename(a), 'error': '{}: {}'.format(os.path.basename(a), exc)}
    return None


def existing_instance():
    """URL of a server that is already running (same build), else None."""
    try:
        with open(LOCK_FILE, 'r', encoding='utf-8') as fh:
            info = json.load(fh)
        req = urllib.request.Request('http://127.0.0.1:{}/api/ping'.format(info['port']), data=b'{}',
                                     headers={'X-Token': info['token'], 'Content-Type': 'application/json'})
        with urllib.request.urlopen(req, timeout=2) as resp:
            if not json.loads(resp.read().decode()).get('ok'):
                return None
    except Exception:
        return None
    if info.get('build') != BUILD:
        try:
            req = urllib.request.Request('http://127.0.0.1:{}/api/quit'.format(info['port']), data=b'{}',
                                         headers={'X-Token': info['token'], 'Content-Type': 'application/json'})
            urllib.request.urlopen(req, timeout=3).close()
            time.sleep(1.0)
        except Exception:
            pass
        return None
    return info


def main():
    global SERVER, PORT
    args = sys.argv[1:]
    no_browser = '--no-browser' in args
    want_port = int(args[args.index('--port') + 1]) if '--port' in args else DEFAULT_PORT
    f = file_arg(args)

    info = existing_instance()
    if info:
        if f:
            try:
                req = urllib.request.Request('http://127.0.0.1:{}/api/open'.format(info['port']),
                                             data=json.dumps({'file': f}).encode('utf-8'),
                                             headers={'X-Token': info['token'], 'Content-Type': 'application/json'})
                urllib.request.urlopen(req, timeout=3).close()
            except Exception:
                pass
        if not no_browser:
            open_ui('http://127.0.0.1:{}/'.format(info['port']))
        return

    STATE['file'] = f
    try:
        SERVER = ThreadingHTTPServer(('127.0.0.1', want_port), Handler)
    except OSError:
        SERVER = ThreadingHTTPServer(('127.0.0.1', 0), Handler)
    SERVER.daemon_threads = True
    PORT = SERVER.server_address[1]
    url = 'http://127.0.0.1:{}/'.format(PORT)
    try:
        os.makedirs(DATA_DIR, exist_ok=True)
        with open(LOCK_FILE, 'w', encoding='utf-8') as fh:
            json.dump({'port': PORT, 'token': TOKEN, 'pid': os.getpid(), 'build': BUILD}, fh)
    except OSError:
        pass
    log('{} running at {}'.format(APP, url))
    threading.Thread(target=watchdog, daemon=True).start()
    if not no_browser:
        threading.Timer(0.3, open_ui, args=(url,)).start()
    try:
        SERVER.serve_forever(poll_interval=0.5)
    except KeyboardInterrupt:
        pass
    finally:
        try:
            with open(LOCK_FILE, 'r', encoding='utf-8') as fh:
                if json.load(fh).get('pid') == os.getpid():
                    os.remove(LOCK_FILE)
        except Exception:
            pass


# ══════════════════════════════════════════════════════════════════════════════
# Conversion engine (JavaScript, runs in the page). Exact BigInt arithmetic.
# ══════════════════════════════════════════════════════════════════════════════
ENGINE_JS = r'''/* DMS <-> DD conversion engine. Exact decimal arithmetic (BigInt), no floating point in results. */
const Engine = (() => {
  'use strict';

  /* ---------- exact decimal arithmetic ---------- */
  const pow10 = n => 10n ** BigInt(n);
  const roundDiv = (a, b) => (2n * a + b) / (2n * b); // a,b >= 0, half away from zero

  function decParts(str) {
    const k = str.indexOf('.');
    if (k < 0) return { m: BigInt(str || '0'), s: 0 };
    const f = str.slice(k + 1);
    return { m: BigInt((str.slice(0, k) + f) || '0'), s: f.length };
  }
  function geq(str, n) { const p = decParts(str); return p.m >= BigInt(n) * pow10(p.s); }
  function makeValue(parts, neg) {
    const W = [3600n, 60n, 1n];
    const ps = parts.map(decParts);
    const L = Math.max(...ps.map(p => p.s));
    let num = 0n;
    ps.forEach((p, i) => { num += p.m * W[i] * pow10(L - p.s); });
    return { neg: !!neg && num !== 0n, num, den: 3600n * pow10(L) };
  }
  function cmpDeg(v, deg) { const t = BigInt(deg) * v.den; return v.num > t ? 1 : v.num < t ? -1 : 0; }
  function toFloat(v) { const x = Number(v.num) / Number(v.den); return v.neg ? -x : x; }
  function fmtFixed(q, dp) {
    let s = q.toString();
    if (!dp) return s;
    s = s.padStart(dp + 1, '0');
    return s.slice(0, -dp) + '.' + s.slice(-dp);
  }
  function pad2(s) { const k = s.indexOf('.'); const ip = k < 0 ? s.length : k; return ip < 2 ? '0'.repeat(2 - ip) + s : s; }
  function ddStr(v, dp) {
    const q = roundDiv(v.num * pow10(dp), v.den);
    return (v.neg && q !== 0n ? '-' : '') + fmtFixed(q, dp);
  }
  function dmsParts(v, dp) {
    const u = pow10(dp);
    const T = roundDiv(v.num * 3600n * u, v.den);
    const d = T / (3600n * u), r = T % (3600n * u);
    return { neg: v.neg && T !== 0n, d: d.toString(), m: pad2((r / (60n * u)).toString()), s: pad2(fmtFixed(r % (60n * u), dp)) };
  }
  function ddmParts(v, dp) {
    const u = pow10(dp);
    const T = roundDiv(v.num * 60n * u, v.den);
    return { neg: v.neg && T !== 0n, d: (T / (60n * u)).toString(), m: pad2(fmtFixed(T % (60n * u), dp)) };
  }
  const STYLES = {
    sym:     { d: '° ', m: "' ", s: '"', hemi: 'suffix', hs: ' ' },
    unicode: { d: '° ', m: '′ ', s: '″', hemi: 'suffix', hs: ' ' },
    compact: { d: '°', m: "'", s: '"', hemi: 'suffix', hs: '' },
    space:   { d: ' ', m: ' ', s: '', hemi: 'suffix', hs: ' ' },
    colon:   { d: ':', m: ':', s: '', hemi: 'suffix', hs: ' ' },
    prefix:  { d: '° ', m: "' ", s: '"', hemi: 'prefix', hs: ' ' },
    signed:  { d: '° ', m: "' ", s: '"', hemi: 'sign', hs: '' }
  };
  function hemiOf(neg, axis) { return axis === 'lat' ? (neg ? 'S' : 'N') : axis === 'lon' ? (neg ? 'W' : 'E') : ''; }
  function wrapHemi(body, neg, axis, st) {
    const h = hemiOf(neg, axis);
    if (!h || st.hemi === 'sign') return (neg ? '-' : '') + body;
    return st.hemi === 'prefix' ? h + ' ' + body : body + st.hs + h;
  }
  function fmtDMS(v, axis, dp, style) {
    const st = STYLES[style] || STYLES.sym, p = dmsParts(v, dp);
    return wrapHemi(p.d + st.d + p.m + st.m + p.s + st.s, p.neg, axis, st);
  }
  function fmtDDM(v, axis, dp, style) {
    const st = STYLES[style] || STYLES.sym, p = ddmParts(v, dp);
    const mSym = style === 'space' || style === 'colon' ? '' : (style === 'unicode' ? '′' : "'");
    return wrapHemi(p.d + st.d + p.m + mSym, p.neg, axis, st);
  }
  function fmtValue(c, F, dp, style) {
    if (F === 'DD') return ddStr(c.v, dp);
    if (F === 'DMS') return fmtDMS(c.v, c.axisFinal, dp, style);
    return fmtDDM(c.v, c.axisFinal, dp, style);
  }

  /* ---------- text normalisation (length-preserving) ---------- */
  const CMAP = {};
  "′’‘´`ʹʼ".split('').forEach(c => { CMAP[c] = "'"; });
  "″”“ʺ".split('').forEach(c => { CMAP[c] = '"'; });
  "º˚ᵒ".split('').forEach(c => { CMAP[c] = '°'; });
  "−–—‐‑".split('').forEach(c => { CMAP[c] = '-'; });
  "    　\t".split('').forEach(c => { CMAP[c] = ' '; });
  function normalize(s) {
    let o = '';
    for (let i = 0; i < s.length; i++) { const c = s[i]; o += CMAP[c] || c; }
    return o.replace(/''/g, '" ');
  }

  /* ---------- tokenizer ---------- */
  const SEP = new Set([' ', ';', '|', '(', ')', '[', ']', '{', '}']);
  function chunks(s, from, decComma) {
    const out = [], n = s.length;
    const isSep = k => {
      const c = s[k];
      if (SEP.has(c)) return true;
      if (c === ',') return !(decComma && /\d/.test(s[k - 1] || '') && /\d/.test(s[k + 1] || ''));
      return false;
    };
    let i = from;
    while (i < n) {
      while (i < n && isSep(i)) i++;
      if (i >= n) break;
      let j = i;
      while (j < n && !isSep(j)) j++;
      out.push({ s: s.slice(i, j), start: i, end: j });
      i = j;
    }
    return out;
  }
  const UNITRE = /(°|[Dd]egrees|[Dd]egree|[Dd]eg|d(?![A-Za-z])|'|"|minutes|minute|mins|min|m(?![A-Za-z])|seconds|second|secs|sec|s(?![A-Za-z])|:)/y;
  function unitOf(u) {
    if (u === ':') return ':';
    if (u === '°' || /^[Dd]/.test(u)) return 'd';
    if (u === "'" || u[0] === 'm') return 'm';
    return 's';
  }
  const LABEL = /^(latitude|lat|longitude|long|lng|lon)\s*([:=])?/i;
  function tokChunk(s, off, decComma) {
    if (/^(north|south|east|west)$/i.test(s)) return [{ t: 'hemi', h: s[0].toUpperCase(), start: off, end: off + s.length }];
    const NUMRE = decComma ? /[+-]?\d+(?:[.,]\d+)?/y : /[+-]?\d+(?:\.\d+)?/y;
    const toks = [];
    let i = 0, m;
    const lab = LABEL.exec(s);
    if (lab && (lab[0].length === s.length || lab[2])) {
      toks.push({ t: 'label', start: off, end: off + lab[0].length });
      i = lab[0].length;
    }
    while (i < s.length) {
      const ch = s[i];
      if (/[NSEWnsew]/.test(ch)) {
        const nx = s[i + 1];
        if (nx === undefined || /\d/.test(nx)) { toks.push({ t: 'hemi', h: ch.toUpperCase(), start: off + i, end: off + i + 1 }); i++; continue; }
        return null;
      }
      if (ch === '°' || ch === "'" || ch === '"') {
        toks.push({ t: 'unit', u: ch === '°' ? 'd' : ch === "'" ? 'm' : 's', start: off + i, end: off + i + 1 }); i++; continue;
      }
      NUMRE.lastIndex = i;
      if ((m = NUMRE.exec(s))) {
        const raw = m[0];
        if ((raw[0] === '+' || raw[0] === '-') && i !== 0) return null;
        const body = raw.replace(/^[+-]/, '').replace(',', '.');
        const tok = { t: 'num', neg: raw[0] === '-', str: body, int: body.indexOf('.') < 0, intDigits: body.split('.')[0].length, start: off + i, end: off + i + raw.length, unit: null };
        i += raw.length;
        UNITRE.lastIndex = i;
        const u = UNITRE.exec(s);
        if (u) { tok.unit = unitOf(u[0]); i += u[0].length; tok.end = off + i; }
        toks.push(tok);
        continue;
      }
      return null;
    }
    return toks;
  }
  function tokenize(Jn, from, decComma) {
    const raw = [];
    for (const c of chunks(Jn, from, decComma)) {
      let s = c.s, off = c.start;
      if (s.length > 2 && (s[0] === '"' || s[0] === "'") && s[s.length - 1] === s[0] && !/[°'"]/.test(s.slice(1, -1))) { s = s.slice(1, -1); off++; }
      const t = tokChunk(s, off, decComma);
      if (t) raw.push(...t); else raw.push({ t: 'brk', start: c.start, end: c.end });
    }
    const toks = [];
    for (const t of raw) {
      if (t.t === 'unit') {
        const p = toks[toks.length - 1];
        if (p && p.t === 'num' && !p.unit) { p.unit = t.u; p.end = t.end; }
        continue;
      }
      toks.push(t);
    }
    for (let i = 0; i < toks.length; i++) {
      const t = toks[i];
      if (t.t !== 'num' || t.unit !== ':') continue;
      const a = toks[i + 1], b = toks[i + 2];
      if (a && a.t === 'num' && (a.unit === null || a.unit === ':')) {
        t.unit = 'd'; t.colon = true;
        if (a.unit === ':' && b && b.t === 'num' && b.unit === null) { a.unit = 'm'; b.unit = 's'; a.colon = b.colon = true; i += 2; }
        else { a.unit = 'm'; a.colon = true; i += 1; }
      } else t.unit = null;
    }
    // N/S/E/W (or North...) with no number beside it is ordinary text, e.g. "Well, north side"
    toks.forEach((t, i) => {
      if (t.t !== 'hemi') return;
      const p = toks[i - 1], n = toks[i + 1];
      if (!(p && p.t === 'num') && !(n && n.t === 'num')) t.t = 'brk';
    });
    return toks;
  }

  /* ---------- grouping numbers into coordinates ---------- */
  const fl = t => parseFloat(t.str);
  // shape only: whole numbers everywhere but the last part, a sign only on the first
  const structOK = w => w.length > 0 && w.length <= 3 && w.every((t, i) => (i === w.length - 1 || t.int) && (i === 0 || !t.neg));
  function validWindow(w, h, allowPacked = true, range = true) {
    if (!w.length || w.length > 3) return false;
    for (let i = 0; i < w.length; i++) {
      if (i < w.length - 1 && !w[i].int) return false;
      if (i > 0 && w[i].neg) return false;
    }
    const maxDeg = h ? (h === 'N' || h === 'S' ? 90 : 180) : 180;
    if (w.length === 1) {
      const t = w[0];
      if (h && allowPacked && !t.unit && (t.intDigits >= 4 || fl(t) > 180)) return validPacked(t, range ? maxDeg : 999);
      return !range || fl(t) <= maxDeg;
    }
    if (range && fl(w[0]) > maxDeg) return false;
    if (fl(w[1]) >= 60) return false;
    if (w[2] && fl(w[2]) >= 60) return false;
    return true;
  }
  function packedParts(str) {
    const [ip, fp] = str.split('.'); const frac = fp ? '.' + fp : '';
    if (ip.length >= 6) return [ip.slice(0, -4), ip.slice(-4, -2), ip.slice(-2) + frac];
    return [ip.slice(0, -2) || '0', ip.slice(-2) + frac];
  }
  function validPacked(t, maxDeg) {
    const p = packedParts(t.str);
    if (parseFloat(p[0]) > maxDeg || parseFloat(p[1]) >= 60) return false;
    if (p[2] && parseFloat(p[2]) >= 60) return false;
    return true;
  }

  function groupMarker(toks) {
    const sig = toks.filter(t => t.t === 'num' || t.t === 'hemi');
    let prefix = false;
    const hs = [];
    sig.forEach((t, k) => { if (t.t === 'hemi') hs.push(k); });
    if (hs.length && sig[sig.length - 1].t === 'num') prefix = hs.every(k => sig[k + 1] && sig[k + 1].t === 'num' && sig[k + 1].unit === 'd');
    const coords = [];
    let cur = null, pend = null;
    const close = () => { if (cur) coords.push(cur); cur = null; };
    const open = (tk, unit) => { close(); cur = { nums: [tk], units: [unit], hemi: pend, marker: !!unit }; pend = null; };
    for (const tk of toks) {
      if (tk.t === 'label') continue;
      if (tk.t === 'brk') { close(); continue; }
      if (tk.t === 'hemi') {
        if (!prefix && cur && !cur.hemi) { cur.hemi = tk; close(); }
        else { close(); pend = tk; }
        continue;
      }
      const u = tk.unit, n = cur ? cur.nums.length : 0, lastU = n ? cur.units[n - 1] : null, last = n ? cur.nums[n - 1] : null;
      if (u === 'd') { open(tk, 'd'); continue; }
      if (u === 'm') {
        if (n === 1 && (lastU === 'd' || lastU === null) && last.int) { cur.nums.push(tk); cur.units.push('m'); cur.marker = true; }
        else { open(tk, 'm'); cur.bad = 'Minutes value has no degrees in front of it'; }
        continue;
      }
      if (u === 's') {
        if (n === 2 && lastU === 'm' && last.int) { cur.nums.push(tk); cur.units.push('s'); }
        else { open(tk, 's'); cur.bad = 'Seconds value has no degrees and minutes in front of it'; }
        continue;
      }
      if (cur && n < 3 && last.int && (cur.marker ? (lastU === 'd' || lastU === 'm') : true)) {
        cur.nums.push(tk); cur.units.push(cur.marker ? (lastU === 'd' ? 'm' : 's') : null);
        continue;
      }
      open(tk, null);
    }
    close();
    // a lone unmarked integer next to marked coordinates is an ID, not a coordinate
    if (coords.some(c => c.marker)) return coords.filter(c => c.marker || c.hemi || c.nums.length > 1 || !c.nums[0].int);
    return coords;
  }

  function segment(toks, style) {
    const segs = [];
    let cur = { nums: [], hemi: null };
    const push = () => { if (cur.nums.length || cur.hemi) segs.push(cur); cur = { nums: [], hemi: null }; };
    for (const t of toks) {
      if (t.t === 'label') continue;
      if (t.t === 'brk') { push(); continue; }
      if (t.t === 'hemi') {
        if (style === 'suffix') { cur.hemi = t; push(); } else { push(); cur.hemi = t; }
        continue;
      }
      cur.nums.push(t);
    }
    push();
    return segs;
  }
  function groupHemi(toks) {
    let best = null, bestScore = -1e9;
    for (const style of ['suffix', 'prefix']) {
      const segs = segment(toks, style);
      const hsegs = segs.filter(s => s.hemi && s.nums.length);
      const empty = segs.filter(s => s.hemi && !s.nums.length).length;
      if (!hsegs.length) continue;
      const win = (nums, k) => style === 'suffix' ? nums.slice(-k) : nums.slice(0, k);
      const ksets = hsegs.map(s => [3, 2, 1].filter(k => k <= s.nums.length && validWindow(win(s.nums, k), s.hemi.h, true, false)));
      const common = [3, 2, 1].filter(k => ksets.every(ks => ks.includes(k)));
      // Minutes or seconds of 60+ make the full reading invalid. Shrinking the window would then turn the degrees into an
      // "ID" and convert the rest without a word. If that leaves numbers stranded between the two values it is a typo:
      // keep the full reading so the line is reported. Otherwise convert, but flag the line.
      const kS = [3, 2, 1].find(k => hsegs.every(s => s.nums.length >= k && structOK(win(s.nums, k)))) || 0;
      const between = i => style === 'suffix' ? i > 0 : i < hsegs.length - 1;
      let kAll = common.length ? common[0] : 0, shrunk = false;
      if (kAll && kS > kAll) {
        if (hsegs.some((s, i) => between(i) && s.nums.length > kAll)) kAll = kS; else shrunk = true;
      }
      const coords = [];
      let bad = 0;
      hsegs.forEach((s, i) => {
        const ks = ksets[i];
        const k = kAll || (ks.length ? ks[0] : Math.min(3, s.nums.length));
        if (!ks.length) bad++;
        const w = win(s.nums, k);
        const c = { nums: w, units: w.map(() => null), hemi: s.hemi, marker: false, seg: s };
        if (shrunk && s.nums.length > k) c.note = 'A number beside this value was left out because the minutes or seconds would be 60 or more; check this line';
        coords.push(c);
      });
      if (coords.length === 1) {
        const c = coords[0], k = c.nums.length, s = c.seg;
        let partner = null;
        if (style === 'suffix') {
          const nx = segs[segs.indexOf(s) + 1];
          if (nx && !nx.hemi && nx.nums.length >= k) partner = nx.nums.slice(0, k);
        } else if (s.nums.length >= 2 * k) partner = s.nums.slice(k, 2 * k);
        if (partner && validWindow(partner, null, false)) coords.push({ nums: partner, units: partner.map(() => null), hemi: null, marker: false });
      }
      const axes = coords.filter(c => c.hemi).map(c => (c.hemi.h === 'N' || c.hemi.h === 'S') ? 'lat' : 'lon');
      let score = coords.length * 10 - bad * 20 - empty * 5;
      if (axes.length === 2 && axes[0] !== axes[1]) score += 10;
      if (score > bestScore) { bestScore = score; best = coords; }
    }
    return best || [];
  }
  function groupRow(toks) {
    const nums = toks.filter(t => t.t === 'num');
    if (!nums.length) return { mode: 'none', coords: [] };
    if (nums.some(t => t.unit)) return { mode: 'marker', coords: groupMarker(toks) };
    if (toks.some(t => t.t === 'hemi')) {
      const hc = groupHemi(toks);
      if (hc.length) return { mode: 'hemi', coords: hc };
    }
    let run = 0;
    const pn = [];
    for (const t of toks) { if (t.t === 'brk') run++; else if (t.t === 'num') { t.run = run; pn.push(t); } }
    return { mode: 'plain', nums: pn, coords: null };
  }

  /* plain numbers (no symbols, no N/S/E/W): one layout is chosen for the whole dataset */
  const LAYOUTS = [
    { lead: 0, k: 3, c: 2, name: 'DMS pair' }, { lead: 1, k: 3, c: 2, name: 'ID + DMS pair' },
    { lead: 0, k: 1, c: 2, name: 'DD pair' }, { lead: 1, k: 1, c: 2, name: 'ID + DD pair' },
    { lead: 0, k: 2, c: 2, name: 'DDM pair' }, { lead: 1, k: 2, c: 2, name: 'ID + DDM pair' },
    { lead: 0, k: 3, c: 1, name: 'DMS' }, { lead: 1, k: 3, c: 1, name: 'ID + DMS' },
    { lead: 0, k: 2, c: 1, name: 'DDM' }, { lead: 1, k: 2, c: 1, name: 'ID + DDM' },
    { lead: 0, k: 1, c: 1, name: 'DD' }, { lead: 1, k: 1, c: 1, name: 'ID + DD' }
  ];
  // force: accept the layout on shape alone, so an out-of-range part is reported as an error instead of re-read as something else
  function fitLayout(nums, L, allowTrail, strict, force) {
    const need = L.lead + L.k * L.c;
    if (nums.length < need || (!allowTrail && nums.length !== need)) return null;
    if (L.lead && !nums[0].int) return null;
    const out = [];
    for (let c = 0; c < L.c; c++) {
      const w = nums.slice(L.lead + c * L.k, L.lead + (c + 1) * L.k);
      if (w.some(t => t.run !== w[0].run)) return null;
      if (force ? !structOK(w) : !validWindow(w, null, false)) return null;
      out.push(w);
    }
    if (L.c === 2 && !force) {
      const a = out[0][out[0].length - 1], b = out[1][out[1].length - 1];
      if (Math.abs(fl(out[0][0])) > 90 && Math.abs(fl(out[1][0])) > 90) return null;
      if (strict && L.k < 3 && a.int !== b.int) return null;
      if (strict && L.k === 1 && a.int && b.int) return null;
    }
    return out;
  }

  /* ---------- coordinate construction ---------- */
  function buildCoord(c, J) {
    const n = c.nums, errs = [], notes = [];
    let parts, packed = false;
    if (n.length === 1 && !n[0].unit && c.hemi && (n[0].intDigits >= 4 || fl(n[0]) > 180)) { parts = packedParts(n[0].str); packed = true; }
    else parts = n.map(t => t.str);
    if (c.bad) errs.push(c.bad);
    if (c.note) notes.push(c.note);
    if (parts.slice(0, -1).some(p => p.includes('.'))) errs.push('Only the last part (degrees, minutes or seconds) may have decimals');
    if (n.slice(1).some(t => t.neg)) errs.push('Minus sign in the middle of the value');
    if (parts[1] !== undefined && geq(parts[1], 60)) errs.push(`Minutes must be below 60 (found ${parts[1]})`);
    if (parts[2] !== undefined && geq(parts[2], 60)) errs.push(`Seconds must be below 60 (found ${parts[2]})`);
    const neg = n[0].neg, h = c.hemi ? c.hemi.h : null, hNeg = h === 'S' || h === 'W';
    if (neg && h && !hNeg) errs.push(`Minus sign conflicts with ${h}`);
    if (neg && hNeg) notes.push(`Both a minus sign and ${h} given; read as ${h}`);
    const kind = parts.length === 3 ? 'DMS' : parts.length === 2 ? 'DDM' : 'DD';
    const v = makeValue(parts, neg || hNeg);
    const dec = (parts[parts.length - 1].split('.')[1] || '').length;
    let start = n[0].start, end = n[n.length - 1].end;
    if (c.hemi) { start = Math.min(start, c.hemi.start); end = Math.max(end, c.hemi.end); }
    return {
      v, kind, dec, parts, packed, colon: n.some(t => t.colon), marker: !!c.marker || n.some(t => t.unit),
      hemi: h, signed: neg, axis: h ? (h === 'N' || h === 'S' ? 'lat' : 'lon') : null, axisFinal: null,
      errs, notes, src: J.slice(start, end).trim(), start, end
    };
  }

  /* ---------- delimiters, fields, header ---------- */
  function detectDecComma(text, pref) {
    if (pref === 'dot') return false;
    if (pref === 'comma') return true;
    if (/\d\.\d/.test(text) || !/\d,\d/.test(text)) return false;
    if (/[\t;]/.test(text)) return true;
    if (/\d,\d+\s*["'°″′”’]/.test(text)) return true;
    if (!/,\s/.test(text) && /\d,\d+\s+[-+]?\d/.test(text)) return true;
    return false;
  }
  function detectDelim(lines, decComma) {
    const L = lines.filter(l => l.trim()).slice(0, 300);
    if (!L.length) return null;
    const frac = re => L.filter(l => re.test(l)).length / L.length;
    if (frac(/\t/) >= 0.6) return '\t';
    if (frac(/;/) >= 0.6) return ';';
    if (frac(/\|/) >= 0.6) return '|';
    if (!decComma && frac(/,/) >= 0.6) return ',';
    return null;
  }
  function splitFields(line, d) {
    const out = [], n = line.length;
    let i = 0;
    for (;;) {
      let j = i;
      while (j < n && line[j] === ' ') j++;
      if (line[j] === '"') {
        let k = j + 1, buf = '', closed = false;
        while (k < n) {
          if (line[k] === '"') {
            if (line[k + 1] === '"') { buf += '"'; k += 2; continue; }
            let e = k + 1;
            while (e < n && line[e] === ' ') e++;
            if (e >= n || line[e] === d) { closed = true; k = e; break; }
            buf += '"'; k++; continue;
          }
          buf += line[k]; k++;
        }
        if (closed) { out.push(buf); if (k >= n) break; i = k + 1; continue; }
      }
      let e = line.indexOf(d, i);
      if (e < 0) e = n;
      out.push(line.slice(i, e));
      if (e >= n) break;
      i = e + 1;
    }
    return out;
  }
  function joinFields(fields) {
    let J = '';
    const spans = [];
    fields.forEach((f, i) => { if (i) J += ' '; spans.push([J.length, J.length + f.length]); J += f; });
    return { J, spans };
  }
  const nameKey = s => s.trim().toLowerCase().replace(/[^a-z0-9]/g, '');
  const isLatName = s => /^(lat|latitude|y)(dms|dd|ddm|decimal|dec|wgs84|deg)?$/.test(nameKey(s));
  const isLonName = s => /^(lon|long|lng|longitude|x)(dms|dd|ddm|decimal|dec|wgs84|deg)?$/.test(nameKey(s));
  const isIdName = s => { const k = nameKey(s); return /^(id|name|point|pointid|pointname|pt|ptid|station|stn|well|wellname|wellid|label|code|no|num|number|fid|objectid|sample|sampleid|bh|borehole|site|siteid|ref|tag|key)$/.test(k) || /(id|name)$/.test(k); };
  function cleanId(s) {
    return s.replace(/\b(latitude|lat|longitude|long|lng|lon)\b\s*[:=]?/gi, ' ').replace(/^[\s:=,;|]+|[\s:=,;|\-–]+$/g, '').replace(/\s{2,}/g, ' ').trim();
  }

  /* ---------- main ---------- */
  function convert(text, opt) {
    opt = Object.assign({ decimal: 'auto', idMode: 'auto', order: 'auto' }, opt || {});
    const lines = text.replace(/\r\n?/g, '\n').split('\n');
    while (lines.length && !lines[lines.length - 1].trim()) lines.pop();
    const decComma = detectDecComma(text, opt.decimal);
    const delim = detectDelim(lines, decComma);
    const ctx = { decComma, idMode: opt.idMode };
    const rows = lines.map((raw, i) => ({ line: i + 1, raw, fields: raw.trim() === '' ? [] : (delim ? splitFields(raw, delim) : [raw]), status: 'blank', id: '', extras: [], errs: [], notes: [], lat: null, lon: null, single: null }));

    // first pass: tokenise + group
    for (const r of rows) {
      if (!r.fields.length) continue;
      const { J, spans } = joinFields(r.fields);
      r.J = J; r.spans = spans; r.from = 0; r.forcedId = null;
      if (opt.idMode === 'first') {
        if (r.fields.length > 1) { r.forcedId = r.fields[0].trim(); r.from = spans[0][1]; }
        else { const m = /^\s*\S+/.exec(J); if (m) { r.forcedId = m[0].trim(); r.from = m[0].length; } }
      }
      r.toks = tokenize(normalize(J), r.from, decComma);
      r.g = groupRow(r.toks);
      // a first word like E1, S12 or W3 is more likely an ID than a hemisphere + degrees
      const [t0, t1, t2] = r.toks;
      if (t0 && t1 && t0.t === 'hemi' && t1.t === 'num' && t1.start === t0.end && t1.int && !t1.unit && (!t2 || t2.start > t1.end)) {
        const alt = [{ t: 'brk', start: t0.start, end: t1.end }].concat(r.toks.slice(2));
        const ga = groupRow(alt);
        const good = g => g.mode === 'plain' ? g.nums.length >= 2 : g.coords.filter(c => !c.bad && validWindow(c.nums, c.hemi && c.hemi.h)).length >= 2;
        if (!good(r.g) && good(ga)) { r.toks = alt; r.g = ga; }
      }
      r.hasData = r.g.mode === 'plain' ? r.g.nums.length > 0 : r.g.coords.length > 0;
      r.status = r.hasData ? 'data' : 'skip';
    }

    // header: last text-only row before the first data row
    let header = null;
    const firstData = rows.findIndex(r => r.status === 'data');
    for (let i = 0; i < (firstData < 0 ? rows.length : firstData); i++) {
      if (rows[i].status === 'skip' && rows[i].toks.some(t => t.t === 'brk' || t.t === 'label')) header = rows[i];
    }
    if (header) header.status = 'header';

    // column mode from header names
    let cm = null;
    if (header && delim) {
      const hf = header.fields;
      const la = hf.map((f, i) => isLatName(f) ? i : -1).filter(i => i >= 0);
      const lo = hf.map((f, i) => isLonName(f) ? i : -1).filter(i => i >= 0);
      if (la.length === 1 && lo.length === 1) {
        cm = { lat: la[0], lon: lo[0], id: -1, hLat: -1, hLon: -1 };
        const dataRows = rows.filter(r => r.status === 'data');
        const isHemiCol = (idx, re) => idx >= 0 && idx < hf.length && dataRows.length && dataRows.filter(r => re.test((r.fields[idx] || '').trim())).length / dataRows.length >= 0.8;
        for (const idx of [cm.lat + 1, cm.lat - 1]) if (idx !== cm.lon && isHemiCol(idx, /^[NSns]$/)) { cm.hLat = idx; break; }
        for (const idx of [cm.lon + 1, cm.lon - 1]) if (idx !== cm.lat && isHemiCol(idx, /^[EWew]$/)) { cm.hLon = idx; break; }
        const used = new Set([cm.lat, cm.lon, cm.hLat, cm.hLon]);
        if (opt.idMode !== 'none') {
          cm.id = hf.findIndex((f, i) => !used.has(i) && isIdName(f));
          if (cm.id < 0 && opt.idMode === 'first') cm.id = 0;
          if (cm.id < 0 && !used.has(0) && Math.min(cm.lat, cm.lon) > 0) cm.id = 0;
        }
      }
    }

    // plain-number layout for the dataset
    const plainRows = cm ? [] : rows.filter(r => r.status === 'data' && r.g.mode === 'plain');
    let layout = null;
    if (plainRows.length) {
      const pick = (allowTrail, strict, force) => {
        let best = null, bc = 0;
        for (const L of LAYOUTS) {
          if (force && !(L.k === 3 && L.c === 2)) continue;
          const cnt = plainRows.filter(r => fitLayout(r.g.nums, L, allowTrail, strict, force)).length;
          if (cnt > bc) { bc = cnt; best = L; }
        }
        return best;
      };
      // exact fits first; "22.5 55" on its own is a pair (in a longer list a whole-number second column is more likely an attribute);
      // six numbers are a DMS pair even when a part is out of range, so the typo is reported
      layout = pick(false, true) || (plainRows.length <= 2 && pick(false, false)) || pick(false, false, true) || pick(true, true) || pick(true, false);
    }

    // second pass: choose coordinates per row
    for (const r of rows) {
      if (r.status !== 'data') continue;
      let chosen = [];
      if (cm) {
        chosen = columnCoords(r, cm, ctx);
      } else if (r.g.mode === 'plain') {
        let w = null;
        if (layout) w = fitLayout(r.g.nums, layout, false, true) || fitLayout(r.g.nums, layout, false, false) || fitLayout(r.g.nums, layout, true, true) || fitLayout(r.g.nums, layout, true, false);
        // same count and shape as the other rows but a part is out of range: a typo, not a different layout
        if (!w && layout && layout.k > 1) w = fitLayout(r.g.nums, layout, false, false, true);
        if (!w) {
          for (const L of LAYOUTS) { w = fitLayout(r.g.nums, L, false, true) || fitLayout(r.g.nums, L, true, true); if (w) { r.notes.push(`Read as ${L.name}, unlike the other rows`); break; } }
        }
        if (!w) { r.status = 'err'; r.errs.push('Could not split these numbers into coordinates'); continue; }
        chosen = w.map(nums => buildCoord({ nums, units: nums.map(() => null), hemi: null, marker: false }, r.J));
      } else {
        const cs = r.g.coords;
        const sel = cs.length <= 2 ? cs : pickPair(cs);
        chosen = sel.map(c => buildCoord(c, r.J));
      }
      r.coords = chosen;
      if (!chosen.length) { r.status = 'err'; r.errs.push('No coordinate found'); continue; }
      if (!cm) {
        const cs = Math.min(...chosen.map(c => c.start)), ce = Math.max(...chosen.map(c => c.end));
        idAndExtras(r, cs, ce, opt.idMode);
      }
    }

    // header names that contain a lat / lon word but were not used as columns (LONG_PSD93, Lat_ED50 ...)
    let headerOrder = null, headerLat = '', headerLon = '';
    if (header && !cm) {
      const words = f => f.replace(/([a-z])([A-Z])/g, '$1 $2').replace(/([A-Za-z])([0-9])|([0-9])([A-Za-z])/g, '$1$3 $2$4').toLowerCase().split(/[^a-z0-9]+/).filter(Boolean);
      const hf = header.fields;
      const la = hf.map((f, i) => words(f).some(w => /^(lat|latitude)$/.test(w)) ? i : -1).filter(i => i >= 0);
      const lo = hf.map((f, i) => words(f).some(w => /^(lon|long|lng|longitude)$/.test(w)) ? i : -1).filter(i => i >= 0);
      if (la.length === 1 && lo.length === 1 && la[0] !== lo[0]) {
        headerOrder = lo[0] < la[0] ? 'lonlat' : 'latlon';
        headerLat = hf[la[0]].trim(); headerLon = hf[lo[0]].trim();
      }
    }

    // dataset shape
    const dataRows = rows.filter(r => r.coords && r.coords.length);
    const pairs = dataRows.filter(r => r.coords.length === 2).length;
    const shape = cm || pairs >= dataRows.length - pairs ? 'pair' : 'single';

    // axis order for pairs without N/S/E/W
    let order = opt.order === 'lonlat' ? 'lonlat' : 'latlon', orderNote = '';
    if (shape === 'pair' && !cm && opt.order === 'auto') {
      const bare = dataRows.filter(r => r.coords.length === 2 && !r.coords[0].axis && !r.coords[1].axis);
      const A = bare.filter(r => Math.abs(toFloat(r.coords[0].v)) > 90).length, B = bare.filter(r => Math.abs(toFloat(r.coords[1].v)) > 90).length;
      if (A > 0 && B === 0) { order = 'lonlat'; orderNote = 'Values without N/S/E/W read as longitude, latitude (first value exceeds 90°)'; }
    }

    for (const r of dataRows) {
      const cs = r.coords;
      if (shape === 'pair') {
        if (cs.length !== 2) { r.status = 'err'; r.errs.push('Only one coordinate found on this line'); continue; }
        if (!cm) {
          let [a, b] = cs;
          if (a.axis && b.axis && a.axis === b.axis) { r.status = 'err'; r.errs.push(`Both values are ${a.axis === 'lat' ? 'latitudes (N/S)' : 'longitudes (E/W)'}`); continue; }
          let latFirst;
          if (a.axis) latFirst = a.axis === 'lat';
          else if (b.axis) latFirst = b.axis === 'lon';
          else latFirst = order === 'latlon';
          r.lat = latFirst ? a : b; r.lon = latFirst ? b : a;
          r.lonFirst = !latFirst;
        }
        r.lat.axisFinal = 'lat'; r.lon.axisFinal = 'lon';
        if (cmpDeg(r.lat.v, 90) > 0) r.errs.push(`Latitude ${r.lat.src} is beyond 90°${!r.lat.axis && !r.lon.axis ? '. Check the column order' : ''}`);
        if (cmpDeg(r.lon.v, 180) > 0) r.errs.push(`Longitude ${r.lon.src} is beyond 180°`);
        for (const c of [r.lat, r.lon]) { r.errs.push(...c.errs); r.notes.push(...c.notes); }
      } else {
        if (cs.length !== 1) { r.status = 'err'; r.errs.push('Two coordinates found; this list has one value per line'); continue; }
        const c = cs[0];
        r.single = c; c.axisFinal = c.axis;
        if (cmpDeg(c.v, c.axis === 'lat' ? 90 : 180) > 0) r.errs.push(`Value ${c.src} is beyond ${c.axis === 'lat' ? 90 : 180}°`);
        r.errs.push(...c.errs); r.notes.push(...c.notes);
      }
      r.status = r.errs.length ? 'err' : 'ok';
    }

    // duplicates and far-off points
    if (shape === 'pair') {
      const good = rows.filter(r => r.status === 'ok');
      const byId = new Map(), byPos = new Map();
      for (const r of good) {
        if (r.id) { if (byId.has(r.id)) r.notes.push(`Duplicate ID (also line ${byId.get(r.id)})`); else byId.set(r.id, r.line); }
        const key = ddStr(r.lat.v, 9) + ',' + ddStr(r.lon.v, 9);
        if (byPos.has(key)) r.notes.push(`Same position as line ${byPos.get(key)}`); else byPos.set(key, r.line);
      }
      if (good.length >= 4) {
        const la = good.map(r => toFloat(r.lat.v)).sort((x, y) => x - y), lo = good.map(r => toFloat(r.lon.v)).sort((x, y) => x - y);
        const med = a => a.length % 2 ? a[(a.length - 1) / 2] : (a[a.length / 2 - 1] + a[a.length / 2]) / 2;
        const mLat = med(la), mLon = med(lo);
        const dist = r => haversine(mLat, mLon, toFloat(r.lat.v), toFloat(r.lon.v));
        const ds = good.map(dist);
        const md = med(ds.slice().sort((x, y) => x - y));
        const lim = Math.max(8 * md, 1);
        good.forEach((r, i) => { if (ds[i] > lim) { r.far = true; r.notes.push(`${fmtKm(ds[i])} from the middle of the other points; check for a typo`); } });
      }
    }
    for (const r of rows) if (r.status === 'ok' && r.notes.length) r.status = 'warn';

    // extra columns and names
    const hasHeader = !!header;
    let idName = 'ID', extraCols = [];
    const extraIdx = new Set();
    rows.forEach(r => r.extras.forEach(e => extraIdx.add(e.idx)));
    if (cm) {
      if (cm.id >= 0) idName = header.fields[cm.id].trim() || 'ID';
    }
    [...extraIdx].sort((a, b) => a - b).forEach((idx, k) => {
      let name = '';
      if (header && delim && header.fields[idx] !== undefined) name = header.fields[idx].trim();
      extraCols.push({ idx, name: name || (extraIdx.size === 1 ? 'EXTRA' : `EXTRA_${k + 1}`) });
    });
    if (header && delim && !cm) {
      const idf = rows.find(r => r.idIdx !== undefined && r.idIdx >= 0);
      if (idf && header.fields[idf.idIdx]) idName = header.fields[idf.idIdx].trim() || 'ID';
    }

    // summary
    const all = dataRows.flatMap(r => r.coords || []);
    const kinds = { DMS: 0, DDM: 0, DD: 0 };
    all.forEach(c => { kinds[c.kind]++; });
    const suggest = kinds.DD > kinds.DMS + kinds.DDM ? 'DMS' : 'DD';
    const req = { dd: 0, sec: 0, min: 0 };
    all.forEach(c => {
      const d = c.dec;
      const dd = c.kind === 'DMS' ? d + 4 : c.kind === 'DDM' ? d + 2 : d;
      const sec = c.kind === 'DMS' ? d : c.kind === 'DDM' ? d - 1 : d - 3;
      const min = c.kind === 'DMS' ? d + 2 : c.kind === 'DDM' ? d : d - 1;
      req.dd = Math.max(req.dd, dd); req.sec = Math.max(req.sec, sec); req.min = Math.max(req.min, min);
    });
    const clamp = (x, a, b) => Math.min(b, Math.max(a, x));
    let singleName = 'VALUE';
    if (shape === 'single') {
      const ax = new Set(dataRows.map(r => r.coords[0] && r.coords[0].axis));
      if (ax.size === 1 && ax.has('lat')) singleName = 'LAT'; else if (ax.size === 1 && ax.has('lon')) singleName = 'LON';
    }
    const count = s => rows.filter(r => r.status === s).length;
    const info = {
      delim, decComma, hasHeader, header: header ? header.fields : null, columnMode: !!cm, layout: layout ? layout.name : null,
      shape, order, orderNote, headerOrder, headerLat, headerLon, suggest, kinds, singleName, idName, extraCols,
      hasId: rows.some(r => r.id),
      auto: { dd: clamp(req.dd, 6, 10), sec: clamp(req.sec, 2, 8), min: clamp(req.min, 4, 10) },
      counts: { ok: count('ok'), warn: count('warn'), err: count('err'), skip: count('skip'), header: count('header'), data: dataRows.length + rows.filter(r => r.status === 'err' && !r.coords).length },
      symbols: all.filter(c => c.marker && !c.colon).length, colon: all.filter(c => c.colon).length, packed: all.filter(c => c.packed).length,
      plain: all.filter(c => !c.marker && !c.packed).length, letters: all.filter(c => c.hemi).length, signs: all.filter(c => c.signed && !c.hemi).length,
      lonFirst: rows.filter(r => r.lonFirst).length
    };
    return { rows, info };
  }

  function pickPair(coords) {
    const axisOf = c => c.hemi ? (c.hemi.h === 'N' || c.hemi.h === 'S' ? 'lat' : 'lon') : null;
    const ok = c => !c.bad && validWindow(c.nums, c.hemi && c.hemi.h);
    let best = coords.slice(0, 2), bs = -1e9;
    for (let i = 0; i < coords.length; i++) for (let j = i + 1; j < coords.length; j++) {
      const a = coords[i], b = coords[j];
      let s = (ok(a) ? 10 : 0) + (ok(b) ? 10 : 0);
      const xa = axisOf(a), xb = axisOf(b);
      if (xa && xb) s += xa !== xb ? 10 : -30;
      if (a.marker === b.marker) s += 4;
      if (a.marker && b.marker) s += 2;
      if (j === i + 1) s += 3;
      if (a.nums.length === b.nums.length) s += 2;
      s -= i * 0.5;
      if (s > bs) { bs = s; best = [a, b]; }
    }
    return best;
  }

  function columnCoords(r, cm, ctx) {
    const f = r.fields, out = [];
    const one = (idx, hIdx, axis) => {
      const s = f[idx] === undefined ? '' : f[idx];
      const toks = tokenize(normalize(s), 0, ctx.decComma);
      const g = groupRow(toks);
      let cs;
      if (g.mode === 'plain') cs = g.nums.length >= 1 && g.nums.length <= 3 ? [{ nums: g.nums, units: g.nums.map(() => null), hemi: null, marker: false }] : [];
      else cs = g.coords;
      if (!cs.length) { r.errs.push(`No ${axis === 'lat' ? 'latitude' : 'longitude'} value`); return null; }
      const c = buildCoord(cs[0], s);
      if (cs.length > 1) c.errs.push(`More than one value in the ${axis === 'lat' ? 'latitude' : 'longitude'} column`);
      if (!c.hemi && hIdx >= 0) {
        const h = (f[hIdx] || '').trim().toUpperCase();
        if (/^[NSEW]$/.test(h)) { c.hemi = h; c.axis = (h === 'N' || h === 'S') ? 'lat' : 'lon'; if ((h === 'S' || h === 'W') && !c.v.neg) c.v = Object.assign({}, c.v, { neg: c.v.num !== 0n }); c.src += ' ' + h; }
      }
      if (c.axis && c.axis !== axis) c.errs.push(`${c.hemi} found in the ${axis === 'lat' ? 'latitude' : 'longitude'} column`);
      c.axis = axis;
      return c;
    };
    const la = one(cm.lat, cm.hLat, 'lat'), lo = one(cm.lon, cm.hLon, 'lon');
    if (!la || !lo) return [];
    r.lat = la; r.lon = lo;
    out.push(la, lo);
    const used = new Set([cm.lat, cm.lon, cm.hLat, cm.hLon, cm.id]);
    r.id = cm.id >= 0 && f[cm.id] !== undefined ? f[cm.id].trim() : '';
    f.forEach((v, i) => { if (!used.has(i)) r.extras.push({ idx: i, text: v.trim() }); });
    return out;
  }

  function idAndExtras(r, cs, ce, idMode) {
    const { J, spans, fields } = r;
    let id = '';
    if (fields.length > 1) {
      let fi = spans.findIndex(([a, b]) => cs >= a && cs <= b);
      let fe = spans.findIndex(([a, b]) => ce >= a && ce <= b);
      if (fi < 0) fi = 0;
      if (fe < 0) fe = fields.length - 1;
      const pre = [], post = [];
      fields.forEach((_, i) => { if (i < fi) pre.push(i); else if (i > fe) post.push(i); });
      const lead = J.slice(spans[fi][0], cs).trim();
      if (pre.length) { id = fields[pre[0]].trim(); r.idIdx = pre[0]; pre.slice(1).forEach(i => r.extras.push({ idx: i, text: fields[i].trim() })); }
      else if (lead) id = lead;
      post.forEach(i => r.extras.push({ idx: i, text: fields[i].trim() }));
    } else {
      id = J.slice(0, cs);
      const tail = J.slice(ce).trim();
      if (tail) r.extras.push({ idx: 1, text: tail });
    }
    if (r.forcedId !== null && r.forcedId !== undefined) id = r.forcedId;
    if (idMode === 'none') { if (id.trim()) r.extras.unshift({ idx: -1, text: cleanId(id) }); id = ''; }
    r.id = cleanId(id);
  }

  function haversine(la1, lo1, la2, lo2) {
    const R = 6371.0088, rad = Math.PI / 180;
    const dla = (la2 - la1) * rad, dlo = (lo2 - lo1) * rad;
    const a = Math.sin(dla / 2) ** 2 + Math.cos(la1 * rad) * Math.cos(la2 * rad) * Math.sin(dlo / 2) ** 2;
    return 2 * R * Math.asin(Math.min(1, Math.sqrt(a)));
  }
  function fmtKm(km) { return km >= 10 ? Math.round(km) + ' km' : km >= 1 ? km.toFixed(1) + ' km' : Math.round(km * 1000) + ' m'; }

  /* ---------- output ---------- */
  const DP_MAX = { DD: 10, DMS: 8, DDM: 10 };
  function resolveDp(R, o) {
    const one = (v, auto, max) => { const n = Math.round(+v); return v === 'auto' || !(n >= 0) ? auto : Math.min(n, max); };
    return { DD: one(o.ddDp, R.info.auto.dd, DP_MAX.DD), DMS: one(o.secDp, R.info.auto.sec, DP_MAX.DMS), DDM: one(o.minDp, R.info.auto.min, DP_MAX.DDM) };
  }
  function resolveFormats(R, o) {
    if (o.format === 'auto') return [R.info.suggest];
    if (o.format === 'DD+DMS') return ['DD', 'DMS'];
    if (o.format === 'all') return ['DD', 'DMS', 'DDM'];
    return [o.format];
  }
  function quoteField(v, d) {
    if (v === '' || v === null || v === undefined) return '';
    v = String(v);
    if (v.includes(d) || /[\r\n]/.test(v) || v[0] === '"' || (d === ' ' && v.includes(' '))) return '"' + v.replace(/"/g, '""') + '"';
    return v;
  }
  function buildTable(R, o) {
    const fmts = resolveFormats(R, o), dp = resolveDp(R, o);
    const pair = R.info.shape === 'pair';
    const axes = pair ? (o.order === 'lonlat' ? ['lon', 'lat'] : ['lat', 'lon']) : ['single'];
    const AX = { lat: 'LAT', lon: 'LON', single: R.info.singleName };
    const cols = [];
    if (o.id && R.info.hasId) cols.push({ h: R.info.idName, f: r => r.id });
    if (o.source) axes.forEach(a => cols.push({ h: `${AX[a]}_SRC`, f: r => r[a] ? r[a].src : '' }));
    fmts.forEach(F => axes.forEach(a => cols.push({ h: `${AX[a]}_${F}`, f: r => (r.status === 'err' || !r[a]) ? '' : fmtValue(r[a], F, dp[F], o.style) })));
    if (o.extras !== false) R.info.extraCols.forEach(ec => cols.push({ h: ec.name, f: r => { const e = r.extras.find(x => x.idx === ec.idx); return e ? e.text : ''; } }));
    const lines = [];
    const wantHeader = o.header === 'on' || (o.header === 'match' && R.info.hasHeader);
    let placed = false, started = false;
    if (wantHeader && !R.info.hasHeader) { lines.push({ kind: 'header' }); placed = true; }
    for (const r of R.rows) {
      if (r.status === 'header') { if (wantHeader && !placed) { lines.push({ kind: 'header' }); placed = true; } started = true; continue; }
      if (r.status === 'blank' || r.status === 'skip') { if (started) lines.push({ kind: 'empty', r }); continue; }
      started = true;
      lines.push({ kind: 'row', r });
    }
    if (!lines.some(L => L.kind === 'row')) lines.length = 0;   // a header with nothing under it is not output
    return { cols, lines, fmts, dp };
  }
  function toText(T, d) {
    return T.lines.map(L => L.kind === 'header' ? T.cols.map(c => quoteField(c.h, d)).join(d)
      : L.kind === 'empty' ? '' : T.cols.map(c => quoteField(c.f(L.r), d)).join(d)).join('\n');
  }
  function toCSV(T) {
    const q = v => { v = v === null || v === undefined ? '' : String(v); return /[",\r\n]/.test(v) ? '"' + v.replace(/"/g, '""') + '"' : v; };
    const out = [T.cols.map(c => q(c.h)).join(',')];
    for (const L of T.lines) if (L.kind === 'row') out.push(T.cols.map(c => q(c.f(L.r))).join(','));
    return '﻿' + out.join('\r\n') + '\r\n';
  }
  function goodPairs(R) { return R.info.shape === 'pair' ? R.rows.filter(r => (r.status === 'ok' || r.status === 'warn') && r.lat && r.lon) : []; }
  function toGeoJSON(R, o) {
    const dp = resolveDp(R, o);
    const feats = goodPairs(R).map(r => {
      const props = { id: r.id || null, line: r.line, lat_dd: ddStr(r.lat.v, dp.DD), lon_dd: ddStr(r.lon.v, dp.DD), lat_dms: fmtDMS(r.lat.v, 'lat', dp.DMS, 'sym'), lon_dms: fmtDMS(r.lon.v, 'lon', dp.DMS, 'sym') };
      R.info.extraCols.forEach(ec => { const e = r.extras.find(x => x.idx === ec.idx); props[ec.name] = e ? e.text : null; });
      return `{"type":"Feature","geometry":{"type":"Point","coordinates":[${ddStr(r.lon.v, dp.DD)},${ddStr(r.lat.v, dp.DD)}]},"properties":${JSON.stringify(props)}}`;
    });
    return `{"type":"FeatureCollection","features":[\n${feats.join(',\n')}\n]}\n`;
  }
  function toKML(R, o, title) {
    const dp = resolveDp(R, o);
    const x = s => String(s).replace(/[<>&'"]/g, c => ({ '<': '&lt;', '>': '&gt;', '&': '&amp;', "'": '&apos;', '"': '&quot;' }[c]));
    const pm = goodPairs(R).map(r => `  <Placemark><name>${x(r.id || 'Line ' + r.line)}</name><description>${x(fmtDMS(r.lat.v, 'lat', dp.DMS, 'sym') + '  ' + fmtDMS(r.lon.v, 'lon', dp.DMS, 'sym'))}</description><Point><coordinates>${ddStr(r.lon.v, dp.DD)},${ddStr(r.lat.v, dp.DD)},0</coordinates></Point></Placemark>`);
    return `<?xml version="1.0" encoding="UTF-8"?>\n<kml xmlns="http://www.opengis.net/kml/2.2">\n<Document>\n  <name>${x(title || 'Converted points')}</name>\n${pm.join('\n')}\n</Document>\n</kml>\n`;
  }

  return { convert, buildTable, toText, toCSV, toGeoJSON, toKML, makeValue, dmsParts, ddmParts, DP_MAX, ddStr, fmtDMS, fmtDDM, fmtValue, toFloat, goodPairs, haversine, fmtKm, resolveDp, resolveFormats, normalize };
})();
'''

# ══════════════════════════════════════════════════════════════════════════════
# Web page (served at /). Never put three single quotes in a row in here.
# ══════════════════════════════════════════════════════════════════════════════
HTML_PAGE = r'''<!doctype html>
<html lang="en">
<head>
<meta charset="utf-8">
<meta name="viewport" content="width=device-width, initial-scale=1">
<title>DMS–DD Converter</title>
<link rel="icon" href="data:image/svg+xml,%3Csvg xmlns='http://www.w3.org/2000/svg' viewBox='0 0 64 64'%3E%3Crect x='3' y='4' width='38' height='24' rx='6.5' fill='%23b6c0cb'/%3E%3Ccircle cx='12.5' cy='16.5' r='4.3' fill='none' stroke='%23ffffff' stroke-width='3'/%3E%3Cpath d='M23.5 11 L21.8 18.2' fill='none' stroke='%23ffffff' stroke-width='2.9' stroke-linecap='round'/%3E%3Cpath d='M31 11 L29.3 18.2 M36.2 11 L34.5 18.2' fill='none' stroke='%23ffffff' stroke-width='2.9' stroke-linecap='round'/%3E%3Crect x='29' y='34' width='32' height='26' rx='6.5' fill='%23fa1228'/%3E%3Ccircle cx='39.5' cy='51.5' r='3' fill='%23ffffff'/%3E%3Ccircle cx='49.5' cy='45' r='4.8' fill='none' stroke='%23ffffff' stroke-width='3.2'/%3E%3Cpath d='M45.5 12 H50 Q55 12 55 17 V27' fill='none' stroke='%23fa1228' stroke-width='4.4' stroke-linecap='round' stroke-linejoin='round'/%3E%3Cpath d='M50 22.5 L55 28 L60 22.5' fill='none' stroke='%23fa1228' stroke-width='4.4' stroke-linecap='round' stroke-linejoin='round'/%3E%3Cpath d='M23 51 H14 Q9 51 9 46 V35.5' fill='none' stroke='%23b6c0cb' stroke-width='4.4' stroke-linecap='round' stroke-linejoin='round'/%3E%3Cpath d='M4 40 L9 34.5 L14 40' fill='none' stroke='%23b6c0cb' stroke-width='4.4' stroke-linecap='round' stroke-linejoin='round'/%3E%3C/svg%3E">
<style>
/* "Instrument panel", one screen: neutral greys with no hue in the chrome, three frosted cards on a flat ground, data in
   hairline-ruled rows (no boxes), large light numerals, colour kept for state and one accent blue for what is active.
   Input fills the left, output sits top right and the map lower right; nothing scrolls except the two sheets.
   Outfit sets the interface and every figure; Geist Mono only sets the raw text you type or paste. */
@font-face { font-family: "Outfit"; src: url(/f/outfit.woff) format("woff"); font-weight: 100 900; font-display: block; }
@font-face { font-family: "Geist Mono"; src: url(/f/geistmono.woff2) format("woff2"); font-weight: 400 600; font-display: block; }
:root {
  --ground: #121314; --surface: #18191b; --raised: #222326; --raised-2: #2c2d31; --seg-on: #3a3b40; --control: #3a3b3f;
  --glass: rgba(27, 28, 30, .8); --glass-strong: rgba(24, 25, 27, .93); --hover: rgba(255, 255, 255, .05); --press: rgba(255, 255, 255, .09);
  --border: rgba(255, 255, 255, .08); --rule: rgba(255, 255, 255, .065);
  --text: #f2f2f2; --text-2: #c3c4c7; --muted: #8c8d91; --faint: #5f6064;
  --accent: #3e6ae1; --accent-hi: #5179e6; --accent-ink: #86a5f2; --accent-soft: rgba(62, 106, 225, .17);
  --negative: #e5484d; --neg-bg: rgba(255, 70, 90, .30); --neg-ink: #f6807f;
  --warning: #ff8f99; --warn-bg: rgba(255, 110, 125, .13); --warn-ink: #ffb3ba;
  --positive: #4fb39a; --pos-bg: rgba(79, 179, 154, .14); --pos-ink: #72cfb5;
  --neu-bg: rgba(255, 255, 255, .075); --neu-ink: #c9cacd;
  --shadow: 0 18px 44px rgba(0, 0, 0, .45), 0 2px 6px rgba(0, 0, 0, .3); --shadow-sm: 0 6px 18px rgba(0, 0, 0, .3); --scrim: rgba(6, 6, 7, .6);
  --ocean: #121314; --land: #1f2023; --geo-line: rgba(255, 255, 255, .16); --grat: rgba(255, 255, 255, .06); --geo-label: #6f7074; --pt-ring: #121314;
  --blur: saturate(1.4) blur(18px);
  --font: "Outfit", system-ui, -apple-system, "Segoe UI", sans-serif;
  --mono: "Geist Mono", "Cascadia Mono", Consolas, monospace;
  --r-card: 16px; --r-ctl: 10px; --gap: 12px; --ctl: 34px; --lh: 24px; --padt: 6px;
  --ease: cubic-bezier(.2, .7, .2, 1); --ease-out: cubic-bezier(.16, 1, .3, 1);
  color-scheme: dark;
}
@media (prefers-color-scheme: light) { :root:not([data-theme="dark"]) {
  --ground: #e9eaec; --surface: #ffffff; --raised: #f2f3f4; --raised-2: #e8e9eb; --seg-on: #ffffff; --control: #c9ccd1;
  --glass: rgba(255, 255, 255, .84); --glass-strong: rgba(255, 255, 255, .95); --hover: rgba(23, 26, 32, .045); --press: rgba(23, 26, 32, .085);
  --border: rgba(23, 26, 32, .09); --rule: rgba(23, 26, 32, .07);
  --text: #171a20; --text-2: #393c41; --muted: #5c5e62; --faint: #8e8e8e;
  --accent: #3e6ae1; --accent-hi: #3159c9; --accent-ink: #2f58c7; --accent-soft: rgba(62, 106, 225, .1);
  --negative: #d93036; --neg-bg: #ffcdd3; --neg-ink: #b9262b;
  --warning: #e0525e; --warn-bg: #ffecee; --warn-ink: #b03542;
  --positive: #13866a; --pos-bg: #e5f3ee; --pos-ink: #0f6e57;
  --neu-bg: #eff0f2; --neu-ink: #393c41;
  --shadow: 0 18px 44px rgba(23, 26, 32, .15), 0 2px 6px rgba(23, 26, 32, .06); --shadow-sm: 0 6px 18px rgba(23, 26, 32, .1); --scrim: rgba(23, 26, 32, .32);
  --ocean: #e3e5e8; --land: #f8f8f9; --geo-line: rgba(23, 26, 32, .22); --grat: rgba(23, 26, 32, .07); --geo-label: #8e8e8e; --pt-ring: #ffffff;
  color-scheme: light;
} }
:root[data-theme="light"] {
  --ground: #e9eaec; --surface: #ffffff; --raised: #f2f3f4; --raised-2: #e8e9eb; --seg-on: #ffffff; --control: #c9ccd1;
  --glass: rgba(255, 255, 255, .84); --glass-strong: rgba(255, 255, 255, .95); --hover: rgba(23, 26, 32, .045); --press: rgba(23, 26, 32, .085);
  --border: rgba(23, 26, 32, .09); --rule: rgba(23, 26, 32, .07);
  --text: #171a20; --text-2: #393c41; --muted: #5c5e62; --faint: #8e8e8e;
  --accent: #3e6ae1; --accent-hi: #3159c9; --accent-ink: #2f58c7; --accent-soft: rgba(62, 106, 225, .1);
  --negative: #d93036; --neg-bg: #ffcdd3; --neg-ink: #b9262b;
  --warning: #e0525e; --warn-bg: #ffecee; --warn-ink: #b03542;
  --positive: #13866a; --pos-bg: #e5f3ee; --pos-ink: #0f6e57;
  --neu-bg: #eff0f2; --neu-ink: #393c41;
  --shadow: 0 18px 44px rgba(23, 26, 32, .15), 0 2px 6px rgba(23, 26, 32, .06); --shadow-sm: 0 6px 18px rgba(23, 26, 32, .1); --scrim: rgba(23, 26, 32, .32);
  --ocean: #e3e5e8; --land: #f8f8f9; --geo-line: rgba(23, 26, 32, .22); --grat: rgba(23, 26, 32, .07); --geo-label: #8e8e8e; --pt-ring: #ffffff;
  color-scheme: light;
}
*, *::before, *::after { box-sizing: border-box; }
html, body { margin: 0; height: 100%; }
body { background: var(--ground); color: var(--text); font: 400 13px/1.45 var(--font); font-feature-settings: "tnum"; -webkit-font-smoothing: antialiased;
  display: flex; flex-direction: column; overflow: hidden; }
[hidden] { display: none !important; }
button, select, input, textarea { font: inherit; color: inherit; }
button { cursor: pointer; }
:focus-visible { outline: 2px solid var(--accent); outline-offset: 2px; border-radius: 6px; }
::selection { background: var(--accent-soft); }
::-webkit-scrollbar { width: 10px; height: 10px; }
::-webkit-scrollbar-thumb { background: var(--raised-2); border: 3px solid transparent; background-clip: padding-box; border-radius: 999px; }
::-webkit-scrollbar-thumb:hover { background-color: var(--control); }
::-webkit-scrollbar-track, ::-webkit-scrollbar-corner { background: transparent; }
kbd { display: inline-grid; place-items: center; min-width: 22px; height: 20px; padding: 0 5px; border-radius: 6px; background: var(--press); color: var(--muted); font: 500 11px/1 var(--font); }

/* ---------- top bar: brand, large light counts, two icon buttons ---------- */
.top { height: 56px; flex: none; display: flex; align-items: center; gap: 4px; padding: 0 14px 0 20px; }
.brand { display: flex; align-items: center; gap: 10px; flex: none; }
.mark { width: 28px; height: 28px; flex: none; display: block; }
.mark .sl { fill: #b6c0cb; }
.mark .sl-s { stroke: #b6c0cb; }
.mark .rd { fill: #fa1228; }
.mark .rd-s { stroke: #fa1228; }
:root[data-theme="light"] .mark .sl { fill: #94a0b0; }
:root[data-theme="light"] .mark .sl-s { stroke: #94a0b0; }
@media (prefers-color-scheme: light) { :root:not([data-theme="dark"]) .mark .sl { fill: #94a0b0; } :root:not([data-theme="dark"]) .mark .sl-s { stroke: #94a0b0; } }
.brand h1 { margin: 0; font-size: 21px; line-height: 28px; font-weight: 500; letter-spacing: -.01em; white-space: nowrap; user-select: none; }
.brand h1 span { color: #fa1228; }
.top .btn.icon { width: 36px; height: 36px; border-radius: 11px; }
.top .btn.icon svg { width: 18px; height: 18px; }
.top .sp { flex: 1; }
.stats { display: flex; align-items: center; margin-left: 22px; min-width: 0; overflow: hidden; }
.stat { display: inline-flex; align-items: baseline; gap: 7px; height: 36px; padding: 0 14px 0 0; margin-right: 14px; border: 0; background: none; border-radius: 10px;
  font-size: 12.5px; color: var(--muted); white-space: nowrap; flex: none; }
.stat + .stat { padding-left: 14px; border-left: 1px solid var(--border); }
.stat b { font-weight: 300; font-size: 24px; line-height: 1; letter-spacing: -.02em; color: var(--text); font-variant-numeric: tabular-nums; }
.stat.warn b { color: var(--warn-ink); }
.stat.err b { color: var(--neg-ink); }
button.stat { cursor: pointer; }
button.stat::after { content: "›"; font-size: 15px; line-height: 1; color: var(--faint); margin-left: 1px; align-self: center; }
button.stat:hover { color: var(--text); }
button.stat:hover::after { color: var(--text); }
.stats .notes { color: var(--faint); font-size: 12.5px; white-space: nowrap; overflow: hidden; text-overflow: ellipsis; }

/* ---------- controls: soft raised fills, no outlines ---------- */
.btn { height: var(--ctl); display: inline-flex; align-items: center; justify-content: center; gap: 8px; border: 0; background: var(--raised); border-radius: var(--r-ctl);
  padding: 0 14px; cursor: pointer; font-size: 13px; font-weight: 500; white-space: nowrap; color: var(--text); flex: none; transition: background .15s, color .15s, transform .1s; }
.btn:hover { background: var(--raised-2); }
.btn:active { transform: scale(.98); }
.btn.primary { background: var(--accent); color: #fff; }
.btn.primary:hover { background: var(--accent-hi); }
.btn.ghost { background: transparent; color: var(--muted); padding: 0 11px; }
.btn.ghost:hover { color: var(--text); background: var(--hover); }
.btn.ghost[aria-pressed="true"] { color: var(--accent-ink); background: var(--accent-soft); }
.btn.icon { width: var(--ctl); padding: 0; }
.btn svg { width: 15px; height: 15px; flex: none; }
.seg { display: inline-flex; padding: 3px; gap: 2px; background: var(--raised); border-radius: 11px; flex: none; }
.seg button { height: 28px; border: 0; background: transparent; padding: 0 11px; font-size: 12.5px; font-weight: 500; color: var(--muted); border-radius: 8px; cursor: pointer; white-space: nowrap;
  transition: color .15s, background .2s, box-shadow .2s; }
.seg button:hover { color: var(--text); }
.seg button[aria-pressed="true"] { background: var(--seg-on); color: var(--text); box-shadow: 0 1px 3px rgba(0, 0, 0, .2); }
.seg.sm button { height: 24px; padding: 0 9px; font-size: 12px; }
.check { display: inline-flex; align-items: center; gap: 8px; font-size: 13px; color: var(--text-2); cursor: pointer; user-select: none; white-space: nowrap; }
.check input { accent-color: var(--accent); margin: 0; width: 15px; height: 15px; }
.opt { display: inline-flex; align-items: center; gap: 8px; font-size: 12.5px; color: var(--muted); white-space: nowrap; }
.opt select { height: 30px; border: 0; border-radius: 9px; background: var(--raised); padding: 0 8px; font-size: 12.5px; font-weight: 500; color: var(--text); max-width: 210px; cursor: pointer; }
.opt select:hover { background: var(--raised-2); }
.opt .res { font-size: 12px; color: var(--faint); font-variant-numeric: tabular-nums; }
details.more { position: relative; flex: none; }
details.more > summary { list-style: none; }
details.more > summary::-webkit-details-marker { display: none; }
.menu { position: absolute; left: 0; bottom: calc(100% + 8px); z-index: 20; background: var(--glass-strong); -webkit-backdrop-filter: var(--blur); backdrop-filter: var(--blur);
  border: 1px solid var(--border); border-radius: 12px; box-shadow: var(--shadow); padding: 6px; min-width: 264px; display: grid; gap: 1px; animation: pop .16s var(--ease-out); transform-origin: bottom left; }
.menu.down { bottom: auto; top: calc(100% + 8px); transform-origin: top right; }
@keyframes pop { from { opacity: 0; transform: scale(.97); } }
.menu button { text-align: left; border: 0; background: transparent; padding: 8px 10px; border-radius: 8px; cursor: pointer; font-size: 13px; font-weight: 500; color: var(--text); }
.menu button:hover { background: var(--hover); }
.menu hr { border: 0; border-top: 1px solid var(--rule); margin: 4px 4px; }
.menu small { color: var(--muted); display: block; font-size: 11.5px; font-weight: 400; margin-top: 1px; }
.menu.right { left: auto; right: 0; transform-origin: bottom right; }
.menu.form { padding: 14px; gap: 10px; min-width: 276px; }
.menu.form .opt { justify-content: space-between; }
.menu.form hr { margin: 2px 0; }
.menu.form .cap { font-size: 12px; line-height: 1.45; color: var(--muted); margin: 0; white-space: normal; }
details.more[open] > summary.btn { background: var(--raised-2); color: var(--text); }
details.more.set > summary.btn { color: var(--accent-ink); }

/* ---------- the three cards ---------- */
main { flex: 1; min-height: 0; padding: 0 14px 14px; display: grid; grid-template-columns: repeat(2, minmax(0, 1fr));
  grid-template-rows: minmax(0, 1.75fr) minmax(0, 1fr); gap: 0 var(--gap); }
.pane { position: relative; background: var(--glass); border: 1px solid var(--border); border-radius: var(--r-card); box-shadow: var(--shadow-sm);
  -webkit-backdrop-filter: var(--blur); backdrop-filter: var(--blur); display: flex; flex-direction: column; min-width: 0; min-height: 0; }
.pane:has(details.more[open]) { z-index: 5; }
#inPane { grid-row: 1 / 3; }
#outPane { border-bottom: 0; border-radius: var(--r-card) var(--r-card) 0 0; }
#wherePane { border-top: 0; border-radius: 0 0 var(--r-card) var(--r-card); }
.pane-h { display: flex; align-items: center; gap: 8px; padding: 10px 12px 10px 18px; min-height: 56px; flex: none; min-width: 0; }
.pane-h h2 { margin: 0 6px 0 0; font-size: 14.5px; line-height: 20px; font-weight: 500; }
.pane-h .sp { flex: 1; }
.src { font-size: 12.5px; color: var(--muted); white-space: nowrap; overflow: hidden; text-overflow: ellipsis; min-width: 0; }
.src.ex { color: var(--neu-ink); background: var(--neu-bg); border-radius: 999px; padding: 2px 10px; font-size: 11.5px; font-weight: 500; }
.pane-f { padding: 9px 12px 9px 18px; display: flex; flex-wrap: wrap; gap: 6px 14px; align-items: center; border-top: 1px solid var(--rule); min-width: 0; flex: none; }
.pane-f.one { flex-wrap: nowrap; }
.pane-f .sp { flex: 1; }
.info { font-size: 12px; color: var(--muted); white-space: nowrap; margin-left: auto; font-variant-numeric: tabular-nums; }

/* the sheet: hairline-ruled rows (row number + content), like a table. The row layer sits behind a transparent textarea
   (input) or the output column grid, moves with --sy and only draws the rows in view. */
.sheet { position: relative; flex: 1; min-height: 0; display: grid; grid-template-columns: auto minmax(0, 1fr); grid-template-rows: minmax(0, 1fr); border-top: 1px solid var(--border); }
.cells { position: absolute; inset: 0; overflow: hidden; pointer-events: none; }
.cells > div { position: absolute; left: 0; right: 0; top: var(--padt); transform: translateY(var(--sy, 0px)); }
.cells i { position: absolute; height: calc(var(--lh) - 2px); border: 1px solid color-mix(in srgb, var(--control) 75%, transparent); border-radius: 6px; font: 500 11px/20px var(--font); color: var(--faint); text-align: right; padding-right: 7px; font-variant-numeric: tabular-nums; }
.cells i.n { left: 8px; }
.cells i.c { right: 8px; }
.cells i.e { border-color: color-mix(in srgb, var(--control) 32%, transparent); }
.cells i.hd { background: var(--hover); }
.cells i.err { background: var(--neg-bg); border-color: color-mix(in srgb, var(--negative) 55%, transparent); }
.cells i.n.err { color: var(--neg-ink); }
.cells i.warn { background: var(--warn-bg); border-color: color-mix(in srgb, var(--warning) 50%, transparent); }
.cells i.n.warn { color: var(--warn-ink); }
.cells i.on { background: var(--accent-soft); border-color: color-mix(in srgb, var(--accent) 70%, transparent); }
.cells i.n.on { color: var(--accent-ink); }
.gutter { position: relative; z-index: 1; width: calc(var(--digits, 2) * 1ch + 30px); font: 11px var(--font); }
textarea.code { position: relative; z-index: 1; display: block; width: 100%; height: 100%; min-height: 0; resize: none; border: 0; outline: 0; margin: 0;
  padding: var(--padt) 18px 8px 12px; background: transparent; font: 13px/var(--lh) var(--mono); white-space: pre; overflow: auto; tab-size: 4; color: var(--text); border-radius: 0; }
textarea.code::placeholder { color: var(--faint); }
.sheet:has(textarea:focus-visible) { box-shadow: inset 0 1px 0 var(--accent); }
.gridbox { position: relative; z-index: 1; min-width: 0; min-height: 0; }
.grid { position: absolute; inset: 0; overflow: auto; outline: 0; }
.grid:focus-visible { box-shadow: inset 0 0 0 2px var(--accent-soft); }
.grid-in { position: relative; min-width: 100%; font: 13px/20px var(--font); font-variant-numeric: tabular-nums; }
.gr { position: absolute; left: 1px; right: 0; top: 0; height: 22px; display: grid; grid-template-columns: var(--cols); column-gap: 4px; margin-top: var(--padt); }
.gc { padding: 0 7px; border: 1px solid color-mix(in srgb, var(--control) 75%, transparent); border-radius: 6px; line-height: 20px; white-space: pre; overflow: hidden; text-overflow: ellipsis; color: var(--text-2); min-width: 0; }
.gc.num { text-align: right; }
.gr.hd .gc { color: var(--muted); font-size: 11.5px; font-weight: 500; background: var(--hover); }
.gr.e .gc { border-color: color-mix(in srgb, var(--control) 32%, transparent); }
.gr.err .gc { background: var(--neg-bg); border-color: color-mix(in srgb, var(--negative) 55%, transparent); }
.gr .gc.msg { color: var(--neg-ink); font-size: 12.5px; font-weight: 500; text-align: left; }
.gr.warn .gc { background: var(--warn-bg); border-color: color-mix(in srgb, var(--warning) 50%, transparent); }
.gr.on .gc { background: var(--accent-soft); border-color: color-mix(in srgb, var(--accent) 70%, transparent); color: var(--text); }
.grid-empty { position: absolute; left: 14px; top: calc(var(--padt) + 2px); color: var(--faint); font-size: 13px; line-height: 20px; pointer-events: none; z-index: 2; }

/* the line you are on, spelled out: status, how it was read, the same point in the other notation */
.insp { display: flex; align-items: center; gap: 10px; min-height: 46px; padding: 6px 10px 6px 18px; border-top: 1px solid var(--rule); min-width: 0; flex: none; white-space: nowrap; }
.insp .hint { color: var(--faint); font-size: 12.5px; }
.insp .where { font-size: 13px; font-weight: 500; color: var(--text); flex: none; max-width: 45%; overflow: hidden; text-overflow: ellipsis; font-variant-numeric: tabular-nums; }
.insp .how { font-size: 12.5px; color: var(--muted); flex: 1 1 0; min-width: 0; overflow: hidden; text-overflow: ellipsis; }
.insp .alt { font-size: 12.5px; line-height: 20px; color: var(--text-2); background: var(--neu-bg); border-radius: 8px; padding: 3px 10px; flex: 0 1 auto; min-width: 0; overflow: hidden; text-overflow: ellipsis; white-space: pre; font-variant-numeric: tabular-nums; }
.insp .e, .insp .w { font-size: 12.5px; flex: 1 1 0; min-width: 0; overflow: hidden; text-overflow: ellipsis; }
.insp .e { color: var(--neg-ink); }
.insp .w { color: var(--warn-ink); }
.insp .sp { display: none; }
.pill { display: inline-flex; align-items: center; gap: 5px; height: 22px; padding: 0 9px; border-radius: 999px; background: var(--neu-bg); color: var(--neu-ink); font-size: 11.5px; font-weight: 500; white-space: nowrap; flex: none; }
.pill.warn { background: var(--warn-bg); color: var(--warn-ink); }
.pill.err { background: var(--neg-bg); color: var(--neg-ink); }
.pill.mut { background: transparent; color: var(--muted); box-shadow: inset 0 0 0 1px var(--border); }
.acts { display: flex; gap: 2px; flex: none; }
.ibtn { border: 0; background: transparent; width: 28px; height: 28px; border-radius: 8px; cursor: pointer; color: var(--muted); display: inline-grid; place-items: center; text-decoration: none; }
.ibtn:hover { color: var(--text); background: var(--hover); }
.ibtn svg { width: 15px; height: 15px; }

/* detection strip: each finding is a chip */
.det { display: flex; flex-wrap: wrap; gap: 6px; font-size: 12px; color: var(--muted); flex: 1; min-width: 0; max-height: 26px; overflow: hidden; }
.det span { white-space: nowrap; background: var(--raised); border-radius: 999px; padding: 0 10px; height: 26px; line-height: 26px; font-weight: 500; color: var(--text-2); }
.det b { color: var(--text); font-weight: 500; }
.det span.warn { background: var(--neg-bg); color: var(--warn-ink); }
.det span.warn b { color: inherit; font-weight: 600; }

/* ---------- world map: fills its card, controls float on it in frosted groups ---------- */
.plotpane { padding: 0 12px 12px; }
.map { position: relative; flex: 1; min-height: 0; border-radius: calc(var(--r-card) - 6px); overflow: hidden; background: var(--ocean); cursor: grab; touch-action: none; user-select: none; isolation: isolate; }
.map.drag { cursor: grabbing; }
.map > svg, .mtiles { position: absolute; inset: 0; width: 100%; height: 100%; display: block; }
#mLand { z-index: 0; }
.mtiles { z-index: 1; overflow: hidden; }
#mTop { z-index: 2; }
.mtiles .tile { position: absolute; }
.mtiles img { position: absolute; inset: 0; width: 100%; height: 100%; display: block; pointer-events: none; user-select: none; }
#mLand .land path { fill: var(--land); stroke: var(--geo-line); stroke-width: .7; stroke-linejoin: round; }
#mLand .grat { stroke: var(--grat); stroke-width: 1; fill: none; shape-rendering: crispEdges; }
#mLand .glab text { font: 500 10px var(--font); fill: var(--faint); paint-order: stroke; stroke: var(--ocean); stroke-width: 3px; stroke-linejoin: round; }
#mLand .clab text { font: 500 9.5px var(--font); letter-spacing: .1em; fill: var(--geo-label); text-anchor: middle; }
#mTop .pt { fill: var(--accent); stroke: var(--pt-ring); stroke-width: 1.6; cursor: pointer; }
#mTop .pt.warn { fill: var(--warning); }
#mTop .pt:hover, #mTop .pt.on { stroke: var(--text); stroke-width: 2.2; r: 6px; }
#mTop .cl { cursor: zoom-in; }
#mTop .cl circle { fill: var(--surface); stroke: var(--accent); stroke-width: 2; }
#mTop .cl .ring { fill: none; stroke: var(--accent); stroke-width: 6; stroke-opacity: .18; }
#mTop .cl:hover circle:not(.ring) { fill: var(--raised); }
#mTop .cl text { font: 600 11px var(--font); fill: var(--accent-ink); text-anchor: middle; pointer-events: none; }
#mTop .lb { font: 500 11px var(--font); fill: var(--text); paint-order: stroke; stroke: var(--surface); stroke-width: 3px; stroke-linejoin: round; pointer-events: none; }
#mTop .scale path { stroke: var(--text-2); stroke-width: 1.5; fill: none; }
#mTop .scale text { font: 500 11px var(--font); fill: var(--text-2); text-anchor: middle; paint-order: stroke; stroke: var(--surface); stroke-width: 3px; }
.map.sat #mTop .lb, .map.sat #mTop .scale text { fill: #FFFFFF; stroke: #101113; stroke-width: 2.6px; font-weight: 600; }
.map.sat #mTop .scale path { stroke: #FFFFFF; }
.mtop { position: absolute; top: 10px; left: 10px; right: 56px; z-index: 4; display: flex; align-items: center; gap: 8px; pointer-events: none; }
.mtop > * { pointer-events: auto; }
.mbase, .mcap, #mRead, .mctl, .mattr { background: var(--glass); border: 1px solid var(--border); box-shadow: var(--shadow-sm); -webkit-backdrop-filter: var(--blur); backdrop-filter: var(--blur); }
.mbase { border-radius: 12px; }
.mcap { height: 32px; line-height: 30px; padding: 0 12px; border-radius: 10px; font-size: 12.5px; color: var(--muted); min-width: 0; white-space: nowrap; overflow: hidden; text-overflow: ellipsis; cursor: default; }
.mcap:empty { display: none; }
.mcap b { color: var(--text); font-weight: 500; }
.mctl { position: absolute; top: 10px; right: 10px; z-index: 4; display: flex; flex-direction: column; border-radius: 12px; overflow: hidden; }
.mctl button { width: 36px; height: 36px; border: 0; border-radius: 0; background: transparent; color: var(--text-2); display: grid; place-items: center; cursor: pointer; padding: 0; transition: background .12s, color .12s; }
.mctl button + button { border-top: 1px solid var(--rule); }
.mctl button:hover { background: var(--hover); color: var(--text); }
.mctl button[aria-pressed="true"] { color: var(--accent-ink); }
.mctl svg { width: 15px; height: 15px; }
.mctl #expandBtn { margin-bottom: 0; }
.mattr { position: absolute; right: 10px; bottom: 10px; z-index: 4; font-size: 11px; line-height: 16px; padding: 3px 9px; color: var(--muted); border-radius: 8px; pointer-events: none; }
#mRead { position: absolute; right: 10px; bottom: 38px; z-index: 4; font-size: 11.5px; line-height: 22px; color: var(--text-2); padding: 0 9px; border-radius: 8px; white-space: pre; pointer-events: none; font-variant-numeric: tabular-nums; }
#mRead:empty { display: none; }
.mmsg { position: absolute; inset: 0; z-index: 3; display: grid; place-items: center; padding: 20px; pointer-events: none; }
.mmsg span { background: var(--glass-strong); border: 1px solid var(--border); color: var(--muted); padding: 8px 13px; border-radius: 10px; font-size: 12.5px; text-align: center; box-shadow: var(--shadow-sm); max-width: 300px; }
/* the points inside a numbered bubble */
.mlist { position: absolute; z-index: 5; width: 336px; max-width: calc(100% - 16px); max-height: min(320px, calc(100% - 16px)); display: flex; flex-direction: column; overflow: hidden;
  background: var(--glass-strong); -webkit-backdrop-filter: var(--blur); backdrop-filter: var(--blur); border: 1px solid var(--border); border-radius: 14px; box-shadow: var(--shadow); cursor: default; animation: pop .16s var(--ease-out); }
.mlist-h { display: flex; align-items: center; gap: 6px; padding: 7px 7px 6px 13px; font-size: 12.5px; color: var(--muted); flex: none; border-bottom: 1px solid var(--rule); }
.mlist-h b { color: var(--text); font-weight: 500; }
.mlist-h .sp { flex: 1; }
.mlist-h .btn { height: 28px; padding: 0 10px; font-size: 12.5px; border-radius: 8px; }
.mlist-b { overflow: auto; padding: 4px 6px 6px; display: grid; gap: 1px; }
.mlist-b button { display: flex; align-items: baseline; gap: 12px; text-align: left; border: 0; background: transparent; border-radius: 8px; padding: 4px 9px; cursor: pointer;
  font-size: 12.5px; line-height: 18px; color: var(--text); white-space: nowrap; min-width: 0; font-variant-numeric: tabular-nums; }
.mlist-b button b { font-weight: 500; overflow: hidden; text-overflow: ellipsis; min-width: 40px; }
.mlist-b button span { color: var(--muted); font-size: 11.5px; margin-left: auto; flex: none; }
.mlist-b button.warn { background: var(--warn-bg); }
.mlist-b button:hover { background: var(--hover); }
.mlist .rest { padding: 5px 9px 2px; font-size: 12px; color: var(--muted); }
#expandBtn .x2 { display: none; }
#expandBtn[aria-pressed="true"] .x1 { display: none; }
#expandBtn[aria-pressed="true"] .x2 { display: block; }
.plotpane.full { position: fixed; inset: 14px; z-index: 31; box-shadow: var(--shadow); background: var(--surface); padding: 5px; border: 1px solid var(--border); border-radius: var(--r-card); }
.scrim { position: fixed; inset: 0; z-index: 30; background: var(--scrim); }

/* ---------- info dialog: conversion math, formats, accuracy ---------- */
dialog.help { border: 1px solid var(--border); padding: 0; background: var(--surface); color: var(--text); border-radius: var(--r-card); box-shadow: var(--shadow);
  width: min(1080px, calc(100vw - 40px)); max-height: calc(100vh - 40px); overflow: hidden; }
dialog.help[open] { display: flex; flex-direction: column; animation: pop .18s var(--ease-out); }
dialog.help::backdrop { background: var(--scrim); -webkit-backdrop-filter: blur(3px); backdrop-filter: blur(3px); }
.help-h { display: flex; align-items: center; gap: 12px; padding: 12px 12px 12px 22px; border-bottom: 1px solid var(--rule); flex: none; }
.help-h h2 { margin: 0; font-size: 16px; line-height: 24px; font-weight: 500; flex: 1; }
.help-body { overflow: auto; padding: 8px 22px 22px; columns: 2; column-gap: 36px; }
.help-body section { break-inside: avoid; padding-top: 14px; }
.help h3 { margin: 0 0 10px; font-size: 14.5px; line-height: 20px; font-weight: 500; color: var(--text); }
.help ul { margin: 0; padding: 0; list-style: none; display: grid; gap: 7px; }
.help li { font-size: 13px; line-height: 1.5; color: var(--text-2); }
.help li code { font: 12px/18px var(--mono); color: var(--text); background: var(--neu-bg); border-radius: 5px; padding: 1px 6px; }
.help p { margin: 0 0 10px; font-size: 13px; line-height: 1.55; color: var(--text-2); }
.help b { color: var(--text); font-weight: 600; }
.help table { border-collapse: collapse; width: auto; margin: 4px 0 12px; font-size: 12.5px; }
.help th { padding: 6px 14px 6px 0; text-align: right; font-size: 11.5px; font-weight: 500; color: var(--muted); white-space: nowrap; border-bottom: 1px solid var(--border); }
.help td { padding: 6px 14px 6px 0; text-align: right; color: var(--text-2); border-bottom: 1px solid var(--rule); font-variant-numeric: tabular-nums; }
.fx { display: grid; gap: 4px; margin: 0 0 12px; }
.fx div { font: 12.5px/20px var(--mono); background: var(--neu-bg); border-radius: 8px; padding: 4px 10px; white-space: pre-wrap; overflow-wrap: anywhere; color: var(--text); }
.fx div.k { background: none; padding: 4px 0 0; font: 13px/20px var(--font); color: var(--muted); }
.fx div.res { background: var(--accent-soft); }

/* ---------- toast / drop ---------- */
.toasts { position: fixed; bottom: 22px; left: 50%; transform: translateX(-50%); display: grid; gap: 8px; z-index: 50; pointer-events: none; justify-items: center; }
.toast { background: var(--glass-strong); -webkit-backdrop-filter: var(--blur); backdrop-filter: var(--blur); border: 1px solid var(--border); color: var(--text); padding: 9px 16px; border-radius: 11px; box-shadow: var(--shadow); font-size: 13px; font-weight: 500; animation: tin .18s var(--ease-out); max-width: 80vw; }
.toast.bad { background: var(--negative); border-color: transparent; color: #fff; }
@keyframes tin { from { opacity: 0; transform: translateY(6px); } }
.drop { position: fixed; inset: 10px; border-radius: 20px; background: var(--accent-soft); border: 2px dashed var(--accent); z-index: 40;
  display: grid; place-items: center; font-size: 17px; font-weight: 500; color: var(--accent-ink); pointer-events: none; }

/* small or short windows: stack the cards and let the page scroll */
@media (max-width: 1180px) { .pane-h h2 { display: none; } .pane-h { padding-left: 12px; } .stats .notes { display: none; } .help-body { columns: 1; } }
@media (max-width: 1000px) { .pane-h { flex-wrap: wrap; } }
@media (max-width: 900px), (max-height: 540px) {
  html, body { height: auto; }
  body { display: block; overflow: auto; }
  main { grid-template-columns: minmax(0, 1fr); grid-template-rows: none; }
  #inPane { grid-row: auto; }
  #outPane { margin-top: var(--gap); }
  .sheet { flex: none; height: 300px; }
  .plotpane { height: 380px; }
  .plotpane.full { height: auto; }
}
@media (max-width: 600px) { .menu { position: fixed; left: 16px; right: 16px; top: auto; bottom: 16px; min-width: 0; } .plotpane.full { inset: 0; border-radius: 0; } .stats { display: none; } }
@media (prefers-reduced-motion: reduce) { * { animation: none !important; transition: none !important; } }
</style>
</head>
<body>
<header class="top">
  <div class="brand">
    <svg class="mark" viewBox="0 0 64 64" aria-hidden="true">
      <rect class="sl" x="3" y="4" width="38" height="24" rx="6.5"/>
      <circle cx="12.5" cy="16.5" r="4.3" fill="none" stroke="#ffffff" stroke-width="3"/>
      <path d="M23.5 11 L21.8 18.2" fill="none" stroke="#ffffff" stroke-width="2.9" stroke-linecap="round"/>
      <path d="M31 11 L29.3 18.2 M36.2 11 L34.5 18.2" fill="none" stroke="#ffffff" stroke-width="2.9" stroke-linecap="round"/>
      <rect class="rd" x="29" y="34" width="32" height="26" rx="6.5"/>
      <circle cx="39.5" cy="51.5" r="3" fill="#ffffff"/>
      <circle cx="49.5" cy="45" r="4.8" fill="none" stroke="#ffffff" stroke-width="3.2"/>
      <path class="rd-s" d="M45.5 12 H50 Q55 12 55 17 V27" fill="none" stroke-width="4.4" stroke-linecap="round" stroke-linejoin="round"/>
      <path class="rd-s" d="M50 22.5 L55 28 L60 22.5" fill="none" stroke-width="4.4" stroke-linecap="round" stroke-linejoin="round"/>
      <path class="sl-s" d="M23 51 H14 Q9 51 9 46 V35.5" fill="none" stroke-width="4.4" stroke-linecap="round" stroke-linejoin="round"/>
      <path class="sl-s" d="M4 40 L9 34.5 L14 40" fill="none" stroke-width="4.4" stroke-linecap="round" stroke-linejoin="round"/>
    </svg>
    <h1 class="logo" aria-label="DMS-DD Converter">D<span>°</span>M<span>′</span>S<span>″</span></h1>
  </div>
  <div class="stats" id="stats"></div>
  <div class="sp"></div>
  <button class="btn ghost icon" id="helpBtn" type="button" title="Formats, accuracy and the conversion math" aria-label="Formats, accuracy and the conversion math"><svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.75" stroke-linecap="round"><circle cx="12" cy="12" r="9"/><path d="M12 11v6"/><circle cx="12" cy="7.5" r=".7" fill="currentColor"/></svg></button>
  <button class="btn ghost icon" id="themeBtn" type="button"></button>
</header>

<main>
  <!-- INPUT: the whole left side -->
  <div class="pane" id="inPane">
    <div class="pane-h">
      <h2>Input</h2>
      <span class="src" id="srcLabel"></span>
      <span class="sp"></span>
      <button class="btn" id="openBtn" type="button" title="Open a CSV, TXT or Excel file (Ctrl+O)">
        <svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.75" stroke-linejoin="round"><path d="M3 7a2 2 0 0 1 2-2h4l2 2h8a2 2 0 0 1 2 2v8a2 2 0 0 1-2 2H5a2 2 0 0 1-2-2z"/></svg>Open file</button>
      <button class="btn" id="pasteBtn" type="button" title="Paste from the clipboard (or press Ctrl+V anywhere)">
        <svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.75" stroke-linejoin="round"><rect x="8" y="3" width="8" height="4" rx="1"/><path d="M8 5H6a2 2 0 0 0-2 2v12a2 2 0 0 0 2 2h12a2 2 0 0 0 2-2V7a2 2 0 0 0-2-2h-2"/></svg>Paste</button>
      <button class="btn ghost" id="exBtn" type="button">Example</button>
      <button class="btn ghost" id="clrBtn" type="button">Clear</button>
      <input type="file" id="fileInp" accept=".csv,.txt,.tsv,.dat,.xyz,.prn,.asc,.xlsx,.xlsm,text/plain,text/csv" hidden>
    </div>
    <div class="sheet" id="inSheet">
      <div class="cells" aria-hidden="true"><div></div></div>
      <div class="gutter" aria-hidden="true"></div>
      <textarea id="inp" class="code" spellcheck="false" autocomplete="off" aria-label="Input coordinates" placeholder="Paste coordinates here (Ctrl+V works anywhere in the window),&#10;or drop a CSV, TXT or Excel file on the window.&#10;&#10;Great Pyramid of Giza, 29° 58' 45.03&quot; N, 31° 08' 03.69&quot; E&#10;Christ the Redeemer, -22.951933, -43.210461"></textarea>
    </div>
    <div class="insp" id="insp" aria-live="off"></div>
    <div class="pane-f one">
      <div class="det" id="detChips"></div>
      <button class="btn ghost" id="swapBtn" type="button" aria-pressed="false"><svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.75" stroke-linecap="round" stroke-linejoin="round"><path d="M4 8h14m0 0-3.5-3.5M18 8l-3.5 3.5M20 16H6m0 0 3.5-3.5M6 16l3.5 3.5"/></svg>Swap lat/lon</button>
      <details class="more" id="inOpts">
        <summary class="btn ghost" title="How the input is read. Everything is automatic by default"><svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.75" stroke-linecap="round"><path d="M4 7h9M17 7h3M4 17h3M11 17h9"/><circle cx="15" cy="7" r="2"/><circle cx="9" cy="17" r="2"/></svg>Reading</summary>
        <div class="menu right form">
          <p class="cap">Everything is read automatically. Change these only when a list is read the wrong way.</p>
          <label class="opt">Decimal mark
            <select id="iDec"><option value="auto">Auto</option><option value="dot">Point 22.5</option><option value="comma">Comma 22,5</option></select></label>
          <label class="opt">ID
            <select id="iId"><option value="auto">Auto</option><option value="first">First word / column</option><option value="none">No ID column</option></select></label>
        </div>
      </details>
    </div>
  </div>

  <!-- OUTPUT: top right -->
  <div class="pane" id="outPane">
    <div class="pane-h">
      <h2>Output</h2>
      <div class="seg" id="fmtSeg" role="group" aria-label="Convert to">
        <button type="button" data-v="auto" id="fmtAuto">Auto</button>
        <button type="button" data-v="DD">DD</button>
        <button type="button" data-v="DMS">DMS</button>
        <button type="button" data-v="DDM">DDM</button>
        <button type="button" data-v="DD+DMS">DD + DMS</button>
      </div>
      <span class="sp"></span>
      <details class="more" id="moreMenu">
        <summary class="btn" title="Save as CSV, KML, GeoJSON or TXT, or copy in another form"><svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.75" stroke-linecap="round" stroke-linejoin="round"><path d="M12 3v12m0 0-4-4m4 4 4-4M5 21h14"/></svg>Save</summary>
        <div class="menu right down">
          <button type="button" id="saveCsvBtn">Save CSV<small>Ready for Excel (Ctrl+S)</small></button>
          <button type="button" id="saveKmlBtn">Save KML<small>For Google Earth</small></button>
          <button type="button" id="saveGeoBtn">Save GeoJSON<small>For QGIS / ArcGIS</small></button>
          <button type="button" id="saveTxtBtn">Save TXT<small>Exactly as copied, with the chosen separator</small></button>
          <hr>
          <button type="button" id="copyPairsBtn">Copy “lat, lon” list<small>For Google Maps / Google Earth search</small></button>
          <button type="button" id="copyKmlBtn">Copy as KML<small>Paste straight into Google Earth Pro</small></button>
          <button type="button" id="copyWktBtn">Copy as WKT points</button>
        </div>
      </details>
      <button class="btn primary" id="copyBtn" type="button" title="Copy the output (Ctrl+Shift+C)">
        <svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.75" stroke-linejoin="round"><rect x="9" y="9" width="11" height="11" rx="2"/><path d="M5 15V5a2 2 0 0 1 2-2h10"/></svg>Copy</button>
    </div>
    <div class="sheet" id="outSheet">
      <div class="cells" aria-hidden="true"><div></div></div>
      <div class="gutter" aria-hidden="true"></div>
      <div class="gridbox" id="gridBox">
        <div class="grid" id="outGrid" tabindex="0" aria-label="Converted coordinates. Double-click a cell to copy it"><div class="grid-in"></div></div>
        <div class="grid-empty" id="gridEmpty">Converted coordinates appear here.</div>
      </div>
    </div>
    <div class="pane-f">
      <label class="opt" id="ddDpWrap" title="Decimals of a degree">DD <select id="oDd"></select> <span class="res" id="ddRes"></span></label>
      <label class="opt" id="secDpWrap" title="Decimals of a second">Sec <select id="oSec"></select> <span class="res" id="secRes"></span></label>
      <label class="opt" id="minDpWrap" title="Decimals of a minute">Min <select id="oMin"></select> <span class="res" id="minRes"></span></label>
      <label class="opt" id="styleWrap" title="How DMS and DDM values are written">
        <select id="oStyle" aria-label="DMS style">
          <option value="sym">22° 07' 55.69" N</option>
          <option value="unicode">22° 07′ 55.69″ N</option>
          <option value="compact">22°07'55.69"N</option>
          <option value="space">22 07 55.69 N</option>
          <option value="colon">22:07:55.69 N</option>
          <option value="prefix">N 22° 07' 55.69"</option>
          <option value="signed">-22° 07' 55.69" (signed)</option>
        </select></label>
      <span class="info" id="outInfo"></span>
      <details class="more" id="colMenu">
        <summary class="btn ghost" title="Separator, column order, header row and which columns to include"><svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.75" stroke-linejoin="round"><rect x="4" y="5" width="16" height="14" rx="2"/><path d="M9.5 5v14M14.5 5v14"/></svg>Columns</summary>
        <div class="menu right form">
          <label class="opt">Separator <select id="oDelim"><option value="match">Same as input</option><option value=",">Comma</option><option value="\t">Tab (Excel)</option><option value=";">Semicolon</option><option value=" ">Space</option></select></label>
          <label class="opt">Order <select id="oOrder"><option value="latlon">Lat, Lon</option><option value="lonlat">Lon, Lat (X, Y)</option></select></label>
          <label class="opt">Header <select id="oHead"><option value="match">Same as input</option><option value="on">Include</option><option value="off">Leave out</option></select></label>
          <hr>
          <label class="check"><input type="checkbox" id="oId"> ID</label>
          <label class="check"><input type="checkbox" id="oSrc"> Original values</label>
          <label class="check"><input type="checkbox" id="oExtra"> Other columns</label>
          <hr>
          <label class="check" title="After you paste, the converted text goes straight to the clipboard"><input type="checkbox" id="autoCopy"> Copy the result after each paste</label>
        </div>
      </details>
    </div>
  </div>

  <!-- MAP: lower right, the expand button takes it full screen -->
  <div class="pane plotpane" id="wherePane">
    <div class="map" id="map">
      <svg id="mLand" aria-hidden="true"></svg>
      <div class="mtiles" id="mTiles"></div>
      <svg id="mTop" role="img" aria-label="World map of the converted points"></svg>
      <div class="mtop">
        <div class="seg sm mbase" id="baseSeg" role="group" aria-label="Map background">
          <button type="button" data-v="outline" title="Country outlines. Works offline">Outline</button><button type="button" data-v="streets" title="OpenStreetMap. Needs internet">Streets</button><button type="button" data-v="satellite" title="Esri World Imagery. Needs internet">Satellite</button>
        </div>
        <div class="mcap" id="mCap"></div>
      </div>
      <div class="mctl">
        <button type="button" id="expandBtn" aria-pressed="false" title="Full screen map" aria-label="Full screen map">
          <svg class="x1" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.9" stroke-linecap="round" stroke-linejoin="round"><path d="M14 4h6v6M10 20H4v-6M20 4l-7 7M4 20l7-7"/></svg>
          <svg class="x2" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.9" stroke-linecap="round" stroke-linejoin="round"><path d="M18 6 6 18M6 6l12 12"/></svg></button>
        <button type="button" id="mZin" title="Zoom in" aria-label="Zoom in"><svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round"><path d="M12 5v14M5 12h14"/></svg></button>
        <button type="button" id="mZout" title="Zoom out" aria-label="Zoom out"><svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round"><path d="M5 12h14"/></svg></button>
        <button type="button" id="mFit" title="Fit the points" aria-label="Fit the points"><svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.8" stroke-linecap="round" stroke-linejoin="round"><path d="M4 9V4h5M20 9V4h-5M4 15v5h5M20 15v5h-5"/><circle cx="12" cy="12" r="2"/></svg></button>
        <button type="button" id="mWorld" title="Whole world" aria-label="Whole world"><svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.6"><circle cx="12" cy="12" r="8.5"/><path d="M3.5 12h17M12 3.5c2.6 2.4 3.6 5.3 3.6 8.5s-1 6.1-3.6 8.5c-2.6-2.4-3.6-5.3-3.6-8.5s1-6.1 3.6-8.5z"/></svg></button>
      </div>
      <div class="mlist" id="mList" hidden></div>
      <div id="mRead"></div>
      <div class="mattr" id="mAttr"></div>
      <div class="mmsg" id="mMsg" hidden><span></span></div>
    </div>
  </div>
</main>
<dialog class="help" id="help" aria-labelledby="helpT">
  <div class="help-h">
    <h2 id="helpT">Formats, accuracy and the conversion math</h2>
    <button class="btn ghost icon" id="helpClose" type="button" title="Close (Esc)" aria-label="Close"><svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.75" stroke-linecap="round"><path d="M18 6 6 18M6 6l12 12"/></svg></button>
  </div>
  <div class="help-body">
    <section>
      <h3>Conversion math</h3>
      <div class="fx">
        <div class="k">DMS or DDM to decimal degrees. S and W make the result negative.</div>
        <div>DD = D + M ÷ 60 + S ÷ 3600</div>
        <div class="k">Decimal degrees to DMS. A negative value becomes S or W.</div>
        <div>D = whole part of |DD|</div>
        <div>M = whole part of (|DD| − D) × 60</div>
        <div>S = ((|DD| − D) × 60 − M) × 60</div>
        <div class="k">Decimal degrees to DDM stops one step earlier.</div>
        <div>M = (|DD| − D) × 60</div>
      </div>
      <div class="fx" id="mathEx"></div>
    </section>
    <section>
      <h3>Accuracy</h3>
      <p>Arithmetic is exact: values are handled as decimal fractions, not floating-point numbers, and rounded once at the last digit you ask for (half away from zero). A seconds value that rounds up carries into the minutes, so you never see 60″.</p>
      <p><b>Auto</b> decimals keep the resolution of your input: 5 decimals of a second (0.3 mm) become 9 decimals of a degree (0.1 mm). Decimal degrees go up to 10 decimals.</p>
      <table>
        <tr><th>DD decimals</th><th>On the ground</th><th>DMS seconds</th><th>On the ground</th></tr>
        <tr><td>6</td><td>0.11 m</td><td>2</td><td>0.31 m</td></tr>
        <tr><td>7</td><td>11 mm</td><td>3</td><td>31 mm</td></tr>
        <tr><td>8</td><td>1.1 mm</td><td>4</td><td>3.1 mm</td></tr>
        <tr><td>9</td><td>0.11 mm</td><td>5</td><td>0.31 mm</td></tr>
        <tr><td>10</td><td>0.011 mm</td><td>6</td><td>0.031 mm</td></tr>
      </table>
      <p>This changes notation only, never the datum: WGS 84 in, WGS 84 out. Checks flag minutes or seconds of 60 or more, latitudes beyond 90°, longitudes beyond 180°, a minus sign that disagrees with N/S/E/W, duplicate IDs and positions, and points far from the rest.</p>
    </section>
    <section>
      <h3>Formats read automatically</h3>
      <ul>
        <li><code>22° 07' 55.69127" N</code> symbols, including <code>º ′ ″ ’ ” ''</code></li>
        <li><code>22 07 55.69127 N</code> spaces only, no symbols</li>
        <li><code>22:07:55.69127N</code> colons</li>
        <li><code>22d07m55.69s N</code> letters for the units</li>
        <li><code>N 22° 07' 55.69"</code> letter before the value</li>
        <li><code>-22 07 55.69</code> minus sign instead of S / W</li>
        <li><code>22° 07.928188' N</code> degrees and decimal minutes (DDM)</li>
        <li><code>22.132136464</code> decimal degrees, converted the other way</li>
        <li><code>220755.69N</code>, <code>2207.9282N</code> packed GPS / NMEA values (need N/S/E/W)</li>
        <li><code>22°07'55,69"</code> decimal comma (with <code>;</code> or tab separators)</li>
      </ul>
    </section>
    <section>
      <h3>Layouts</h3>
      <ul>
        <li>One point per line, with or without an ID in front</li>
        <li>Separated by spaces, commas, tabs (copied Excel cells), semicolons or <code>|</code></li>
        <li>Latitude or longitude first: N/S/E/W decide. Without letters, a first value above 90° means longitude first. If a list without letters is still read the wrong way round, <b>Swap lat/lon</b> under the input reads it in the other order</li>
        <li>A header row is recognised and kept. Columns named Lat / Lon are used directly</li>
        <li>Degrees, minutes, seconds and N/S in separate Excel columns</li>
        <li>Other columns (elevation, notes) are carried through to the output</li>
        <li>A single column of latitudes or of longitudes</li>
        <li>Files: CSV, TXT, TSV and Excel .xlsx (first sheet). ANSI-encoded files keep their ° signs</li>
      </ul>
    </section>
    <section>
      <h3>Map</h3>
      <ul>
        <li><b>Outline</b> works offline: Natural Earth country borders, accurate to about 1 km. The label on the map names the country each point falls in, so a swapped value or a wrong N/S shows up at once</li>
        <li><b>Streets</b> (OpenStreetMap) and <b>Satellite</b> (Esri) download map images while you look at them. They need internet, and those services see which area you view</li>
        <li>Drag to pan, scroll to zoom, double-click to zoom in. Hover a point to find its line, click it to select that line. Click a numbered bubble to list the points inside it; the arrows button takes the map full screen</li>
      </ul>
    </section>
  </div>
</dialog>
<div class="scrim" id="scrim" hidden></div>
<div class="toasts" id="toasts" role="status" aria-live="polite"></div>
<div class="drop" id="drop" hidden>Drop the file to convert it</div>

<script>
/*__ENGINE__*/
</script>
<script>
'use strict';
const TOKEN = '__TOKEN__';
const $ = s => document.querySelector(s);
const inp = $('#inp'), out = { value: '' }, grid = $('#outGrid'), gridIn = $('#outGrid .grid-in');
const DEFAULTS = { format: 'auto', ddDp: 'auto', secDp: 'auto', minDp: 'auto', style: 'sym', order: 'latlon', delim: 'match', header: 'match', id: true, source: false, extras: true, decimal: 'auto', idMode: 'auto', inOrder: 'auto', autoCopy: true, theme: 'auto', base: 'outline' };
let O = Object.assign({}, DEFAULTS);
let R = null, T = null, srcName = '', openHandle = null, isExample = false;
const EXAMPLE = `Wonder, Latitude, Longitude
Great Pyramid of Giza, 29° 58' 45.03" N, 31° 08' 03.69" E
Petra (Al-Khazneh), 30° 19′ 19.63″ N, 35° 27′ 05.40″ E
Colosseum, 41°53'24.61"N, 12°29'32.16"E
Taj Mahal, N 27 10 30.00, E 78 02 31.56
Great Wall (Badaling), 40:21:25.00N, 116:00:25.00E
Chichen Itza, 20° 40.9770' N, 88° 34.1142' W
Machu Picchu, 130947.27S, 0723241.85W
Christ the Redeemer, -22.951933, -43.210461
Atlantis (bad test), 29° 65' 10.00" N, 31° 08' 00.00" E`;

/* ---------- server ---------- */
async function api(path, body, raw) {
  const opt = { method: 'POST', headers: { 'X-Token': TOKEN } };
  if (raw) { opt.body = raw; opt.headers['Content-Type'] = 'application/octet-stream'; }
  else { opt.body = JSON.stringify(body || {}); opt.headers['Content-Type'] = 'application/json'; }
  const res = await fetch(path, opt);
  const j = await res.json().catch(() => ({}));
  if (!res.ok || j.error) throw new Error(j.error || ('HTTP ' + res.status));
  return j;
}
let saveTimer;
function saveSettings() {
  clearTimeout(saveTimer);
  saveTimer = setTimeout(() => {
    const text = inp.value.length <= 500000 ? inp.value : '';
    api('/api/settings', { opts: O, input: isExample ? '' : text, example: isExample }).catch(() => {});
  }, 600);
}

/* ---------- toast / clipboard ---------- */
function toast(msg, bad) {
  const el = document.createElement('div');
  el.className = 'toast' + (bad ? ' bad' : '');
  el.textContent = msg;
  $('#toasts').appendChild(el);
  setTimeout(() => el.remove(), bad ? 5200 : 2600);
}
async function copyText(text) {
  try { await navigator.clipboard.writeText(text); return true; }
  catch (e) {
    const ta = document.createElement('textarea');
    ta.value = text; ta.style.position = 'fixed'; ta.style.opacity = '0';
    document.body.appendChild(ta); ta.select();
    let ok = false;
    try { ok = document.execCommand('copy'); } catch (e2) {}
    ta.remove();
    return ok;
  }
}

/* ---------- helpers ---------- */
const esc = s => String(s == null ? '' : s).replace(/[&<>"]/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' }[c]));
const fmtN = n => n.toLocaleString('en-US');
function groundRes(kind, dp) {
  const m = kind === 'DD' ? 111320 * Math.pow(10, -dp) : kind === 'DMS' ? 30.87 * Math.pow(10, -dp) : 1855.3 * Math.pow(10, -dp);
  if (m >= 1000) return '≈ ' + (m / 1000).toFixed(m >= 10000 ? 0 : 1) + ' km';
  if (m >= 1) return '≈ ' + (m >= 10 ? Math.round(m) : m.toFixed(1)) + ' m';
  const mm = m * 1000;
  if (mm >= 1) return '≈ ' + (mm >= 10 ? Math.round(mm) : mm.toFixed(1)) + ' mm';
  if (mm >= 0.1) return '≈ ' + mm.toFixed(2) + ' mm';
  return '≈ ' + (mm * 1000).toPrecision(2) + ' µm';
}
function delimOut() {
  if (O.delim !== 'match') return O.delim === '\\t' ? '\t' : O.delim;
  return (R && R.info.delim) || ',';
}
const DELIM_NAME = { '\t': 'tab', ',': 'comma', ';': 'semicolon', '|': 'pipe', ' ': 'space' };
const dmsShort = (v, h) => {
  const s = v < 0 ? h[1] : h[0];
  let t = Math.round(Math.abs(v) * 36000);
  const d = Math.floor(t / 36000); t -= d * 36000;
  const m = Math.floor(t / 600); t -= m * 600;
  return `${d}° ${String(m).padStart(2, '0')}' ${(t / 10).toFixed(1).padStart(4, '0')}" ${s}`;
};

/* ---------- convert ---------- */
function run() {
  R = Engine.convert(inp.value, { decimal: O.decimal, idMode: O.idMode, order: O.inOrder });
  T = Engine.buildTable(R, O);
  out.value = Engine.toText(T, delimOut());
  G.cache = new Map();
  render();
}
let runTimer;
function runSoon() { clearTimeout(runTimer); runTimer = setTimeout(() => { run(); saveSettings(); }, 140); }

function setInput(text, name, fromExample, keepOrder) {
  inp.value = text;
  isExample = !!fromExample;
  srcName = name || '';
  if (!name) openHandle = null;
  inp.scrollTop = 0;
  INSP = 0; jumpAt = 0;
  if (!keepOrder) O.inOrder = 'auto';
  run(); saveSettings();
}
async function afterPaste(how) {
  const c = R.info.counts;
  const n = c.ok + c.warn;
  const issues = c.err ? ` · ${c.err} need fixing` : c.warn ? ` · ${c.warn} to check` : '';
  if (O.autoCopy && n) {
    const ok = await copyText(out.value);
    toast(ok ? `Converted ${fmtN(n)} ${n === 1 ? 'line' : 'lines'}${issues}. Result copied` : `Converted ${fmtN(n)} lines${issues}. Press Copy to copy the result`);
  } else if (how) toast(n ? `Converted ${fmtN(n)} ${n === 1 ? 'line' : 'lines'}${issues}` : 'No coordinates found in the pasted text', !n);
}

/* ---------- render ---------- */
function render() {
  const I = R.info;
  renderSource();
  document.querySelectorAll('#fmtSeg button').forEach(b => b.setAttribute('aria-pressed', String(b.dataset.v === O.format)));
  $('#fmtAuto').textContent = 'Auto → ' + I.suggest;
  const fmts = Engine.resolveFormats(R, O), dp = Engine.resolveDp(R, O);
  if (O.ddDp !== 'auto' && !(+O.ddDp <= 10)) O.ddDp = '10';
  fillDp('#oDd', O.ddDp, I.auto.dd, 0, 10);
  fillDp('#oSec', O.secDp, I.auto.sec, 0, 8);
  fillDp('#oMin', O.minDp, I.auto.min, 0, 10);
  $('#ddDpWrap').hidden = !fmts.includes('DD');
  $('#secDpWrap').hidden = !fmts.includes('DMS');
  $('#minDpWrap').hidden = !fmts.includes('DDM');
  $('#styleWrap').hidden = !(fmts.includes('DMS') || fmts.includes('DDM'));
  $('#ddRes').textContent = groundRes('DD', dp.DD);
  $('#secRes').textContent = groundRes('DMS', dp.DMS);
  $('#minRes').textContent = groundRes('DDM', dp.DDM);
  const dName = DELIM_NAME[delimOut()] || 'comma';
  const lines = T.lines.filter(l => l.kind === 'row').length;
  $('#outInfo').textContent = lines ? `${fmtN(lines)} ${lines === 1 ? 'line' : 'lines'} · ${dName}-separated` : '';
  $('#inOpts').classList.toggle('set', O.decimal !== 'auto' || O.idMode !== 'auto');
  renderSwap();
  renderChips(); renderStatus(); renderSheets(); renderWhere(); renderInspect();
  if ($('#help').open) renderMath();
  const l = LINK; LINK = -1; link(l);
}
function renderSource() {
  const el = $('#srcLabel');
  el.className = 'src' + (isExample ? ' ex' : '');
  el.textContent = isExample ? 'Example data. Paste to replace it' : srcName;
  el.title = isExample ? '' : srcName;
}

/* ---------- sheets: rounded row cells, painted only for the rows in view ---------- */
const LH = 24, PADT = 6;
const ST = { err: 'err', warn: 'warn', header: 'hd' };
const G = { cache: new Map(), num: [], c0: -1, ck: 0, hdLine: 0 };
const SH = {
  in: { el: $('#inSheet'), sc: inp, n: 0, st: [], text: true, on: 0 },
  out: { el: $('#outSheet'), sc: grid, n: 0, st: [], text: false, on: 0 },
};
let outRowOf = new Map();
function lineCount(v) {
  if (!v) return 0;
  let n = 1;
  for (let i = v.indexOf('\n'); i !== -1; i = v.indexOf('\n', i + 1)) n++;
  return n;
}
function setDigits(S) { S.el.style.setProperty('--digits', String(Math.max(2, String(S.n).length))); }
function outLineOf(i) { const L = T && T.lines[i]; return !L ? 0 : L.r ? L.r.line : L.kind === 'header' ? G.hdLine : 0; }
function renderSheets() {
  SH.in.n = lineCount(inp.value);
  SH.in.st = [];
  for (const r of R.rows) SH.in.st[r.line] = ST[r.status] || '';
  const hdr = R.rows.find(r => r.status === 'header');
  G.hdLine = hdr ? hdr.line : 0;
  SH.out.n = out.value ? T.lines.length : 0;
  SH.out.st = [];
  outRowOf = new Map();
  T.lines.forEach((L, i) => {
    SH.out.st[i + 1] = L.kind === 'header' ? 'hd' : L.kind === 'row' ? (ST[L.r.status] || '') : '';
    const ln = outLineOf(i);
    if (ln) outRowOf.set(ln, i + 1);
  });
  G.aligned = SH.out.n > 0;
  for (const [ln, row] of outRowOf) if (ln !== row) { G.aligned = false; break; }
  setDigits(SH.in); setDigits(SH.out);
  gridCols();
  $('#gridEmpty').hidden = SH.out.n > 0;
  syncScroll(SH.in); syncScroll(SH.out);
  paintSheets();
}
function gridCols() {
  const k = T.cols.length;
  const w = T.cols.map(c => Math.max(3, c.h.length));
  G.num = T.cols.map(c => /_(DD|DMS|DDM)$/.test(c.h));
  G.c0 = G.num.indexOf(true);
  G.ck = G.num.filter(Boolean).length;
  const lim = Math.min(T.lines.length, 2500);
  for (let i = 0; i < lim; i++) {
    if (T.lines[i].kind !== 'row') continue;
    const v = rowVals(i);
    for (let j = 0; j < k; j++) if (v[j].length > w[j]) w[j] = v[j].length;
  }
  for (let j = 0; j < k; j++) w[j] = Math.min(w[j], 40);
  const sum = w.reduce((a, b) => a + b, 0);
  gridIn.style.setProperty('--cols', w.map(n => `calc(${n}ch + 18px)`).join(' '));
  gridIn.style.width = `calc(${sum}ch + ${k * 18 + Math.max(0, k - 1) * 4 + 12}px)`;
  gridIn.style.height = (SH.out.n * LH + PADT + 8) + 'px';
}
function rowVals(i) {
  let v = G.cache.get(i);
  if (!v) {
    const r = T.lines[i].r;
    v = T.cols.map(c => { const x = c.f(r); return x == null ? '' : String(x); });
    if (G.cache.size > 5000) G.cache.clear();
    G.cache.set(i, v);
  }
  return v;
}
function viewRows(sc) {
  const h = sc.clientHeight, top = sc.scrollTop;
  return [Math.max(0, Math.floor((top - PADT) / LH) - 6), Math.ceil((top + h) / LH) + 6, h];
}
function paintCells(S) {
  const box = S.el.querySelector('.cells > div'), sc = S.sc;
  if (!sc.clientHeight) { box.innerHTML = ''; return; }
  const [a, b0, h] = viewRows(sc);
  const b = Math.min(b0, Math.max(S.n, Math.floor((h - PADT) / LH)));
  const gw = S.el.querySelector('.gutter').offsetWidth;
  let s = '';
  for (let i = a; i < b; i++) {
    const n = i + 1, real = n <= S.n;
    const cls = (real ? S.st[n] || '' : 'e') + (real && n === S.on ? ' on' : '');
    const y = i * LH + 2;
    s += `<i class="n ${cls}" style="top:${y}px;width:${gw - 9}px">${real ? n : ''}</i>`;
    if (S.text || !S.n) s += `<i class="c ${cls}" style="top:${y}px;left:${gw + 1}px"></i>`;
  }
  box.innerHTML = s;
}
function paintGrid() {
  if (SH.out.text) return;
  if (!grid.clientHeight || !SH.out.n) { gridIn.innerHTML = ''; return; }
  const [a, b0, h] = viewRows(grid);
  const k = T.cols.length, n = SH.out.n;
  const b = Math.min(b0, Math.max(n, Math.floor((h - PADT) / LH)));
  const blank = '<span class="gc"></span>'.repeat(k);
  const cell = (x, j) => `<span class="gc${G.num[j] ? ' num' : ''}">${esc(x)}</span>`;
  let s = '';
  for (let i = a; i < b; i++) {
    const L = i < n ? T.lines[i] : null, y = i * LH + 2, on = SH.out.on === i + 1 ? ' on' : '';
    if (!L || L.kind === 'empty') { s += `<div class="gr e${on}" style="top:${y}px">${blank}</div>`; continue; }
    if (L.kind === 'header') { s += `<div class="gr hd${on}" style="top:${y}px">${T.cols.map((c, j) => cell(c.h, j)).join('')}</div>`; continue; }
    const r = L.r, v = rowVals(i);
    let cells = '';
    if (r.status === 'err' && G.ck) {
      for (let j = 0; j < k; j++) {
        if (j === G.c0) {
          cells += `<span class="gc msg" style="grid-column:span ${G.ck}" title="${esc(r.errs.join(' · '))}">${esc(r.errs[0] || 'Not converted')}</span>`;
          j += G.ck - 1;
        } else cells += cell(v[j], j);
      }
    } else cells = v.map(cell).join('');
    s += `<div class="gr${r.status === 'err' ? ' err' : r.status === 'warn' ? ' warn' : ''}${on}" style="top:${y}px">${cells}</div>`;
  }
  gridIn.innerHTML = s;
}
function paintSheets() { if (!T) return; paintCells(SH.in); paintCells(SH.out); paintGrid(); }
let paintRaf = 0;
function paintSoon() { if (!paintRaf) paintRaf = requestAnimationFrame(() => { paintRaf = 0; paintSheets(); }); }
function syncScroll(S) { S.el.style.setProperty('--sy', -S.sc.scrollTop + 'px'); }
// while output row n is input line n, the two sheets scroll as one
function setTop(el, v) { const b = el.scrollTop; el.scrollTop = v; if (el.scrollTop !== b) el._mir = true; }
function mirror(from, to) {
  if (from._mir) { from._mir = false; return; }
  if (G.aligned) setTop(to, from.scrollTop);
}
[[inp, SH.in, grid], [grid, SH.out, inp]].forEach(([el, S, other]) => el.addEventListener('scroll', () => { syncScroll(S); paintSoon(); mirror(el, other); }, { passive: true }));

/* ---------- one line, everywhere: input row, output row, table row and point light up together ---------- */
let LINK = 0, hovLine = 0, caretLine = 0;
function link(line) {
  line = +line || 0;
  if (line === LINK) return;
  LINK = line;
  SH.in.on = line;
  SH.out.on = line ? (outRowOf.get(line) || 0) : 0;
  paintSoon();
  document.querySelectorAll('.pt.on').forEach(p => p.classList.remove('on'));
  if (!line) return;
  document.querySelectorAll(`.pt[data-line="${line}"]`).forEach(p => { p.classList.add('on'); p.parentNode.appendChild(p); });
  if (line !== INSP) { INSP = line; renderInspect(); }
}
const setHov = l => { hovLine = +l || 0; link(hovLine || caretLine); };
const setCaret = l => { caretLine = l; link(hovLine || caretLine); };
function caretRow() {
  const v = inp.value, p = inp.selectionStart;
  let n = 1;
  for (let i = v.indexOf('\n'); i !== -1 && i < p; i = v.indexOf('\n', i + 1)) n++;
  return n;
}
function followOut() {
  const r = outRowOf.get(caretLine);
  if (!r) return;
  const sc = SH.out.sc, y = PADT + (r - 1) * LH;
  if (y < sc.scrollTop || y + LH > sc.scrollTop + sc.clientHeight) setTop(sc, Math.max(0, y - sc.clientHeight / 2));
}
['keyup', 'mouseup'].forEach(ev => inp.addEventListener(ev, () => { setCaret(caretRow()); followOut(); }));
inp.addEventListener('blur', () => setCaret(0));
const rowAt = (el, e) => Math.floor((e.clientY - el.getBoundingClientRect().top + el.scrollTop - PADT) / LH) + 1;
inp.addEventListener('mousemove', e => { const n = rowAt(inp, e); setHov(n >= 1 && n <= SH.in.n ? n : 0); });
inp.addEventListener('mouseleave', () => setHov(0));
grid.addEventListener('mousemove', e => { const n = rowAt(grid, e); setHov(n >= 1 && n <= SH.out.n ? outLineOf(n - 1) : 0); });
grid.addEventListener('mouseleave', () => setHov(0));
grid.addEventListener('dblclick', async e => {
  const c = e.target.closest('.gc');
  if (!c || c.classList.contains('msg') || !c.textContent) return;
  const t = c.textContent;
  toast(await copyText(t) ? 'Copied ' + t : 'Copy was blocked', false);
});

function fillDp(sel, val, auto, lo, hi) {
  const el = $(sel);
  let h = `<option value="auto">Auto (${auto})</option>`;
  for (let i = lo; i <= hi; i++) h += `<option value="${i}">${i}</option>`;
  if (el.dataset.h !== h) { el.innerHTML = h; el.dataset.h = h; }
  el.value = String(val);
}
function renderChips() {
  const I = R.info, c = [];
  if (!inp.value.trim()) {
    $('#detChips').innerHTML = '<span>Reads <b>DMS</b>, <b>DDM</b> and <b>DD</b></span><span>with <b>° \' "</b>, spaces or colons</span><span><b>N S E W</b> or <b>±</b> signs</span><span>Excel cells, <b>CSV</b>, <b>TXT</b>, <b>XLSX</b></span>';
    return;
  }
  const k = { DMS: 0, DDM: 0, DD: 0 };
  R.rows.forEach(r => { if (r.coords && r.coords.length) k[r.coords[0].kind]++; });
  const total = k.DMS + k.DDM + k.DD;
  if (total) {
    const parts = ['DMS', 'DDM', 'DD'].filter(x => k[x]).map(x => `${x}${k[x] !== total ? ' ×' + k[x] : ''}`);
    c.push(`Read as <b>${parts.join(' · ')}</b>`);
  }
  const nota = [];
  if (I.symbols) nota.push('° \' " symbols');
  if (I.plain) nota.push('spaces');
  if (I.colon) nota.push('colons');
  if (I.packed) nota.push('packed');
  if (nota.length) c.push(`Notation <b>${nota.join(', ')}</b>`);
  const hem = [];
  if (I.letters) hem.push('N/S/E/W');
  if (I.signs) hem.push('± signs');
  if (hem.length) c.push(`Hemisphere <b>${hem.join(' + ')}</b>`);
  c.push(`Separator <b>${I.delim ? DELIM_NAME[I.delim] : 'spaces'}</b>`);
  if (I.decComma) c.push('Decimal <b>comma</b>');
  if (I.hasHeader) c.push(`Header <b>${I.columnMode ? 'Lat/Lon columns' : 'yes'}</b>`);
  if (I.shape === 'single') c.push(`<b>One value per line</b>`);
  if (I.lonFirst) c.push(`<b>Longitude first</b> in ${I.lonFirst} ${I.lonFirst === 1 ? 'line' : 'lines'}`);
  if (I.order === 'lonlat' && I.orderNote) c.push('<b>Lon, Lat</b> order (values over 90°)');
  const ow = orderWarning();
  $('#detChips').innerHTML = (ow ? `<span class="warn" title="${esc(ow)}"><b>Check order:</b> header has ${esc(I.headerOrder === 'lonlat' ? I.headerLon : I.headerLat)} first</span>` : '') + c.map(x => `<span>${x}</span>`).join('');
  if (ow && ow !== orderWarnKey) toast(ow, true);
  if (ow) orderWarnKey = ow; else if (!inp.value.trim()) orderWarnKey = '';
}
let orderWarnKey = '';
/* the header names a different order than the one the values were read in (only lists without N/S/E/W) */
function orderWarning() {
  const I = R && R.info;
  if (!I || !I.headerOrder || I.shape !== 'pair' || I.columnMode || I.headerOrder === I.order) return '';
  const bare = R.rows.some(r => r.coords && r.coords.length === 2 && !r.coords[0].axis && !r.coords[1].axis);
  if (!bare) return '';
  const first = I.headerOrder === 'lonlat' ? I.headerLon : I.headerLat, second = I.headerOrder === 'lonlat' ? I.headerLat : I.headerLon;
  return `The header lists ${first} before ${second}, but the values were read as ${I.order === 'lonlat' ? 'longitude, latitude' : 'latitude, longitude'}. Click Swap lat/lon if that is wrong.`;
}
/* ---------- status pills in the top bar; the warn / error pills step through those lines ---------- */
function renderStatus() {
  const c = R.info.counts, el = $('#stats');
  if (!inp.value.trim()) { el.innerHTML = ''; return; }
  const s = [`<span class="stat"><b>${fmtN(c.ok + c.warn)}</b> converted</span>`];
  if (c.warn) s.push(`<button class="stat warn" type="button" data-jump="warn" title="Go to the next line to check"><b>${fmtN(c.warn)}</b> to check</button>`);
  if (c.err) s.push(`<button class="stat err" type="button" data-jump="err" title="Go to the next line that was not converted. It is left blank in the output"><b>${fmtN(c.err)}</b> not converted</button>`);
  const extra = [];
  if (c.header) extra.push('header row kept');
  if (c.skip) extra.push(`${c.skip} ${c.skip === 1 ? 'line' : 'lines'} without coordinates skipped`);
  if (extra.length) s.push(`<span class="notes">${extra.join(' · ')}</span>`);
  el.innerHTML = s.join('');
}
let jumpAt = 0;
function jumpIssue(st) {
  const rows = R.rows.filter(r => r.status === st);
  if (!rows.length) return;
  const next = rows.find(r => r.line > jumpAt) || rows[0];
  jumpAt = next.line;
  showLine(next.line);
}

/* ---------- the line you are on, spelled out under the input ---------- */
const ICON_COPY = '<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.75" stroke-linejoin="round"><rect x="9" y="9" width="11" height="11" rx="2"/><path d="M5 15V5a2 2 0 0 1 2-2h10"/></svg>';
const ICON_PIN = '<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.75" stroke-linejoin="round"><path d="M12 21s-7-6.2-7-11.5A7 7 0 0 1 19 9.5C19 14.8 12 21 12 21z"/><circle cx="12" cy="9.5" r="2.5"/></svg>';
function coordTags(c) {
  const t = [c.kind];
  t.push(c.colon ? 'colons' : c.packed ? 'packed' : c.marker ? 'symbols' : 'spaces');
  if (c.hemi) t.push(c.hemi); else if (c.signed) t.push('−');
  return t;
}
let INSP = 0;
function renderInspect() {
  const el = $('#insp');
  if (!R || !inp.value.trim()) { el.innerHTML = '<span class="hint">Point at a line to see how it was read.</span>'; return; }
  let r = INSP ? R.rows.find(x => x.line === INSP && x.status !== 'blank') : null;
  if (!r) r = R.rows.find(x => x.status === 'err') || R.rows.find(x => x.status === 'warn') || R.rows.find(x => x.status === 'ok');
  if (!r) { el.innerHTML = '<span class="hint">No coordinates found in this text.</span>'; return; }
  const st = r.status, good = st === 'ok' || st === 'warn', pair = R.info.shape === 'pair';
  const cs = pair ? [r.lat, r.lon] : [r.single];
  let h = st === 'ok' ? '<span class="pill">OK</span>' : st === 'warn' ? '<span class="pill warn">Check</span>' : st === 'err' ? '<span class="pill err">Error</span>' : st === 'header' ? '<span class="pill mut">Header</span>' : '<span class="pill mut">Skipped</span>';
  h += `<span class="where">Line ${r.line}${r.id ? ' · ' + esc(r.id) : ''}</span>`;
  if (good && cs.every(Boolean)) {
    const fmts = Engine.resolveFormats(R, O), dp = Engine.resolveDp(R, O);
    const F2 = fmts[0] === 'DD' ? 'DMS' : 'DD';
    const tags = [...new Set(cs.flatMap(coordTags))];
    if (r.lonFirst) tags.push('lon first');
    const how = 'Read as ' + tags.join(' · ');
    if (r.notes.length) h += `<span class="w" title="${esc(r.notes.join(' · ') + '\n' + how)}">${esc(r.notes.join(' · '))}</span>`;
    else h += `<span class="how" title="${esc(how)}">${esc(tags.join(' · '))}</span>`;
    const alt = cs.map(c => Engine.fmtValue(c, F2, dp[F2], O.style)).join('   ');
    h += `<span class="alt" title="The same ${pair ? 'point' : 'value'} in ${F2}">${esc(alt)}</span><span class="sp"></span>`;
    if (pair) {
      const la = Engine.ddStr(r.lat.v, dp.DD), lo = Engine.ddStr(r.lon.v, dp.DD);
      h += `<span class="acts"><button class="ibtn" type="button" data-copy="${la}, ${lo}" title="Copy “${la}, ${lo}”">${ICON_COPY}</button><a class="ibtn" href="https://www.google.com/maps/search/?api=1&query=${la},${lo}" target="_blank" rel="noopener" title="Open in Google Maps">${ICON_PIN}</a></span>`;
    }
  } else if (st === 'err') {
    const e = r.errs.join(' · ') || 'Could not read this line';
    h += `<span class="e" title="${esc(e)}">${esc(e)}</span>`;
  } else h += `<span class="how">${st === 'header' ? 'Header row' : 'No coordinates on this line'}</span>`;
  el.innerHTML = h;
}

/* ---------- points on the map ---------- */
function renderWhere() {
  loadWorld(); mapData(); requestMap();
}

/* ---------- world map: Web Mercator, offline outline + optional online tiles ---------- */
const MAXLAT = 85.0511287798;
const mercX = lon => (lon + 180) / 360;
const mercY = lat => { const s = Math.sin(Math.max(-MAXLAT, Math.min(MAXLAT, lat)) * Math.PI / 180); return 0.5 - Math.log((1 + s) / (1 - s)) / (4 * Math.PI); };
const lonOf = x => x * 360 - 180;
const latOf = y => Math.atan(Math.sinh(Math.PI * (1 - 2 * y))) * 180 / Math.PI;
const BASES = {
  outline: { attr: 'Borders: Natural Earth' },
  streets: { max: 19, urls: ['https://tile.openstreetmap.org/{z}/{x}/{y}.png'], attr: '© OpenStreetMap contributors' },
  satellite: { max: 17, urls: ['https://server.arcgisonline.com/ArcGIS/rest/services/World_Imagery/MapServer/tile/{z}/{y}/{x}', 'https://server.arcgisonline.com/ArcGIS/rest/services/Reference/World_Boundaries_and_Places/MapServer/tile/{z}/{y}/{x}'], attr: 'Imagery: Esri, Maxar, Earthstar Geographics' },
};
const M = { z: 1, cx: 0.5, cy: 0.5, auto: true, key: '', world: null, loading: null, failed: false, pts: [], cl: [], slots: new Map(), base: '', ok: 0, bad: 0, raf: 0 };
const mapEl = $('#map'), mLand = $('#mLand'), mTiles = $('#mTiles'), mTop = $('#mTop');
function loadWorld() {
  if (M.world || M.loading || M.failed) return;
  M.loading = fetch('/d/world.json').then(r => r.json()).then(j => {
    const q = j.q;
    const arcs = j.a.map(f => {
      const o = new Float64Array(f.length);
      let x = 0, y = 0;
      for (let i = 0; i < f.length; i += 2) { x += f[i]; y += f[i + 1]; o[i] = mercX(x / q); o[i + 1] = mercY(y / q); }
      return o;
    });
    M.world = j.c.map(([name, lx, ly, polys]) => {
      const rings = [], rbb = [], bb = [1, 1, 0, 0];
      let lb = null, lbA = -1;
      for (const poly of polys) for (const refs of poly) {
        const pts = [];
        for (const ref of refs) {
          const a = arcs[ref < 0 ? ~ref : ref], n = a.length / 2;
          for (let k = pts.length ? 1 : 0; k < n; k++) { const t = ref < 0 ? n - 1 - k : k; pts.push(a[2 * t], a[2 * t + 1]); }
        }
        if (pts.length < 6) continue;
        let x0 = 1, y0 = 1, x1 = 0, y1 = 0;
        for (let i = 0; i < pts.length; i += 2) { x0 = Math.min(x0, pts[i]); x1 = Math.max(x1, pts[i]); y0 = Math.min(y0, pts[i + 1]); y1 = Math.max(y1, pts[i + 1]); }
        rings.push(Float64Array.from(pts)); rbb.push([x0, y0, x1, y1]);
        bb[0] = Math.min(bb[0], x0); bb[1] = Math.min(bb[1], y0); bb[2] = Math.max(bb[2], x1); bb[3] = Math.max(bb[3], y1);
        const A = (x1 - x0) * (y1 - y0);
        if (A > lbA) { lbA = A; lb = [x0, y0, x1, y1]; }
      }
      return { name, label: name.toUpperCase(), lx: mercX(lx), ly: mercY(ly), rings, rbb, bb, lb };
    }).filter(C => C.rings.length);
    M.loading = null;
    mapCaption(); requestMap();
  }).catch(() => { M.loading = null; M.failed = true; requestMap(); });
}
function mapData() {
  const P = Engine.goodPairs(R).map(r => { const lat = Engine.toFloat(r.lat.v), lon = Engine.toFloat(r.lon.v); return { r, lat, lon, x: mercX(lon), y: mercY(lat) }; });
  let sum = 0;
  for (const p of P) sum += p.lat * 3.1 + p.lon * 7.7;
  const key = P.length + '|' + sum.toFixed(8);
  M.pts = P;
  if (key !== M.key) { M.key = key; M.auto = true; }
  mapCaption();
}
function countryAt(x, y) {
  for (const C of M.world) {
    const b = C.bb;
    if (x < b[0] || x > b[2] || y < b[1] || y > b[3]) continue;
    let ins = false;
    for (let k = 0; k < C.rings.length; k++) {
      const rb = C.rbb[k];
      if (x < rb[0] || x > rb[2] || y < rb[1] || y > rb[3]) continue;
      const r = C.rings[k];
      let c = false;
      for (let i = 0, j = r.length - 2; i < r.length; j = i, i += 2) {
        const yi = r[i + 1], yj = r[j + 1];
        if ((yi > y) !== (yj > y) && x < (r[j] - r[i]) * (y - yi) / (yj - yi) + r[i]) c = !c;
      }
      if (c) ins = !ins;
    }
    if (ins) return C.name;
  }
  return '';
}
function mapCaption() {
  const el = $('#mCap'), P = M.pts;
  if (!P.length || !M.world) { el.textContent = ''; return; }
  const cnt = new Map(), sea = [];
  for (const p of P.slice(0, 5000)) {
    const c = countryAt(p.x, p.y);
    if (c) cnt.set(c, (cnt.get(c) || 0) + 1); else sea.push(p.r.id || 'line ' + p.r.line);
  }
  const parts = [...cnt].sort((a, b) => b[1] - a[1]);
  let h = '';
  if (parts.length === 1 && !sea.length) h = P.length === 1 ? `The point is in <b>${esc(parts[0][0])}</b>` : `All ${fmtN(P.length)} points are in <b>${esc(parts[0][0])}</b>`;
  else {
    h = parts.slice(0, 3).map(([c, n]) => `${fmtN(n)} in <b>${esc(c)}</b>`).join(', ');
    if (parts.length > 3) h += `, ${fmtN(parts.slice(3).reduce((s, x) => s + x[1], 0))} elsewhere`;
    if (sea.length) h += `${h ? '; ' : ''}${fmtN(sea.length)} at sea or on the coast${sea.length <= 2 ? ': ' + esc(sea.join(', ')) : ''}`;
  }
  el.innerHTML = h; el.title = el.textContent;
}
const zMin = (W, H) => Math.log2(Math.max(W, H) / 256);
function clampView(W, H) {
  M.z = Math.max(zMin(W, H), Math.min(19.5, M.z));
  const S = 256 * 2 ** M.z, hx = W / 2 / S, hy = H / 2 / S;
  M.cx = hx >= 0.5 ? 0.5 : Math.max(hx, Math.min(1 - hx, M.cx));
  M.cy = hy >= 0.5 ? 0.5 : Math.max(hy, Math.min(1 - hy, M.cy));
}
function fitMap(W, H) {
  const P = M.pts;
  if (!P.length) { M.z = zMin(W, H); M.cx = 0.5; M.cy = 0.5; return; }
  let x0 = 1, x1 = 0, y0 = 1, y1 = 0;
  for (const p of P) { x0 = Math.min(x0, p.x); x1 = Math.max(x1, p.x); y0 = Math.min(y0, p.y); y1 = Math.max(y1, p.y); }
  frameBox(x0, y0, x1, y1, W, H, O.base === 'outline' ? 5 : 16, -99);
}
const FR = { l: 30, r: 56, t: 62, b: 44 };
function frameBox(x0, y0, x1, y1, W, H, zMax, zMinWanted) {
  const fw = Math.max(40, W - FR.l - FR.r), fh = Math.max(40, H - FR.t - FR.b);
  const z = Math.log2(Math.min(fw / Math.max(x1 - x0, 1e-12), fh / Math.max(y1 - y0, 1e-12)) / 256);
  M.z = Math.max(zMinWanted, Math.min(z, zMax));
  M.z = Math.max(zMin(W, H), Math.min(19.5, M.z));
  const S = 256 * 2 ** M.z;
  M.cx = (x0 + x1) / 2 - ((FR.l + W - FR.r) / 2 - W / 2) / S;
  M.cy = (y0 + y1) / 2 - ((FR.t + H - FR.b) / 2 - H / 2) / S;
}
function requestMap() { if (!M.raf) M.raf = requestAnimationFrame(drawMap); }
function clipRing(P, x0, y0, x1, y1) {
  for (const [ax, val, sg] of [[0, x0, 1], [0, x1, -1], [1, y0, 1], [1, y1, -1]]) {
    const n = P.length / 2;
    if (!n) break;
    const Q = [];
    for (let i = 0; i < n; i++) {
      const j = (i + n - 1) % n;
      const cx = P[2 * i], cy = P[2 * i + 1], px = P[2 * j], py = P[2 * j + 1];
      const cv = ax ? cy : cx, pv = ax ? py : px;
      const cIn = sg * (cv - val) >= 0, pIn = sg * (pv - val) >= 0;
      if (cIn !== pIn) { const t = (val - pv) / (cv - pv); Q.push(px + t * (cx - px), py + t * (cy - py)); }
      if (cIn) Q.push(cx, cy);
    }
    P = Q;
  }
  return P;
}
function ringPath(r, rb, S, ox, oy, W, H) {
  const sx0 = ox + rb[0] * S, sx1 = ox + rb[2] * S, sy0 = oy + rb[1] * S, sy1 = oy + rb[3] * S;
  if (sx1 < -2 || sx0 > W + 2 || sy1 < -2 || sy0 > H + 2) return '';
  if (sx1 - sx0 < 1.2 && sy1 - sy0 < 1.2) return '';
  const P = [], n = r.length;
  let px = NaN, py = NaN;
  for (let i = 0; i < n; i += 2) {
    const x = ox + r[i] * S, y = oy + r[i + 1] * S;
    if (i && i < n - 2 && Math.abs(x - px) < 0.8 && Math.abs(y - py) < 0.8) continue;
    P.push(x, y); px = x; py = y;
  }
  const m = 40;
  const Q = (sx0 < -m || sy0 < -m || sx1 > W + m || sy1 > H + m) ? clipRing(P, -m, -m, W + m, H + m) : P;
  if (Q.length < 6) return '';
  let d = 'M' + Q[0].toFixed(1) + ' ' + Q[1].toFixed(1);
  for (let i = 2; i < Q.length; i += 2) d += 'L' + Q[i].toFixed(1) + ' ' + Q[i + 1].toFixed(1);
  return d + 'Z';
}
const GSTEP = [30, 15, 10, 5, 2, 1, 0.5, 0.25, 1 / 6, 1 / 12, 1 / 30, 1 / 60, 1 / 120, 1 / 360, 1 / 720, 1 / 1800, 1 / 3600];
function fmtGrat(v, step, hs) {
  const h = v < -1e-9 ? hs[1] : v > 1e-9 ? hs[0] : '';
  let sec = Math.round(Math.abs(v) * 3600);
  const d = Math.floor(sec / 3600); sec -= d * 3600;
  const m = Math.floor(sec / 60); sec -= m * 60;
  let t = d + '°';
  if (step < 1) t += String(m).padStart(2, '0') + "'";
  if (step < 1 / 60) t += String(sec).padStart(2, '0') + '"';
  return t + h;
}
function drawLand(W, H, S, ox, oy) {
  let land = '', grat = '', glab = '', clab = '';
  if (M.world) {
    for (const C of M.world) {
      const b = C.bb;
      if (ox + b[2] * S < 0 || ox + b[0] * S > W || oy + b[3] * S < 0 || oy + b[1] * S > H) continue;
      let d = '';
      for (let k = 0; k < C.rings.length; k++) d += ringPath(C.rings[k], C.rbb[k], S, ox, oy, W, H);
      if (d) land += `<path d="${d}"/>`;
    }
  }
  if (O.base === 'outline') {
    const span = W / S * 360;
    const step = GSTEP.find(s => span / s >= 3.2) || GSTEP[GSTEP.length - 1];
    const lon0 = lonOf(-ox / S), lon1 = lonOf((W - ox) / S), lat0 = latOf((H - oy) / S), lat1 = latOf(-oy / S);
    let d = '';
    for (let i = Math.ceil(lon0 / step); i * step <= lon1 + 1e-9; i++) {
      const v = i * step, x = Math.round(ox + mercX(v) * S) + 0.5;
      d += `M${x} 0V${H}`;
      if (x > 30 && x < W - 60) glab += `<text x="${x + 3}" y="${H - 5}">${fmtGrat(v, step, 'EW')}</text>`;
    }
    for (let i = Math.ceil(Math.max(lat0, -85) / step); i * step <= Math.min(lat1, 85) + 1e-9; i++) {
      const v = i * step, y = Math.round(oy + mercY(v) * S) + 0.5;
      d += `M0 ${y}H${W}`;
      if (y > 50 && y < H - 30) glab += `<text x="5" y="${y - 3}">${fmtGrat(v, step, 'NS')}</text>`;
    }
    grat = `<path class="grat" d="${d}"/>`;
    const occ = new Set();
    let np = 0;
    for (const p of M.pts) {
      const x = ox + p.x * S, y = oy + p.y * S;
      if (x < -20 || x > W + 20 || y < -20 || y > H + 20) continue;
      occ.add(Math.floor(x / 12) + ',' + Math.floor(y / 12));
      if (++np > 20000) break;
    }
    const hit = (x0, y0, x1, y1) => {
      for (let i = Math.floor(x0 / 12); i <= Math.floor(x1 / 12); i++) for (let j = Math.floor(y0 / 12); j <= Math.floor(y1 / 12); j++) if (occ.has(i + ',' + j)) return true;
      return false;
    };
    if (M.world) for (const C of M.world) {
      const lb = C.lb, tw = C.label.length * 6.6 + 8;
      if ((lb[2] - lb[0]) * S < tw || (lb[3] - lb[1]) * S < 16) continue;
      const x = ox + C.lx * S, y = oy + C.ly * S;
      if (x < 40 || x > W - 40 || y < 14 || y > H - 14) continue;
      if (hit(x - tw / 2 - 14, y - 22, x + tw / 2 + 14, y + 20)) continue;
      clab += `<text x="${x.toFixed(1)}" y="${(y + 3).toFixed(1)}">${esc(C.label)}</text>`;
    }
  }
  mLand.innerHTML = `<g class="land">${land}</g>${grat}<g class="clab">${clab}</g><g class="glab">${glab}</g>`;
}
function drawTiles(W, H, S, ox, oy) {
  const B = BASES[O.base] || BASES.outline;
  if (M.base !== O.base) { mTiles.textContent = ''; M.slots.clear(); M.base = O.base; M.ok = 0; M.bad = 0; }
  if (!B.urls) return;
  const tz = Math.max(0, Math.min(B.max, Math.round(M.z))), n = 2 ** tz, ts = S / n;
  const i0 = Math.max(0, Math.floor(-ox / ts)), i1 = Math.min(n - 1, Math.floor((W - ox) / ts));
  const j0 = Math.max(0, Math.floor(-oy / ts)), j1 = Math.min(n - 1, Math.floor((H - oy) / ts));
  if ((i1 - i0 + 1) * (j1 - j0 + 1) > 300) return;
  const want = new Set();
  let pending = 0;
  for (let i = i0; i <= i1; i++) for (let j = j0; j <= j1; j++) {
    const key = tz + '/' + i + '/' + j;
    want.add(key);
    let sl = M.slots.get(key);
    if (!sl) {
      sl = document.createElement('div');
      sl.className = 'tile'; sl._t = [tz, i, j]; sl._done = false;
      B.urls.forEach((u, k) => {
        const im = new Image();
        im.alt = ''; im.draggable = false; im.decoding = 'async';
        if (!k) {
          im.onload = () => { sl._done = true; M.ok++; requestMap(); };
          im.onerror = () => { sl._done = true; M.bad++; im.remove(); requestMap(); };
        } else im.onerror = () => im.remove();
        im.src = u.replace('{z}', tz).replace('{x}', i).replace('{y}', j);
        sl.appendChild(im);
      });
      M.slots.set(key, sl);
      mTiles.appendChild(sl);
    }
    if (!sl._done) pending++;
  }
  for (const [key, sl] of M.slots) {
    const [tz2, i, j] = sl._t, ts2 = S / 2 ** tz2, keep = want.has(key);
    if (!keep && (!pending || tz2 === tz || M.slots.size > 400)) { sl.remove(); M.slots.delete(key); continue; }
    const x0 = Math.round(ox + i * ts2), x1 = Math.round(ox + (i + 1) * ts2), y0 = Math.round(oy + j * ts2), y1 = Math.round(oy + (j + 1) * ts2);
    sl.style.cssText = `left:${x0}px;top:${y0}px;width:${x1 - x0}px;height:${y1 - y0}px;z-index:${keep ? 2 : 1}`;
  }
}
function drawTop(W, H, S, ox, oy) {
  const vis = [];
  for (const p of M.pts) {
    const x = ox + p.x * S, y = oy + p.y * S;
    if (x < -20 || x > W + 20 || y < -20 || y > H + 20) continue;
    vis.push([p, x, y]);
    if (vis.length >= 20000) break;
  }
  // points closer than CR px merge into a numbered bubble; clicking it zooms to them
  const CR = M.z >= 18 ? 0 : 15, cells = new Map(), cl = [];
  for (const v of vis) {
    let c = null;
    if (CR) {
      const gx = Math.floor(v[1] / CR), gy = Math.floor(v[2] / CR);
      for (let a = -1; a <= 1 && !c; a++) for (let b = -1; b <= 1 && !c; b++) {
        const arr = cells.get((gx + a) + ',' + (gy + b));
        if (arr) for (const k of arr) if (Math.abs(k.x - v[1]) < CR && Math.abs(k.y - v[2]) < CR) { c = k; break; }
      }
      if (!c) { c = { x: v[1], y: v[2], m: [] }; cl.push(c); const key = gx + ',' + gy; if (!cells.has(key)) cells.set(key, []); cells.get(key).push(c); }
    } else { c = { x: v[1], y: v[2], m: [] }; cl.push(c); }
    c.m.push(v);
  }
  M.cl = cl;
  let dots = '', bubbles = '', labs = '';
  const singles = cl.filter(c => c.m.length === 1);
  const placed = [];
  const free = (x0, y0, x1, y1) => !placed.some(b => x0 < b[2] && x1 > b[0] && y0 < b[3] && y1 > b[1]);
  cl.forEach((c, i) => {
    if (c.m.length > 1) {
      let sx = 0, sy = 0;
      for (const v of c.m) { sx += v[1]; sy += v[2]; }
      const x = sx / c.m.length, y = sy / c.m.length, n = c.m.length; c.cx = x; c.cy = y; const r = Math.min(20, 10 + Math.log2(n) * 1.8);
      const names = c.m.slice(0, 4).map(v => v[0].r.id || 'Line ' + v[0].r.line).join(', ') + (n > 4 ? ', …' : '');
      bubbles += `<g class="cl" data-cl="${i}"><circle class="ring" cx="${x.toFixed(1)}" cy="${y.toFixed(1)}" r="${(r + 3).toFixed(1)}"/><circle cx="${x.toFixed(1)}" cy="${y.toFixed(1)}" r="${r.toFixed(1)}"/><text x="${x.toFixed(1)}" y="${(y + 4).toFixed(1)}">${fmtN(n)}</text><title>${esc(fmtN(n) + ' points: ' + names + '\nClick to list them')}</title></g>`;
      placed.push([x - r, y - r, x + r, y + r]);
      return;
    }
    const [p, x, y] = c.m[0], name = p.r.id || 'Line ' + p.r.line;
    dots += `<circle class="pt${p.r.status === 'warn' ? ' warn' : ''}${p.r.line === LINK ? ' on' : ''}" data-line="${p.r.line}" cx="${x.toFixed(1)}" cy="${y.toFixed(1)}" r="4.5"><title>${esc(name + '\n' + dmsShort(p.lat, 'NS') + '   ' + dmsShort(p.lon, 'EW'))}</title></circle>`;
    placed.push([x - 5, y - 5, x + 5, y + 5]);
  });
  if (singles.length <= 80) for (const c of singles) {
    const [p, x, y] = c.m[0];
    if (!p.r.id) continue;
    const w = p.r.id.length * 6.3 + 2;
    for (const [lx, ly] of [[x + 8, y + 4], [x - 8 - w, y + 4], [x - w / 2, y - 9], [x - w / 2, y + 17]]) {
      if (lx < 2 || lx + w > W - 2 || ly < 12 || ly > H - 4 || !free(lx, ly - 10, lx + w, ly + 3)) continue;
      placed.push([lx, ly - 10, lx + w, ly + 3]);
      labs += `<text class="lb" x="${lx.toFixed(1)}" y="${ly.toFixed(1)}">${esc(p.r.id)}</text>`;
      break;
    }
  }
  const mpp = 40075016.686 * Math.cos(latOf(M.cy) * Math.PI / 180) / S;
  const target = 110 * mpp, p10 = 10 ** Math.floor(Math.log10(target));
  const nice = [5, 2, 1].map(f => f * p10).find(v => v <= target) || p10;
  const bw = nice / mpp, sx = 12, sy = H - (O.base === 'outline' ? 26 : 12);
  const sl = nice >= 1000 ? +(nice / 1000).toPrecision(3) + ' km' : nice >= 1 ? +nice.toPrecision(3) + ' m' : +(nice * 100).toPrecision(3) + ' cm';
  const bar = `<g class="scale"><path d="M${sx} ${sy - 4}V${sy}H${(sx + bw).toFixed(1)}V${sy - 4}"/><text x="${(sx + bw / 2).toFixed(1)}" y="${sy - 7}">${sl}</text></g>`;
  mTop.innerHTML = labs + bubbles + dots + bar;
}
function closeList() {
  const el = $('#mList');
  M.listView = ''; M.listCl = null;
  if (!el.hidden) { el.hidden = true; el.innerHTML = ''; }
}
function openCluster(i) {
  const c = M.cl && M.cl[i];
  if (!c) return;
  const el = $('#mList'), n = c.m.length, CAP = 200;
  const rows = c.m.map(v => v[0]).sort((a, b) => a.r.line - b.r.line);
  el.innerHTML = `<div class="mlist-h"><b>${fmtN(n)}</b> points here<span class="sp"></span><button class="btn" type="button" data-zoom title="Zoom the map in on these points">Zoom in</button>`
    + `<button class="ibtn" type="button" data-close title="Close (Esc)" aria-label="Close"><svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.75" stroke-linecap="round"><path d="M18 6 6 18M6 6l12 12"/></svg></button></div><div class="mlist-b">`
    + rows.slice(0, CAP).map(p => `<button type="button" data-line="${p.r.line}"${p.r.status === 'warn' ? ' class="warn"' : ''} title="Line ${p.r.line}. Click to select it in the input"><b>${esc(p.r.id || 'Line ' + p.r.line)}</b><span>${esc(dmsShort(p.lat, 'NS') + '  ' + dmsShort(p.lon, 'EW'))}</span></button>`).join('')
    + (n > CAP ? `<div class="rest">and ${fmtN(n - CAP)} more. Zoom in to separate them.</div>` : '') + '</div>';
  el.hidden = false;
  const W = mapEl.clientWidth, H = mapEl.clientHeight, w = el.offsetWidth, h = el.offsetHeight;
  let x = c.cx + 22;
  if (x + w > W - 8) x = c.cx - 22 - w;
  el.style.left = Math.max(8, Math.min(W - w - 8, x)) + 'px';
  el.style.top = Math.max(8, Math.min(H - h - 8, c.cy - 24)) + 'px';
  M.listView = M.vk; M.listCl = c;
}
function zoomToCluster(i) {
  const c = typeof i === 'object' ? i : M.cl && M.cl[i];
  if (!c) return;
  let x0 = 1, x1 = 0, y0 = 1, y1 = 0;
  for (const [p] of c.m) { x0 = Math.min(x0, p.x); x1 = Math.max(x1, p.x); y0 = Math.min(y0, p.y); y1 = Math.max(y1, p.y); }
  M.auto = false;
  frameBox(x0, y0, x1, y1, mapEl.clientWidth, mapEl.clientHeight, 19.5, M.z + 1);
  requestMap();
}
function drawMap() {
  M.raf = 0;
  const W = mapEl.clientWidth, H = mapEl.clientHeight;
  if (!W || !H) return;
  if (M.auto) fitMap(W, H);
  clampView(W, H);
  M.vk = [M.z, M.cx, M.cy, W, H, M.key].join('|');
  if (M.listView && M.listView !== M.vk) closeList();
  const S = 256 * 2 ** M.z, ox = W / 2 - M.cx * S, oy = H / 2 - M.cy * S;
  mLand.setAttribute('viewBox', `0 0 ${W} ${H}`);
  mTop.setAttribute('viewBox', `0 0 ${W} ${H}`);
  mapEl.classList.toggle('sat', O.base === 'satellite');
  drawLand(W, H, S, ox, oy);
  drawTiles(W, H, S, ox, oy);
  drawTop(W, H, S, ox, oy);
  document.querySelectorAll('#baseSeg button').forEach(b => b.setAttribute('aria-pressed', String(b.dataset.v === O.base)));
  $('#mAttr').textContent = (BASES[O.base] || BASES.outline).attr;
  let msg = '';
  if (M.loading && !M.world) msg = 'Loading the map…';
  else if (M.failed && O.base === 'outline') msg = 'The map outline could not be loaded.';
  else if (!M.pts.length) msg = R && R.info.shape === 'single' && inp.value.trim() ? 'The map needs latitude and longitude pairs. This list has one value per line.' : 'Converted points will be shown here.';
  else if (O.base !== 'outline' && M.bad && !M.ok) msg = 'Map images could not be loaded. Check the internet connection, or use Outline, which works offline.';
  $('#mMsg').hidden = !msg;
  $('#mMsg span').textContent = msg;
}
function zoomAt(clientX, clientY, dz) {
  const rc = mapEl.getBoundingClientRect(), W = rc.width, H = rc.height;
  const px = clientX - rc.left - W / 2, py = clientY - rc.top - H / 2;
  const S0 = 256 * 2 ** M.z, wx = M.cx + px / S0, wy = M.cy + py / S0;
  M.z = Math.max(zMin(W, H), Math.min(19.5, M.z + dz));
  M.auto = false;
  const S1 = 256 * 2 ** M.z;
  M.cx = wx - px / S1; M.cy = wy - py / S1;
  requestMap();
}
function mapRead(e) {
  const rc = mapEl.getBoundingClientRect(), S = 256 * 2 ** M.z;
  const x = M.cx + (e.clientX - rc.left - rc.width / 2) / S, y = M.cy + (e.clientY - rc.top - rc.height / 2) / S;
  $('#mRead').textContent = y > 0 && y < 1 ? dmsShort(latOf(y), 'NS') + '   ' + dmsShort(lonOf(Math.max(0, Math.min(1, x))), 'EW') : '';
}
const onCtl = e => e.target.closest('.mctl, .mtop, .mlist');
let mdrag = null;
mapEl.addEventListener('pointerdown', e => {
  if (e.button !== 0 || onCtl(e)) return;
  mdrag = { x: e.clientX, y: e.clientY, cx: M.cx, cy: M.cy, moved: false };
  mapEl.setPointerCapture(e.pointerId);
});
mapEl.addEventListener('pointermove', e => {
  if (!onCtl(e)) mapRead(e);
  if (!mdrag) return;
  const dx = e.clientX - mdrag.x, dy = e.clientY - mdrag.y;
  if (!mdrag.moved && Math.hypot(dx, dy) < 4) return;
  mdrag.moved = true; M.auto = false;
  mapEl.classList.add('drag');
  const S = 256 * 2 ** M.z;
  M.cx = mdrag.cx - dx / S; M.cy = mdrag.cy - dy / S;
  requestMap();
});
mapEl.addEventListener('pointerup', e => {
  if (!mdrag) return;
  const d = mdrag; mdrag = null;
  mapEl.classList.remove('drag');
  if (d.moved) return;
  const el = document.elementFromPoint(e.clientX, e.clientY);
  const cg = el && el.closest && el.closest('#mTop .cl');
  if (cg) { openCluster(+cg.dataset.cl); return; }
  closeList();
  const pt = el && el.closest && el.closest('#mTop .pt');
  if (pt && !$('#wherePane').classList.contains('full')) showLine(+pt.dataset.line);
});
mapEl.addEventListener('pointercancel', () => { mdrag = null; mapEl.classList.remove('drag'); });
mapEl.addEventListener('pointerleave', () => { if (!mdrag) $('#mRead').textContent = ''; });
mapEl.addEventListener('wheel', e => { if (e.target.closest('.mlist')) return; e.preventDefault(); zoomAt(e.clientX, e.clientY, -e.deltaY * (e.deltaMode ? 0.05 : 0.0022)); }, { passive: false });
mapEl.addEventListener('dblclick', e => { if (!onCtl(e) && !e.target.closest('.cl')) zoomAt(e.clientX, e.clientY, 1); });
mTop.addEventListener('mouseover', e => { const p = e.target.closest('.pt'); setHov(p ? p.dataset.line : 0); });
mTop.addEventListener('mouseleave', () => setHov(0));
const zoomMid = dz => { const rc = mapEl.getBoundingClientRect(); zoomAt(rc.left + (FR.l + rc.width - FR.r) / 2, rc.top + (FR.t + rc.height - FR.b) / 2, dz); };
$('#mZin').addEventListener('click', () => zoomMid(1));
$('#mZout').addEventListener('click', () => zoomMid(-1));
$('#mFit').addEventListener('click', () => { M.auto = true; requestMap(); });
$('#mWorld').addEventListener('click', () => { M.auto = false; M.z = -99; M.cx = 0.5; M.cy = 0.5; requestMap(); });
$('#baseSeg').addEventListener('click', e => {
  const b = e.target.closest('button');
  if (!b || b.dataset.v === O.base) return;
  O.base = b.dataset.v;
  requestMap(); saveSettings();
});
$('#mList').addEventListener('click', e => {
  if (e.target.closest('[data-close]')) { closeList(); return; }
  if (e.target.closest('[data-zoom]')) { const c = M.listCl; closeList(); zoomToCluster(c); return; }
  const b = e.target.closest('[data-line]');
  if (b) showLine(+b.dataset.line);
});
$('#mList').addEventListener('mouseover', e => { const b = e.target.closest('[data-line]'); setHov(b ? b.dataset.line : 0); });
$('#mList').addEventListener('mouseleave', () => setHov(0));
new ResizeObserver(() => requestMap()).observe(mapEl);
function setFull(on) {
  const p = $('#wherePane');
  if (on === p.classList.contains('full')) return;
  p.classList.toggle('full', on);
  $('#scrim').hidden = !on;
  const b = $('#expandBtn');
  b.setAttribute('aria-pressed', String(on));
  b.title = on ? 'Close the full screen map (Esc)' : 'Full screen map';
  b.setAttribute('aria-label', b.title);
  if (M.auto) requestMap();
}
$('#expandBtn').addEventListener('click', () => setFull(!$('#wherePane').classList.contains('full')));
$('#scrim').addEventListener('click', () => setFull(false));

/* ---------- jump to a line in the input ---------- */
function showLine(line) {
  const lines = inp.value.split('\n');
  let start = 0;
  for (let i = 0; i < line - 1 && i < lines.length; i++) start += lines[i].length + 1;
  const end = start + (lines[line - 1] || '').length;
  inp.focus();
  inp.setSelectionRange(start, end);
  inp.scrollTop = Math.max(0, (line - 3) * LH);
  setCaret(line); followOut();
}

/* ---------- files ---------- */
function decodeText(buf) {
  const b = new Uint8Array(buf);
  if (b[0] === 0xFF && b[1] === 0xFE) return new TextDecoder('utf-16le').decode(buf);
  if (b[0] === 0xFE && b[1] === 0xFF) return new TextDecoder('utf-16be').decode(buf);
  try { return new TextDecoder('utf-8', { fatal: true }).decode(buf).replace(/^﻿/, ''); }
  catch (e) { return new TextDecoder('windows-1252').decode(buf); }
}
async function loadFile(file, handle) {
  try {
    const name = file.name || 'file';
    const buf = await file.arrayBuffer();
    let text;
    if (/\.xls[xm]$/i.test(name)) {
      const j = await api('/api/xlsx', null, buf);
      text = j.text;
      if (j.sheets && j.sheets.length > 1) toast(`Read sheet “${j.sheet}” (the first of ${j.sheets.length})`);
    } else if (/\.xls$/i.test(name)) {
      toast('Old .xls files are not supported. Save it as .xlsx or CSV, or copy the cells and paste them here.', true); return;
    } else text = decodeText(buf);
    openHandle = handle || null;
    setInput(text, name);
    const c = R.info.counts;
    toast(`${name}: ${fmtN(c.ok + c.warn)} converted${c.err ? `, ${c.err} with errors` : ''}`);
  } catch (e) { toast('Could not read the file: ' + e.message, true); }
}
async function openFile() {
  if (window.showOpenFilePicker) {
    try {
      const [h] = await window.showOpenFilePicker({ id: 'dmsdd', types: [{ description: 'Coordinate files', accept: { 'text/plain': ['.txt', '.csv', '.tsv', '.dat', '.xyz', '.prn', '.asc'], 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet': ['.xlsx', '.xlsm'] } }] });
      return loadFile(await h.getFile(), h);
    } catch (e) { if (e.name === 'AbortError') return; }
  }
  $('#fileInp').click();
}
function baseName() { return (srcName ? srcName.replace(/\.[^.]+$/, '') : 'coordinates') + '_converted'; }
async function saveFile(data, name, desc, mime, ext) {
  if (window.showSaveFilePicker) {
    try {
      const opts = { suggestedName: name, id: 'dmsdd', types: [{ description: desc, accept: { [mime]: [ext] } }] };
      if (openHandle) opts.startIn = openHandle;
      const h = await window.showSaveFilePicker(opts);
      const w = await h.createWritable();
      await w.write(data); await w.close();
      toast('Saved ' + h.name);
      return;
    } catch (e) { if (e.name === 'AbortError') return; }
  }
  const a = document.createElement('a');
  a.href = URL.createObjectURL(new Blob([data], { type: mime }));
  a.download = name; document.body.appendChild(a); a.click(); a.remove();
  setTimeout(() => URL.revokeObjectURL(a.href), 4000);
  toast('Saved ' + name + ' to Downloads');
}
function needData() {
  if (!R || !T.lines.some(l => l.kind === 'row')) { toast('Nothing to save yet. Paste or open some coordinates first.', true); return false; }
  return true;
}
function needPairs() {
  if (!needData()) return false;
  if (!Engine.goodPairs(R).length) { toast(R.info.shape === 'single' ? 'Maps need latitude and longitude pairs. This list has one value per line.' : 'No converted points to export.', true); return false; }
  return true;
}

/* ---------- events ---------- */
inp.addEventListener('input', () => {
  if (isExample) isExample = false;
  SH.in.n = lineCount(inp.value); setDigits(SH.in); paintSoon();
  runSoon();
});
inp.addEventListener('paste', e => {
  const t = e.clipboardData && e.clipboardData.getData('text/plain');
  if (t == null) return;
  e.preventDefault();
  if (isExample || !inp.value.trim()) { setInput(t); }
  else { inp.setRangeText(t, inp.selectionStart, inp.selectionEnd, 'end'); isExample = false; run(); saveSettings(); }
  afterPaste(false);
});
document.addEventListener('paste', e => {
  const tg = e.target;
  if (tg === inp || (tg && (tg.tagName === 'INPUT' || tg.tagName === 'TEXTAREA' || tg.tagName === 'SELECT'))) return;
  const t = e.clipboardData && e.clipboardData.getData('text/plain');
  if (!t) return;
  e.preventDefault();
  setInput(t);
  afterPaste(true);
});
$('#pasteBtn').addEventListener('click', async () => {
  try {
    const t = await navigator.clipboard.readText();
    if (!t) { toast('The clipboard has no text', true); return; }
    setInput(t); afterPaste(true);
  } catch (e) { toast('Clipboard access was blocked. Press Ctrl+V instead.', true); }
});
$('#exBtn').addEventListener('click', () => { setInput(EXAMPLE, '', true); });
$('#clrBtn').addEventListener('click', () => { setInput(''); inp.focus(); });
$('#openBtn').addEventListener('click', openFile);
$('#fileInp').addEventListener('change', e => { const f = e.target.files[0]; if (f) loadFile(f, null); e.target.value = ''; });
$('#copyBtn').addEventListener('click', async () => {
  if (!out.value) { toast('Nothing to copy yet', true); return; }
  const ok = await copyText(out.value);
  toast(ok ? 'Output copied' : 'Copy was blocked. Use Save CSV instead.', !ok);
});
$('#fmtSeg').addEventListener('click', e => { const b = e.target.closest('button'); if (!b) return; O.format = b.dataset.v; run(); saveSettings(); });
const bind = (sel, key, conv) => $(sel).addEventListener('change', e => { O[key] = conv ? conv(e.target) : e.target.value; run(); saveSettings(); });
bind('#oDd', 'ddDp'); bind('#oSec', 'secDp'); bind('#oMin', 'minDp'); bind('#oStyle', 'style'); bind('#oOrder', 'order');
bind('#oDelim', 'delim'); bind('#oHead', 'header'); bind('#iDec', 'decimal'); bind('#iId', 'idMode');
bind('#oId', 'id', t => t.checked); bind('#oSrc', 'source', t => t.checked); bind('#oExtra', 'extras', t => t.checked);
$('#autoCopy').addEventListener('change', e => { O.autoCopy = e.target.checked; saveSettings(); });
$('#saveCsvBtn').addEventListener('click', () => { $('#moreMenu').open = false; if (needData()) saveFile(Engine.toCSV(T), baseName() + '.csv', 'CSV for Excel', 'text/csv', '.csv'); });
$('#saveKmlBtn').addEventListener('click', () => { $('#moreMenu').open = false; if (needPairs()) saveFile(Engine.toKML(R, O, baseName()), baseName() + '.kml', 'KML for Google Earth', 'application/vnd.google-earth.kml+xml', '.kml'); });
$('#saveGeoBtn').addEventListener('click', () => { $('#moreMenu').open = false; if (needPairs()) saveFile(Engine.toGeoJSON(R, O), baseName() + '.geojson', 'GeoJSON', 'application/geo+json', '.geojson'); });
$('#saveTxtBtn').addEventListener('click', () => { $('#moreMenu').open = false; if (needData()) saveFile(out.value + '\r\n', baseName() + '.txt', 'Text', 'text/plain', '.txt'); });
$('#copyPairsBtn').addEventListener('click', async () => {
  $('#moreMenu').open = false; if (!needPairs()) return;
  const dp = Engine.resolveDp(R, O);
  const t = Engine.goodPairs(R).map(r => Engine.ddStr(r.lat.v, dp.DD) + ', ' + Engine.ddStr(r.lon.v, dp.DD)).join('\n');
  toast(await copyText(t) ? 'Copied “lat, lon” list' : 'Copy was blocked', false);
});
$('#copyKmlBtn').addEventListener('click', async () => { $('#moreMenu').open = false; if (needPairs()) toast(await copyText(Engine.toKML(R, O, baseName())) ? 'KML copied. In Google Earth Pro press Ctrl+V' : 'Copy was blocked'); });
$('#copyWktBtn').addEventListener('click', async () => {
  $('#moreMenu').open = false; if (!needPairs()) return;
  const dp = Engine.resolveDp(R, O);
  const t = Engine.goodPairs(R).map(r => `POINT (${Engine.ddStr(r.lon.v, dp.DD)} ${Engine.ddStr(r.lat.v, dp.DD)})`).join('\n');
  toast(await copyText(t) ? 'WKT copied (lon lat order)' : 'Copy was blocked');
});
document.addEventListener('click', e => {
  document.querySelectorAll('details.more').forEach(d => { if (!d.contains(e.target)) d.open = false; });
});
$('#stats').addEventListener('click', e => { const b = e.target.closest('[data-jump]'); if (b) jumpIssue(b.dataset.jump); });
$('#insp').addEventListener('click', async e => {
  const cb = e.target.closest('[data-copy]');
  if (cb) toast(await copyText(cb.dataset.copy) ? 'Copied ' + cb.dataset.copy : 'Copy was blocked');
});
/* ---------- swap: read a list without N/S/E/W in the other order. Lasts until the next list ---------- */
function renderSwap() {
  const b = $('#swapBtn'), on = O.inOrder === 'latlon' || O.inOrder === 'lonlat';
  if (!on) O.inOrder = 'auto';
  b.setAttribute('aria-pressed', String(on));
  b.title = on ? `Reading ${O.inOrder === 'lonlat' ? 'longitude' : 'latitude'} first. Click to go back to automatic` : 'Latitude and longitude the wrong way round? Read this list in the other order';
}
$('#swapBtn').addEventListener('click', () => {
  if (O.inOrder !== 'auto') { O.inOrder = 'auto'; run(); saveSettings(); toast('Order: automatic again'); return; }
  const bare = R && !R.info.columnMode && R.info.shape === 'pair' && R.rows.some(r => r.coords && r.coords.length === 2 && !r.coords[0].axis && !r.coords[1].axis);
  if (!bare) { toast(inp.value.trim() ? 'Nothing to swap: N/S/E/W letters or Lat / Lon column names already decide the order in this list.' : 'Nothing to swap yet', true); return; }
  O.inOrder = R.info.order === 'lonlat' ? 'latlon' : 'lonlat';
  run(); saveSettings();
  toast(O.inOrder === 'lonlat' ? 'Swapped: reading longitude, latitude' : 'Swapped: reading latitude, longitude');
});

/* ---------- info dialog ---------- */
const helpDlg = $('#help');
$('#helpBtn').addEventListener('click', () => { renderMath(); helpDlg.showModal(); helpDlg.querySelector('.help-body').scrollTop = 0; });
$('#helpClose').addEventListener('click', () => helpDlg.close());
helpDlg.addEventListener('click', e => { if (e.target === helpDlg) helpDlg.close(); });
// the conversion worked through with the numbers of the line you are on (or the first converted line)
function renderMath() {
  const el = $('#mathEx');
  const good = r => (r.status === 'ok' || r.status === 'warn') && (r.lat || r.single);
  const r = R && (R.rows.find(x => x.line === LINK && good(x)) || R.rows.find(good));
  if (!r) { el.innerHTML = '<div class="k">Paste a coordinate and its own numbers are worked through here.</div>'; return; }
  const c = r.lat || r.single, v = c.v, dp = Engine.resolveDp(R, O), axis = c.axisFinal;
  const abs = { neg: false, num: v.num, den: v.den };
  const trim = s => s.includes('.') ? s.replace(/0+$/, '').replace(/\.$/, '') : s;
  const lead = s => s.replace(/^0+(?=\d)/, '');
  const hemi = axis === 'lat' ? (v.neg ? 'S' : 'N') : axis === 'lon' ? (v.neg ? 'W' : 'E') : '';
  const row = (t, cls) => `<div${cls ? ' class="' + cls + '"' : ''}>${esc(t)}</div>`;
  const L = [`<div class="k">Worked example, line ${r.line}${r.id ? ' · ' + esc(r.id) : ''}${r.lat ? ', latitude' : ''}: <b>${esc(c.src)}</b></div>`];
  if (c.kind === 'DD') {
    const n = c.dec, m = Engine.ddmParts(abs, n), s = Engine.dmsParts(abs, n);
    const fracD = trim(Engine.ddStr({ neg: false, num: v.num - BigInt(m.d) * v.den, den: v.den }, n));
    const fracM = trim('0.' + (m.m.split('.')[1] || '0')), M = lead(s.m), S = trim(lead(s.s));
    L.push(row(`|DD| = ${trim(Engine.ddStr(abs, n))}`));
    L.push(row(`D = ${m.d}`));
    L.push(row(`M = ${fracD} × 60 = ${trim(lead(m.m))}  →  ${M}`));
    L.push(row(`S = ${fracM} × 60 = ${S}`));
    L.push(row(`${m.d}° ${M}' ${S}"${hemi ? ' ' + hemi : v.neg ? '  (negative)' : ''}`, 'res'));
    L.push(`<div class="k">Rounded once, to ${dp.DMS} decimals of a second: <b>${esc(Engine.fmtDMS(v, axis, dp.DMS, O.style))}</b></div>`);
  } else {
    const p = c.parts.map(lead), show = Math.max(dp.DD, 6);
    const t1 = Engine.ddStr(Engine.makeValue(['0', p[1]], false), show);
    const t2 = p[2] === undefined ? '' : Engine.ddStr(Engine.makeValue(['0', '0', p[2]], false), show);
    L.push(row(`DD = ${p[0]} + ${p[1]} ÷ 60${t2 ? ` + ${p[2]} ÷ 3600` : ''}`));
    L.push(row(`   = ${p[0]} + ${t1}${t2 ? ' + ' + t2 : ''}`));
    L.push(row(`   = ${v.neg ? '−' : ''}${Engine.ddStr(abs, show)}${v.neg ? `   (${hemi || 'minus sign'}: negative)` : ''}`, 'res'));
    L.push(`<div class="k">The parts are rounded here for display. The result is computed exactly and rounded once, to ${dp.DD} decimals: <b>${esc(Engine.ddStr(v, dp.DD))}</b></div>`);
  }
  el.innerHTML = L.join('');
}

/* ---------- theme: one button steps through Auto, Light, Dark ---------- */
const TH_SVG = '<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.75" stroke-linecap="round" stroke-linejoin="round">';
const THEMES = {
  auto: ['Auto (follows Windows)', TH_SVG + '<circle cx="12" cy="12" r="8.5"/><path d="M12 3.5a8.5 8.5 0 0 1 0 17z" fill="currentColor"/></svg>'],
  light: ['Light', TH_SVG + '<circle cx="12" cy="12" r="4"/><path d="M12 2.5V5M12 19v2.5M2.5 12H5M19 12h2.5M5.3 5.3l1.8 1.8M16.9 16.9l1.8 1.8M5.3 18.7l1.8-1.8M16.9 7.1l1.8-1.8"/></svg>'],
  dark: ['Dark', TH_SVG + '<path d="M20 14.5A8.5 8.5 0 0 1 9.5 4a8.5 8.5 0 1 0 10.5 10.5z"/></svg>'],
};
const nextTheme = () => { const k = Object.keys(THEMES); return k[(k.indexOf(O.theme) + 1) % k.length]; };
function applyTheme() {
  if (!THEMES[O.theme]) O.theme = 'auto';
  if (O.theme === 'auto') document.documentElement.removeAttribute('data-theme'); else document.documentElement.setAttribute('data-theme', O.theme);
  const b = $('#themeBtn');
  b.innerHTML = THEMES[O.theme][1];
  b.title = `Theme: ${THEMES[O.theme][0]}. Click for ${THEMES[nextTheme()][0]}`;
  b.setAttribute('aria-label', b.title);
}
$('#themeBtn').addEventListener('click', () => { O.theme = nextTheme(); applyTheme(); toast('Theme: ' + THEMES[O.theme][0]); saveSettings(); });
document.addEventListener('keydown', e => {
  if (e.key === 'Escape') {
    const open = document.querySelector('details.more[open]');
    if (open) { open.open = false; return; }
    if (!$('#mList').hidden) { closeList(); return; }
    if ($('#wherePane').classList.contains('full')) { setFull(false); return; }
  }
  if (!e.ctrlKey) return;
  const k = e.key.toLowerCase();
  if (k === 'o') { e.preventDefault(); openFile(); }
  else if (k === 's') { e.preventDefault(); $('#saveCsvBtn').click(); }
  else if (k === 'c' && e.shiftKey) { e.preventDefault(); $('#copyBtn').click(); }
});
// drag and drop
let dragN = 0;
document.addEventListener('dragenter', e => { if ([...(e.dataTransfer.types || [])].includes('Files')) { dragN++; $('#drop').hidden = false; } });
document.addEventListener('dragleave', () => { dragN = Math.max(0, dragN - 1); if (!dragN) $('#drop').hidden = true; });
document.addEventListener('dragover', e => e.preventDefault());
document.addEventListener('drop', async e => {
  e.preventDefault(); dragN = 0; $('#drop').hidden = true;
  const f = e.dataTransfer.files && e.dataTransfer.files[0];
  if (!f) { const t = e.dataTransfer.getData('text/plain'); if (t) { setInput(t); afterPaste(true); } return; }
  let h = null;
  try { const it = e.dataTransfer.items && e.dataTransfer.items[0]; if (it && it.getAsFileSystemHandle) h = await it.getAsFileSystemHandle(); } catch (err) {}
  loadFile(f, h);
});

/* ---------- window lifecycle ---------- */
const PAGE_ID = Math.random().toString(36).slice(2);
const winInfo = () => ({ w: window.outerWidth, h: window.outerHeight, x: window.screenX, y: window.screenY });
let winTimer;
window.addEventListener('resize', () => {
  clearTimeout(winTimer); winTimer = setTimeout(() => api('/api/window', winInfo()).catch(() => {}), 800);
  paintSoon();
});
const sheetRO = new ResizeObserver(() => paintSoon());
sheetRO.observe(inp); sheetRO.observe(grid);
window.addEventListener('pagehide', () => {
  const w = winInfo();
  try { navigator.sendBeacon(`/api/bye?t=${TOKEN}&page=${PAGE_ID}&w=${w.w}&h=${w.h}&x=${w.x}&y=${w.y}`); } catch (e) {}
});
setInterval(() => api('/api/ping', { page: PAGE_ID }).catch(() => {}), 30000);

/* ---------- start ---------- */
function syncControls() {
  $('#oStyle').value = O.style; $('#oOrder').value = O.order; $('#oDelim').value = O.delim === '\t' ? '\\t' : O.delim; $('#oHead').value = O.header;
  $('#oId').checked = O.id; $('#oSrc').checked = O.source; $('#oExtra').checked = O.extras !== false;
  $('#iDec').value = O.decimal; $('#iId').value = O.idMode; $('#autoCopy').checked = O.autoCopy;
  if (!BASES[O.base]) O.base = 'outline';
}
(async function start() {
  let init = {};
  try { init = await api('/api/init', { page: PAGE_ID }); } catch (e) {}
  O = Object.assign({}, DEFAULTS, (init.settings && init.settings.opts) || {});
  applyTheme(); syncControls();
  if (init.file) {
    if (init.file.error) { toast(init.file.error, true); setInput(''); }
    else { setInput(init.file.text, init.file.name); toast(`${init.file.name}: ${fmtN(R.info.counts.ok + R.info.counts.warn)} converted`); }
  } else if (init.settings && init.settings.input) setInput(init.settings.input, '', false, true);
  else if (!init.settings || !init.settings.seen) setInput(EXAMPLE, '', true);
  else setInput('');
  inp.focus();
})();
</script>
</body>
</html>
'''

# Outfit (Latin subset, weight axis kept) and Geist Mono (SIL Open Font License), embedded so the app works offline.
FONTS = {
    'outfit.woff': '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',
    'geistmono.woff2': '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',
}

# Country outlines for the map view: Natural Earth 1:50m (public domain) via world-atlas 2.0.2
# (ISC licence, Mike Bostock), simplified to about 1.3 km. zlib-compressed JSON, base64.
WORLD = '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'


if __name__ == '__main__':
    try:
        main()
    except Exception:
        message = traceback.format_exc()
        try:
            import ctypes
            ctypes.windll.user32.MessageBoxW(0, message, APP, 0x10)
        except Exception:
            print(message, file=sys.stderr)
