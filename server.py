"""DBS Bank and PhillipCapital 3-in-1 demo, version 4: local server with a live Excel log.

Run:  python server.py        then open http://localhost:8773
The workbook is data/PhillipCapital_DBS_3in1_Demo_V4_Log.xlsx. It is written within about a second of every event.

Online hosting (optional): set HOST=0.0.0.0, DEMO_PASS and ADMIN_PASS. The server does not start on a public
address without both passwords. Visitors sign in as "demo". "admin" can also see and download the full log.
"""
import base64
import hmac
import json
import os
import shutil
import sys
import threading
import time
import webbrowser
from datetime import datetime
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
from urllib.parse import parse_qs, urlparse

BASE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, os.path.join(BASE, 'vendor', 'libs.zip'))
sys.path.insert(0, os.path.join(BASE, 'app'))
from exceldb import ExcelDB  # noqa: E402
from schema import REFERENCE, SCHEMA, seed  # noqa: E402

HOST = os.environ.get('HOST', '127.0.0.1')
PORT = int(os.environ.get('PORT') or os.environ.get('DEMO_PORT') or 8773)
PUBLIC = HOST not in ('127.0.0.1', 'localhost')
PASS, ADMIN = os.environ.get('DEMO_PASS', ''), os.environ.get('ADMIN_PASS', '')
DATA = os.path.join(BASE, 'data')
FILE = 'PhillipCapital_DBS_3in1_Demo_V4_Log.xlsx'
XLSX = os.path.join(DATA, FILE)
MAX_ROWS = 20000                    # per sheet; protects the workbook if a link is misused
TYPES = {'.html': 'text/html; charset=utf-8', '.js': 'application/javascript; charset=utf-8', '.css': 'text/css; charset=utf-8', '.woff2': 'font/woff2'}
os.makedirs(os.path.join(DATA, 'backups'), exist_ok=True)
db = ExcelDB(XLSX, SCHEMA, os.path.join(DATA, 'journal.jsonl'))
COLS = {n: c for n, c in SCHEMA}


def fresh():
    db.tables = db._empty_tables()
    for name, rows in seed().items():
        db.tables[name]['rows'] = [{c: r.get(c, '') for c in COLS[name]} for r in rows]
    db.pending = [{'op': 'replace_all', 't': n, 'rows': [dict(r) for r in db.tables[n]['rows']]} for n in COLS]
    db.dirty = True
    db.sync_once()


def backup():
    dst = os.path.join(DATA, 'backups', 'Log_' + datetime.now().strftime('%Y%m%d_%H%M%S') + '.xlsx')
    shutil.copy2(XLSX, dst)
    return os.path.basename(dst)


def boot():
    if os.path.exists(XLSX):
        try:
            db.load()
            for name, rows in seed().items():
                db.tables[name]['rows'] = rows
            return
        except Exception as e:
            print('The log file could not be read (' + str(e) + '). A copy is kept and a new one is created.')
            backup()
    fresh()


def clean(v):
    """Plain values only. Text that Excel would treat as a formula is kept as text."""
    if isinstance(v, bool) or v is None:
        return '' if v is None else str(v)
    if isinstance(v, (int, float)):
        return v
    v = ''.join(c for c in str(v)[:4000] if c >= ' ' or c == '\n')
    return "'" + v if v[:1] in ('=', '+', '@') or (v[:1] == '-' and not v[1:2].isdigit()) else v


def log(rows):
    n = 0
    for x in rows[:200]:
        t, row = x.get('t'), x.get('row')
        if t not in COLS or t in REFERENCE or not isinstance(row, dict) or len(db.rows(t)) >= MAX_ROWS:
            continue
        db.insert(t, {c: clean(row.get(c)) for c in COLS[t]})
        n += 1
    return n


class Handler(BaseHTTPRequestHandler):
    protocol_version = 'HTTP/1.1'
    server_version = 'Demo'

    def log_message(self, *a):
        pass

    def send(self, code, body, ctype='application/json', extra=()):
        if not isinstance(body, bytes):
            body = json.dumps(body, default=str).encode('utf-8')
        self.send_response(code)
        for k, v in (('Content-Type', ctype), ('Content-Length', str(len(body))), ('Cache-Control', 'no-store'), ('X-Robots-Tag', 'noindex, nofollow'),
                     ('X-Content-Type-Options', 'nosniff'), ('X-Frame-Options', 'DENY'), ('Referrer-Policy', 'no-referrer'), *extra):
            self.send_header(k, v)
        self.end_headers()
        if self.command != 'HEAD':
            self.wfile.write(body)

    def user(self):
        """'full' sees the whole log; 'visitor' sees only the own visit; None must sign in."""
        relayed = any(self.headers.get(h) for h in ('Cf-Connecting-Ip', 'Cf-Ray', 'X-Forwarded-For'))
        if not PUBLIC:
            return 'visitor' if relayed or self.client_address[0] not in ('127.0.0.1', '::1') else 'full'
        try:
            name, pw = base64.b64decode(self.headers.get('Authorization', '')[6:]).decode('utf-8').split(':', 1)
        except Exception:
            return None
        if name == 'admin' and hmac.compare_digest(pw.encode(), ADMIN.encode()):
            return 'full'
        return 'visitor' if name == 'demo' and hmac.compare_digest(pw.encode(), PASS.encode()) else None

    def handle_any(self):
        u = urlparse(self.path)
        p, q = u.path, parse_qs(u.query)
        if p == '/health':
            return self.send(200, {'ok': True})
        who = self.user()
        if not who:
            time.sleep(0.4)
            return self.send(401, b'Sign in to see the demo.', 'text/plain', (('WWW-Authenticate', 'Basic realm="Demo"'),))
        if self.command == 'POST':
            n = int(self.headers.get('Content-Length') or 0)
            if n > 600000 or 'application/json' not in self.headers.get('Content-Type', ''):
                self.close_connection = True
                return self.send(413, {'ok': False})
            try:
                body = json.loads(self.rfile.read(n) or b'{}')
            except ValueError:
                return self.send(400, {'ok': False})
            if p == '/api/log' and isinstance(body.get('rows'), list):
                with db.lock:
                    return self.send(200, {'ok': True, 'saved': log([r for r in body['rows'] if isinstance(r, dict)])})
            if p == '/api/reset' and who == 'full':
                with db.lock:
                    db.sync_once()
                    name = backup()
                    fresh()
                return self.send(200, {'ok': True, 'message': 'New log started. The old log is in data\\backups\\' + name + '.'})
            return self.send(404, {'ok': False})
        if p == '/api/meta':
            return self.send(200, {'full': who == 'full', 'file': FILE, 'sync': db.sync_info() if who == 'full' else None})
        if p == '/api/rows':
            t, s = q.get('name', [''])[0], q.get('session', [''])[0]
            if t not in COLS or (who != 'full' and (not s or t in REFERENCE)):
                return self.send(404, {'ok': False})
            with db.lock:
                rows = [r for r in db.rows(t) if not s or r.get('Session_ID') == s]
                return self.send(200, {'cols': db.tables[t]['cols'], 'rows': rows[-300:][::-1], 'total': len(rows), 'sync': db.sync_info() if who == 'full' else None})
        if p == '/download/excel' and who == 'full':
            db.sync_once()
            with open(XLSX, 'rb') as f:
                return self.send(200, f.read(), 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet', (('Content-Disposition', 'attachment; filename="' + FILE + '"'),))
        rel = 'index.html' if p in ('/', '/index.html') else p.lstrip('/')
        f = os.path.realpath(os.path.join(BASE, rel))
        if (rel == 'index.html' or f.startswith(os.path.realpath(os.path.join(BASE, 'assets')) + os.sep)) and os.path.isfile(f):
            with open(f, 'rb') as fh:
                return self.send(200, fh.read(), TYPES.get(os.path.splitext(f)[1], 'application/octet-stream'))
        return self.send(404, b'Not found', 'text/plain')

    do_GET = do_POST = do_HEAD = handle_any


def main():
    if PUBLIC and (len(PASS) < 8 or len(ADMIN) < 8 or PASS == ADMIN):
        sys.exit('Set DEMO_PASS and ADMIN_PASS (two different passwords, 8 characters or more) before opening the demo to other computers.')
    boot()
    threading.Thread(target=db.run_forever, daemon=True).start()
    try:
        srv = ThreadingHTTPServer((HOST, PORT), Handler)
    except OSError:
        sys.exit(f'Port {PORT} is already in use. The demo may already be open at http://localhost:{PORT}')
    url = f'http://localhost:{PORT}'
    print('=' * 70 + f'\n DBS Bank 3-in-1 demo, Version 4, is running\n Open:      {url}\n Excel log: {XLSX}\n Keep this window open. Press Ctrl+C to stop.\n' + '=' * 70, flush=True)
    if not PUBLIC and os.environ.get('DEMO_NO_BROWSER') != '1':
        threading.Timer(1.0, lambda: webbrowser.open(url)).start()
    try:
        srv.serve_forever()
    except KeyboardInterrupt:
        pass
    finally:
        db.sync_once()


if __name__ == '__main__':
    main()
