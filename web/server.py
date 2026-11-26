#!/usr/bin/env python3
"""Small, dependency-free HTTP server around the Python workbook generator."""
from argparse import ArgumentParser
from collections import OrderedDict
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
from pathlib import Path
from threading import Lock, BoundedSemaphore
from urllib.parse import urlparse
import json
import mimetypes
import secrets
import time

from architect import generate_workbook, DEFAULT_CONFIG
from architect.random_structure import random_structure

ROOT = Path(__file__).resolve().parent
STATIC = ROOT / 'static'
FILES = OrderedDict()
LOCK = Lock()
GENERATING = BoundedSemaphore(2)
MAX_FILES = 12
TTL = 3600


class Handler(BaseHTTPRequestHandler):
    def reply(self, status, data, content_type='application/json', filename=None):
        if isinstance(data, dict): data = json.dumps(data).encode()
        self.send_response(status)
        self.send_header('Content-Type', content_type)
        self.send_header('Content-Length', str(len(data)))
        self.send_header('X-Content-Type-Options', 'nosniff')
        self.send_header('Cache-Control', 'no-store')
        self.send_header('Referrer-Policy', 'same-origin')
        if filename: self.send_header('Content-Disposition', f'attachment; filename="{filename}"')
        self.end_headers()
        self.wfile.write(data)

    def do_GET(self):
        path = urlparse(self.path).path
        if path == '/api/randomize':
            return self.reply(200, random_structure())
        if path == '/api/config':
            return self.reply(200, DEFAULT_CONFIG)
        if path.startswith('/download/'):
            parts = path.split('/')
            if len(parts) != 4 or parts[3] not in ('architect.xlsx','forward.py'):
                return self.reply(404, {'error':'File not found.'})
            with LOCK:
                item = FILES.get(parts[2])
            if not item or time.monotonic() - item['created'] > TTL:
                return self.reply(404, {'error':'This download expired. Generate the workbook again.'})
            is_xlsx = parts[3].endswith('.xlsx')
            return self.reply(200, item['xlsx'] if is_xlsx else item['code'].encode(),
                              'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' if is_xlsx else 'text/x-python; charset=utf-8',
                              'The-Architect-Forward.xlsx' if is_xlsx else 'forward.py')
        file = STATIC / ('index.html' if path == '/' else path.lstrip('/'))
        file = file.resolve()
        if not file.is_relative_to(STATIC) or not file.is_file():
            return self.reply(404, {'error':'Page not found.'})
        return self.reply(200, file.read_bytes(), mimetypes.guess_type(file.name)[0] or 'application/octet-stream')

    def do_POST(self):
        if urlparse(self.path).path != '/api/generate':
            return self.reply(404, {'error':'Page not found.'})
        try:
            length = int(self.headers.get('Content-Length','0'))
            if not 1 <= length <= 32768:
                return self.reply(413, {'error':'Configuration is too large.'})
            config = json.loads(self.rfile.read(length))
            if not GENERATING.acquire(blocking=False):
                return self.reply(429, {'error':'The generator is busy. Please try again shortly.'})
            try:
                xlsx, code, meta = generate_workbook(config)
            finally:
                GENERATING.release()
            token = secrets.token_urlsafe(18)
            with LOCK:
                now = time.monotonic()
                for key in [key for key,item in FILES.items() if now-item['created']>TTL]: FILES.pop(key)
                FILES[token] = {'created':now,'xlsx':xlsx,'code':code}
                while len(FILES)>MAX_FILES: FILES.popitem(last=False)
            return self.reply(200, {'workbook':f'/download/{token}/architect.xlsx', 'code':f'/download/{token}/forward.py',
                                    'layers':len(meta['config']['layers']), 'bytes':len(xlsx)})
        except (ValueError, TypeError, KeyError, OverflowError) as error:
            return self.reply(400, {'error':str(error)})
        except Exception:
            import traceback
            traceback.print_exc()
            return self.reply(500, {'error':'The workbook could not be generated. Please try again.'})


def main():
    parser=ArgumentParser(description='The Architect — Python forward-pass generator')
    parser.add_argument('--host',default='127.0.0.1')
    parser.add_argument('--port',type=int,default=8030)
    args=parser.parse_args()
    server=ThreadingHTTPServer((args.host,args.port),Handler)
    print(f'The Architect: http://{args.host}:{args.port}',flush=True)
    try: server.serve_forever()
    except KeyboardInterrupt: pass
    finally: server.server_close()


if __name__ == '__main__': main()
