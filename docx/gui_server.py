#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""docx-review 本地网页版：拖文件 → 检查 → 看报告（不联网、不上传云端）

启动：
  python gui_server.py                 # 默认 http://127.0.0.1:8765
  python gui_server.py --port 9000 --no-browser
"""
import argparse
import json
import io
import os
import sys
import tempfile
import threading
import webbrowser
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)
import check_docx as CD

def _force_utf8_stdio():
    """Windows 上 stdout 默认是 cp1252/cp936，打印中文会崩，这里强制 UTF-8。"""
    for name in ("stdout", "stderr"):
        stream = getattr(sys, name, None)
        if stream is None:
            continue
        try:
            stream.reconfigure(encoding="utf-8", errors="replace")
            continue
        except Exception:
            pass
        try:
            setattr(sys, name, io.TextIOWrapper(
                stream.buffer, encoding="utf-8", errors="replace", line_buffering=True))
        except Exception:
            pass


_force_utf8_stdio()



def load_page():
    path = os.path.join(HERE, 'web', 'index.html')
    with open(path, encoding='utf-8') as fh:
        return fh.read()


PAGE = load_page()


def parse_multipart(body, content_type):
    """极简 multipart 解析：返回 {字段名: 字节}。"""
    if 'boundary=' not in content_type:
        return {}
    boundary = content_type.split('boundary=', 1)[1].strip().strip('"').encode()
    fields = {}
    for part in body.split(b'--' + boundary):
        if b'Content-Disposition' not in part:
            continue
        head, _, data = part.partition(b'\r\n\r\n')
        header = head.decode('utf-8', 'ignore')
        name = ''
        for token in header.replace(';', '; ').split(';'):
            token = token.strip()
            if token.startswith('name='):
                name = token[5:].strip('"')
        if name:
            fields[name] = data.rstrip(b'\r\n-')
    return fields


class Handler(BaseHTTPRequestHandler):
    def log_message(self, fmt, *args):
        pass

    def _send(self, code, body, ctype='text/html; charset=utf-8'):
        if isinstance(body, str):
            body = body.encode('utf-8')
        self.send_response(code)
        self.send_header('Content-Type', ctype)
        self.send_header('Content-Length', str(len(body)))
        self.end_headers()
        self.wfile.write(body)

    def do_GET(self):
        if self.path in ('/', '/index.html'):
            self._send(200, PAGE)
        elif self.path == '/health':
            self._send(200, json.dumps({'ok': True}), 'application/json')
        else:
            self._send(404, 'not found')

    def do_POST(self):
        if self.path != '/check':
            self._send(404, 'not found')
            return
        length = int(self.headers.get('Content-Length') or 0)
        body = self.rfile.read(length)
        fields = parse_multipart(body, self.headers.get('Content-Type', ''))
        blob = fields.get('file')
        if not blob:
            self._send(200, json.dumps({'error': '没有收到文件'}, ensure_ascii=False),
                       'application/json')
            return
        locate = fields.get('locate', b'1') in (b'1', b'true')
        tmpdir = tempfile.mkdtemp(prefix='docx-review-gui-')
        path = os.path.join(tmpdir, 'upload.docx')
        with open(path, 'wb') as fh:
            fh.write(blob)
        try:
            rep = CD.review(path, [], locate=locate)
            rep['name'] = '上传的文档'
            self._send(200, json.dumps(rep, ensure_ascii=False), 'application/json')
        except Exception as e:
            self._send(200, json.dumps({'error': '%s' % e}, ensure_ascii=False),
                       'application/json')
        finally:
            try:
                os.remove(path)
                os.rmdir(tmpdir)
            except OSError:
                pass


def main():
    ap = argparse.ArgumentParser(description='docx-review 本地网页版')
    ap.add_argument('--port', type=int, default=8765)
    ap.add_argument('--host', default='127.0.0.1')
    ap.add_argument('--no-browser', action='store_true')
    args = ap.parse_args()
    srv = ThreadingHTTPServer((args.host, args.port), Handler)
    url = 'http://%s:%d' % (args.host, args.port)
    print('docx-review 网页版已启动：%s' % url)
    if not args.no_browser:
        threading.Timer(0.8, lambda: webbrowser.open(url)).start()
    try:
        srv.serve_forever()
    except KeyboardInterrupt:
        print('已退出')


if __name__ == '__main__':
    main()
