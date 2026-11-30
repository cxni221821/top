#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""portal_server.py — 评测报告生成平台后端
功能：
  GET  /                      → 门户页 portal.html
  GET  /report_template.html  → 模板页（?data=xx.json 用）
  GET  /reports/<file>        → 生成的报告
  POST /api/upload            → 上传本地 xlsx/csv 并生成报告
  POST /api/generate          → 服务器路径直接生成
  GET  /api/reports           → 历史报告列表
  POST /api/delete            → 删除报告
依赖：仅 Python 标准库 + gen_report.py（同目录）
启动：python3 portal_server.py [端口，默认 8378]
"""
import json
import os
import re
import sys
import shutil
import datetime
import zipfile
from http.server import HTTPServer, SimpleHTTPRequestHandler
from urllib.parse import unquote

BASE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, BASE)
import gen_report  # noqa: E402

OUT_DIR = os.path.join(BASE, 'reports')
INDEX = os.path.join(OUT_DIR, 'index.json')
os.makedirs(OUT_DIR, exist_ok=True)

ALLOWED_LAN_DIRS = ['/data', '/home/ubuntu', '/tmp', '/mnt', '/media']  # 服务器路径白名单


def load_index():
    if os.path.exists(INDEX):
        with open(INDEX, encoding='utf-8') as f:
            return json.load(f)
    return []


def save_index(idx):
    with open(INDEX, 'w', encoding='utf-8') as f:
        json.dump(idx, f, ensure_ascii=False, indent=1)


def safe_name(s):
    s = re.sub(r'[\\/:*?"<>|\s]+', '_', s).strip('._')
    return s[:60] or 'report'


def make_report(src_path, title, rid, theme, origin_name=None):
    gen_report.backup_version('before-generate ' + (title or ''))
    stamp = datetime.datetime.now().strftime('%Y%m%d_%H%M%S')
    fname = f'{safe_name(title)}_{stamp}.html'
    out_html = os.path.join(OUT_DIR, fname)
    payload = gen_report.build(src_path, out_html, title, rid, theme, src_name=origin_name or src_path)
    rec = {
        'title': title,
        'rid': rid,
        'date': datetime.datetime.now().strftime('%Y-%m-%d %H:%M'),
        'file': fname,
        'url': f'/reports/{fname}',
        'samples': payload.get('metaSamples'),
        'dims': [d['name'] for d in payload.get('dims', [])],
    }
    idx = load_index()
    idx.insert(0, rec)
    save_index(idx)
    return rec


def ext_of(name):
    return os.path.splitext(name)[1].lower()


class Handler(SimpleHTTPRequestHandler):

    def log_message(self, fmt, *args):
        print('[%s] %s' % (datetime.datetime.now().strftime('%H:%M:%S'), fmt % args))

    # ---- helpers ----
    def _serve_file(self, path):
        ctype = 'text/html; charset=utf-8' if path.endswith('.html') else 'application/octet-stream'
        with open(path, 'rb') as f:
            body = f.read()
        self.send_response(200)
        self.send_header('Content-Type', ctype)
        self.send_header('Content-Length', str(len(body)))
        self.end_headers()
        self.wfile.write(body)

    def _json(self, obj, code=200):
        body = json.dumps(obj, ensure_ascii=False).encode('utf-8')
        self.send_response(code)
        self.send_header('Content-Type', 'application/json; charset=utf-8')
        self.send_header('Content-Length', str(len(body)))
        self.end_headers()
        self.wfile.write(body)

    def _route(self):
        p = unquote(self.path.split('?')[0])
        if p == '/' or p == '/portal.html':
            self._serve_file(os.path.join(BASE, 'portal.html'))
        elif os.path.normpath(os.path.join(BASE, p.lstrip('/'))) == os.path.join(BASE, 'report_template.html'):
            self._serve_file(os.path.join(BASE, 'report_template.html'))
        else:
            super().do_GET()

    def do_GET(self):
        if self.path.startswith('/api/'):
            if self.path.split('?')[0] == '/api/reports':
                return self._json({'ok': True, 'reports': load_index()})
            return self._json({'ok': False, 'error': 'unknown api'}, 404)
        self._route()

    def do_POST(self):
        path = self.path.split('?')[0]
        if path == '/api/upload':
            return self._api_upload()
        if path == '/api/generate':
            return self._api_generate()
        if path == '/api/delete':
            return self._api_delete()
        return self._json({'ok': False, 'error': 'unknown api'}, 404)

    def _read_body_json(self):
        n = int(self.headers.get('Content-Length') or 0)
        raw = self.rfile.read(n) if n else b'{}'
        try:
            return json.loads(raw.decode('utf-8'))
        except Exception:
            return {}

    def _api_generate(self):
        j = self._read_body_json()
        path = j.get('path', '').strip()
        if not path:
            return self._json({'ok': False, 'error': 'path required'})
        path = os.path.realpath(path)
        if not os.path.isfile(path):
            return self._json({'ok': False, 'error': f'文件不存在: {path}'})
        if ext_of(path) not in ('.xlsx', '.csv'):
            return self._json({'ok': False, 'error': '仅支持 .xlsx / .csv'})
        if not any(path.startswith(os.path.realpath(d)) for d in ALLOWED_LAN_DIRS):
            return self._json({'ok': False, 'error': '路径不在允许的目录内: ' + ', '.join(ALLOWED_LAN_DIRS)})
        try:
            rec = make_report(path, j.get('title') or '评测报告', j.get('rid', ''), j.get('theme', 'blue'))
            return self._json({'ok': True, 'message': f"已从 {path} 生成报告", 'url': rec['url'], 'title': rec['title']})
        except Exception as e:
            return self._json({'ok': False, 'error': f'{type(e).__name__}: {e}'}, 500)

    def _api_upload(self):
        ct = self.headers.get('Content-Type', '')
        if 'multipart/form-data' not in ct:
            return self._json({'ok': False, 'error': 'multipart required'})
        try:
            form, files = self._parse_multipart(ct)
        except Exception as e:
            return self._json({'ok': False, 'error': f'表单解析失败: {e}'}, 400)
        if not files:
            return self._json({'ok': False, 'error': '未收到文件'})
        fname, fdata = files[0]
        if ext_of(fname) not in ('.xlsx', '.csv'):
            return self._json({'ok': False, 'error': '仅支持 .xlsx / .csv 文件'})
        tmp = os.path.join(OUT_DIR, 'upload_' + datetime.datetime.now().strftime('%Y%m%d%H%M%S') + ext_of(fname))
        with open(tmp, 'wb') as f:
            f.write(fdata)
        try:
            rec = make_report(tmp, form.get('title') or '评测报告', form.get('rid', ''), form.get('theme', 'blue'), origin_name=fname)
        except Exception as e:
            os.path.exists(tmp) and os.remove(tmp)
            return self._json({'ok': False, 'error': f'{type(e).__name__}: {e}'}, 500)
        finally:
            os.path.exists(tmp) and os.remove(tmp)
        return self._json({'ok': True, 'message': f'已生成报告（来源：{fname}）', 'url': rec['url'], 'title': rec['title']})

    def _parse_multipart(self, ct):
        boundary = ct.split('boundary=')[1].strip().encode()
        n = int(self.headers.get('Content-Length') or 0)
        body = self.rfile.read(n)
        parts = body.split(b'--' + boundary)
        form, files = {}, []
        for part in parts:
            if not part or part in (b'--\r\n', b'\r\n', b'--'):
                continue
            seg = part.strip(b'\r\n')
            if seg.endswith(b'--'):
                seg = seg[:-2].rstrip(b'\r\n')
            hdr, sep, val = seg.partition(b'\r\n\r\n')
            if not sep:
                continue
            headers = hdr.decode('utf-8', 'replace')
            m = re.search(r'name="([^"]+)"', headers)
            if not m:
                continue
            name = m.group(1)
            m2 = re.search(r'filename="([^"]*)"', headers)
            if m2 and m2.group(1):
                files.append((os.path.basename(m2.group(1)), val))
            else:
                form[name] = val.decode('utf-8', 'replace')
        return form, files

    def _api_delete(self):
        j = self._read_body_json()
        fname = j.get('file', '')
        if not re.fullmatch(r'[\w\-\u4e00-\u9fff]+\.html', fname):
            return self._json({'ok': False, 'error': 'bad file name'})
        idx = [r for r in load_index() if r['file'] != fname]
        save_index(idx)
        for suffix in ('.html', '.json'):
            p = os.path.join(OUT_DIR, fname + suffix if suffix == '.html' else re.sub(r'\.html$', '.json', fname))
            if os.path.exists(p):
                try:
                    os.remove(p)
                except Exception:
                    pass
        return self._json({'ok': True})


def main():
    port = int(sys.argv[1]) if len(sys.argv) > 1 else 8378
    os.chdir(BASE)
    server = HTTPServer(('0.0.0.0', port), Handler)
    print(f'评测报告生成平台已启动: http://0.0.0.0:{port}/  (Ctrl+C 停止)')
    print(f'报告输出目录: {OUT_DIR}')
    server.serve_forever()


if __name__ == '__main__':
    main()
