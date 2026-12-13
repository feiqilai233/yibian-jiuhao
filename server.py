# -*- coding: utf-8 -*-
"""
一遍就好 · 本地智能工作台（服务端）
==================================
识别并填回原有 Word / Excel 表格，或整理名单、票据生成 Word 文书。

依赖：Python 标准库 + python-docx + PIL + openpyxl（均已就绪）
可选：本机 tesseract（已装则图片走本地 OCR；未装则提示粘贴文本）

启动：  python server.py
访问：  http://127.0.0.1:8766
"""
import os
import re
import json
import base64
import shutil
import tempfile
import subprocess
import urllib.parse
import sys
import webbrowser
from http.client import HTTPConnection, HTTPException
from io import BytesIO
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
from urllib.parse import urlparse, parse_qs

import templates
import docgen
import formfill
import materials
import universal

BASE = os.path.dirname(os.path.abspath(__file__))
PORT = 8766
URL = f'http://127.0.0.1:{PORT}'
STATIC = {'/': 'studio.html', '/index.html': 'studio.html', '/signup': 'workspace.html',
          '/generate': 'index.html', '/app.css': 'app.css', '/app.js': 'app.js',
          '/studio.js': 'studio.js', '/studio.css': 'studio.css'}
FORM_ROUTES = {'/api/inspect', '/api/fill', '/api/material', '/api/match', '/api/pack'}
VERSION = 'recreat-0.4'

# ---------------- OCR ----------------
TESSERACT = shutil.which("tesseract") or r"C:\Program Files\Tesseract-OCR\tesseract.exe"


def ocr_image_bytes(data: bytes, lang="chi_sim+eng"):
    """用 tesseract 识别图片为文本；失败返回 None。"""
    exe = TESSERACT
    if not exe or not os.path.exists(exe):
        return None
    tmpdir = tempfile.mkdtemp(prefix="recreat_ocr_")
    try:
        img = os.path.join(tmpdir, "in.png")
        with open(img, "wb") as f:
            f.write(data)
        out = os.path.join(tmpdir, "out")
        # 预处理：放大 + 灰度 + 二值化（PIL 可选）
        try:
            from PIL import Image, ImageEnhance
            im = Image.open(img).convert("L")
            w, h = im.size
            if max(w, h) < 1200:
                im = im.resize((int(w * 2), int(h * 2)), Image.LANCZOS)
            im = ImageEnhance.Contrast(im).enhance(1.6)
            im.save(img)
        except Exception:
            pass
        cmd = [exe, img, out, "-l", lang, "--psm", "6"]
        subprocess.run(cmd, capture_output=True, timeout=60)
        txt_path = out + ".txt"
        if os.path.exists(txt_path):
            with open(txt_path, "r", encoding="utf-8", errors="ignore") as f:
                return f.read()
        return None
    except Exception as e:
        return None
    finally:
        shutil.rmtree(tmpdir, ignore_errors=True)


# ---------------- Excel 解析 ----------------
def parse_excel(data: bytes):
    """读取第一个 sheet，把每行单元格拼成制表符文本。"""
    try:
        import openpyxl
    except ImportError:
        return None
    try:
        wb = openpyxl.load_workbook(BytesIO(data), data_only=True)
        ws = wb.active
        lines = []
        for row in ws.iter_rows(values_only=True):
            cells = [("" if c is None else str(c).strip()) for c in row]
            if any(cells):
                lines.append("\t".join(cells).rstrip("\t"))
        return "\n".join(lines)
    except Exception:
        return None


# ---------------- 业务 ----------------
def analyze(payload):
    """统一入口：接收文本/文件，返回识别出的模板、字段、结构化数据。"""
    text = payload.get("text", "") or ""
    ocr_used = False
    excel_used = False
    source = payload.get("source", "text")
    if source == 'roster':
        people = payload.get('people')
        if not isinstance(people, list) or not people or not all(
            isinstance(pair, list) and len(pair) == 2 and all(isinstance(value, str) for value in pair)
            for pair in people
        ):
            return {'ok': False, 'error': '请重新选择本次成员。'}
        text = '\n'.join(' '.join(pair) for pair in people)

    if source in ("image", "file"):
        raw = payload.get("raw", "")
        mime = payload.get("mime", "")
        try:
            data = base64.b64decode(raw)
        except Exception:
            data = b""
        if data:
            if source == "image" or mime.startswith("image/"):
                t = ocr_image_bytes(data)
                if t:
                    text = t
                    ocr_used = True
            else:
                # 尝试 Excel，失败则当普通文本
                t = parse_excel(data)
                if t:
                    text = t
                    excel_used = True
                else:
                    try:
                        text = data.decode("utf-8")
                    except Exception:
                        text = ""

    if not text.strip():
        return {"ok": False, "error": "没有可识别的文本内容"}

    force = 'normal' if source == 'roster' else payload.get("forceTpl", "")
    if force and templates.get_template(force):
        tpl_id = force
        score = None
        scores = {}
    else:
        tpl_id, score, scores = templates.recognize(text)
    tpl = templates.get_template(tpl_id)
    cfg = templates.extract_fields(text, tpl_id)
    parse_fn = templates.PARSE_FUNCS.get(tpl_id)
    parsed = {'people': people} if source == 'roster' else (parse_fn(text) if parse_fn else {})
    headers, rows = templates.flatten(tpl_id, parsed)
    cnt = templates.record_count(tpl_id, parsed)

    return {
        "ok": True,
        "tpl": tpl_id,
        "tplName": tpl["name"] if tpl else tpl_id,
        "score": score,
        "scores": scores,
        "ocrUsed": ocr_used,
        "excelUsed": excel_used,
        "cfg": cfg,
        "fields": tpl.get("fields", []) if tpl else [],
        "headers": headers,
        "rows": rows,
        "count": cnt,
        "parsed": parsed,  # 结构化数据，生成时原样回传
        "text": text,  # 回显，便于用户校对 OCR 结果
        "ocrAvailable": bool(TESSERACT and os.path.exists(TESSERACT)),
    }


def generate_doc(payload):
    tpl_id = payload.get("tpl", "normal")
    cfg = payload.get("cfg", {})
    data = payload.get("data", {})
    refs = payload.get("refs", [])
    add_ref = bool(payload.get("addRef", False))

    # 裁判数据注入 cfg，供 build_cert 使用
    cfg = dict(cfg)
    cfg["_add_ref"] = add_ref
    cfg["_refs"] = refs

    builder = docgen.BUILDERS.get(tpl_id)
    if not builder:
        return {"ok": False, "error": "未知模板：" + tpl_id}
    try:
        docx_bytes = builder(cfg, data)
    except Exception as e:
        return {"ok": False, "error": "生成失败：" + str(e)}

    fname = re.sub(r'[\\/:*?"<>|]', "", cfg.get("标题", "证明"))[:50] + ".docx"
    return {"ok": True, "bytes": base64.b64encode(docx_bytes).decode("ascii"), "fname": fname}


# ---------------- HTTP ----------------
class Handler(BaseHTTPRequestHandler):
    def log_message(self, fmt, *args):
        print("[%s] %s" % (self.address_string(), fmt % args))

    def _send(self, data, ctype="application/json; charset=utf-8", status=200, extra=None):
        self.send_response(status)
        self.send_header("Content-Type", ctype)
        self.send_header("Content-Length", str(len(data)))
        self.send_header('Cache-Control', 'no-store')
        self.send_header('X-Content-Type-Options', 'nosniff')
        self.send_header('X-Frame-Options', 'DENY')
        if extra:
            for k, v in extra.items():
                self.send_header(k, v)
        self.end_headers()
        self.wfile.write(data)

    def do_GET(self):
        path = urlparse(self.path).path
        if path in STATIC:
            filename = STATIC[path]
            mime = {'html': 'text/html', 'js': 'text/javascript', 'css': 'text/css'}[filename.split('.')[-1]]
            with open(os.path.join(BASE, filename), 'rb') as source:
                self._send(source.read(), mime + '; charset=utf-8')
        elif path == '/api/status':
            self._send(json.dumps({'app':VERSION}).encode())
        elif path in ('/api/demo.docx', '/api/demo.xlsx'):
            kind = path.split('.')[-1]
            self._send(universal.demo(kind), formfill.MIME[kind])
        elif path in ('/api/example.docx', '/api/example.xlsx'):
            kind = path.split('.')[-1]
            self._send(formfill.example(kind), formfill.MIME[kind])
        elif path == "/favicon.ico":
            self._send(b"", "image/x-icon")
        elif path == "/api/templates":
            meta = [{"id": t["id"], "name": t["name"], "desc": t["desc"],
                     "inputHint": t["inputHint"], "fields": t["fields"]} for t in templates.TEMPLATES]
            self._send(json.dumps(meta, ensure_ascii=False).encode("utf-8"))
        else:
            self._send("Not Found".encode("utf-8"), status=404)

    def do_POST(self):
        path = urlparse(self.path).path
        if path not in FORM_ROUTES and path not in ("/api/analyze", "/api/generate"):
            self._send(b'{"ok":false,"error":"no such endpoint"}', status=404)
            return
        origin = self.headers.get('Origin')
        if self.headers.get_content_type() != 'application/json' or (origin and origin not in (URL, f'http://localhost:{PORT}')):
            self._send(b'{"error":"Invalid request origin or type"}', status=403)
            return
        try:
            length = int(self.headers.get('Content-Length', 0))
        except ValueError:
            length = 0
        if not 0 < length <= 16 * 1024**2:
            self._send(json.dumps({'error':'文件过大或请求为空，请使用 10 MB 以内的模板。'}).encode(), status=413)
            return
        raw = self.rfile.read(length)
        try:
            payload = json.loads(raw.decode("utf-8"))
            if not isinstance(payload, dict):
                raise ValueError()
        except Exception:
            self._send(b'{"ok":false,"error":"invalid json"}', status=400)
            return

        if path in FORM_ROUTES:
            try:
                if path == '/api/material':
                    result = materials.extract(payload, ocr_image_bytes)
                elif path == '/api/match':
                    result = materials.match(payload)
                elif path == '/api/pack':
                    result = universal.batch(payload)
                elif payload.get('mode') == 'general':
                    result = universal.fill(payload, export=path == '/api/fill')
                else:
                    result = formfill.process(payload, export=path == '/api/fill')
            except Exception as error:
                message = str(error) if isinstance(error, formfill.FormError) else '无法读取文件，请检查是否加密、损坏或格式不符。'
                self._send(json.dumps({'error':message}).encode(), status=400)
                return
            if path == '/api/pack':
                self._send(result, 'application/zip')
            elif path == '/api/fill':
                self._send(result, formfill.MIME[payload['kind']])
            else:
                self._send(json.dumps(result, ensure_ascii=False).encode())
        elif path == "/api/analyze":
            result = analyze(payload)
            self._send(json.dumps(result, ensure_ascii=False).encode("utf-8"))
        else:
            result = generate_doc(payload)
            if result.get("ok"):
                docx_bytes = base64.b64decode(result["bytes"])
                fname_enc = urllib.parse.quote(result["fname"])
                self._send(
                    docx_bytes,
                    "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
                    200,
                    {"Content-Disposition": "attachment; filename*=UTF-8''%s" % fname_enc},
                )
            else:
                self._send(json.dumps(result, ensure_ascii=False).encode("utf-8"), status=500)


class LocalServer(ThreadingHTTPServer):
    allow_reuse_address = os.name != 'nt'


def main():
    try:
        srv = LocalServer(('127.0.0.1', PORT), Handler)
    except OSError:
        if '--open' in sys.argv:
            connection = HTTPConnection('127.0.0.1', PORT, timeout=2)
            try:
                connection.request('GET', '/api/status')
                with connection.getresponse() as response:
                    if response.status == 200 and json.loads(response.read(256)).get('app') == VERSION:
                        webbrowser.open(URL)
                        return
            except (OSError, ValueError, AttributeError, HTTPException):
                pass
            finally:
                connection.close()
        sys.exit(f'无法启动，请检查本机端口 {PORT} 是否已被占用。')
    print("=" * 50)
    print("一遍就好 · 本地工作台已启动")
    print("本机打开:  http://127.0.0.1:%d" % PORT)
    print("OCR:      %s" % ("可用" if (TESSERACT and os.path.exists(TESSERACT)) else "未检测到（图片上传将提示粘贴文本）"))
    print("按 Ctrl+C 停止")
    print("=" * 50)
    if '--open' in sys.argv:
        webbrowser.open(URL)
    try:
        srv.serve_forever()
    except KeyboardInterrupt:
        print("\n已停止")
    finally:
        srv.server_close()


if __name__ == "__main__":
    main()
