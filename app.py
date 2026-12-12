"""Word 格式迁移工具（网页版）——调用 core.py，视觉模型按需加载。"""
from __future__ import annotations

import json
import os
import urllib.parse
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer

import core

BASE = os.path.dirname(os.path.abspath(__file__))
INBOX = os.path.join(BASE, "inbox")
OUT = os.path.join(BASE, "out")
for d in (INBOX, OUT):
    os.makedirs(d, exist_ok=True)


class Handler(BaseHTTPRequestHandler):
    server_version = "DocMigrate/2.0"

    def log_message(self, fmt, *args):
        pass

    def _send(self, code, body=b"", ctype="application/json; charset=utf-8", extra=None):
        self.send_response(code)
        self.send_header("Content-Type", ctype)
        self.send_header("Content-Length", str(len(body)))
        for k, v in (extra or {}).items():
            self.send_header(k, v)
        self.end_headers()
        self.wfile.write(body)

    def _json(self, obj, code=200):
        self._send(code, json.dumps(obj, ensure_ascii=False).encode("utf-8"))

    def do_GET(self):
        path = urllib.parse.urlparse(self.path).path
        if path in ("/", "/index.html"):
            with open(os.path.join(BASE, "index.html"), "rb") as fh:
                self._send(200, fh.read(), "text/html; charset=utf-8")
            return
        if path == "/file":
            qs = urllib.parse.parse_qs(urllib.parse.urlparse(self.path).query)
            name = os.path.basename(qs.get("name", [""])[0])
            target = os.path.join(OUT, name)
            if os.path.isfile(target):
                with open(target, "rb") as fh:
                    data = fh.read()
                self._send(200, data, "application/octet-stream", {
                    "Content-Disposition":
                        f"attachment; filename*=UTF-8''{urllib.parse.quote(name)}"
                })
            else:
                self._json({"error": "文件不存在"}, 404)
            return
        self._json({"error": "not found"}, 404)

    def do_POST(self):
        path = urllib.parse.urlparse(self.path).path
        length = int(self.headers.get("Content-Length", 0))
        body = self.rfile.read(length) if length else b""
        try:
            if path == "/upload":
                name = urllib.parse.unquote(self.headers.get("X-Filename", "upload.docx"))
                name = core.safe_name(os.path.basename(name), "upload.docx")
                if not name.lower().endswith(".docx"):
                    self._json({"error": "只支持 .docx（老式 .doc 请先在 Word 里另存为 .docx）"}, 400)
                    return
                target = os.path.join(INBOX, f"{core.stamp()}_{name}")
                with open(target, "wb") as fh:
                    fh.write(body)
                self._json({"file": target, "name": name, "size": len(body)})
                return

            if path == "/run":
                payload = json.loads(body.decode("utf-8"))
                task = payload.get("task")
                src = payload.get("file", "")
                if not os.path.isfile(src):
                    self._json({"error": "文件不存在，请重新上传"}, 400)
                    return
                self._dispatch(task, src, payload)
                return
        except Exception as exc:  # noqa: BLE001
            self._json({"error": f"{type(exc).__name__}: {exc}"}, 500)
            return
        self._json({"error": "not found"}, 404)

    def _dispatch(self, task, src, payload):
        base = os.path.splitext(os.path.basename(src))[0]

        if task == "analyze":
            report = core.analyze(src)
            # 同时落一份 JSON 报告，方便留档
            report_path = os.path.join(OUT, core.safe_name(f"{base}_格式报告") + ".json")
            with open(report_path, "w", encoding="utf-8") as fh:
                json.dump(report, fh, ensure_ascii=False, indent=2)
            self._json({"ok": True, "data": report, "report": os.path.basename(report_path)})
            return

        if task == "blank":
            out = os.path.join(OUT, core.safe_name(f"{base}_空白格式_{core.stamp()}") + ".docx")
            path = core.blank(src, out=out,
                              skeleton=bool(payload.get("skeleton")),
                              clear_hf=bool(payload.get("clearHeaderFooter")))
            self._json({"ok": True, "file": os.path.basename(path)})
            return

        if task == "fill":
            out = os.path.join(OUT, core.safe_name(f"{base}_成稿_{core.stamp()}") + ".docx")
            path, missing = core.fill(src, payload.get("markdown", ""),
                                      title=payload.get("title", ""), out=out)
            self._json({"ok": True, "file": os.path.basename(path), "missing": missing})
            return

        if task == "extract":
            fmt = payload.get("tableFormat", "xlsx")
            if fmt not in ("xlsx", "docx", "csv"):
                fmt = "xlsx"
            out_dir = os.path.join(OUT, core.safe_name(f"素材_{base}_{core.stamp()}"))
            use_vision = bool(payload.get("vision"))

            logs = []
            if use_vision:
                # 视觉模块是可选组件：只有这个分支（vision）才带，主分支不含。
                try:
                    import vision
                except ImportError:
                    vision = None
                if vision is None:
                    result = core.extract(src, out_dir=out_dir, table_format=fmt)
                    logs = ["当前版本不含视觉模块（vision 分支才有），已按无模型方式提取"]
                else:
                    try:
                        with vision.VisionSession() as session:
                            result = core.extract(src, out_dir=out_dir, table_format=fmt,
                                                  vision=session.describe, describe_uncaptioned=True)
                            logs = list(session.log)
                    except Exception as exc:  # noqa: BLE001
                        result = core.extract(src, out_dir=out_dir, table_format=fmt)
                        logs = [f"视觉模型不可用，已跳过：{exc}"]
            else:
                result = core.extract(src, out_dir=out_dir, table_format=fmt)

            self._json({
                "ok": True,
                "file": os.path.basename(result["zip"]),
                "count": len(result["manifest"]),
                "manifest": result["manifest"][:80],
                "warnings": result["warnings"] + logs,
            })
            return

        self._json({"error": f"未知任务 {task}"}, 400)


def main():
    port = int(os.environ.get("PORT", "8765"))
    print(f"Word 格式迁移工具已启动： http://127.0.0.1:{port}")
    print("按 Ctrl+C 停止")
    ThreadingHTTPServer(("127.0.0.1", port), Handler).serve_forever()


if __name__ == "__main__":
    main()