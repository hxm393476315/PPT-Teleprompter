"""本地提词 PPT 转换桌面服务入口（支持 Web 拖拽界面与命令行模式）。"""

from __future__ import annotations

import argparse
import base64
import io
import json
import sys
import tempfile
import threading
import urllib.parse
import uuid
import webbrowser
import zipfile
from http import HTTPStatus
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
from pathlib import Path

from core.converter import ConversionOptions, convert_file

# 缓存本次会话生成的输出文件，供浏览器下载与打包 ZIP
_OUTPUT_STORE: dict[str, tuple[str, Path]] = {}
_STORE_LOCK = threading.Lock()
_SESSION_TMP_DIR = Path(tempfile.mkdtemp(prefix="teleprompter_session_"))


def get_resource_path(relative_path: str) -> Path:
    """兼容源码运行与 PyInstaller 打包后的资源路径。"""
    base = Path(getattr(sys, "_MEIPASS", Path(__file__).resolve().parent))
    return base / relative_path


class TeleprompterHandler(BaseHTTPRequestHandler):
    """处理静态页面与本地文件转换请求。"""

    server_version = "TeleprompterPPT/0.1"

    def log_message(self, format: str, *args) -> None:  # noqa: A002
        # 保持终端输出简洁
        pass

    def _send_json(self, status: int, payload: dict) -> None:
        data = json.dumps(payload, ensure_ascii=False).encode("utf-8")
        self.send_response(status)
        self.send_header("Content-Type", "application/json; charset=utf-8")
        self.send_header("Content-Length", str(len(data)))
        self.end_headers()
        self.wfile.write(data)

    def do_GET(self) -> None:  # noqa: N802
        parsed = urllib.parse.urlparse(self.path)
        if parsed.path in {"/", "/index.html"}:
            html_path = get_resource_path("ui/index.html")
            if not html_path.exists():
                self.send_error(HTTPStatus.NOT_FOUND, "UI file not found")
                return
            content = html_path.read_bytes()
            self.send_response(HTTPStatus.OK)
            self.send_header("Content-Type", "text/html; charset=utf-8")
            self.send_header("Content-Length", str(len(content)))
            self.end_headers()
            self.wfile.write(content)
            return

        if parsed.path.startswith("/api/download/"):
            file_id = parsed.path.removeprefix("/api/download/")
            with _STORE_LOCK:
                item = _OUTPUT_STORE.get(file_id)
            if item is None or not item[1].exists():
                self.send_error(HTTPStatus.NOT_FOUND, "File not found")
                return
            filename, file_path = item
            data = file_path.read_bytes()
            encoded_name = urllib.parse.quote(filename)
            self.send_response(HTTPStatus.OK)
            self.send_header(
                "Content-Type",
                "application/vnd.openxmlformats-officedocument.presentationml.presentation",
            )
            self.send_header(
                "Content-Disposition", f"attachment; filename*=UTF-8''{encoded_name}"
            )
            self.send_header("Content-Length", str(len(data)))
            self.end_headers()
            self.wfile.write(data)
            return

        if parsed.path == "/api/download-zip":
            query = urllib.parse.parse_qs(parsed.query)
            ids = query.get("ids", [""])[0].split(",")
            buf = io.BytesIO()
            added = 0
            with zipfile.ZipFile(buf, "w", compression=zipfile.ZIP_DEFLATED) as zf:
                with _STORE_LOCK:
                    for fid in ids:
                        item = _OUTPUT_STORE.get(fid.strip())
                        if item and item[1].exists():
                            zf.write(item[1], arcname=item[0])
                            added += 1
            if added == 0:
                self.send_error(HTTPStatus.NOT_FOUND, "No files available")
                return
            zip_bytes = buf.getvalue()
            encoded_name = urllib.parse.quote("提词PPT批量导出.zip")
            self.send_response(HTTPStatus.OK)
            self.send_header("Content-Type", "application/zip")
            self.send_header(
                "Content-Disposition", f"attachment; filename*=UTF-8''{encoded_name}"
            )
            self.send_header("Content-Length", str(len(zip_bytes)))
            self.end_headers()
            self.wfile.write(zip_bytes)
            return

        self.send_error(HTTPStatus.NOT_FOUND, "Not found")

    def do_POST(self) -> None:  # noqa: N802
        parsed = urllib.parse.urlparse(self.path)
        if parsed.path != "/api/convert":
            self.send_error(HTTPStatus.NOT_FOUND, "Not found")
            return

        try:
            length = int(self.headers.get("Content-Length", "0"))
        except ValueError:
            self._send_json(HTTPStatus.BAD_REQUEST, {"error": "无效的请求长度"})
            return

        body = self.rfile.read(length)
        try:
            payload = json.loads(body.decode("utf-8"))
        except json.JSONDecodeError:
            self._send_json(HTTPStatus.BAD_REQUEST, {"error": "JSON 解析失败"})
            return

        raw_opts = payload.get("options", {})
        options = ConversionOptions(
            sync_animations=bool(raw_opts.get("sync_animations", True)),
            show_empty_placeholder=bool(raw_opts.get("show_empty_placeholder", True)),
            show_page_number=bool(raw_opts.get("show_page_number", True)),
            show_click_hint=bool(raw_opts.get("show_click_hint", True)),
            dark_mode=bool(raw_opts.get("dark_mode", True)),
        )

        files = payload.get("files", [])
        if not files:
            self._send_json(HTTPStatus.BAD_REQUEST, {"error": "未收到任何文件"})
            return

        results = []
        for item in files:
            name = Path(str(item.get("name", "presentation.pptx"))).name
            b64_data = str(item.get("data", ""))
            try:
                raw_bytes = base64.b64decode(b64_data)
                batch_dir = _SESSION_TMP_DIR / uuid.uuid4().hex
                batch_dir.mkdir(parents=True, exist_ok=True)
                in_path = batch_dir / name
                in_path.write_bytes(raw_bytes)

                out_name = f"{in_path.stem}_提词版.pptx"
                out_path = batch_dir / out_name
                res = convert_file(in_path, out_path, options)

                file_id = uuid.uuid4().hex
                with _STORE_LOCK:
                    _OUTPUT_STORE[file_id] = (out_name, res.output_path)

                results.append(
                    {
                        "ok": True,
                        "source_name": name,
                        "output_name": out_name,
                        "file_id": file_id,
                        "download_url": f"/api/download/{file_id}",
                        "total_slides": res.total_slides,
                        "notes_slides": res.notes_slides,
                        "animated_slides": res.animated_slides,
                        "total_clicks": res.total_clicks,
                    }
                )
            except Exception as exc:  # noqa: BLE001
                results.append(
                    {
                        "ok": False,
                        "source_name": name,
                        "error": str(exc),
                    }
                )

        self._send_json(HTTPStatus.OK, {"results": results})


def run_cli(paths: list[str]) -> int:
    """命令行直接批量转换文件到原文件同目录。"""
    exit_code = 0
    for p in paths:
        try:
            res = convert_file(p)
            print(
                f"[成功] {res.source_path.name} -> {res.output_path.name} "
                f"(共 {res.total_slides} 页，含提词 {res.notes_slides} 页，"
                f"同步动画停顿 {res.total_clicks} 次)"
            )
        except Exception as exc:  # noqa: BLE001
            print(f"[失败] {p}: {exc}", file=sys.stderr)
            exit_code = 1
    return exit_code


def main() -> int:
    parser = argparse.ArgumentParser(description="现场控台提词 PPT 一键生成工具")
    parser.add_argument("files", nargs="*", help="可选：直接传入要转换的 .pptx / .key 文件")
    parser.add_argument("--no-browser", action="store_true", help="启动服务但不自动打开浏览器")
    parser.add_argument("--port", type=int, default=0, help="指定监听端口（默认随机空闲端口）")
    args = parser.parse_args()

    if args.files:
        return run_cli(args.files)

    server = ThreadingHTTPServer(("127.0.0.1", args.port), TeleprompterHandler)
    actual_port = server.server_address[1]
    url = f"http://127.0.0.1:{actual_port}/"
    print(f"提词 PPT 控台工具已启动：{url}")

    if not args.no_browser:
        threading.Timer(0.4, lambda: webbrowser.open(url)).start()

    try:
        server.serve_forever()
    except KeyboardInterrupt:
        print("\n服务已停止")
    finally:
        server.server_close()
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
