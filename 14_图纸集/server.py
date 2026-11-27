#!/usr/bin/env python3
"""本地图纸集。只监听本机。"""

from __future__ import annotations

import json
import mimetypes
import os
import webbrowser
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
from pathlib import Path
from urllib.parse import parse_qs, quote, urlparse

from drawingset import service
from drawingset.service import AppError

ROOT = Path(__file__).resolve().parent
STATIC = ROOT / "static"
HOST = "127.0.0.1"
PORT = 8766


def _ignore_title(payload: dict) -> bool:
    if "ignore_title" not in payload:
        return True
    return bool(payload.get("ignore_title"))


def parse_multipart(body: bytes, content_type: str) -> tuple[dict, dict]:
    if "boundary=" not in content_type:
        raise AppError("上传格式不正确。")
    boundary = content_type.split("boundary=", 1)[1].strip().strip('"')
    marker = ("--" + boundary).encode()
    fields: dict[str, str] = {}
    files: dict[str, tuple[str, bytes]] = {}
    for part in body.split(marker)[1:]:
        if part.startswith(b"--") or not part.strip():
            continue
        header, _, content = part.partition(b"\r\n\r\n")
        content = content[:-2] if content.endswith(b"\r\n") else content
        header_text = header.decode("utf-8", "replace")
        name = ""
        filename = ""
        for piece in header_text.split(";"):
            piece = piece.strip()
            if piece.startswith("name="):
                name = piece.split("=", 1)[1].strip('"')
            if piece.startswith("filename="):
                filename = piece.split("=", 1)[1].strip('"')
        if not name:
            continue
        if filename:
            files[name] = (Path(filename).name, content)
        else:
            fields[name] = content.decode("utf-8", "replace")
    return fields, files


class Handler(BaseHTTPRequestHandler):
    def log_message(self, fmt, *args):
        print("%s - %s" % (self.address_string(), fmt % args))

    def _json(self, status: int, payload) -> None:
        raw = json.dumps(payload, ensure_ascii=False).encode("utf-8")
        self.send_response(status)
        self.send_header("Content-Type", "application/json; charset=utf-8")
        self.send_header("Content-Length", str(len(raw)))
        self.end_headers()
        self.wfile.write(raw)

    def _bytes(self, status: int, raw: bytes, content_type: str, download: str | None = None) -> None:
        self.send_response(status)
        self.send_header("Content-Type", content_type)
        self.send_header("Content-Length", str(len(raw)))
        if download:
            self.send_header("Content-Disposition", f"attachment; filename*=UTF-8''{quote(download)}")
        self.end_headers()
        self.wfile.write(raw)

    def _error(self, exc: Exception) -> None:
        status = 400 if isinstance(exc, AppError) else 500
        self._json(status, {"error": str(exc)})

    def _read_json(self) -> dict:
        length = int(self.headers.get("Content-Length") or 0)
        if length <= 0:
            return {}
        return json.loads(self.rfile.read(length).decode("utf-8"))

    def do_GET(self):
        try:
            parsed = urlparse(self.path)
            path = parsed.path
            query = parse_qs(parsed.query)
            if path in ("/", "/index.html"):
                raw = (STATIC / "index.html").read_bytes()
                self._bytes(200, raw, "text/html; charset=utf-8")
                return
            if path.startswith("/static/"):
                file_path = (STATIC / path[len("/static/"):]).resolve()
                if not str(file_path).startswith(str(STATIC.resolve())) or not file_path.is_file():
                    self._json(404, {"error": "没有这个文件。"})
                    return
                mime = mimetypes.guess_type(file_path.name)[0] or "application/octet-stream"
                self._bytes(200, file_path.read_bytes(), mime)
                return
            self._get_api(path, query)
        except Exception as exc:
            self._error(exc)

    def _get_api(self, path: str, query: dict) -> None:
        parts = [item for item in path.split("/") if item]
        if parts == ["api", "projects"]:
            self._json(200, {"projects": service.list_projects()})
            return
        if len(parts) == 3 and parts[:2] == ["api", "projects"]:
            self._json(200, service.get_project(parts[2]))
            return
        if len(parts) == 4 and parts[:2] == ["api", "projects"] and parts[3] == "tree":
            mode = (query.get("mode") or [None])[0]
            self._json(200, service.tree(parts[2], mode))
            return
        if len(parts) == 4 and parts[:2] == ["api", "projects"] and parts[3] == "stage":
            self._json(200, service.list_stage(parts[2]))
            return
        if len(parts) == 4 and parts[:2] == ["api", "projects"] and parts[3] == "snapshots":
            self._json(200, service.list_snapshots(parts[2]))
            return
        if len(parts) == 6 and parts[3] == "imports" and parts[5] == "preview.svg":
            svg = service.import_preview_svg(parts[2], parts[4])
            self._bytes(200, svg.encode("utf-8"), "image/svg+xml")
            return
        if len(parts) == 6 and parts[3] == "imports" and parts[5] == "page.json":
            page = int((query.get("page") or ["0"])[0])
            conn_info = service.import_preview_png(
                parts[2],
                parts[4],
                page,
                service.project_dir(parts[2]) / "cache" / f"import-{parts[4]}-{page}.png",
            )
            conn_info["page"] = page
            self._json(200, conn_info)
            return
        if len(parts) == 6 and parts[3] == "imports" and parts[5] == "page.png":
            page = int((query.get("page") or ["0"])[0])
            out = service.project_dir(parts[2]) / "cache" / f"import-{parts[4]}-{page}.png"
            meta = service.import_preview_png(parts[2], parts[4], page, out)
            self._bytes(200, out.read_bytes(), "image/png")
            self._last_pdf_meta = meta
            return
        if len(parts) == 4 and parts[:2] == ["api", "drawings"]:
            self._json(200, service.drawing_detail(parts[2], parts[3]))
            return
        if len(parts) == 5 and parts[:2] == ["api", "versions"] and parts[4] == "cad.svg":
            svg, warnings = service.preview_cad(parts[2], parts[3])
            self._bytes(200, svg.encode("utf-8"), "image/svg+xml")
            return
        if len(parts) == 5 and parts[:2] == ["api", "versions"] and parts[4] == "page.png":
            out = service.project_dir(parts[2]) / "cache" / f"ver-{parts[3]}.png"
            service.preview_pdf(parts[2], parts[3], out)
            self._bytes(200, out.read_bytes(), "image/png")
            return
        if len(parts) == 4 and parts[:2] == ["api", "projects"] and parts[3] == "download":
            rel = (query.get("rel") or [""])[0]
            file_path = (service.project_dir(parts[2]) / rel).resolve()
            root = service.project_dir(parts[2]).resolve()
            if not str(file_path).startswith(str(root)) or "exports" not in file_path.parts and "cache" not in file_path.parts:
                raise AppError("不能下载这个路径。")
            if not file_path.is_file():
                raise AppError("文件不存在。")
            mime = mimetypes.guess_type(file_path.name)[0] or "application/octet-stream"
            inline = (query.get("inline") or ["0"])[0] == "1"
            self._bytes(200, file_path.read_bytes(), mime, download=None if inline else file_path.name)
            return
        self._json(404, {"error": "没有这个接口。"})

    def do_POST(self):
        try:
            parsed = urlparse(self.path)
            parts = [item for item in parsed.path.split("/") if item]
            ctype = self.headers.get("Content-Type") or ""
            if "multipart/form-data" in ctype:
                length = int(self.headers.get("Content-Length") or 0)
                fields, files = parse_multipart(self.rfile.read(length), ctype)
                self._post_multipart(parts, fields, files)
                return
            payload = self._read_json()
            self._post_json(parts, payload)
        except Exception as exc:
            self._error(exc)

    def _post_json(self, parts: list[str], payload: dict) -> None:
        if parts == ["api", "projects"]:
            self._json(200, service.create_project(payload.get("name", ""), payload.get("workshops") or [], payload.get("disciplines") or [], payload.get("view_mode") or "workshop"))
            return
        if len(parts) == 4 and parts[:2] == ["api", "projects"] and parts[3] == "view":
            self._json(200, service.set_view_mode(parts[2], payload.get("view_mode", "")))
            return
        if len(parts) == 4 and parts[:2] == ["api", "projects"] and parts[3] == "terms":
            self._json(200, service.add_term(parts[2], payload.get("kind", ""), payload.get("name", "")))
            return
        if len(parts) == 4 and parts[:2] == ["api", "projects"] and parts[3] == "register":
            self._json(200, service.register_sheets(parts[2], payload["import_id"], payload.get("sheets") or []))
            return
        if len(parts) == 4 and parts[:2] == ["api", "projects"] and parts[3] == "stage":
            self._json(200, service.stage_sheets(parts[2], payload["import_id"], payload.get("sheets") or []))
            return
        if len(parts) == 5 and parts[:2] == ["api", "projects"] and parts[3] == "stage" and parts[4] == "remove":
            self._json(200, service.unstage_sheet(parts[2], payload.get("id") or ""))
            return
        if len(parts) == 5 and parts[:2] == ["api", "projects"] and parts[3] == "snapshots" and parts[4] == "plan":
            self._json(200, service.plan_snapshot(parts[2], payload.get("mode") or "patch", _ignore_title(payload)))
            return
        if len(parts) == 4 and parts[:2] == ["api", "projects"] and parts[3] == "snapshots":
            self._json(200, service.commit_snapshot(
                parts[2],
                payload.get("message") or "",
                payload.get("received_on") or "",
                payload.get("mode") or "patch",
                _ignore_title(payload),
            ))
            return
        if len(parts) == 5 and parts[:2] == ["api", "projects"] and parts[3] == "snapshots" and parts[4] == "diff":
            self._json(200, service.diff_snapshots(parts[2], payload.get("old_id") or "", payload.get("new_id") or ""))
            return
        if len(parts) == 5 and parts[:2] == ["api", "drawings"] and parts[4] == "correct":
            self._json(200, service.correct_drawing(parts[2], parts[3], payload))
            return
        if len(parts) == 5 and parts[:2] == ["api", "drawings"] and parts[4] == "status":
            self._json(200, service.set_status(parts[2], parts[3], payload.get("status", "")))
            return
        if len(parts) == 5 and parts[:2] == ["api", "versions"] and parts[4] == "boundary":
            self._json(200, service.correct_boundary(parts[2], parts[3], payload.get("boundary"), payload.get("region")))
            return
        if len(parts) == 4 and parts[:2] == ["api", "projects"] and parts[3] == "compare":
            result = service.compare_versions(
                parts[2],
                payload["old_id"],
                payload["new_id"],
                payload.get("align") or {},
                bool(payload.get("ignore_title")),
                float(payload.get("same_opacity") or 0.35),
            )
            self._json(200, result)
            return
        if len(parts) == 4 and parts[:2] == ["api", "projects"] and parts[3] == "export":
            form = payload.get("form")
            common = (
                parts[2],
                payload.get("workshop_id") or None,
                payload.get("discipline_id") or None,
                bool(payload.get("history")),
                payload.get("order") or "workshop",
            )
            if form == "cad":
                self._json(200, service.export_cad(*common))
                return
            if form == "pdf":
                self._json(200, service.export_pdf(*common))
                return
            if form == "package":
                path = service.export_package(parts[2], False)
                self._json(200, {"path": str(path.relative_to(service.project_dir(parts[2]))), "complete": True})
                return
            if form == "delivery":
                path = service.export_package(parts[2], True)
                self._json(200, {"path": str(path.relative_to(service.project_dir(parts[2]))), "complete": True})
                return
            raise AppError("不认识的导出形式。")
        if parts == ["api", "packages"]:
            raise AppError("请用文件上传工程包。")
        self._json(404, {"error": "没有这个接口。"})

    def _post_multipart(self, parts: list[str], fields: dict, files: dict) -> None:
        if len(parts) == 4 and parts[:2] == ["api", "projects"] and parts[3] == "import":
            filename, data = files["file"]
            self._json(200, service.import_file(parts[2], filename, data))
            return
        if parts == ["api", "packages"]:
            _filename, data = files["file"]
            self._json(200, service.import_package(data))
            return
        raise AppError("没有这个上传接口。")


def main() -> None:
    server = ThreadingHTTPServer((HOST, PORT), Handler)
    url = f"http://{HOST}:{PORT}/"
    print(f"图纸集已在 {url}")
    if not os.environ.get("CADSET_NO_BROWSER"):
        webbrowser.open(url)
    server.serve_forever()


if __name__ == "__main__":
    main()
