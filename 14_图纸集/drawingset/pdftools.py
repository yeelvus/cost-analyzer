"""PDF 用页面或页面区域，沿用图纸集的分类和版本。差异是视觉差异，不是图元解释。"""

from __future__ import annotations

import hashlib
from pathlib import Path

import pymupdf
from PIL import Image, ImageChops, ImageEnhance


def open_pdf(path: Path) -> pymupdf.Document:
    try:
        return pymupdf.open(str(path))
    except Exception as exc:
        raise RuntimeError(f"无法读取 PDF：{path.name}（{exc}）") from exc


def page_count(path: Path) -> int:
    doc = open_pdf(path)
    try:
        return doc.page_count
    finally:
        doc.close()


def page_size(path: Path, page_index: int) -> tuple[float, float]:
    doc = open_pdf(path)
    try:
        if page_index < 0 or page_index >= doc.page_count:
            raise RuntimeError("页码超出 PDF 范围。")
        rect = doc[page_index].rect
        return float(rect.width), float(rect.height)
    finally:
        doc.close()


def render_png(path: Path, page_index: int, out: Path, region: dict | None = None, zoom: float = 1.5) -> None:
    doc = open_pdf(path)
    try:
        if page_index < 0 or page_index >= doc.page_count:
            raise RuntimeError("页码超出 PDF 范围。")
        page = doc[page_index]
        clip = None
        if region:
            clip = pymupdf.Rect(float(region["x0"]), float(region["y0"]), float(region["x1"]), float(region["y1"]))
        pix = page.get_pixmap(matrix=pymupdf.Matrix(zoom, zoom), clip=clip, alpha=False)
        out.parent.mkdir(parents=True, exist_ok=True)
        pix.save(str(out))
    finally:
        doc.close()


def _load(path: Path, page_index: int, region: dict | None, zoom: float) -> Image.Image:
    doc = open_pdf(path)
    try:
        page = doc[page_index]
        clip = None
        if region:
            clip = pymupdf.Rect(float(region["x0"]), float(region["y0"]), float(region["x1"]), float(region["y1"]))
        pix = page.get_pixmap(matrix=pymupdf.Matrix(zoom, zoom), clip=clip, alpha=False)
        image = Image.frombytes("RGB", (pix.width, pix.height), pix.samples)
        return image
    finally:
        doc.close()


def page_digest(path: Path, page_index: int, region: dict | None) -> dict:
    """PDF 按页面像素指纹比较。重新打印可能被当成修改，图签无法单独排除。"""
    image = _load(path, page_index, region, zoom=1.0).convert("L")
    payload = f"{image.width}x{image.height}\n".encode("ascii") + image.tobytes()
    return {
        "hash": hashlib.sha256(payload).hexdigest(),
        "count": image.width * image.height,
        "reliable": True,
        "warnings": [],
    }


def _rotate(image: Image.Image, rot: float) -> Image.Image:
    turns = int(round(rot / 90)) % 4
    if turns == 0:
        return image
    return image.rotate(-90 * turns, expand=True, fillcolor=(255, 255, 255))


def visual_diff(old_path: Path, old_page: int, old_region, new_path: Path, new_page: int, new_region, align: dict | None = None, same_opacity: float = 0.35) -> dict:
    """相同区域变淡，新增墨线偏绿，消失墨线偏红。不缩放页面。"""
    align = align or {}
    warnings: list[str] = []
    zoom = 1.25
    old = _rotate(_load(old_path, old_page, old_region, zoom), float(align.get("rot") or 0))
    new = _load(new_path, new_page, new_region, zoom)
    if old.size != new.size:
        warnings.append("两页像素尺寸不同。没有自动拉伸，只比较左上角重叠的部分。")
    dx = int(round(float(align.get("dx") or 0) * zoom))
    dy = int(round(float(align.get("dy") or 0) * zoom))
    canvas_w = max(old.width + abs(dx), new.width)
    canvas_h = max(old.height + abs(dy), new.height)
    old_layer = Image.new("RGB", (canvas_w, canvas_h), (255, 255, 255))
    new_layer = Image.new("RGB", (canvas_w, canvas_h), (255, 255, 255))
    old_layer.paste(old, (max(dx, 0), max(dy, 0)))
    new_layer.paste(new, (max(-dx, 0), max(-dy, 0)))
    old_g = old_layer.convert("L")
    new_g = new_layer.convert("L")
    # 墨色：越暗越有线
    old_ink = Image.eval(old_g, lambda p: 255 - p)
    new_ink = Image.eval(new_g, lambda p: 255 - p)
    both = ImageChops.multiply(old_ink, new_ink)
    added = ImageChops.subtract(new_ink, old_ink)
    removed = ImageChops.subtract(old_ink, new_ink)
    gray = ImageEnhance.Brightness(new_layer.convert("RGB")).enhance(0.55 + 0.45 * (1 - same_opacity))
    gray = ImageEnhance.Color(gray).enhance(0)
    result = Image.new("RGB", (canvas_w, canvas_h), (247, 245, 240))
    result.paste(gray, (0, 0))
    # 绿：新墨；红：旧墨
    green = Image.new("RGB", (canvas_w, canvas_h), (27, 127, 58))
    red = Image.new("RGB", (canvas_w, canvas_h), (198, 40, 40))
    result.paste(red, (0, 0), removed.point(lambda p: 255 if p > 30 else 0))
    result.paste(green, (0, 0), added.point(lambda p: 255 if p > 30 else 0))
    changed = sum(1 for px in added.getdata() if px > 30) + sum(1 for px in removed.getdata() if px > 30)
    same = sum(1 for px in both.getdata() if px > 30)
    return {"image": result, "warnings": warnings, "stats": {"same_ink": same, "changed_ink": changed}}


def build_booklet(project_name: str, rows: list[dict], out: Path) -> dict:
    """rows: label, pdf path, page_index, region, or None when this version has no PDF."""
    booklet = pymupdf.open()
    warnings = []
    included = []
    missing = []
    width, height = 842, 595  # A3 横向，目录页
    cover = booklet.new_page(width=width, height=height)
    cover.insert_text((40, 80), project_name, fontsize=22, fontname="china-s")
    cover.insert_text((40, 120), "图纸目录", fontsize=16, fontname="china-s")
    y = 160
    for row in rows:
        line = row["catalog"]
        if y > height - 40:
            cover = booklet.new_page(width=width, height=height)
            y = 50
        cover.insert_text((40, y), line[:110], fontsize=10, fontname="china-s")
        y += 16
        if not row.get("path"):
            missing.append(row["label"])
            continue
        src = pymupdf.open(str(row["path"]))
        try:
            page_index = int(row.get("page_index") or 0)
            if page_index < 0 or page_index >= src.page_count:
                missing.append(row["label"])
                warnings.append(f"{row['label']} 的页码不在 PDF 内，未编入图册。")
                continue
            src_page = src[page_index]
            region = row.get("region")
            clip = None
            if region:
                clip = pymupdf.Rect(float(region["x0"]), float(region["y0"]), float(region["x1"]), float(region["y1"]))
            rect = clip or src_page.rect
            page = booklet.new_page(width=rect.width + 36, height=rect.height + 48)
            page.insert_text((18, 22), row["label"][:120], fontsize=11, fontname="china-s")
            page.show_pdf_page(pymupdf.Rect(18, 32, 18 + rect.width, 32 + rect.height), src, page_index, clip=clip)
            included.append(row["label"])
        finally:
            src.close()
    if missing:
        warnings.append("这些图纸的当前采用版本没有 PDF，图册未用旧版 PDF 顶上：" + "、".join(missing))
    out.parent.mkdir(parents=True, exist_ok=True)
    booklet.save(str(out))
    booklet.close()
    return {"included": included, "missing": missing, "warnings": warnings, "path": str(out)}
