"""DXF 图框范围、预览、版本对比和汇编。颜色只出现在对比图里。"""

from __future__ import annotations

import hashlib
import math
from collections import Counter
from pathlib import Path

import ezdxf
from ezdxf import bbox as ezbbox
from ezdxf.addons.importer import Importer
from ezdxf.math import Matrix44

Frame = tuple[float, float, float, float]  # xmin, ymin, xmax, ymax
ROUND = 3


def load_doc(path: Path):
    warnings: list[str] = []
    try:
        doc = ezdxf.readfile(str(path))
    except Exception as exc:
        raise RuntimeError(f"无法读取 CAD 文件：{path.name}（{exc}）") from exc
    auditor = doc.audit()
    if auditor.has_errors:
        warnings.append(f"{path.name} 读取时有 {len(auditor.errors)} 条错误，对比和汇编可能不完整。")
    return doc, warnings


def frame_of(raw) -> Frame | None:
    if not raw:
        return None
    return (float(raw["xmin"]), float(raw["ymin"]), float(raw["xmax"]), float(raw["ymax"]))


def valid_frame(frame: Frame) -> bool:
    return frame[2] > frame[0] and frame[3] > frame[1]


def _box_of(entity):
    try:
        box = ezbbox.extents([entity])
    except Exception:
        return None
    if box is None or not box.has_data:
        return None
    return box


def _overlaps(box, frame: Frame) -> bool:
    return not (
        box.extmax.x < frame[0]
        or box.extmin.x > frame[2]
        or box.extmax.y < frame[1]
        or box.extmin.y > frame[3]
    )


def _center_in(box, frame: Frame) -> bool:
    cx = (box.extmin.x + box.extmax.x) / 2
    cy = (box.extmin.y + box.extmax.y) / 2
    return frame[0] <= cx <= frame[2] and frame[1] <= cy <= frame[3]


def title_strip(frame: Frame, ratio: float = 0.18) -> Frame:
    """图签通常在图框下部。只在对比时使用，不改原图。"""
    height = frame[3] - frame[1]
    return (frame[0], frame[1], frame[2], frame[1] + height * ratio)


def extents(path: Path) -> tuple[Frame, list[str]]:
    doc, warnings = load_doc(path)
    box = ezbbox.extents(doc.modelspace())
    if box is None or not box.has_data:
        return (0.0, 0.0, 100.0, 100.0), warnings + ["模型空间没有可计算范围的图元。"]
    frame = (box.extmin.x, box.extmin.y, box.extmax.x, box.extmax.y)
    return frame, warnings


def _round_pt(x: float, y: float) -> tuple[float, float]:
    return (round(float(x), ROUND), round(float(y), ROUND))


def _primitive_key(entity) -> tuple | None:
    kind = entity.dxftype()
    try:
        if kind == "LINE":
            a = _round_pt(entity.dxf.start.x, entity.dxf.start.y)
            b = _round_pt(entity.dxf.end.x, entity.dxf.end.y)
            return (kind, tuple(sorted((a, b))))
        if kind == "CIRCLE":
            c = _round_pt(entity.dxf.center.x, entity.dxf.center.y)
            return (kind, c, round(float(entity.dxf.radius), ROUND))
        if kind == "ARC":
            c = _round_pt(entity.dxf.center.x, entity.dxf.center.y)
            return (
                kind,
                c,
                round(float(entity.dxf.radius), ROUND),
                round(float(entity.dxf.start_angle), 2),
                round(float(entity.dxf.end_angle), 2),
            )
        if kind in ("LWPOLYLINE", "POLYLINE"):
            pts = []
            if kind == "LWPOLYLINE":
                pts = [_round_pt(p[0], p[1]) for p in entity.get_points("xy")]
                closed = bool(entity.closed)
            else:
                pts = [_round_pt(v.dxf.location.x, v.dxf.location.y) for v in entity.vertices]
                closed = bool(entity.is_closed)
            return (kind, tuple(pts), closed)
        if kind == "POINT":
            return (kind, _round_pt(entity.dxf.location.x, entity.dxf.location.y))
        if kind in ("TEXT", "MTEXT", "ATTRIB"):
            text = entity.dxf.text if kind != "MTEXT" else entity.text
            ins = entity.dxf.insert
            return (kind, _round_pt(ins.x, ins.y), " ".join(str(text).split()))
        if kind == "ELLIPSE":
            c = _round_pt(entity.dxf.center.x, entity.dxf.center.y)
            return (kind, c, _round_pt(entity.dxf.major_axis.x, entity.dxf.major_axis.y), round(float(entity.dxf.ratio), ROUND))
        if kind == "SPLINE":
            pts = tuple(_round_pt(p[0], p[1]) for p in entity.control_points)
            return (kind, pts)
        if kind == "INSERT":
            return (
                kind,
                entity.dxf.name,
                _round_pt(entity.dxf.insert.x, entity.dxf.insert.y),
                round(float(entity.dxf.get("xscale", 1)), ROUND),
                round(float(entity.dxf.get("yscale", 1)), ROUND),
                round(float(entity.dxf.get("rotation", 0)), 2),
            )
    except Exception:
        return None
    return ("OTHER", kind, str(getattr(entity.dxf, "handle", id(entity))))


def _iter_geometry(entity):
    """块参照展开成图元，展开失败时保留参照本身。"""
    if entity.dxftype() == "INSERT":
        try:
            yielded = False
            for virtual in entity.virtual_entities():
                yielded = True
                yield from _iter_geometry(virtual)
            if yielded:
                return
        except Exception:
            pass
    yield entity


def collect(path: Path, frame: Frame | None, ignore: Frame | None = None) -> tuple[list, list[str]]:
    doc, warnings = load_doc(path)
    kept = []
    unsupported = 0
    for entity in doc.modelspace():
        for piece in _iter_geometry(entity):
            box = _box_of(piece)
            if box is None:
                unsupported += 1
                continue
            if frame is not None and not _overlaps(box, frame):
                continue
            if ignore is not None and _center_in(box, ignore):
                continue
            key = _primitive_key(piece)
            if key is None or (isinstance(key, tuple) and key and key[0] == "OTHER"):
                unsupported += 1
                if key is None:
                    continue
            kept.append((key, piece, box))
    if unsupported:
        warnings.append(f"有 {unsupported} 个图元未能可靠读取，未计入“没有差异”。")
    return kept, warnings


def _unreliable(warnings: list[str]) -> bool:
    return any(("未能可靠读取" in item) or ("读取时有" in item) for item in warnings)


def _hash_keys(keys: list) -> str:
    counts = Counter(keys)
    lines = [f"{counts[key]}:{key!r}" for key in sorted(counts, key=lambda item: repr(item))]
    return hashlib.sha256("\n".join(lines).encode("utf-8")).hexdigest()


def content_digest(path: Path, frame: Frame | None, ignore_title: bool = True) -> dict:
    """图框几何指纹。先平移到图框左下角，同一张图在文件里的位置不影响判断。

    读不全时 reliable 为假，哈希为空。调用方不能把这种结果当成“没有差异”。
    """
    ignore = title_strip(frame) if ignore_title and frame else None
    kept, warnings = collect(path, frame, ignore)
    reliable = not _unreliable(warnings)
    notes: list[str] = []
    if ignore_title and frame is None:
        notes.append("没有图框范围，图签无法单独排除。")
    if frame is not None and reliable:
        ox, oy = frame[0], frame[1]
        if abs(ox) > 1e-9 or abs(oy) > 1e-9:
            matrix = Matrix44.translate(-ox, -oy, 0)
            for _key, entity, _box in kept:
                try:
                    entity.transform(matrix)
                except Exception:
                    reliable = False
                    warnings.append("有图元无法对齐到图框原点，不能当成没有差异。")
                    break
    keys = []
    if reliable:
        for _key, entity, _box in kept:
            key = _primitive_key(entity)
            if key is None or (isinstance(key, tuple) and key[:1] == ("OTHER",)):
                reliable = False
                warnings.append("有图元未能可靠读取，未计入“没有差异”。")
                keys = []
                break
            keys.append(key)
    return {
        "hash": _hash_keys(keys) if reliable else None,
        "count": len(keys) if reliable else len(kept),
        "reliable": reliable,
        "warnings": warnings + notes,
    }


def _svg_point(x, y, origin):
    return x - origin[0], origin[1] - y


def _draw_entity(entity, origin) -> str | None:
    kind = entity.dxftype()
    try:
        if kind == "LINE":
            x1, y1 = _svg_point(entity.dxf.start.x, entity.dxf.start.y, origin)
            x2, y2 = _svg_point(entity.dxf.end.x, entity.dxf.end.y, origin)
            return f'<line x1="{x1:.3f}" y1="{y1:.3f}" x2="{x2:.3f}" y2="{y2:.3f}" />'
        if kind == "CIRCLE":
            cx, cy = _svg_point(entity.dxf.center.x, entity.dxf.center.y, origin)
            return f'<circle cx="{cx:.3f}" cy="{cy:.3f}" r="{float(entity.dxf.radius):.3f}" />'
        if kind == "ARC":
            return _arc_path(entity, origin)
        if kind == "LWPOLYLINE":
            pts = [_svg_point(p[0], p[1], origin) for p in entity.get_points("xy")]
            return _poly(pts, bool(entity.closed))
        if kind == "POINT":
            x, y = _svg_point(entity.dxf.location.x, entity.dxf.location.y, origin)
            return f'<circle cx="{x:.3f}" cy="{y:.3f}" r="0.6" />'
        if kind in ("TEXT", "MTEXT", "ATTRIB"):
            ins = entity.dxf.insert
            x, y = _svg_point(ins.x, ins.y, origin)
            text = entity.dxf.text if kind != "MTEXT" else entity.plain_text()
            height = float(entity.dxf.get("height", 2.5) or 2.5)
            safe = (
                str(text)
                .replace("&", "&amp;")
                .replace("<", "&lt;")
                .replace(">", "&gt;")
            )
            return (
                f'<text x="{x:.3f}" y="{y:.3f}" font-size="{height:.3f}" '
                f'font-family="PingFang SC, sans-serif">{safe}</text>'
            )
        if kind == "ELLIPSE":
            cx, cy = _svg_point(entity.dxf.center.x, entity.dxf.center.y, origin)
            rx = math.hypot(entity.dxf.major_axis.x, entity.dxf.major_axis.y)
            ry = rx * float(entity.dxf.ratio)
            return f'<ellipse cx="{cx:.3f}" cy="{cy:.3f}" rx="{rx:.3f}" ry="{ry:.3f}" />'
        if kind == "SPLINE":
            pts = [_svg_point(p[0], p[1], origin) for p in entity.control_points]
            return _poly(pts, False)
    except Exception:
        return None
    return None


def _poly(pts, closed: bool) -> str:
    if len(pts) < 2:
        return ""
    d = "M " + " L ".join(f"{x:.3f} {y:.3f}" for x, y in pts)
    if closed:
        d += " Z"
    return f'<path d="{d}" />'


def _arc_path(entity, origin) -> str:
    cx, cy, r = entity.dxf.center.x, entity.dxf.center.y, float(entity.dxf.radius)
    a0 = math.radians(float(entity.dxf.start_angle))
    a1 = math.radians(float(entity.dxf.end_angle))
    x0, y0 = cx + r * math.cos(a0), cy + r * math.sin(a0)
    x1, y1 = cx + r * math.cos(a1), cy + r * math.sin(a1)
    sx, sy = _svg_point(x0, y0, origin)
    ex, ey = _svg_point(x1, y1, origin)
    sweep = (float(entity.dxf.end_angle) - float(entity.dxf.start_angle)) % 360
    large = 1 if sweep > 180 else 0
    # SVG y 已翻转，扫描方向取 0
    return (
        f'<path d="M {sx:.3f} {sy:.3f} A {r:.3f} {r:.3f} 0 {large} 0 {ex:.3f} {ey:.3f}" />'
    )


def render_svg(path: Path, frame: Frame | None = None) -> tuple[str, list[str]]:
    items, warnings = collect(path, frame, None)
    if frame is None:
        frame, ext_warnings = extents(path)
        warnings.extend(ext_warnings)
    xmin, ymin, xmax, ymax = frame
    width = max(xmax - xmin, 1)
    height = max(ymax - ymin, 1)
    origin = (xmin, ymax)
    parts = []
    for _key, entity, _box in items:
        drawn = _draw_entity(entity, origin)
        if drawn:
            parts.append(drawn)
    svg = (
        f'<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 {width:.3f} {height:.3f}" '
        f'data-xmin="{xmin}" data-ymin="{ymin}" data-xmax="{xmax}" data-ymax="{ymax}">'
        f'<rect width="100%" height="100%" fill="#f7f5f0"/>'
        f'<g fill="none" stroke="#1c2430" stroke-width="{max(width, height) / 800:.4f}" '
        f'stroke-linecap="round" stroke-linejoin="round">{"".join(parts)}</g></svg>'
    )
    return svg, warnings


def _apply_align(entity, frame: Frame, align: dict):
    dx = float(align.get("dx") or 0)
    dy = float(align.get("dy") or 0)
    rot = float(align.get("rot") or 0) % 360
    if dx == 0 and dy == 0 and rot == 0:
        return
    cx = (frame[0] + frame[2]) / 2
    cy = (frame[1] + frame[3]) / 2
    matrix = Matrix44.translate(-cx, -cy, 0) @ Matrix44.z_rotate(math.radians(rot)) @ Matrix44.translate(cx + dx, cy + dy, 0)
    try:
        entity.transform(matrix)
    except Exception:
        pass


def compare(path_old: Path, frame_old: Frame | None, path_new: Path, frame_new: Frame | None, align: dict | None = None, ignore_title: bool = False, same_opacity: float = 0.35) -> dict:
    align = align or {}
    if frame_old and frame_new:
        ow, oh = frame_old[2] - frame_old[0], frame_old[3] - frame_old[1]
        nw, nh = frame_new[2] - frame_new[0], frame_new[3] - frame_new[1]
        warnings = []
        if ow > 0 and nw > 0 and (abs(ow - nw) / max(ow, nw) > 0.02 or abs(oh - nh) / max(oh, nh) > 0.02):
            warnings.append("两个图框的尺寸不一致。未自动拉伸，请核对单位和比例后再看差异。")
    else:
        warnings = []
    ignore_old = title_strip(frame_old) if ignore_title and frame_old else None
    ignore_new = title_strip(frame_new) if ignore_title and frame_new else None
    old_items, w1 = collect(path_old, frame_old, ignore_old)
    new_items, w2 = collect(path_new, frame_new, ignore_new)
    warnings.extend(w1)
    warnings.extend(w2)
    if frame_old:
        for _key, entity, _box in old_items:
            _apply_align(entity, frame_old, align)
        # 对齐后按新坐标重算指纹
        realigned = []
        for _key, entity, box in old_items:
            key = _primitive_key(entity)
            if key:
                realigned.append((key, entity, box))
        old_items = realigned
    old_map: dict[tuple, list] = {}
    new_map: dict[tuple, list] = {}
    for key, entity, box in old_items:
        old_map.setdefault(key, []).append(entity)
    for key, entity, box in new_items:
        new_map.setdefault(key, []).append(entity)
    same_keys = set(old_map) & set(new_map)
    removed = []
    added = []
    for key, ents in old_map.items():
        if key not in same_keys:
            removed.extend(ents)
    for key, ents in new_map.items():
        if key not in same_keys:
            added.extend(ents)
    modified = _pair_modified(removed, added)
    removed = [e for e in removed if e not in modified[0]]
    added = [e for e in added if e not in modified[1]]
    bounds = frame_new or frame_old or (0, 0, 100, 100)
    if frame_old and frame_new:
        bounds = (
            min(frame_old[0], frame_new[0]),
            min(frame_old[1], frame_new[1]),
            max(frame_old[2], frame_new[2]),
            max(frame_old[3], frame_new[3]),
        )
    xmin, ymin, xmax, ymax = bounds
    width = max(xmax - xmin, 1)
    height = max(ymax - ymin, 1)
    origin = (xmin, ymax)
    weight = max(width, height) / 700

    def group(entities, attrs: str) -> str:
        body = "".join(filter(None, (_draw_entity(e, origin) for e in entities)))
        return f'<g {attrs}>{body}</g>'

    same_ents = []
    for key in same_keys:
        same_ents.extend(new_map[key])
    opacity = min(max(same_opacity, 0.05), 1)
    svg = (
        f'<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 {width:.3f} {height:.3f}">'
        f'<rect width="100%" height="100%" fill="#f7f5f0"/>'
        f'{group(same_ents, f"fill=\"none\" stroke=\"#9aa0a6\" stroke-opacity=\"{opacity:.2f}\" stroke-width=\"{weight:.4f}\"")}'
        f'{group(modified[0], f"fill=\"none\" stroke=\"#c62828\" stroke-dasharray=\"{weight*4:.3f} {weight*2:.3f}\" stroke-width=\"{weight*1.4:.4f}\"")}'
        f'{group(modified[1], f"fill=\"none\" stroke=\"#1565c0\" stroke-width=\"{weight*1.6:.4f}\"")}'
        f'{group(removed, f"fill=\"none\" stroke=\"#c62828\" stroke-dasharray=\"{weight*4:.3f} {weight*2:.3f}\" stroke-width=\"{weight*1.4:.4f}\"")}'
        f'{group(added, f"fill=\"none\" stroke=\"#1b7f3a\" stroke-width=\"{weight*1.6:.4f}\"")}'
        f"</svg>"
    )
    if w1 or w2:
        pass
    return {
        "svg": svg,
        "stats": {
            "same": len(same_ents),
            "added": len(added),
            "removed": len(removed),
            "modified": len(modified[1]),
        },
        "warnings": warnings,
    }


def _anchor(entity) -> tuple[float, float] | None:
    kind = entity.dxftype()
    try:
        if kind == "LINE":
            return ((entity.dxf.start.x + entity.dxf.end.x) / 2, (entity.dxf.start.y + entity.dxf.end.y) / 2)
        if kind in ("CIRCLE", "ARC", "ELLIPSE"):
            return (entity.dxf.center.x, entity.dxf.center.y)
        if kind in ("TEXT", "MTEXT", "ATTRIB", "INSERT"):
            return (entity.dxf.insert.x, entity.dxf.insert.y)
        if kind == "LWPOLYLINE":
            pts = list(entity.get_points("xy"))
            if not pts:
                return None
            return (sum(p[0] for p in pts) / len(pts), sum(p[1] for p in pts) / len(pts))
    except Exception:
        return None
    return None


def _pair_modified(removed: list, added: list) -> tuple[set, set]:
    """起点接近、类型相同但几何不同的，标成修改，不强行配对其余变化。"""
    old_used = set()
    new_used = set()
    pool: dict[str, list] = {}
    for entity in removed:
        pool.setdefault(entity.dxftype(), []).append(entity)
    for entity in added:
        anchor = _anchor(entity)
        if anchor is None:
            continue
        best = None
        best_d = 1.0  # 1 个绘图单位内才认为可能是同一处修改
        for candidate in pool.get(entity.dxftype(), []):
            if id(candidate) in old_used:
                continue
            other = _anchor(candidate)
            if other is None:
                continue
            dist = math.hypot(anchor[0] - other[0], anchor[1] - other[1])
            if dist < best_d:
                best_d = dist
                best = candidate
        if best is not None:
            old_used.add(id(best))
            new_used.add(id(entity))
    return (
        {e for e in removed if id(e) in old_used},
        {e for e in added if id(e) in new_used},
    )


def _prefix_names(doc, prefix: str, warnings: list[str]) -> None:
    for layer in list(doc.layers):
        name = layer.dxf.name
        if name.upper() in ("0", "DEFPOINTS"):
            continue
        new_name = f"{prefix}_{name}"[:255]
        try:
            layer.rename(new_name)
        except Exception:
            warnings.append(f"图层 {name} 未能加前缀，汇编里可能与其他图纸冲突。")
    for block in list(doc.blocks):
        name = block.name
        if name.startswith("*"):
            continue
        new_name = f"{prefix}_{name}"[:255]
        try:
            doc.blocks.rename_block(name, new_name)
        except Exception:
            warnings.append(f"图块 {name} 未能加前缀，汇编里可能与其他图纸冲突。")


def _clip_and_move(doc, frame: Frame | None, dx: float, dy: float, warnings: list[str]) -> int:
    msp = doc.modelspace()
    removed = 0
    if frame is not None:
        for entity in list(msp):
            box = _box_of(entity)
            if box is None or not _overlaps(box, frame):
                msp.delete_entity(entity)
                removed += 1
    matrix = Matrix44.translate(dx, dy, 0)
    failed = 0
    for entity in list(msp):
        try:
            entity.transform(matrix)
        except Exception:
            failed += 1
    if failed:
        warnings.append(f"有 {failed} 个图元不能平移，已留在原位，汇编位置可能不正确。")
    return removed


def compile_sheets(sheets: list[dict], out_path: Path) -> dict:
    """按目录顺序把每张图的图框范围放进同一个 DXF，不缩放。"""
    assembly = ezdxf.new("R2018")
    assembly.header["$INSUNITS"] = 4
    warnings: list[str] = []
    placed = []
    skipped = []
    cursor_y = 0.0
    gap = 0.0
    for index, sheet in enumerate(sheets, start=1):
        path = Path(sheet["path"])
        if path.suffix.lower() != ".dxf" or not path.exists():
            skipped.append({"label": sheet["label"], "reason": "没有可汇编的 DXF。DWG 需要先转换成功。"})
            continue
        try:
            doc, load_warnings = load_doc(path)
        except RuntimeError as exc:
            skipped.append({"label": sheet["label"], "reason": str(exc)})
            continue
        warnings.extend(load_warnings)
        frame = frame_of(sheet.get("frame"))
        if frame and not valid_frame(frame):
            skipped.append({"label": sheet["label"], "reason": "图框范围无效。"})
            continue
        prefix = f"S{index:03d}"
        _prefix_names(doc, prefix, warnings)
        if frame:
            width = frame[2] - frame[0]
            height = frame[3] - frame[1]
            dx = -frame[0]
            dy = cursor_y - frame[1]
        else:
            box = ezbbox.extents(doc.modelspace())
            if box is None or not box.has_data:
                skipped.append({"label": sheet["label"], "reason": "图内没有可放置的图元。"})
                continue
            width = box.extmax.x - box.extmin.x
            height = box.extmax.y - box.extmin.y
            dx = -box.extmin.x
            dy = cursor_y - box.extmin.y
            warnings.append(f"{sheet['label']} 没有单独图框，汇编时使用了整张模型空间。")
        _clip_and_move(doc, frame, dx, dy, warnings)
        before = {e.dxf.handle for e in assembly.modelspace()}
        importer = Importer(doc, assembly)
        importer.import_modelspace()
        importer.finalize()
        added = [e for e in assembly.modelspace() if e.dxf.handle not in before]
        if not added:
            skipped.append({"label": sheet["label"], "reason": "图框范围内没有写入汇编文件的图元。"})
            continue
        label_height = max(height * 0.03, 2.5)
        assembly.modelspace().add_text(
            sheet["label"],
            dxfattribs={"insert": (0, cursor_y + height + label_height * 0.4), "height": label_height},
        )
        placed.append({"label": sheet["label"], "x": 0, "y": cursor_y, "width": width, "height": height})
        step = height + max(height * 0.08, gap)
        cursor_y += step
    if not placed:
        raise RuntimeError("没有图纸写入汇编文件。")
    # 目录放在图纸左侧，避免盖住图形
    catalog_x = -max(item["width"] for item in placed) * 0.05 - 80
    # 用第一张图的字高估一个固定栏宽：按图纸单位写在右侧空白更安全
    text_x = max(item["width"] for item in placed) + 20
    text_y = cursor_y
    msp = assembly.modelspace()
    msp.add_text(sheets[0].get("project") or "图纸目录", dxfattribs={"insert": (text_x, text_y), "height": 8})
    text_y -= 14
    for row, item in enumerate(placed, start=1):
        msp.add_text(f"{row}  {item['label']}", dxfattribs={"insert": (text_x, text_y), "height": 4})
        text_y -= 7
    out_path.parent.mkdir(parents=True, exist_ok=True)
    assembly.saveas(str(out_path))
    return {"placed": placed, "skipped": skipped, "warnings": warnings, "path": str(out_path)}
