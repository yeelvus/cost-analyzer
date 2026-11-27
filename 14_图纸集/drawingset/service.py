"""图纸身份是车间 + 专业 + 图号。版本挂在图纸下面，不参与身份。"""

from __future__ import annotations

import csv
import io
import json
import shutil
import zipfile
from pathlib import Path

from . import cad, convert, pdftools, store

ROOT = Path(__file__).resolve().parent.parent
DATA = ROOT / "data"


class AppError(Exception):
    pass


def project_dir(project_id: str) -> Path:
    return DATA / project_id


def db_path(project_id: str) -> Path:
    return project_dir(project_id) / "project.sqlite"


def _conn(project_id: str):
    return store.connect(db_path(project_id))


def _natural(text: str):
    import re

    return [int(part) if part.isdigit() else part for part in re.split(r"(\d+)", text or "")]


def list_projects() -> list[dict]:
    if not DATA.exists():
        return []
    found = []
    for folder in DATA.iterdir():
        if not (folder / "project.sqlite").exists():
            continue
        conn = store.connect(folder / "project.sqlite")
        row = conn.execute("SELECT id, name, view_mode, created_at FROM project").fetchone()
        conn.close()
        if row:
            found.append(dict(row))
    return sorted(found, key=lambda item: item["created_at"], reverse=True)


def create_project(name: str, workshops: list[str], disciplines: list[str], view_mode: str = "workshop") -> dict:
    name = name.strip()
    if not name:
        raise AppError("请填写项目名称。")
    shops = [item.strip() for item in workshops if item.strip()]
    discs = [item.strip() for item in disciplines if item.strip()]
    if not shops or not discs:
        raise AppError("请至少填写一个车间／栋号和一个专业。")
    if view_mode not in ("workshop", "discipline"):
        view_mode = "workshop"
    project_id = store.new_id()
    folder = project_dir(project_id)
    folder.mkdir(parents=True)
    conn = _conn(project_id)
    conn.execute(
        "INSERT INTO project (id, name, view_mode, created_at) VALUES (?, ?, ?, ?)",
        (project_id, name, view_mode, store.now()),
    )
    for index, shop in enumerate(shops):
        conn.execute(
            "INSERT INTO workshop (id, project_id, name, sort_order) VALUES (?, ?, ?, ?)",
            (store.new_id(), project_id, shop, index),
        )
    for index, disc in enumerate(discs):
        conn.execute(
            "INSERT INTO discipline (id, project_id, name, sort_order) VALUES (?, ?, ?, ?)",
            (store.new_id(), project_id, disc, index),
        )
    conn.commit()
    conn.close()
    return get_project(project_id)


def get_project(project_id: str) -> dict:
    conn = _conn(project_id)
    row = conn.execute("SELECT * FROM project WHERE id = ?", (project_id,)).fetchone()
    if row is None:
        conn.close()
        raise AppError("工程不存在。")
    project = dict(row)
    project["workshops"] = [dict(item) for item in conn.execute("SELECT * FROM workshop WHERE project_id = ? ORDER BY sort_order, name", (project_id,))]
    project["disciplines"] = [dict(item) for item in conn.execute("SELECT * FROM discipline WHERE project_id = ? ORDER BY sort_order, name", (project_id,))]
    conn.close()
    return project


def set_view_mode(project_id: str, view_mode: str) -> dict:
    if view_mode not in ("workshop", "discipline"):
        raise AppError("目录方式只能是按车间或按专业。")
    conn = _conn(project_id)
    conn.execute("UPDATE project SET view_mode = ? WHERE id = ?", (view_mode, project_id))
    conn.commit()
    conn.close()
    return get_project(project_id)


def add_term(project_id: str, kind: str, name: str) -> dict:
    name = name.strip()
    if not name:
        raise AppError("名称不能为空。")
    table = "workshop" if kind == "workshop" else "discipline"
    conn = _conn(project_id)
    order = conn.execute(f"SELECT COALESCE(MAX(sort_order), -1) + 1 FROM {table} WHERE project_id = ?", (project_id,)).fetchone()[0]
    try:
        conn.execute(
            f"INSERT INTO {table} (id, project_id, name, sort_order) VALUES (?, ?, ?, ?)",
            (store.new_id(), project_id, name, order),
        )
        conn.commit()
    except Exception as exc:
        conn.close()
        raise AppError("这个名称已经有了。") from exc
    conn.close()
    return get_project(project_id)


def import_file(project_id: str, filename: str, data: bytes) -> dict:
    suffix = Path(filename).suffix.lower()
    if suffix not in (".dxf", ".dwg", ".pdf"):
        raise AppError("只接收 DXF、DWG 和 PDF。")
    kind = suffix[1:]
    import_id = store.new_id()
    folder = project_dir(project_id)
    original = folder / "originals" / f"{import_id}{suffix}"
    working = folder / "working" / f"{import_id}{suffix}"
    original.parent.mkdir(parents=True, exist_ok=True)
    working.parent.mkdir(parents=True, exist_ok=True)
    original.write_bytes(data)
    shutil.copy2(original, working)
    geometry = None
    page_count = None
    warnings = []
    if kind in ("dxf", "dwg"):
        try:
            geometry_path = convert.to_dxf(working, folder / "working")
            geometry = str(geometry_path.relative_to(folder))
        except Exception as exc:
            warnings.append(str(exc))
    else:
        page_count = pdftools.page_count(working)
    conn = _conn(project_id)
    conn.execute(
        """INSERT INTO import_file
           (id, project_id, original_rel, working_rel, geometry_rel, filename, kind, page_count, imported_at)
           VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?)""",
        (
            import_id,
            project_id,
            str(original.relative_to(folder)),
            str(working.relative_to(folder)),
            geometry,
            Path(filename).name,
            kind,
            page_count,
            store.now(),
        ),
    )
    conn.commit()
    conn.close()
    info = {"id": import_id, "filename": Path(filename).name, "kind": kind, "page_count": page_count, "warnings": warnings}
    if geometry:
        frame, ext_warnings = cad.extents(folder / geometry)
        info["extents"] = {"xmin": frame[0], "ymin": frame[1], "xmax": frame[2], "ymax": frame[3]}
        info["warnings"].extend(ext_warnings)
    elif kind == "pdf":
        width, height = pdftools.page_size(working, 0)
        info["page"] = {"width": width, "height": height}
    return info


def _import_row(conn, project_id: str, import_id: str):
    row = conn.execute("SELECT * FROM import_file WHERE id = ? AND project_id = ?", (import_id, project_id)).fetchone()
    if row is None:
        raise AppError("来图文件不存在。")
    return row


def _find_drawing(conn, project_id, workshop_id, discipline_id, number):
    return conn.execute(
        """SELECT * FROM drawing
           WHERE project_id = ? AND workshop_id = ? AND discipline_id = ? AND number = ?""",
        (project_id, workshop_id, discipline_id, number),
    ).fetchone()


def register_sheets(project_id: str, import_id: str, sheets: list[dict]) -> dict:
    if not sheets:
        raise AppError("请至少登记一张图纸。")
    conn = _conn(project_id)
    source = _import_row(conn, project_id, import_id)
    folder = project_dir(project_id)
    created = []
    try:
        for sheet in sheets:
            created.append(_register_one(conn, folder, project_id, source, sheet))
        conn.commit()
    except Exception:
        conn.rollback()
        conn.close()
        raise
    conn.close()
    return {"sheets": created}


def _register_one(conn, folder: Path, project_id: str, source, sheet: dict) -> dict:
    number = str(sheet.get("number") or "").strip()
    title = str(sheet.get("title") or "").strip()
    workshop_id = sheet.get("workshop_id")
    discipline_id = sheet.get("discipline_id")
    if not number or not workshop_id or not discipline_id:
        raise AppError("车间、专业和图号都要填写。")
    if conn.execute("SELECT 1 FROM workshop WHERE id = ? AND project_id = ?", (workshop_id, project_id)).fetchone() is None:
        raise AppError("车间不在这个工程里。")
    if conn.execute("SELECT 1 FROM discipline WHERE id = ? AND project_id = ?", (discipline_id, project_id)).fetchone() is None:
        raise AppError("专业不在这个工程里。")
    form = "pdf" if source["kind"] == "pdf" else "cad"
    drawing = _find_drawing(conn, project_id, workshop_id, discipline_id, number)
    if drawing is not None and drawing["status"] == "void":
        raise AppError(f"{number} 已作废。取消作废后才能登记新版本。")
    historical = bool(sheet.get("historical"))
    attach_id = sheet.get("attach_version_id")
    note = (sheet.get("note") or "").strip()
    if attach_id:
        version = conn.execute("SELECT * FROM version WHERE id = ?", (attach_id,)).fetchone()
        if version is None or (drawing is None) or version["drawing_id"] != drawing["id"]:
            raise AppError(f"{number} 与要挂接的版本不是同一张图。")
        if not sheet.get("confirm_same_version"):
            raise AppError("把 CAD 和 PDF 放在同一版本下需要明确确认。")
        exists = conn.execute("SELECT 1 FROM sheet_file WHERE version_id = ? AND form = ?", (attach_id, form)).fetchone()
        if exists:
            raise AppError("这个版本已经有这种文件。")
        _add_sheet_file(conn, folder, source, attach_id, form, sheet)
        _audit(conn, project_id, drawing["id"], "attach_form", f"{form} 挂到 V{version['seq']}")
        return {"drawing_id": drawing["id"], "version_id": attach_id, "action": "attach", "seq": version["seq"]}
    if drawing is None:
        drawing_id = store.new_id()
        conn.execute(
            """INSERT INTO drawing (id, project_id, workshop_id, discipline_id, number, title, status, created_at)
               VALUES (?, ?, ?, ?, ?, ?, 'active', ?)""",
            (drawing_id, project_id, workshop_id, discipline_id, number, title, store.now()),
        )
        seq = 1
        make_current = True
        action = "create"
    else:
        drawing_id = drawing["id"]
        if title and title != drawing["title"]:
            conn.execute("UPDATE drawing SET title = ? WHERE id = ?", (title, drawing_id))
        seq = conn.execute("SELECT COALESCE(MAX(seq), 0) + 1 FROM version WHERE drawing_id = ?", (drawing_id,)).fetchone()[0]
        make_current = not historical
        action = "backfill" if historical else "version"
    version_id = store.new_id()
    if make_current:
        conn.execute("UPDATE version SET is_current = 0 WHERE drawing_id = ?", (drawing_id,))
    is_current = 1 if make_current or seq == 1 else 0
    conn.execute(
        """INSERT INTO version
           (id, drawing_id, seq, received_on, batch, owner_rev, plot_date, note, is_current, kind, created_at)
           VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)""",
        (
            version_id,
            drawing_id,
            seq,
            sheet.get("received_on") or "",
            sheet.get("batch") or "",
            sheet.get("owner_rev") or "",
            sheet.get("plot_date") or "",
            note,
            is_current,
            "backfill" if historical else "intake",
            store.now(),
        ),
    )
    _add_sheet_file(conn, folder, source, version_id, form, sheet)
    _audit(conn, project_id, drawing_id, action, f"V{seq} {form}")
    return {"drawing_id": drawing_id, "version_id": version_id, "action": action, "seq": seq, "is_current": bool(is_current)}


def _add_sheet_file(conn, folder: Path, source, version_id: str, form: str, sheet: dict) -> None:
    dest_dir = folder / "versions" / version_id
    dest_dir.mkdir(parents=True, exist_ok=True)
    original_src = folder / source["original_rel"]
    working_src = folder / source["working_rel"]
    original_rel = dest_dir / f"original{original_src.suffix.lower()}"
    working_rel = dest_dir / f"working{working_src.suffix.lower()}"
    shutil.copy2(original_src, original_rel)
    shutil.copy2(working_src, working_rel)
    geometry_rel = None
    if source["geometry_rel"]:
        geometry_src = folder / source["geometry_rel"]
        geometry_path = dest_dir / "geometry.dxf"
        shutil.copy2(geometry_src, geometry_path)
        geometry_rel = str(geometry_path.relative_to(folder))
    boundary = sheet.get("boundary")
    visible = sheet.get("visible") or boundary
    conn.execute(
        """INSERT INTO sheet_file
           (id, version_id, form, original_rel, working_rel, geometry_rel, source_name,
            boundary_json, visible_json, page_index, region_json)
           VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)""",
        (
            store.new_id(),
            version_id,
            form,
            str(original_rel.relative_to(folder)),
            str(working_rel.relative_to(folder)),
            geometry_rel,
            source["filename"],
            store.dumps(boundary),
            store.dumps(visible),
            sheet.get("page_index"),
            store.dumps(sheet.get("region")),
        ),
    )


def _audit(conn, project_id, drawing_id, action, detail) -> None:
    conn.execute(
        "INSERT INTO audit (id, project_id, drawing_id, at, action, detail) VALUES (?, ?, ?, ?, ?, ?)",
        (store.new_id(), project_id, drawing_id, store.now(), action, detail),
    )


def correct_drawing(project_id: str, drawing_id: str, fields: dict) -> dict:
    conn = _conn(project_id)
    drawing = conn.execute("SELECT * FROM drawing WHERE id = ? AND project_id = ?", (drawing_id, project_id)).fetchone()
    if drawing is None:
        conn.close()
        raise AppError("图纸不存在。")
    workshop_id = fields.get("workshop_id") or drawing["workshop_id"]
    discipline_id = fields.get("discipline_id") or drawing["discipline_id"]
    number = str(fields.get("number") if fields.get("number") is not None else drawing["number"]).strip()
    title = str(fields.get("title") if fields.get("title") is not None else drawing["title"]).strip()
    if not number:
        conn.close()
        raise AppError("图号不能为空。")
    other = _find_drawing(conn, project_id, workshop_id, discipline_id, number)
    if other is not None and other["id"] != drawing_id:
        conn.close()
        raise AppError("车间、专业、图号已经对应另一张图纸。")
    before = f"{drawing['workshop_id']}|{drawing['discipline_id']}|{drawing['number']}|{drawing['title']}"
    after = f"{workshop_id}|{discipline_id}|{number}|{title}"
    conn.execute(
        "UPDATE drawing SET workshop_id = ?, discipline_id = ?, number = ?, title = ? WHERE id = ?",
        (workshop_id, discipline_id, number, title, drawing_id),
    )
    if before != after:
        _audit(conn, project_id, drawing_id, "admin_fix", f"{before} -> {after}")
    conn.commit()
    conn.close()
    return drawing_detail(project_id, drawing_id)


def correct_boundary(project_id: str, version_id: str, boundary: dict | None, region: dict | None) -> dict:
    conn = _conn(project_id)
    version = conn.execute(
        """SELECT v.*, d.project_id FROM version v JOIN drawing d ON d.id = v.drawing_id
           WHERE v.id = ? AND d.project_id = ?""",
        (version_id, project_id),
    ).fetchone()
    if version is None:
        conn.close()
        raise AppError("版本不存在。")
    if boundary is not None:
        conn.execute(
            "UPDATE sheet_file SET boundary_json = ?, visible_json = ? WHERE version_id = ? AND form = 'cad'",
            (store.dumps(boundary), store.dumps(boundary), version_id),
        )
    if region is not None:
        conn.execute(
            "UPDATE sheet_file SET region_json = ? WHERE version_id = ? AND form = 'pdf'",
            (store.dumps(region), version_id),
        )
    _audit(conn, project_id, version["drawing_id"], "admin_fix", f"调整 V{version['seq']} 的管理范围")
    conn.commit()
    conn.close()
    return drawing_detail(project_id, version["drawing_id"])


CHANGES = ("added", "modified", "unchanged", "removed", "carried", "uncertain")


def _blank_stats() -> dict:
    return {name: 0 for name in CHANGES}


def _frame_dict(raw, keys: tuple[str, ...], label: str):
    if not raw:
        return None
    if not isinstance(raw, dict) or any(key not in raw for key in keys):
        raise AppError(f"{label}不完整。")
    return {key: float(raw[key]) for key in keys}


def _stage_list(conn, project_id: str) -> dict:
    rows = conn.execute(
        """SELECT st.*, w.name AS workshop_name, s.name AS discipline_name, i.filename
           FROM stage_sheet st
           JOIN workshop w ON w.id = st.workshop_id
           JOIN discipline s ON s.id = st.discipline_id
           JOIN import_file i ON i.id = st.import_id
           WHERE st.project_id = ?
           ORDER BY w.sort_order, s.sort_order, st.number""",
        (project_id,),
    ).fetchall()
    sheets = []
    for row in rows:
        item = dict(row)
        item["boundary"] = store.loads(item.pop("boundary_json"))
        item["region"] = store.loads(item.pop("region_json"))
        sheets.append(item)
    return {"sheets": sheets}


def list_stage(project_id: str) -> dict:
    conn = _conn(project_id)
    result = _stage_list(conn, project_id)
    conn.close()
    return result


def stage_sheets(project_id: str, import_id: str, sheets: list[dict]) -> dict:
    if not sheets:
        raise AppError("请至少放入一张图纸。")
    conn = _conn(project_id)
    source = _import_row(conn, project_id, import_id)
    seen = set()
    try:
        for sheet in sheets:
            number = str(sheet.get("number") or "").strip()
            workshop_id = sheet.get("workshop_id")
            discipline_id = sheet.get("discipline_id")
            key = (workshop_id, discipline_id, number)
            if key in seen:
                raise AppError(f"{number} 在这次放入里重复了。")
            seen.add(key)
            _stage_one(conn, project_id, source, sheet)
        conn.commit()
    except Exception:
        conn.rollback()
        conn.close()
        raise
    result = _stage_list(conn, project_id)
    conn.close()
    return result


def _stage_one(conn, project_id: str, source, sheet: dict) -> None:
    number = str(sheet.get("number") or "").strip()
    title = str(sheet.get("title") or "").strip()
    workshop_id = sheet.get("workshop_id")
    discipline_id = sheet.get("discipline_id")
    if not number or not workshop_id or not discipline_id:
        raise AppError("车间、专业和图号都要填写。")
    if conn.execute("SELECT 1 FROM workshop WHERE id = ? AND project_id = ?", (workshop_id, project_id)).fetchone() is None:
        raise AppError("车间不在这个工程里。")
    if conn.execute("SELECT 1 FROM discipline WHERE id = ? AND project_id = ?", (discipline_id, project_id)).fetchone() is None:
        raise AppError("专业不在这个工程里。")
    boundary = _frame_dict(sheet.get("boundary"), ("xmin", "ymin", "xmax", "ymax"), "图框范围")
    region = _frame_dict(sheet.get("region"), ("x0", "y0", "x1", "y1"), "页面区域")
    page_index = sheet.get("page_index")
    if source["kind"] == "pdf":
        page_index = int(page_index or 0)
        if page_index < 0 or (source["page_count"] and page_index >= source["page_count"]):
            raise AppError("页码超出 PDF 范围。")
    conn.execute(
        """DELETE FROM stage_sheet
           WHERE project_id = ? AND workshop_id = ? AND discipline_id = ? AND number = ?""",
        (project_id, workshop_id, discipline_id, number),
    )
    conn.execute(
        """INSERT INTO stage_sheet
           (id, project_id, import_id, workshop_id, discipline_id, number, title,
            boundary_json, region_json, page_index, note, created_at)
           VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)""",
        (
            store.new_id(),
            project_id,
            source["id"],
            workshop_id,
            discipline_id,
            number,
            title,
            store.dumps(boundary),
            store.dumps(region),
            page_index,
            (sheet.get("note") or "").strip(),
            store.now(),
        ),
    )


def unstage_sheet(project_id: str, stage_id: str) -> dict:
    conn = _conn(project_id)
    cursor = conn.execute("DELETE FROM stage_sheet WHERE id = ? AND project_id = ?", (stage_id, project_id))
    if cursor.rowcount == 0:
        conn.close()
        raise AppError("待提交里没有这张图。")
    conn.commit()
    result = _stage_list(conn, project_id)
    conn.close()
    return result


def _head_row(conn, project_id: str):
    return conn.execute(
        "SELECT * FROM snapshot WHERE project_id = ? ORDER BY seq DESC LIMIT 1",
        (project_id,),
    ).fetchone()


def _head_members(conn, project_id: str) -> dict | None:
    head = _head_row(conn, project_id)
    if head is None:
        return None
    rows = conn.execute(
        "SELECT drawing_id, version_id FROM snapshot_entry WHERE snapshot_id = ? AND version_id IS NOT NULL",
        (head["id"],),
    )
    return {row["drawing_id"]: row["version_id"] for row in rows}


def _pick_hash(digest: dict, ignore_title: bool) -> tuple[str | None, bool, list]:
    if ignore_title:
        return digest["hash"], bool(digest["reliable"]), list(digest["warnings"])
    warnings = digest.get("warnings_full") or digest["warnings"]
    return digest["hash_full"], bool(digest["reliable_full"]), list(warnings)


def _digest_source(folder: Path, source, boundary, region, page_index) -> dict:
    if source["kind"] == "pdf":
        digested = pdftools.page_digest(folder / source["working_rel"], int(page_index or 0), region)
        return {
            "form": "pdf",
            "hash": digested["hash"],
            "hash_full": digested["hash"],
            "reliable": True,
            "reliable_full": True,
            "warnings": [],
            "warnings_full": [],
            "count": digested["count"],
        }
    if not source["geometry_rel"]:
        warnings = ["这份来图没有可计算的 CAD 几何。"]
        return {
            "form": "cad",
            "hash": None,
            "hash_full": None,
            "reliable": False,
            "reliable_full": False,
            "warnings": warnings,
            "warnings_full": warnings,
            "count": 0,
        }
    path = folder / source["geometry_rel"]
    frame = cad.frame_of(boundary)
    titled = cad.content_digest(path, frame, True)
    full = cad.content_digest(path, frame, False)
    return {
        "form": "cad",
        "hash": titled["hash"],
        "hash_full": full["hash"],
        "reliable": bool(titled["reliable"]),
        "reliable_full": bool(full["reliable"]),
        "warnings": titled["warnings"],
        "warnings_full": full["warnings"],
        "count": titled["count"] if titled["reliable"] else full["count"],
    }


def _digest_version(conn, folder: Path, version_id: str) -> dict | None:
    cad_file = conn.execute("SELECT * FROM sheet_file WHERE version_id = ? AND form = 'cad'", (version_id,)).fetchone()
    pdf_file = conn.execute("SELECT * FROM sheet_file WHERE version_id = ? AND form = 'pdf'", (version_id,)).fetchone()
    if cad_file is not None and cad_file["geometry_rel"]:
        digested = _digest_source(
            folder,
            {"kind": "dxf", "working_rel": cad_file["working_rel"], "geometry_rel": cad_file["geometry_rel"]},
            store.loads(cad_file["boundary_json"]),
            None,
            None,
        )
        digested["version_id"] = version_id
        return digested
    if pdf_file is not None:
        digested = _digest_source(
            folder,
            {"kind": "pdf", "working_rel": pdf_file["working_rel"], "geometry_rel": None, "page_count": None},
            None,
            store.loads(pdf_file["region_json"]),
            pdf_file["page_index"],
        )
        digested["version_id"] = version_id
        return digested
    return None


def _parent_map(conn, snapshot_id: str) -> dict:
    rows = conn.execute(
        """SELECT e.*, d.number, d.title, d.workshop_id, d.discipline_id, d.status,
                  w.name AS workshop_name, s.name AS discipline_name, v.seq
           FROM snapshot_entry e
           JOIN drawing d ON d.id = e.drawing_id
           JOIN workshop w ON w.id = d.workshop_id
           JOIN discipline s ON s.id = d.discipline_id
           LEFT JOIN version v ON v.id = e.version_id
           WHERE e.snapshot_id = ? AND e.version_id IS NOT NULL""",
        (snapshot_id,),
    )
    found = {}
    for row in rows:
        item = dict(row)
        found[(item["workshop_id"], item["discipline_id"], item["number"])] = item
    return found


def _classify(parent, digest: dict, drawing_digest: dict | None, ignore_title: bool) -> tuple[str, str, str | None, bool]:
    selected, reliable, _warnings = _pick_hash(digest, ignore_title)
    if not reliable:
        if parent is None and drawing_digest is None:
            return "added", "新图。有图元未能可靠读取，仍按新版本登记。", None, False
        return "uncertain", "有图元未能可靠读取，不能当成没有差异。", None, False
    if parent is not None:
        if digest["form"] != parent["form"]:
            return "modified", "文件种类与上一套不同。", None, False
        parent_hash = parent["content_hash"] if ignore_title else parent["content_hash_full"]
        parent_reliable = bool(parent["reliable"] if ignore_title else parent["reliable_full"])
        if not parent_reliable:
            return "uncertain", "上一套这张图有未能读取的图元，不能当成没有差异。", None, False
        if parent_hash and selected == parent_hash:
            return "unchanged", "与上一套相同，沿用原版本。", parent["version_id"], True
        return "modified", "与上一套不同，记为新版本。", None, False
    if drawing_digest is None:
        return "added", "新图。", None, False
    other_hash, other_reliable, _other_warnings = _pick_hash(drawing_digest, ignore_title)
    if digest["form"] == drawing_digest["form"] and other_reliable and selected == other_hash:
        return "added", "上一套没有。与这张图现有版本相同，沿用。", drawing_digest["version_id"], True
    return "added", "上一套没有，记为新版本。", None, False


def _plan_snapshot(conn, folder: Path, project_id: str, mode: str, ignore_title: bool) -> dict:
    if mode not in ("full", "patch"):
        raise AppError("提交方式只能是整套或补图。")
    staged = _stage_list(conn, project_id)["sheets"]
    if not staged:
        raise AppError("待提交里还没有图纸。先导入来图，再放入待提交。")
    seen = set()
    for sheet in staged:
        key = (sheet["workshop_id"], sheet["discipline_id"], sheet["number"])
        if key in seen:
            raise AppError(f"{sheet['number']} 在待提交里出现了两次。")
        seen.add(key)
    head = _head_row(conn, project_id)
    parent_entries = _parent_map(conn, head["id"]) if head is not None else {}
    items = []
    staged_keys = set()
    for sheet in staged:
        key = (sheet["workshop_id"], sheet["discipline_id"], sheet["number"])
        staged_keys.add(key)
        drawing = _find_drawing(conn, project_id, sheet["workshop_id"], sheet["discipline_id"], sheet["number"])
        if drawing is not None and drawing["status"] == "void":
            raise AppError(f"{sheet['number']} 已作废。取消作废后才能放进新的一套。")
        source = _import_row(conn, project_id, sheet["import_id"])
        digest = _digest_source(folder, source, sheet["boundary"], sheet["region"], sheet["page_index"])
        parent = parent_entries.get(key)
        drawing_digest = None
        if parent is None and drawing is not None:
            current = conn.execute(
                "SELECT id FROM version WHERE drawing_id = ? AND is_current = 1",
                (drawing["id"],),
            ).fetchone()
            if current is not None:
                drawing_digest = _digest_version(conn, folder, current["id"])
        change, reason, version_id, reuse = _classify(parent, digest, drawing_digest, ignore_title)
        selected, reliable, warnings = _pick_hash(digest, ignore_title)
        seq = None
        if version_id:
            version = conn.execute("SELECT seq FROM version WHERE id = ?", (version_id,)).fetchone()
            seq = version["seq"] if version else None
        items.append({
            "change": change,
            "reason": reason,
            "reuse": reuse,
            "number": sheet["number"],
            "title": sheet["title"],
            "workshop_id": sheet["workshop_id"],
            "discipline_id": sheet["discipline_id"],
            "workshop_name": sheet["workshop_name"],
            "discipline_name": sheet["discipline_name"],
            "drawing_id": drawing["id"] if drawing is not None else None,
            "version_id": version_id,
            "seq": seq,
            "form": digest["form"],
            "hash": digest["hash"],
            "hash_full": digest["hash_full"],
            "reliable": digest["reliable"],
            "reliable_full": digest["reliable_full"],
            "warnings": warnings,
            "selected_reliable": reliable,
            "stage_id": sheet["id"],
            "import_id": sheet["import_id"],
            "boundary": sheet["boundary"],
            "region": sheet["region"],
            "page_index": sheet["page_index"],
            "note": sheet["note"],
            "selected_hash": selected,
        })
    for key, parent in parent_entries.items():
        if key in staged_keys:
            continue
        change = "removed" if mode == "full" else "carried"
        reason = "本套未提交。整套提交后从当前套移除，历史版本仍在。" if change == "removed" else "本套未提交，沿用上一套。"
        items.append({
            "change": change,
            "reason": reason,
            "reuse": change == "carried",
            "number": parent["number"],
            "title": parent["title"],
            "workshop_id": parent["workshop_id"],
            "discipline_id": parent["discipline_id"],
            "workshop_name": parent["workshop_name"],
            "discipline_name": parent["discipline_name"],
            "drawing_id": parent["drawing_id"],
            "version_id": parent["version_id"] if change == "carried" else None,
            "seq": parent["seq"] if change == "carried" else parent["seq"],
            "form": parent["form"],
            "hash": parent["content_hash"],
            "hash_full": parent["content_hash_full"],
            "reliable": bool(parent["reliable"]),
            "reliable_full": bool(parent["reliable_full"]),
            "warnings": [],
            "selected_reliable": bool(parent["reliable"] if ignore_title else parent["reliable_full"]),
            "stage_id": None,
            "import_id": None,
            "boundary": None,
            "region": None,
            "page_index": None,
            "note": "",
            "selected_hash": parent["content_hash"] if ignore_title else parent["content_hash_full"],
        })
    covered = {(item["workshop_id"], item["discipline_id"], item["number"]) for item in items}
    outside = []
    for row in conn.execute(
        """SELECT d.*, w.name AS workshop_name, s.name AS discipline_name
           FROM drawing d
           JOIN workshop w ON w.id = d.workshop_id
           JOIN discipline s ON s.id = d.discipline_id
           WHERE d.project_id = ? AND d.status = 'active'""",
        (project_id,),
    ):
        key = (row["workshop_id"], row["discipline_id"], row["number"])
        if key in covered:
            continue
        outside.append({
            "number": row["number"],
            "title": row["title"],
            "workshop_name": row["workshop_name"],
            "discipline_name": row["discipline_name"],
            "reason": "不在上一套，也没放入这次待提交。提交后不会进入当前套。",
        })
    stats = _blank_stats()
    for item in items:
        stats[item["change"]] += 1
    items.sort(key=lambda item: (_natural(item["workshop_name"]), _natural(item["discipline_name"]), _natural(item["number"])))
    outside.sort(key=lambda item: (_natural(item["workshop_name"]), _natural(item["discipline_name"]), _natural(item["number"])))
    return {
        "mode": mode,
        "ignore_title": ignore_title,
        "parent_id": head["id"] if head is not None else None,
        "parent_seq": head["seq"] if head is not None else None,
        "items": items,
        "outside": outside,
        "stats": stats,
    }


def _public_plan(plan: dict) -> dict:
    items = []
    for item in plan["items"]:
        items.append({
            "change": item["change"],
            "reason": item["reason"],
            "number": item["number"],
            "title": item["title"],
            "workshop_name": item["workshop_name"],
            "discipline_name": item["discipline_name"],
            "seq": item["seq"],
            "form": item["form"],
            "warnings": item["warnings"],
            "stage_id": item["stage_id"],
        })
    return {
        "mode": plan["mode"],
        "ignore_title": plan["ignore_title"],
        "parent_seq": plan["parent_seq"],
        "items": items,
        "outside": plan["outside"],
        "stats": plan["stats"],
    }


def plan_snapshot(project_id: str, mode: str, ignore_title: bool = True) -> dict:
    conn = _conn(project_id)
    try:
        plan = _plan_snapshot(conn, project_dir(project_id), project_id, mode, ignore_title)
    finally:
        conn.close()
    return _public_plan(plan)


def _snapshot_sheet(item: dict, received_on: str, seq: int, message: str) -> dict:
    return {
        "workshop_id": item["workshop_id"],
        "discipline_id": item["discipline_id"],
        "number": item["number"],
        "title": item["title"],
        "boundary": item["boundary"],
        "region": item["region"],
        "page_index": item["page_index"],
        "received_on": received_on,
        "batch": f"S{seq}",
        "note": item["note"] or message,
    }


def commit_snapshot(project_id: str, message: str, received_on: str, mode: str, ignore_title: bool = True) -> dict:
    message = (message or "").strip()
    if not message:
        raise AppError("请写提交说明。")
    conn = _conn(project_id)
    folder = project_dir(project_id)
    try:
        plan = _plan_snapshot(conn, folder, project_id, mode, ignore_title)
        if not any(item["change"] in ("added", "modified", "uncertain", "removed") for item in plan["items"]):
            raise AppError("这一套和当前套没有差异，没有提交。")
        head = _head_row(conn, project_id)
        seq = 1 if head is None else int(head["seq"]) + 1
        snap_id = store.new_id()
        conn.execute(
            """INSERT INTO snapshot
               (id, project_id, parent_id, seq, message, received_on, mode, created_at)
               VALUES (?, ?, ?, ?, ?, ?, ?, ?)""",
            (snap_id, project_id, plan["parent_id"], seq, message, received_on or "", mode, store.now()),
        )
        for item in plan["items"]:
            version_id = item["version_id"]
            drawing_id = item["drawing_id"]
            if item["change"] in ("added", "modified", "uncertain") and not item["reuse"]:
                source = _import_row(conn, project_id, item["import_id"])
                registered = _register_one(conn, folder, project_id, source, _snapshot_sheet(item, received_on or "", seq, message))
                version_id = registered["version_id"]
                drawing_id = registered["drawing_id"]
                item["seq"] = registered["seq"]
            elif item["change"] == "unchanged" and item["title"] and drawing_id:
                current_title = conn.execute("SELECT title FROM drawing WHERE id = ?", (drawing_id,)).fetchone()
                if current_title is not None and item["title"] != current_title["title"]:
                    conn.execute("UPDATE drawing SET title = ? WHERE id = ?", (item["title"], drawing_id))
                    _audit(conn, project_id, drawing_id, "admin_fix", "提交时更正图名，未开新版本")
            if item["change"] != "removed" and not version_id:
                raise AppError(f"{item['number']} 没有可沿用的版本。")
            if item["change"] != "removed" and not drawing_id:
                raise AppError(f"{item['number']} 没有写进这一套。")
            conn.execute(
                """INSERT INTO snapshot_entry
                   (id, snapshot_id, drawing_id, version_id, change, form, content_hash, content_hash_full, reliable, reliable_full)
                   VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?)""",
                (
                    store.new_id(),
                    snap_id,
                    drawing_id,
                    version_id,
                    item["change"],
                    item["form"],
                    item["hash"],
                    item["hash_full"],
                    1 if item["reliable"] else 0,
                    1 if item["reliable_full"] else 0,
                ),
            )
        conn.execute("DELETE FROM stage_sheet WHERE project_id = ?", (project_id,))
        _audit(conn, project_id, None, "snapshot", f"S{seq} {message}")
        conn.commit()
    except Exception:
        conn.rollback()
        conn.close()
        raise
    conn.close()
    public = _public_plan(plan)
    public["id"] = snap_id
    public["seq"] = seq
    public["message"] = message
    return public


def list_snapshots(project_id: str) -> dict:
    conn = _conn(project_id)
    rows = conn.execute(
        "SELECT * FROM snapshot WHERE project_id = ? ORDER BY seq DESC",
        (project_id,),
    ).fetchall()
    snapshots = []
    for row in rows:
        stats = _blank_stats()
        for entry in conn.execute("SELECT change FROM snapshot_entry WHERE snapshot_id = ?", (row["id"],)):
            stats[entry["change"]] = stats.get(entry["change"], 0) + 1
        snapshots.append({
            "id": row["id"],
            "seq": row["seq"],
            "parent_id": row["parent_id"],
            "message": row["message"],
            "received_on": row["received_on"],
            "mode": row["mode"],
            "created_at": row["created_at"],
            "stats": stats,
        })
    conn.close()
    return {"snapshots": snapshots}


def _snapshot_tree(conn, snapshot_id: str) -> dict:
    rows = conn.execute(
        """SELECT e.*, d.number, d.title, d.workshop_id, d.discipline_id,
                  w.name AS workshop_name, s.name AS discipline_name, v.seq
           FROM snapshot_entry e
           JOIN drawing d ON d.id = e.drawing_id
           JOIN workshop w ON w.id = d.workshop_id
           JOIN discipline s ON s.id = d.discipline_id
           LEFT JOIN version v ON v.id = e.version_id
           WHERE e.snapshot_id = ? AND e.version_id IS NOT NULL""",
        (snapshot_id,),
    )
    found = {}
    for row in rows:
        item = dict(row)
        found[(item["workshop_id"], item["discipline_id"], item["number"])] = item
    return found


def diff_snapshots(project_id: str, old_id: str, new_id: str) -> dict:
    if old_id == new_id:
        raise AppError("请选择两套不同的图纸。")
    conn = _conn(project_id)
    old = conn.execute("SELECT * FROM snapshot WHERE id = ? AND project_id = ?", (old_id, project_id)).fetchone()
    new = conn.execute("SELECT * FROM snapshot WHERE id = ? AND project_id = ?", (new_id, project_id)).fetchone()
    if old is None or new is None:
        conn.close()
        raise AppError("套图记录不存在。")
    old_map = _snapshot_tree(conn, old_id)
    new_map = _snapshot_tree(conn, new_id)
    conn.close()
    items = []
    for key in set(old_map) | set(new_map):
        before = old_map.get(key)
        after = new_map.get(key)
        sample = after or before
        if before is None:
            change, reason = "added", "只在较新的一套里。"
            seq = after["seq"]
        elif after is None:
            change, reason = "removed", "只在较旧的一套里。"
            seq = before["seq"]
        elif before["form"] != after["form"]:
            change, reason = "modified", "文件种类不同。"
            seq = after["seq"]
        elif not before["reliable"] or not after["reliable"]:
            change, reason = "uncertain", "有未能可靠读取的图元，不能当成没有差异。"
            seq = after["seq"]
        elif before["content_hash"] and before["content_hash"] == after["content_hash"]:
            change, reason = "unchanged", "几何指纹相同。"
            seq = after["seq"]
        else:
            change, reason = "modified", "几何指纹不同。"
            seq = after["seq"]
        items.append({
            "change": change,
            "reason": reason,
            "number": sample["number"],
            "title": sample["title"],
            "workshop_name": sample["workshop_name"],
            "discipline_name": sample["discipline_name"],
            "seq": seq,
            "form": sample["form"],
            "warnings": [],
        })
    items.sort(key=lambda item: (_natural(item["workshop_name"]), _natural(item["discipline_name"]), _natural(item["number"])))
    stats = _blank_stats()
    for item in items:
        stats[item["change"]] += 1
    return {
        "old": {"id": old["id"], "seq": old["seq"], "message": old["message"]},
        "new": {"id": new["id"], "seq": new["seq"], "message": new["message"]},
        "items": items,
        "stats": stats,
    }


def set_status(project_id: str, drawing_id: str, status: str) -> dict:
    if status not in ("active", "void"):
        raise AppError("状态只能是在用或作废。")
    conn = _conn(project_id)
    drawing = conn.execute("SELECT * FROM drawing WHERE id = ? AND project_id = ?", (drawing_id, project_id)).fetchone()
    if drawing is None:
        conn.close()
        raise AppError("图纸不存在。")
    conn.execute("UPDATE drawing SET status = ? WHERE id = ?", (status, drawing_id))
    _audit(conn, project_id, drawing_id, "void" if status == "void" else "restore", drawing["number"])
    conn.commit()
    conn.close()
    return drawing_detail(project_id, drawing_id)


def tree(project_id: str, mode: str | None = None) -> dict:
    project = get_project(project_id)
    mode = mode or project["view_mode"]
    conn = _conn(project_id)
    drawings = [dict(row) for row in conn.execute(
        """SELECT d.*, w.name AS workshop_name, w.sort_order AS workshop_sort,
                  s.name AS discipline_name, s.sort_order AS discipline_sort
           FROM drawing d
           JOIN workshop w ON w.id = d.workshop_id
           JOIN discipline s ON s.id = d.discipline_id
           WHERE d.project_id = ?""",
        (project_id,),
    )]
    versions = {}
    for row in conn.execute(
        """SELECT v.*, d.project_id FROM version v JOIN drawing d ON d.id = v.drawing_id
           WHERE d.project_id = ? ORDER BY v.seq""",
        (project_id,),
    ):
        item = dict(row)
        item["files"] = [
            {
                "form": f["form"],
                "source_name": f["source_name"],
                "page_index": f["page_index"],
                "has_geometry": bool(f["geometry_rel"]),
            }
            for f in conn.execute("SELECT * FROM sheet_file WHERE version_id = ?", (item["id"],))
        ]
        versions.setdefault(item["drawing_id"], []).append(item)
    head_row = _head_row(conn, project_id)
    head = dict(head_row) if head_row is not None else None
    head_versions = {}
    if head is not None:
        for row in conn.execute(
            """SELECT e.drawing_id, v.seq FROM snapshot_entry e
               JOIN version v ON v.id = e.version_id
               WHERE e.snapshot_id = ?""",
            (head["id"],),
        ):
            head_versions[row["drawing_id"]] = row["seq"]
    conn.close()
    drawings.sort(key=lambda item: (_natural(item["workshop_name"]), _natural(item["discipline_name"]), _natural(item["number"])))
    for drawing in drawings:
        drawing["versions"] = versions.get(drawing["id"], [])
        current = next((v for v in drawing["versions"] if v["is_current"]), None)
        drawing["current_seq"] = current["seq"] if current else None
        drawing["set_seq"] = head_versions.get(drawing["id"])
        drawing["in_set"] = head is None or drawing["id"] in head_versions
        forms = set()
        if current:
            forms = {f["form"] for f in current["files"]}
        drawing["pdf_behind"] = "cad" in forms and "pdf" not in forms and any(
            "pdf" in {f["form"] for f in v["files"]} for v in drawing["versions"] if not v["is_current"]
        )
    if mode == "discipline":
        nodes = _group(project["disciplines"], drawings, "discipline_id", "discipline_name", "workshops", "workshop_id", "workshop_name")
    else:
        nodes = _group(project["workshops"], drawings, "workshop_id", "workshop_name", "disciplines", "discipline_id", "discipline_name")
    head_info = None
    if head is not None:
        head_info = {"id": head["id"], "seq": head["seq"], "message": head["message"], "mode": head["mode"]}
    return {"mode": mode, "nodes": nodes, "drawing_count": len(drawings), "head": head_info}


def _group(parents, drawings, parent_key, parent_name, child_label, child_key, child_name):
    nodes = []
    for parent in parents:
        children = []
        related = [d for d in drawings if d[parent_key] == parent["id"]]
        child_ids = []
        for drawing in related:
            if drawing[child_key] not in child_ids:
                child_ids.append(drawing[child_key])
        for child_id in child_ids:
            sheets = [d for d in related if d[child_key] == child_id]
            children.append({"id": child_id, "name": sheets[0][child_name], "drawings": sheets})
        nodes.append({"id": parent["id"], "name": parent["name"], child_label: children})
    return nodes


def drawing_detail(project_id: str, drawing_id: str) -> dict:
    conn = _conn(project_id)
    drawing = conn.execute(
        """SELECT d.*, w.name AS workshop_name, s.name AS discipline_name
           FROM drawing d
           JOIN workshop w ON w.id = d.workshop_id
           JOIN discipline s ON s.id = d.discipline_id
           WHERE d.id = ? AND d.project_id = ?""",
        (drawing_id, project_id),
    ).fetchone()
    if drawing is None:
        conn.close()
        raise AppError("图纸不存在。")
    result = dict(drawing)
    result["versions"] = []
    for version in conn.execute("SELECT * FROM version WHERE drawing_id = ? ORDER BY seq DESC", (drawing_id,)):
        item = dict(version)
        item["files"] = []
        for sheet in conn.execute("SELECT * FROM sheet_file WHERE version_id = ?", (version["id"],)):
            file_info = dict(sheet)
            file_info["boundary"] = store.loads(file_info.pop("boundary_json"))
            file_info["visible"] = store.loads(file_info.pop("visible_json"))
            file_info["region"] = store.loads(file_info.pop("region_json"))
            item["files"].append(file_info)
        result["versions"].append(item)
    result["audit"] = [dict(row) for row in conn.execute("SELECT * FROM audit WHERE drawing_id = ? ORDER BY at DESC", (drawing_id,))]
    conn.close()
    current = next((v for v in result["versions"] if v["is_current"]), None)
    current_forms = {f["form"] for f in current["files"]} if current else set()
    older_pdf = any("pdf" in {f["form"] for f in v["files"]} for v in result["versions"] if not v["is_current"])
    result["pdf_behind"] = "pdf" not in current_forms and older_pdf
    return result


def _version_file(project_id: str, version_id: str, form: str):
    conn = _conn(project_id)
    row = conn.execute(
        """SELECT f.*, v.seq, v.drawing_id, d.project_id
           FROM sheet_file f
           JOIN version v ON v.id = f.version_id
           JOIN drawing d ON d.id = v.drawing_id
           WHERE f.version_id = ? AND f.form = ? AND d.project_id = ?""",
        (version_id, form, project_id),
    ).fetchone()
    conn.close()
    return row


def preview_cad(project_id: str, version_id: str) -> tuple[str, list[str]]:
    row = _version_file(project_id, version_id, "cad")
    if row is None or not row["geometry_rel"]:
        raise AppError("这个版本没有可预览的 CAD。")
    path = project_dir(project_id) / row["geometry_rel"]
    frame = cad.frame_of(store.loads(row["boundary_json"]))
    return cad.render_svg(path, frame)


def preview_pdf(project_id: str, version_id: str, out: Path) -> Path:
    row = _version_file(project_id, version_id, "pdf")
    if row is None:
        raise AppError("这个版本没有 PDF。")
    pdftools.render_png(
        project_dir(project_id) / row["working_rel"],
        int(row["page_index"] or 0),
        out,
        store.loads(row["region_json"]),
    )
    return out


def import_preview_svg(project_id: str, import_id: str) -> str:
    conn = _conn(project_id)
    source = _import_row(conn, project_id, import_id)
    conn.close()
    if not source["geometry_rel"]:
        raise AppError("这份来图还不能预览 CAD。")
    svg, _warnings = cad.render_svg(project_dir(project_id) / source["geometry_rel"], None)
    return svg


def import_preview_png(project_id: str, import_id: str, page_index: int, out: Path) -> dict:
    conn = _conn(project_id)
    source = _import_row(conn, project_id, import_id)
    conn.close()
    if source["kind"] != "pdf":
        raise AppError("这不是 PDF。")
    path = project_dir(project_id) / source["working_rel"]
    pdftools.render_png(path, page_index, out, None, zoom=1.4)
    width, height = pdftools.page_size(path, page_index)
    return {"width": width, "height": height, "zoom": 1.4}


def compare_versions(project_id: str, old_id: str, new_id: str, align: dict | None, ignore_title: bool, same_opacity: float) -> dict:
    conn = _conn(project_id)
    old = conn.execute(
        "SELECT v.*, d.project_id, d.id drawing_id FROM version v JOIN drawing d ON d.id = v.drawing_id WHERE v.id = ?",
        (old_id,),
    ).fetchone()
    new = conn.execute(
        "SELECT v.*, d.project_id, d.id drawing_id FROM version v JOIN drawing d ON d.id = v.drawing_id WHERE v.id = ?",
        (new_id,),
    ).fetchone()
    if old is None or new is None or old["project_id"] != project_id or new["project_id"] != project_id:
        conn.close()
        raise AppError("版本不存在。")
    if old["drawing_id"] != new["drawing_id"]:
        conn.close()
        raise AppError("只能比较同一张图的不同版本。")
    old_cad = conn.execute("SELECT * FROM sheet_file WHERE version_id = ? AND form = 'cad'", (old_id,)).fetchone()
    new_cad = conn.execute("SELECT * FROM sheet_file WHERE version_id = ? AND form = 'cad'", (new_id,)).fetchone()
    old_pdf = conn.execute("SELECT * FROM sheet_file WHERE version_id = ? AND form = 'pdf'", (old_id,)).fetchone()
    new_pdf = conn.execute("SELECT * FROM sheet_file WHERE version_id = ? AND form = 'pdf'", (new_id,)).fetchone()
    conn.close()
    folder = project_dir(project_id)
    if old_cad and new_cad and old_cad["geometry_rel"] and new_cad["geometry_rel"]:
        result = cad.compare(
            folder / old_cad["geometry_rel"],
            cad.frame_of(store.loads(old_cad["boundary_json"])),
            folder / new_cad["geometry_rel"],
            cad.frame_of(store.loads(new_cad["boundary_json"])),
            align,
            ignore_title,
            same_opacity,
        )
        result["kind"] = "cad"
        return result
    if old_pdf and new_pdf:
        image = pdftools.visual_diff(
            folder / old_pdf["working_rel"],
            int(old_pdf["page_index"] or 0),
            store.loads(old_pdf["region_json"]),
            folder / new_pdf["working_rel"],
            int(new_pdf["page_index"] or 0),
            store.loads(new_pdf["region_json"]),
            align,
            same_opacity,
        )
        cache = folder / "cache" / f"diff-{old_id}-{new_id}.png"
        cache.parent.mkdir(parents=True, exist_ok=True)
        image["image"].save(cache)
        return {"kind": "pdf", "image": str(cache.relative_to(folder)), "stats": image["stats"], "warnings": image["warnings"]}
    raise AppError("这两个版本没有同一种可比较的文件。")


def _selection(project_id: str, workshop_id: str | None, discipline_id: str | None, history: bool) -> list[dict]:
    conn = _conn(project_id)
    project = conn.execute("SELECT name FROM project WHERE id = ?", (project_id,)).fetchone()
    sql = """SELECT d.*, w.name AS workshop_name, w.sort_order AS workshop_sort,
                    s.name AS discipline_name, s.sort_order AS discipline_sort
             FROM drawing d
             JOIN workshop w ON w.id = d.workshop_id
             JOIN discipline s ON s.id = d.discipline_id
             WHERE d.project_id = ? AND d.status = 'active'"""
    args: list = [project_id]
    if workshop_id:
        sql += " AND d.workshop_id = ?"
        args.append(workshop_id)
    if discipline_id:
        sql += " AND d.discipline_id = ?"
        args.append(discipline_id)
    drawings = [dict(row) for row in conn.execute(sql, args)]
    drawings.sort(key=lambda item: (item["workshop_sort"], item["discipline_sort"], _natural(item["number"])))
    members = None if history else _head_members(conn, project_id)
    rows = []
    for drawing in drawings:
        if members is not None and drawing["id"] not in members:
            continue
        if history:
            versions = conn.execute("SELECT * FROM version WHERE drawing_id = ? ORDER BY seq", (drawing["id"],)).fetchall()
        elif members is not None:
            versions = conn.execute("SELECT * FROM version WHERE id = ?", (members[drawing["id"]],)).fetchall()
        else:
            versions = conn.execute("SELECT * FROM version WHERE drawing_id = ? AND is_current = 1", (drawing["id"],)).fetchall()
        for version in versions:
            files = {f["form"]: dict(f) for f in conn.execute("SELECT * FROM sheet_file WHERE version_id = ?", (version["id"],))}
            rows.append({
                "project": project["name"],
                "drawing": drawing,
                "version": dict(version),
                "files": files,
            })
    conn.close()
    return rows


def _ordered(rows: list[dict], order: str) -> list[dict]:
    if order == "discipline":
        rows = sorted(rows, key=lambda item: (item["drawing"]["discipline_sort"], item["drawing"]["workshop_sort"], _natural(item["drawing"]["number"]), item["version"]["seq"]))
    else:
        rows = sorted(rows, key=lambda item: (item["drawing"]["workshop_sort"], item["drawing"]["discipline_sort"], _natural(item["drawing"]["number"]), item["version"]["seq"]))
    return rows


def _label(row: dict) -> str:
    drawing = row["drawing"]
    version = row["version"]
    date = version.get("received_on") or ""
    title = drawing["title"] or "未命名"
    return f"{drawing['workshop_name']}／{drawing['discipline_name']}／{drawing['number']}｜{title}｜V{version['seq']}" + (f"｜{date}" if date else "")


def _catalog_line(index: int, row: dict) -> str:
    drawing = row["drawing"]
    version = row["version"]
    return "  ".join([
        str(index),
        drawing["workshop_name"],
        drawing["discipline_name"],
        drawing["number"],
        drawing["title"] or "",
        f"V{version['seq']}",
        version.get("received_on") or "",
    ])


def export_cad(project_id: str, workshop_id: str | None, discipline_id: str | None, history: bool, order: str) -> dict:
    rows = _ordered(_selection(project_id, workshop_id, discipline_id, history), order)
    if not rows:
        raise AppError("这个范围里没有在用的图纸。")
    folder = project_dir(project_id)
    sheets = []
    missing = []
    for row in rows:
        cad_file = row["files"].get("cad")
        label = _label(row)
        if not cad_file or not cad_file.get("geometry_rel"):
            missing.append(label)
            continue
        sheets.append({
            "path": str(folder / cad_file["geometry_rel"]),
            "frame": store.loads(cad_file["boundary_json"]),
            "label": label,
            "project": row["project"],
        })
    if not sheets:
        raise AppError("选定范围的当前版本没有 CAD，未用旧版顶上。" + " ".join(missing))
    stamp = store.now().replace(":", "").replace("-", "")
    out_dir = folder / "exports"
    dxf_path = out_dir / f"汇编-{stamp}.dxf"
    report = cad.compile_sheets(sheets, dxf_path)
    report["missing"] = missing
    if missing:
        report["warnings"].append("以下图纸这次没有 CAD，未编入文件：" + "；".join(missing))
    dwg_error = ""
    try:
        dwg = convert.to_dwg(dxf_path, out_dir)
        report["dwg"] = str(dwg.relative_to(folder))
    except Exception as exc:
        dwg_error = str(exc)
        report["warnings"].append(dwg_error)
    report["dxf"] = str(dxf_path.relative_to(folder))
    catalog = out_dir / f"目录-{stamp}.csv"
    _write_catalog(catalog, rows)
    report["catalog"] = str(catalog.relative_to(folder))
    report["complete"] = not report["skipped"] and not missing and not dwg_error
    return report


def export_pdf(project_id: str, workshop_id: str | None, discipline_id: str | None, history: bool, order: str) -> dict:
    rows = _ordered(_selection(project_id, workshop_id, discipline_id, history), order)
    if not rows:
        raise AppError("这个范围里没有在用的图纸。")
    folder = project_dir(project_id)
    booklet_rows = []
    for index, row in enumerate(rows, start=1):
        pdf = row["files"].get("pdf")
        booklet_rows.append({
            "label": _label(row),
            "catalog": _catalog_line(index, row),
            "path": str(folder / pdf["working_rel"]) if pdf else None,
            "page_index": (pdf or {}).get("page_index") or 0,
            "region": store.loads(pdf["region_json"]) if pdf else None,
        })
    stamp = store.now().replace(":", "").replace("-", "")
    out = folder / "exports" / f"图册-{stamp}.pdf"
    return pdftools.build_booklet(rows[0]["project"], booklet_rows, out)


def _write_catalog(path: Path, rows: list[dict]) -> None:
    path.parent.mkdir(parents=True, exist_ok=True)
    with path.open("w", newline="", encoding="utf-8-sig") as handle:
        writer = csv.writer(handle)
        writer.writerow(["序号", "车间／栋号", "专业", "图号", "图名", "输出版本", "收图日期", "来源文件"])
        for index, row in enumerate(rows, start=1):
            files = row["files"]
            source = "、".join(item["source_name"] for item in files.values())
            version = row["version"]
            drawing = row["drawing"]
            writer.writerow([
                index,
                drawing["workshop_name"],
                drawing["discipline_name"],
                drawing["number"],
                drawing["title"],
                f"V{version['seq']}",
                version.get("received_on") or "",
                source,
            ])


def export_package(project_id: str, delivery_only: bool = False) -> Path:
    project = get_project(project_id)
    folder = project_dir(project_id)
    stamp = store.now().replace(":", "").replace("-", "")
    name = "最新交付包" if delivery_only else "完整工程包"
    out = folder / "exports" / f"{project['name']}-{name}-{stamp}.zip"
    out.parent.mkdir(parents=True, exist_ok=True)
    if delivery_only:
        rows = _ordered(_selection(project_id, None, None, False), project["view_mode"])
        catalog = folder / "exports" / f"目录-{stamp}.csv"
        _write_catalog(catalog, rows)
        with zipfile.ZipFile(out, "w", zipfile.ZIP_DEFLATED) as archive:
            archive.write(catalog, "目录.csv")
            note = io.StringIO()
            note.write(f"{project['name']}\n当前采用版本。作废图未收入。\n")
            for row in rows:
                label = _label(row)
                for form, sheet in row["files"].items():
                    rel = sheet.get("geometry_rel") or sheet["working_rel"]
                    src = folder / rel
                    if src.exists():
                        archive.write(src, f"图纸/{label}/{src.name}")
                if "cad" not in row["files"]:
                    note.write(f"{label} 没有 CAD\n")
                if "pdf" not in row["files"]:
                    note.write(f"{label} 没有 PDF\n")
            archive.writestr("说明.txt", note.getvalue())
        return out
    with zipfile.ZipFile(out, "w", zipfile.ZIP_DEFLATED) as archive:
        for path in folder.rglob("*"):
            if not path.is_file():
                continue
            if "exports" in path.relative_to(folder).parts:
                continue
            archive.write(path, path.relative_to(folder).as_posix())
        archive.writestr("manifest.json", json.dumps({"id": project_id, "name": project["name"], "kind": "drawing-set"}, ensure_ascii=False))
    return out


def import_package(data: bytes) -> dict:
    import tempfile

    with tempfile.TemporaryDirectory() as tmp:
        archive_path = Path(tmp) / "package.zip"
        archive_path.write_bytes(data)
        with zipfile.ZipFile(archive_path) as archive:
            names = archive.namelist()
            if "project.sqlite" not in names or "manifest.json" not in names:
                raise AppError("这不是可以重新打开的完整工程包。")
            manifest = json.loads(archive.read("manifest.json"))
            project_id = manifest["id"]
            if project_dir(project_id).exists():
                raise AppError("这台电脑上已经有这个工程。")
            target = project_dir(project_id)
            for info in archive.infolist():
                name = info.filename
                if name.startswith("/") or ".." in Path(name).parts:
                    raise AppError("工程包里有不安全的路径。")
            archive.extractall(target)
    return get_project(project_id)
