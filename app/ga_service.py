"""Service module tái sử dụng engine Giáo Án THLX (TT17) cho cả server độc lập và App Hợp Nhất."""
from __future__ import annotations

import base64
import threading
import zipfile
from datetime import date, datetime, timedelta
from pathlib import Path
from typing import Any, Callable, Dict, List, Optional
from urllib.parse import quote

from app.excel_parser import (
    _canonical_prac_key,
    build_teacher_lesson_plan,
    fold_vi,
    norm_name,
    parse_khdt_workbook,
    parse_phan_xe_workbook,
    split_cumulative_ranges,
)
from app.word_generator import (
    NOTEBOOK_TEMPLATE_PATH,
    build_cover_info,
    build_notebook_info,
    generate_teacher_docx,
    generate_teacher_notebook_docx,
    sanitize_filename,
)

GA_BASE_DIR = Path(__file__).resolve().parent.parent
GA_UPLOAD_DIR = GA_BASE_DIR / "uploads"
GA_OUT_DIR = GA_BASE_DIR / "GiaoAn_Output"

GA_UPLOAD_DIR.mkdir(parents=True, exist_ok=True)
GA_OUT_DIR.mkdir(parents=True, exist_ok=True)

_GA_LOCK = threading.RLock()
_GA_STATE: Dict[str, Any] = {
    "khdt_path": None,
    "phan_xe_path": None,
    "khdt_paths": [],
    "phan_xe_paths": [],
    "khdt": {},
    "phan_xe": {},
    "loaded": False,
}


def _find_default_files() -> tuple[List[Path], List[Path]]:
    khdts: List[Path] = []
    phan_xes: List[Path] = []
    for p in sorted(GA_BASE_DIR.glob("*.xlsx"), key=lambda x: x.stat().st_mtime):
        if p.name.startswith("~$"):
            continue
        low = fold_vi(p.name)
        if "khdt" in low:
            khdts.append(p)
        elif "phan xe" in low or "phanxe" in low:
            phan_xes.append(p)
    return khdts, phan_xes


def _ensure_loaded(force: bool = False) -> None:
    with _GA_LOCK:
        if _GA_STATE["loaded"] and not force:
            return
        def_khdts, def_pxs = _find_default_files()
        if _GA_STATE["khdt_path"] is None:
            _GA_STATE["khdt_paths"] = def_khdts
            merged_k: Dict[str, Dict[str, Any]] = {}
            for p in def_khdts:
                if p.exists():
                    merged_k.update(parse_khdt_workbook(p))
            _GA_STATE["khdt"] = merged_k
        else:
            p = Path(_GA_STATE["khdt_path"])
            _GA_STATE["khdt_paths"] = [p] if p.exists() else []
            _GA_STATE["khdt"] = parse_khdt_workbook(p) if p.exists() else {}

        if _GA_STATE["phan_xe_path"] is None:
            _GA_STATE["phan_xe_paths"] = def_pxs
            merged_p: Dict[str, Dict[str, Any]] = {}
            for p in def_pxs:
                if p.exists():
                    merged_p.update(parse_phan_xe_workbook(p))
            _GA_STATE["phan_xe"] = merged_p
        else:
            p = Path(_GA_STATE["phan_xe_path"])
            _GA_STATE["phan_xe_paths"] = [p] if p.exists() else []
            _GA_STATE["phan_xe"] = parse_phan_xe_workbook(p) if p.exists() else {}

        _GA_STATE["loaded"] = True


def _serialize_lesson(ls: Dict[str, Any]) -> Dict[str, Any]:
    return {
        "order": ls.get("ga"),
        "lesson_name": ls.get("title", ""),
        "hours": ls.get("hours", ""),
        "start_date": ls.get("start_date", ""),
        "end_date": ls.get("end_date", ""),
        "sign_date": ls.get("sign_date", ""),
        "plate": ls.get("plate", ""),
        "source": ls.get("source", ""),
        "adjusted": bool(ls.get("makeup_days", 0) > 0),
        "adjust_note": ls.get("makeup_note", ""),
    }


def _match_teachers(groups: List[Dict[str, Any]], query: str) -> List[Dict[str, Any]]:
    q = fold_vi(query)
    if not q:
        return list(groups)
    return [g for g in groups if q in fold_vi(g.get("teacher", ""))]


def ga_courses() -> Dict[str, Any]:
    _ensure_loaded()
    with _GA_LOCK:
        khdt = _GA_STATE["khdt"]
        phan_xe = _GA_STATE["phan_xe"]
        courses = []
        all_codes = sorted(set(khdt.keys()) | set(phan_xe.keys()))
        for code in all_codes:
            k = khdt.get(code)
            p = phan_xe.get(code)
            courses.append(
                {
                    "code": code,
                    "has_khdt": k is not None,
                    "has_phan_xe": p is not None,
                    "course_type": (k or {}).get("course_type") or "",
                    "teacher_count": len((p or {}).get("groups", [])),
                }
            )
        khdt_names = [Path(p).name for p in _GA_STATE.get("khdt_paths", [])]
        px_names = [Path(p).name for p in _GA_STATE.get("phan_xe_paths", [])]
        return {
            "khdt_file": " + ".join(khdt_names) if khdt_names else (Path(_GA_STATE["khdt_path"]).name if _GA_STATE["khdt_path"] else None),
            "phan_xe_file": " + ".join(px_names) if px_names else (Path(_GA_STATE["phan_xe_path"]).name if _GA_STATE["phan_xe_path"] else None),
            "output_dir": str(GA_OUT_DIR),
            "courses": courses,
        }


def ga_course_detail(course_code: str) -> Dict[str, Any]:
    _ensure_loaded()
    with _GA_LOCK:
        code = course_code.strip().upper()
        k = _GA_STATE["khdt"].get(code)
        p = _GA_STATE["phan_xe"].get(code)
        if not k and not p:
            return {"error": f"Không tìm thấy khóa {code}"}
        groups = (p or {}).get("groups", [])
        return {
            "code": code,
            "course_type": (k or {}).get("course_type") or "",
            "has_khdt": k is not None,
            "has_phan_xe": p is not None,
            "teachers": [
                {
                    "stt": g["stt"],
                    "teacher": g["teacher"],
                    "plate": g.get("plate", ""),
                    "students_count": g.get("students_count"),
                    "note": g.get("note", ""),
                }
                for g in groups
            ],
        }


def _norm_course_type(ct: str) -> str:
    u = ct.strip().upper().replace("_", "")
    if u in ("B", "BSS"):
        return "Bss"
    if u == "BSTD":
        return "Bstd"
    if u == "C1":
        return "C1"
    return ""


def _apply_course_type(khdt_course: Dict[str, Any], course_type_override: str = "") -> Dict[str, Any]:
    ct = _norm_course_type(course_type_override)
    if ct:
        copy_k = dict(khdt_course)
        copy_k["course_type"] = ct
        return copy_k
    return khdt_course


def _resolve_course_code(raw_code: str, preferred_type: str = "") -> Optional[str]:
    q = raw_code.strip().upper()
    if not q:
        return None
    all_codes = sorted(set(_GA_STATE["khdt"].keys()) | set(_GA_STATE["phan_xe"].keys()))
    if q in all_codes:
        return q
    matches = [c for c in all_codes if q in c]
    if not matches:
        return None
    pt = preferred_type.strip().upper()
    if pt:
        for c in matches:
            k = _GA_STATE["khdt"].get(c)
            if k and (k.get("course_type") or "").upper() == pt:
                return c
    return matches[0]


def ga_preview(course_code: str, stt: int, course_type_override: str = "") -> Dict[str, Any]:
    _ensure_loaded()
    with _GA_LOCK:
        code = _resolve_course_code(course_code, course_type_override) or course_code.strip().upper()
        k = _GA_STATE["khdt"].get(code)
        p = _GA_STATE["phan_xe"].get(code)
        if not k or not p:
            return {"error": f"Thiếu dữ liệu KHDT hoặc Phân xe cho khóa {code}"}
        teacher_row = next((g for g in p.get("groups", []) if g["stt"] == stt), None)
        if not teacher_row:
            return {"error": f"Không tìm thấy giáo viên STT={stt}"}
        k_eff = _apply_course_type(k, course_type_override)
        lessons, warnings = build_teacher_lesson_plan(k_eff, teacher_row["teacher"], teacher_row.get("plate", ""))
        return {
            "course_code": code,
            "course_type": k_eff["course_type"],
            "teacher": teacher_row,
            "warnings": warnings,
            "lessons": [_serialize_lesson(ls) for ls in lessons],
        }


def ga_all_teachers() -> Dict[str, Any]:
    _ensure_loaded()
    with _GA_LOCK:
        name_map: Dict[str, Dict[str, Any]] = {}
        for code, p in sorted(_GA_STATE["phan_xe"].items()):
            for g in p.get("groups", []):
                name = norm_name(g.get("teacher", ""))
                key = fold_vi(name)
                if not key:
                    continue
                if key not in name_map:
                    name_map[key] = {"teacher": name, "courses": []}
                if code not in name_map[key]["courses"]:
                    name_map[key]["courses"].append(code)
        teachers = sorted(name_map.values(), key=lambda x: fold_vi(x["teacher"]))
        return {"teachers": teachers}


def ga_search_teachers(query: str) -> Dict[str, Any]:
    _ensure_loaded()
    with _GA_LOCK:
        q = fold_vi(query)
        results = []
        if not q:
            return {"results": results}
        for code, p in sorted(_GA_STATE["phan_xe"].items()):
            k = _GA_STATE["khdt"].get(code)
            for g in p.get("groups", []):
                if q in fold_vi(g.get("teacher", "")):
                    results.append(
                        {
                            "course_code": code,
                            "course_type": (k or {}).get("course_type") or "",
                            "has_khdt": k is not None,
                            "stt": g["stt"],
                            "teacher": g["teacher"],
                            "plate": g.get("plate", ""),
                            "students_count": g.get("students_count"),
                            "note": g.get("note", ""),
                        }
                    )
        return {"results": results}


def ga_generate(
    course_code: str,
    teacher_stts: Optional[List[int]] = None,
    teacher_query: str = "",
    course_type_override: str = "",
) -> Dict[str, Any]:
    _ensure_loaded()
    with _GA_LOCK:
        code = _resolve_course_code(course_code, course_type_override) or course_code.strip().upper()
        k = _GA_STATE["khdt"].get(code)
        p = _GA_STATE["phan_xe"].get(code)
        if not k or not p:
            return {"error": f"Thiếu dữ liệu KHDT hoặc Phân xe cho khóa {code}"}
        k_eff = _apply_course_type(k, course_type_override)

        groups = p.get("groups", [])
        if teacher_stts:
            stt_set = {int(x) for x in teacher_stts}
            targets = [g for g in groups if g["stt"] in stt_set]
        else:
            targets = list(groups)

        if teacher_query.strip():
            targets = _match_teachers(targets, teacher_query)

        if not targets:
            return {"error": "Không có giáo viên nào khớp điều kiện lọc."}

        course_out_dir = GA_OUT_DIR / sanitize_filename(code)
        course_out_dir.mkdir(parents=True, exist_ok=True)

        generated = []
        for g in targets:
            plate = g.get("plate", "")
            lessons, warnings = build_teacher_lesson_plan(k_eff, g["teacher"], plate)
            plate_part = sanitize_filename(plate or "ChuaRoBienSo")
            teacher_part = sanitize_filename(g["teacher"])
            fname = f"GA_{sanitize_filename(code)}_{g['stt']:02d}_{teacher_part}_{plate_part}.docx"
            out_path = course_out_dir / fname
            cover_info = build_cover_info(code, k_eff, g)
            generate_teacher_docx(k_eff["course_type"], lessons, out_path, cover_info=cover_info)
            rel = f"{course_out_dir.name}/{fname}"

            nb_fname = None
            nb_rel = None
            if NOTEBOOK_TEMPLATE_PATH.exists():
                nb_fname = f"SotayGV_{sanitize_filename(code)}_{g['stt']:02d}_{teacher_part}_{plate_part}.docx"
                nb_info = build_notebook_info(code, k_eff, g, lessons=lessons)
                generate_teacher_notebook_docx(nb_info, course_out_dir / nb_fname)
                nb_rel = f"{course_out_dir.name}/{nb_fname}"

            generated.append(
                {
                    "stt": g["stt"],
                    "teacher": g["teacher"],
                    "plate": plate,
                    "filename": fname,
                    "relative_path": rel,
                    "download_url": f"/api/ga/download/{quote(rel, safe='/')}",
                    "notebook_filename": nb_fname,
                    "notebook_relative_path": nb_rel,
                    "notebook_download_url": f"/api/ga/download/{quote(nb_rel, safe='/')}" if nb_rel else None,
                    "warnings": warnings,
                }
            )

        zip_rel = None
        if len(generated) > 1:
            suffix = f"_{sanitize_filename(teacher_query.strip())}" if teacher_query.strip() else ""
            zip_name = f"GiaoAn_{sanitize_filename(code)}{suffix}.zip"
            zip_path = GA_OUT_DIR / zip_name
            with zipfile.ZipFile(zip_path, "w", zipfile.ZIP_DEFLATED) as zf:
                for item in generated:
                    fpath = GA_OUT_DIR / item["relative_path"]
                    zf.write(fpath, arcname=item["filename"])
                    if item.get("notebook_relative_path"):
                        nb_fpath = GA_OUT_DIR / item["notebook_relative_path"]
                        zf.write(nb_fpath, arcname=item["notebook_filename"])
            zip_rel = zip_name

        return {
            "course_code": code,
            "count": len(generated),
            "output_dir": str(course_out_dir),
            "files": generated,
            "zip_url": f"/api/ga/download/{quote(zip_rel, safe='/')}" if zip_rel else None,
            "zip_name": zip_rel,
        }


def ga_generate_batch(course_codes: List[str], teacher_query: str = "") -> Dict[str, Any]:
    _ensure_loaded()
    with _GA_LOCK:
        codes = [c.strip().upper() for c in course_codes if str(c).strip()]
        if not codes:
            return {"error": "Vui lòng chọn ít nhất 1 khóa học."}

        all_generated = []
        missing_courses = []
        for code in codes:
            k = _GA_STATE["khdt"].get(code)
            p = _GA_STATE["phan_xe"].get(code)
            if not k or not p:
                missing_courses.append(code)
                continue
            targets = _match_teachers(p.get("groups", []), teacher_query)
            if not targets:
                continue
            course_out_dir = GA_OUT_DIR / sanitize_filename(code)
            course_out_dir.mkdir(parents=True, exist_ok=True)
            for g in targets:
                plate = g.get("plate", "")
                lessons, warnings = build_teacher_lesson_plan(k, g["teacher"], plate)
                plate_part = sanitize_filename(plate or "ChuaRoBienSo")
                teacher_part = sanitize_filename(g["teacher"])
                fname = f"GA_{sanitize_filename(code)}_{g['stt']:02d}_{teacher_part}_{plate_part}.docx"
                out_path = course_out_dir / fname
                cover_info = build_cover_info(code, k, g)
                generate_teacher_docx(k["course_type"], lessons, out_path, cover_info=cover_info)
                rel = f"{course_out_dir.name}/{fname}"

                nb_fname = None
                nb_rel = None
                if NOTEBOOK_TEMPLATE_PATH.exists():
                    nb_fname = f"SotayGV_{sanitize_filename(code)}_{g['stt']:02d}_{teacher_part}_{plate_part}.docx"
                    nb_info = build_notebook_info(code, k, g, lessons=lessons)
                    generate_teacher_notebook_docx(nb_info, course_out_dir / nb_fname)
                    nb_rel = f"{course_out_dir.name}/{nb_fname}"

                all_generated.append(
                    {
                        "course_code": code,
                        "stt": g["stt"],
                        "teacher": g["teacher"],
                        "plate": plate,
                        "filename": fname,
                        "relative_path": rel,
                        "download_url": f"/api/ga/download/{quote(rel, safe='/')}",
                        "notebook_filename": nb_fname,
                        "notebook_relative_path": nb_rel,
                        "notebook_download_url": f"/api/ga/download/{quote(nb_rel, safe='/')}" if nb_rel else None,
                        "warnings": warnings,
                    }
                )

        if not all_generated:
            return {"error": "Không có giáo viên nào khớp bộ lọc trong các khóa đã chọn."}

        zip_rel = None
        if len(all_generated) > 1 or len(codes) > 1:
            t_tag = sanitize_filename(teacher_query.strip()) if teacher_query.strip() else "TatCaGV"
            c_tag = sanitize_filename("_".join(codes[:3])) + (f"_va_{len(codes) - 3}khoa" if len(codes) > 3 else "")
            zip_name = f"GiaoAn_{c_tag}_{t_tag}.zip"
            zip_path = GA_OUT_DIR / zip_name
            with zipfile.ZipFile(zip_path, "w", zipfile.ZIP_DEFLATED) as zf:
                for item in all_generated:
                    fpath = GA_OUT_DIR / item["relative_path"]
                    zf.write(fpath, arcname=item["relative_path"])
                    if item.get("notebook_relative_path"):
                        nb_fpath = GA_OUT_DIR / item["notebook_relative_path"]
                        zf.write(nb_fpath, arcname=item["notebook_relative_path"])
            zip_rel = zip_name

        return {
            "courses": codes,
            "missing_courses": missing_courses,
            "count": len(all_generated),
            "output_dir": str(GA_OUT_DIR),
            "files": all_generated,
            "zip_url": f"/api/ga/download/{quote(zip_rel, safe='/')}" if zip_rel else None,
            "zip_name": zip_rel,
        }


def ga_upload_base64(kind: str, filename: str, content_b64: str) -> Dict[str, Any]:
    if kind not in ("khdt", "phan_xe"):
        return {"error": "Loại tệp không hợp lệ (chỉ hỗ trợ khdt hoặc phan_xe)."}
    safe_name = Path(filename or f"{kind}.xlsx").name
    dest = GA_UPLOAD_DIR / f"{kind}_{safe_name}"
    try:
        raw = base64.b64decode(content_b64)
        dest.write_bytes(raw)
        with _GA_LOCK:
            if kind == "khdt":
                _GA_STATE["khdt_path"] = dest
            else:
                _GA_STATE["phan_xe_path"] = dest
            _ensure_loaded(force=True)
        return {"ok": True, "file": safe_name, **ga_courses()}
    except Exception as exc:
        return {"error": f"Không đọc được file Excel {safe_name}: {exc}"}


def ga_get_download_path(rel_path: str) -> Optional[Path]:
    clean = rel_path.lstrip("/\\")
    target = (GA_OUT_DIR / clean).resolve()
    try:
        target.relative_to(GA_OUT_DIR.resolve())
    except ValueError:
        return None
    if not target.exists() or not target.is_file():
        return None
    return target


def _parse_dmy(val: Any) -> Optional[date]:
    if not val:
        return None
    s = str(val).strip()
    for fmt in ("%d/%m/%Y", "%d-%m-%Y", "%Y-%m-%d", "%d/%m/%y"):
        try:
            return datetime.strptime(s, fmt).date()
        except ValueError:
            continue
    return None


def _expand_dates(start_d: date, end_d: date, rest_dates: set[date]) -> List[date]:
    out = []
    cur = start_d
    while cur <= end_d:
        if cur.weekday() != 6 and cur not in rest_dates:
            out.append(cur)
        cur += timedelta(days=1)
    return out


def ga_quick_lookup(course_code: str, teacher_name: str, course_type: str = "") -> Dict[str, Any]:
    _ensure_loaded()
    with _GA_LOCK:
        code = _resolve_course_code(course_code, course_type)
        if not code:
            return {"error": f"Không tìm thấy khóa '{course_code}' trong dữ liệu KHDT/Phân xe hiện tại."}
        k = _GA_STATE["khdt"].get(code)
        p = _GA_STATE["phan_xe"].get(code)
        if not k or not p:
            return {"error": f"Khóa {code} thiếu {'KHDT' if not k else 'Phân xe'}. Hãy nạp đủ cả 2 bảng."}
        targets = _match_teachers(p.get("groups", []), teacher_name)
        if not targets:
            return {"error": f"Không tìm thấy giáo viên '{teacher_name}' trong khóa {code}."}
        return {
            "course_code": code,
            "course_type": (course_type.strip().upper() if course_type.strip().upper() in ("B", "B_STD", "C1") else k.get("course_type", "")),
            "matches": [
                {"stt": g["stt"], "teacher": g["teacher"], "plate": g.get("plate", ""), "students_count": g.get("students_count")}
                for g in targets
            ],
        }


def ga_upload_images_ocr(
    kind: str,
    images: List[Dict[str, str]],
    gemini_fn: Callable[[List[Dict[str, Any]]], Any],
    course_hint: str = "",
    course_type_hint: str = "",
) -> Dict[str, Any]:
    if kind not in ("khdt", "phan_xe"):
        return {"error": "Loại dữ liệu không hợp lệ (chỉ hỗ trợ khdt hoặc phan_xe)."}
    if not images:
        return {"error": "Chưa chọn ảnh nào."}

    _ensure_loaded()
    parts: List[Dict[str, Any]] = []
    if kind == "phan_xe":
        prompt = (
            "Đọc bảng PHÂN XE VIẾT GIÁO ÁN THỰC HÀNH LÁI XE từ các ảnh sau.\n"
            f"Gợi ý khóa: '{course_hint}', hạng: '{course_type_hint}'.\n"
            "Trả về JSON thuần (không markdown) theo cấu trúc:\n"
            '{"courses":[{"code":"235B","course_type":"B","groups":[{"stt":1,"teacher":"Nguyễn Văn A","plate":"81A-123.45","students_count":5,"note":""}]}]}\n'
            "Lưu ý: giữ nguyên dấu tiếng Việt tên giáo viên, biển số xe chính xác."
        )
    else:
        prompt = (
            "Đọc bảng KẾ HOẠCH ĐÀO TẠO (KHDT) THỰC HÀNH LÁI XE từ các ảnh sau.\n"
            f"Gợi ý khóa: '{course_hint}', hạng: '{course_type_hint}' (B=số sàn, B_STD=số tự động, C1=C1).\n"
            "Trả về JSON thuần (không markdown) theo cấu trúc:\n"
            '{"courses":[{"code":"235B","course_type":"B","khai_giang":"dd/mm/yyyy","be_giang":"dd/mm/yyyy",'
            '"rest_dates":["dd/mm/yyyy"],'
            '"daily_entries":[{"date":"dd/mm/yyyy","topic":"Tên bài thực hành","hours":4}],'
            '"base_ranges":{"san_1":["dd/mm/yyyy","dd/mm/yyyy"],"san_2":["dd/mm/yyyy","dd/mm/yyyy"],'
            '"san_th":["dd/mm/yyyy","dd/mm/yyyy"],"duong_1":["dd/mm/yyyy","dd/mm/yyyy"],'
            '"duong_2":["dd/mm/yyyy","dd/mm/yyyy"],"duong_th":["dd/mm/yyyy","dd/mm/yyyy"],'
            '"cabin":["dd/mm/yyyy","dd/mm/yyyy"],"xe_std":["dd/mm/yyyy","dd/mm/yyyy"]},'
            '"cabin_by_teacher":[{"teacher":"Nguyễn Văn A","start":"dd/mm/yyyy","end":"dd/mm/yyyy"}],'
            '"auto_by_teacher":[{"teacher":"Nguyễn Văn A","start":"dd/mm/yyyy","end":"dd/mm/yyyy","plate":"81A-..."}]}]}\n'
            "Nếu ảnh là bảng chi tiết từng ngày thì điền daily_entries; nếu là bảng tổng hợp thì điền base_ranges. Ngày định dạng dd/mm/yyyy."
        )
    parts.append({"text": prompt})
    for img in images:
        b64 = str(img.get("content_b64", "")).strip()
        mime = str(img.get("mime_type", "image/jpeg")).strip() or "image/jpeg"
        if b64:
            parts.append({"inline_data": {"mime_type": mime, "data": b64}})

    try:
        parsed = gemini_fn(parts)
    except Exception as exc:
        return {"error": f"Lỗi Gemini Vision OCR: {exc}"}

    courses_raw = parsed.get("courses") if isinstance(parsed, dict) else None
    if not isinstance(courses_raw, list) or not courses_raw:
        return {"error": "Không nhận dạng được bảng dữ liệu khóa học từ ảnh."}

    updated_codes = []
    with _GA_LOCK:
        if kind == "phan_xe":
            for c in courses_raw:
                code = str(c.get("code") or course_hint or "").strip().upper()
                if not code:
                    continue
                groups = []
                for idx, g in enumerate(c.get("groups") or [], start=1):
                    t_name = norm_name(str(g.get("teacher") or ""))
                    if not t_name:
                        continue
                    groups.append(
                        {
                            "stt": int(g.get("stt") or idx),
                            "teacher": t_name,
                            "plate": str(g.get("plate") or "").strip(),
                            "students_count": g.get("students_count"),
                            "note": str(g.get("note") or "").strip(),
                        }
                    )
                if groups:
                    _GA_STATE["phan_xe"][code] = {"sheet": "OCR_Anh", "code": code, "title": code, "groups": groups}
                    updated_codes.append(code)
            _GA_STATE["phan_xe_path"] = Path(f"OCR từ {len(images)} ảnh ({', '.join(updated_codes)})")
        else:
            for c in courses_raw:
                code = str(c.get("code") or course_hint or "").strip().upper()
                if not code:
                    continue
                ctype = str(c.get("course_type") or course_type_hint or "B").strip().upper()
                if ctype not in ("B", "B_STD", "C1"):
                    ctype = "B_STD" if "STD" in code else ("C1" if "C1" in code else "B")
                rest_dates = {d for d in (_parse_dmy(x) for x in (c.get("rest_dates") or [])) if d}
                base_ranges: Dict[str, Any] = {}
                base_active_dates: Dict[str, List[date]] = {}
                topic_entries: Dict[str, List[tuple[date, float]]] = {}
                for ent in (c.get("daily_entries") or []):
                    dt = _parse_dmy(ent.get("date"))
                    tp = str(ent.get("topic") or "").strip()
                    hrs = float(ent.get("hours") or 0)
                    if dt and tp and hrs > 0:
                        if fold_vi(tp).startswith("nghi"):
                            rest_dates.add(dt)
                            continue
                        topic_entries.setdefault(_canonical_prac_key(tp), []).append((dt, hrs))
                for k_topic, ents in topic_entries.items():
                    if k_topic == "tong_hop":
                        targets = [48.0, 48.0, 36.0] if ctype == "C1" else [40.0, 32.0, 26.0]
                        for p_idx, (s_d, e_d, c_dates) in enumerate(split_cumulative_ranges(ents, targets), start=1):
                            base_ranges[f"tong_hop_{p_idx}"] = (s_d, e_d)
                            base_active_dates[f"tong_hop_{p_idx}"] = c_dates
                    else:
                        d_list = sorted({d for d, _ in ents})
                        base_ranges[k_topic] = (d_list[0], d_list[-1])
                        base_active_dates[k_topic] = d_list

                for r_key, pair in (c.get("base_ranges") or {}).items():
                    if r_key in base_ranges or not isinstance(pair, list) or len(pair) < 2:
                        continue
                    s_d, e_d = _parse_dmy(pair[0]), _parse_dmy(pair[1])
                    if s_d and e_d:
                        base_ranges[r_key] = (s_d, e_d)
                        base_active_dates[r_key] = _expand_dates(s_d, e_d, rest_dates)

                cabin_by_teacher: Dict[str, Dict[str, Any]] = {}
                for cb in (c.get("cabin_by_teacher") or []):
                    t_name = norm_name(str(cb.get("teacher") or ""))
                    s_d = _parse_dmy(cb.get("start"))
                    e_d = _parse_dmy(cb.get("end")) or s_d
                    if t_name and s_d and e_d:
                        cabin_by_teacher[norm_name(t_name)] = {"teacher": t_name, "start": s_d, "end": e_d}

                auto_by_teacher: Dict[str, Dict[str, Any]] = {}
                for ab in (c.get("auto_by_teacher") or []):
                    t_name = norm_name(str(ab.get("teacher") or ""))
                    s_d = _parse_dmy(ab.get("start"))
                    e_d = _parse_dmy(ab.get("end")) or s_d
                    if t_name and s_d and e_d:
                        auto_by_teacher[norm_name(t_name)] = {
                            "teacher": t_name,
                            "start": s_d,
                            "end": e_d,
                            "dates": _expand_dates(s_d, e_d, rest_dates),
                            "auto_plate": str(ab.get("plate") or "").strip(),
                            "raw": str(ab.get("plate") or "").strip(),
                        }

                _GA_STATE["khdt"][code] = {
                    "sheet": "OCR_Anh",
                    "code": code,
                    "title": code,
                    "course_type": ctype,
                    "khai_giang": _parse_dmy(c.get("khai_giang")),
                    "be_giang": _parse_dmy(c.get("be_giang")),
                    "duration_label": "",
                    "prac_total": None,
                    "base_ranges": base_ranges,
                    "base_active_dates": base_active_dates,
                    "rest_dates": rest_dates,
                    "cabin_by_teacher": cabin_by_teacher,
                    "auto_by_teacher": auto_by_teacher,
                    "warnings": [],
                }
                updated_codes.append(code)
            _GA_STATE["khdt_path"] = Path(f"OCR từ {len(images)} ảnh ({', '.join(updated_codes)})")

    return {"ok": True, "updated_courses": updated_codes, **ga_courses()}
