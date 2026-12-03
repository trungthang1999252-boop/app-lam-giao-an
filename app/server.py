import os
import zipfile
from pathlib import Path
from typing import Any, Dict, List, Optional

from fastapi import FastAPI, File, HTTPException, UploadFile
from fastapi.responses import FileResponse, HTMLResponse
from pydantic import BaseModel

from app.excel_parser import (
    build_teacher_lesson_plan,
    _lookup_teacher_entry,
    fold_vi,
    norm_name,
    parse_khdt_workbook,
    parse_phan_xe_workbook,
)
from app.word_generator import (
    NOTEBOOK_TEMPLATE_PATH,
    build_cover_info,
    build_notebook_info,
    generate_teacher_docx,
    generate_teacher_notebook_docx,
    sanitize_filename,
)

BASE_DIR = Path(__file__).resolve().parent.parent
APP_DIR = Path(__file__).resolve().parent
STATIC_DIR = APP_DIR / "static"
UPLOAD_DIR = APP_DIR / "uploads"
OUTPUT_DIR = BASE_DIR / "Output"

UPLOAD_DIR.mkdir(parents=True, exist_ok=True)
OUTPUT_DIR.mkdir(parents=True, exist_ok=True)

app = FastAPI(title="App Sinh Giáo Án THLX - TT17")


def _find_default_files(pattern: str) -> List[Path]:
    candidates = [
        p for p in BASE_DIR.glob(pattern)
        if p.is_file() and not p.name.startswith("~$")
    ]
    return sorted(candidates, key=lambda p: p.stat().st_mtime)


def _infer_file_group(path: Path) -> str:
    return "C1" if "c1" in fold_vi(path.name) else "B"


STATE: Dict[str, Any] = {
    "khdt_paths": _find_default_files("*KHDT*.xlsx"),
    "phan_xe_paths": _find_default_files("*Phan xe*.xlsx"),
    "khdt_courses": {},
    "phan_xe_courses": {},
}


def _reload_data() -> None:
    khdt_merged: Dict[str, Dict[str, Any]] = {}
    for p in STATE["khdt_paths"]:
        pp = Path(p)
        if pp.exists():
            khdt_merged.update(parse_khdt_workbook(pp))
    STATE["khdt_courses"] = khdt_merged

    px_merged: Dict[str, Dict[str, Any]] = {}
    for p in STATE["phan_xe_paths"]:
        pp = Path(p)
        if pp.exists():
            px_merged.update(parse_phan_xe_workbook(pp))
    STATE["phan_xe_courses"] = px_merged


_reload_data()


class GenerateRequest(BaseModel):
    course_code: str
    selected_stts: List[int] = []
    teacher_name: Optional[str] = None


class GenerateBatchRequest(BaseModel):
    course_codes: List[str]
    teacher_name: Optional[str] = None


@app.get("/", response_class=HTMLResponse)
def index() -> HTMLResponse:
    html_path = STATIC_DIR / "index.html"
    return HTMLResponse(html_path.read_text(encoding="utf-8"))


@app.get("/favicon.ico")
def favicon() -> FileResponse:
    return FileResponse(str(APP_DIR / "app_icon.ico"), media_type="image/x-icon")


@app.get("/static/favicon.png")
def favicon_png() -> FileResponse:
    return FileResponse(str(STATIC_DIR / "favicon.png"), media_type="image/png")


@app.get("/static/manifest.json")
def manifest_json() -> FileResponse:
    return FileResponse(str(STATIC_DIR / "manifest.json"), media_type="application/manifest+json")


@app.get("/api/status")
def get_status() -> Dict[str, Any]:
    khdt_names = [Path(p).name for p in STATE["khdt_paths"] if Path(p).exists()]
    px_names = [Path(p).name for p in STATE["phan_xe_paths"] if Path(p).exists()]
    return {
        "khdt_files": khdt_names,
        "phan_xe_files": px_names,
        "khdt_file": " + ".join(khdt_names) if khdt_names else None,
        "phan_xe_file": " + ".join(px_names) if px_names else None,
    }


def _replace_group_path(paths: List[Path], new_path: Path) -> List[Path]:
    grp = _infer_file_group(new_path)
    kept = [p for p in paths if _infer_file_group(Path(p)) != grp]
    kept.append(new_path)
    return kept


@app.post("/api/upload")
async def upload_files(
    khdt_file: Optional[UploadFile] = File(default=None),
    phan_xe_file: Optional[UploadFile] = File(default=None),
) -> Dict[str, Any]:
    if khdt_file and khdt_file.filename:
        dst = UPLOAD_DIR / sanitize_filename(khdt_file.filename)
        dst.write_bytes(await khdt_file.read())
        STATE["khdt_paths"] = _replace_group_path(STATE["khdt_paths"], dst)
    if phan_xe_file and phan_xe_file.filename:
        dst = UPLOAD_DIR / sanitize_filename(phan_xe_file.filename)
        dst.write_bytes(await phan_xe_file.read())
        STATE["phan_xe_paths"] = _replace_group_path(STATE["phan_xe_paths"], dst)
    _reload_data()
    return {"ok": True, **get_status(), "courses": get_courses()["courses"]}


@app.get("/api/courses")
def get_courses(hang: Optional[str] = None) -> Dict[str, Any]:
    khdt = STATE["khdt_courses"]
    px = STATE["phan_xe_courses"]
    items = []
    for code, kc in khdt.items():
        ctype = kc["course_type"]
        if hang and hang != "ALL":
            if hang == "B" and ctype not in ("Bss", "Bstd"):
                continue
            if hang != "B" and ctype != hang:
                continue
        px_course = px.get(code)
        items.append({
            "code": code,
            "sheet_khdt": kc["sheet"],
            "sheet_phan_xe": px_course["sheet"] if px_course else None,
            "title": kc["title"],
            "course_type": ctype,
            "khai_giang": kc["khai_giang"].strftime("%d/%m/%Y") if kc["khai_giang"] else "",
            "be_giang": kc["be_giang"].strftime("%d/%m/%Y") if kc["be_giang"] else "",
            "duration": kc["duration_label"],
            "prac_total": kc["prac_total"],
            "teacher_count": len(px_course["groups"]) if px_course else 0,
            "warnings_count": len(kc["warnings"]),
        })
    return {"courses": items}


@app.get("/api/teachers/all")
def get_all_teachers() -> Dict[str, Any]:
    names = {}
    for code, px_course in STATE["phan_xe_courses"].items():
        if code not in STATE["khdt_courses"]:
            continue
        for g in px_course["groups"]:
            t = g["teacher"].strip()
            if t:
                names[fold_vi(t)] = t
    return {"teachers": sorted(names.values(), key=fold_vi)}


@app.get("/api/teachers/search")
def search_teachers(q: str = "") -> Dict[str, Any]:
    qk = fold_vi(q)
    if not qk:
        return {"matches": []}
    matches = []
    for code, kc in STATE["khdt_courses"].items():
        px_course = STATE["phan_xe_courses"].get(code)
        if not px_course:
            continue
        for g in px_course["groups"]:
            if qk in fold_vi(g["teacher"]):
                matches.append({
                    "course_code": code,
                    "course_type": kc["course_type"],
                    "khai_giang": kc["khai_giang"].strftime("%d/%m/%Y") if kc["khai_giang"] else "",
                    "stt": g["stt"],
                    "teacher": g["teacher"],
                    "plate": g["plate"],
                    "student_count": g["student_count"],
                })
    return {"matches": matches}


@app.get("/api/course/{code}")
def get_course_detail(code: str) -> Dict[str, Any]:
    kc = STATE["khdt_courses"].get(code)
    if not kc:
        raise HTTPException(status_code=404, detail=f"Không tìm thấy khóa {code} trong KHDT")
    px_course = STATE["phan_xe_courses"].get(code)
    teachers = []
    if px_course:
        for g in px_course["groups"]:
            cab = _lookup_teacher_entry(kc["cabin_by_teacher"], g["teacher"])
            auto = _lookup_teacher_entry(kc["auto_by_teacher"], g["teacher"])
            _, notes = build_teacher_lesson_plan(kc, g["teacher"], g["plate"])
            teachers.append({
                "stt": g["stt"],
                "teacher": g["teacher"],
                "plate": g["plate"],
                "student_count": g["student_count"],
                "cabin_date": cab["start"].strftime("%d/%m/%Y") if cab else "",
                "auto_plate": auto["auto_plate"] if auto else "",
                "auto_dates": auto["raw"] if auto else "",
                "notes": notes,
            })
    return {
        "code": code,
        "title": kc["title"],
        "course_type": kc["course_type"],
        "khai_giang": kc["khai_giang"].strftime("%d/%m/%Y") if kc["khai_giang"] else "",
        "be_giang": kc["be_giang"].strftime("%d/%m/%Y") if kc["be_giang"] else "",
        "warnings": kc["warnings"],
        "teachers": teachers,
    }


@app.get("/api/preview/{code}/{stt}")
def preview_teacher(code: str, stt: int) -> Dict[str, Any]:
    kc = STATE["khdt_courses"].get(code)
    px_course = STATE["phan_xe_courses"].get(code)
    if not kc or not px_course:
        raise HTTPException(status_code=404, detail="Không tìm thấy dữ liệu khóa học")
    grp = next((g for g in px_course["groups"] if g["stt"] == stt), None)
    if not grp:
        raise HTTPException(status_code=404, detail=f"Không tìm thấy giáo viên STT {stt}")
    lessons, notes = build_teacher_lesson_plan(kc, grp["teacher"], grp["plate"])
    return {
        "course_code": code,
        "teacher": grp["teacher"],
        "plate": grp["plate"],
        "student_count": grp["student_count"],
        "notes": notes,
        "lessons": lessons,
    }


@app.post("/api/generate")
def generate_course_docs(req: GenerateRequest) -> Dict[str, Any]:
    kc = STATE["khdt_courses"].get(req.course_code)
    px_course = STATE["phan_xe_courses"].get(req.course_code)
    if not kc or not px_course:
        raise HTTPException(status_code=404, detail="Không tìm thấy khóa học hoặc chưa có danh sách phân xe")

    groups = px_course["groups"]
    if req.teacher_name and req.teacher_name.strip():
        q = fold_vi(req.teacher_name)
        exact = [g for g in groups if fold_vi(g["teacher"]) == q]
        groups = exact if exact else [g for g in groups if q in fold_vi(g["teacher"])]
    elif req.selected_stts:
        selected_set = set(req.selected_stts)
        groups = [g for g in groups if g["stt"] in selected_set]

    if not groups:
        raise HTTPException(status_code=400, detail="Không tìm thấy giáo viên phù hợp để xuất")

    course_out = OUTPUT_DIR / sanitize_filename(req.course_code)
    course_out.mkdir(parents=True, exist_ok=True)

    generated = []
    for grp in groups:
        lessons, _ = build_teacher_lesson_plan(kc, grp["teacher"], grp["plate"])
        fname = sanitize_filename(
            f"{req.course_code}_{grp['stt']:02d}_{grp['teacher']}_{grp['plate']}.docx"
        )
        out_path = course_out / fname
        cover_info = build_cover_info(req.course_code, kc, grp)
        generate_teacher_docx(kc["course_type"], lessons, out_path, cover_info=cover_info)

        nb_fname = None
        nb_url = None
        if NOTEBOOK_TEMPLATE_PATH.exists():
            nb_fname = sanitize_filename(
                f"SotayGV_{req.course_code}_{grp['stt']:02d}_{grp['teacher']}_{grp['plate']}.docx"
            )
            nb_info = build_notebook_info(req.course_code, kc, grp, lessons=lessons)
            generate_teacher_notebook_docx(nb_info, course_out / nb_fname)
            nb_url = f"/api/download/file/{req.course_code}/{nb_fname}"

        generated.append({
            "stt": grp["stt"],
            "teacher": grp["teacher"],
            "plate": grp["plate"],
            "filename": fname,
            "download_url": f"/api/download/file/{req.course_code}/{fname}",
            "notebook_filename": nb_fname,
            "notebook_download_url": nb_url,
        })

    zip_path = OUTPUT_DIR / f"{sanitize_filename(req.course_code)}.zip"
    with zipfile.ZipFile(zip_path, "w", zipfile.ZIP_DEFLATED) as zf:
        for item in generated:
            zf.write(course_out / item["filename"], arcname=item["filename"])
            if item.get("notebook_filename"):
                zf.write(course_out / item["notebook_filename"], arcname=item["notebook_filename"])

    return {
        "ok": True,
        "count": len(generated),
        "output_dir": str(course_out),
        "zip_url": f"/api/download/zip/{req.course_code}",
        "files": generated,
    }


@app.post("/api/generate-batch")
def generate_batch_courses(req: GenerateBatchRequest) -> Dict[str, Any]:
    if not req.course_codes:
        raise HTTPException(status_code=400, detail="Chưa chọn khóa học nào để xuất")

    q = fold_vi(req.teacher_name) if (req.teacher_name and req.teacher_name.strip()) else ""
    generated_all = []
    skipped_courses = []

    for code in req.course_codes:
        kc = STATE["khdt_courses"].get(code)
        px_course = STATE["phan_xe_courses"].get(code)
        if not kc or not px_course:
            skipped_courses.append(code)
            continue

        groups = px_course["groups"]
        if q:
            exact = [g for g in groups if fold_vi(g["teacher"]) == q]
            groups = exact if exact else [g for g in groups if q in fold_vi(g["teacher"])]
        if not groups:
            continue

        course_out = OUTPUT_DIR / sanitize_filename(code)
        course_out.mkdir(parents=True, exist_ok=True)
        for grp in groups:
            lessons, _ = build_teacher_lesson_plan(kc, grp["teacher"], grp["plate"])
            fname = sanitize_filename(f"{code}_{grp['stt']:02d}_{grp['teacher']}_{grp['plate']}.docx")
            out_path = course_out / fname
            cover_info = build_cover_info(code, kc, grp)
            generate_teacher_docx(kc["course_type"], lessons, out_path, cover_info=cover_info)

            nb_fname = None
            nb_abs = None
            if NOTEBOOK_TEMPLATE_PATH.exists():
                nb_fname = sanitize_filename(
                    f"SotayGV_{code}_{grp['stt']:02d}_{grp['teacher']}_{grp['plate']}.docx"
                )
                nb_abs = course_out / nb_fname
                nb_info = build_notebook_info(code, kc, grp, lessons=lessons)
                generate_teacher_notebook_docx(nb_info, nb_abs)

            generated_all.append({
                "course_code": code,
                "stt": grp["stt"],
                "teacher": grp["teacher"],
                "plate": grp["plate"],
                "filename": fname,
                "rel_path": f"{sanitize_filename(code)}/{fname}",
                "abs_path": str(out_path),
                "download_url": f"/api/download/file/{code}/{fname}",
                "notebook_filename": nb_fname,
                "notebook_rel_path": f"{sanitize_filename(code)}/{nb_fname}" if nb_fname else None,
                "notebook_abs_path": str(nb_abs) if nb_abs else None,
                "notebook_download_url": f"/api/download/file/{code}/{nb_fname}" if nb_fname else None,
            })

    if not generated_all:
        raise HTTPException(status_code=400, detail="Không có giáo viên nào khớp trong các khóa đã chọn")

    zip_name = "GiaoAn_NhieuKhoa.zip"
    zip_path = OUTPUT_DIR / zip_name
    with zipfile.ZipFile(zip_path, "w", zipfile.ZIP_DEFLATED) as zf:
        for item in generated_all:
            zf.write(item["abs_path"], arcname=item["rel_path"])
            if item.get("notebook_abs_path"):
                zf.write(item["notebook_abs_path"], arcname=item["notebook_rel_path"])

    return {
        "ok": True,
        "count": len(generated_all),
        "courses_processed": sorted({x["course_code"] for x in generated_all}),
        "skipped_courses": skipped_courses,
        "output_dir": str(OUTPUT_DIR),
        "zip_url": f"/api/download/batch-zip/{zip_name}",
        "files": generated_all,
    }


@app.get("/api/download/batch-zip/{zip_name}")
def download_batch_zip(zip_name: str) -> FileResponse:
    zpath = OUTPUT_DIR / sanitize_filename(zip_name)
    if not zpath.exists():
        raise HTTPException(status_code=404, detail="Không tìm thấy tệp ZIP")
    return FileResponse(path=str(zpath), filename=zpath.name, media_type="application/zip")


@app.get("/api/download/file/{course_code}/{filename}")
def download_single_file(course_code: str, filename: str) -> FileResponse:
    fpath = OUTPUT_DIR / sanitize_filename(course_code) / sanitize_filename(filename)
    if not fpath.exists():
        raise HTTPException(status_code=404, detail="Không tìm thấy tệp")
    return FileResponse(
        path=str(fpath),
        filename=filename,
        media_type="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
    )


@app.get("/api/download/zip/{course_code}")
def download_zip(course_code: str) -> FileResponse:
    zpath = OUTPUT_DIR / f"{sanitize_filename(course_code)}.zip"
    if not zpath.exists():
        raise HTTPException(status_code=404, detail="Không tìm thấy tệp ZIP")
    return FileResponse(path=str(zpath), filename=zpath.name, media_type="application/zip")


@app.post("/api/open-output/{course_code}")
def open_output_folder(course_code: str) -> Dict[str, Any]:
    folder = OUTPUT_DIR / sanitize_filename(course_code)
    folder.mkdir(parents=True, exist_ok=True)
    if hasattr(os, "startfile"):
        os.startfile(str(folder))
        return {"ok": True, "opened": True, "path": str(folder)}
    return {
        "ok": True,
        "opened": False,
        "path": str(folder),
        "message": "Đang chạy trên máy chủ web — hãy dùng nút Tải GA / Sổ tay GV hoặc Tải (.zip) để lưu về máy.",
    }
    return {"ok": True, "path": str(folder)}
