import copy
import io
import re
import unicodedata
from datetime import datetime
from pathlib import Path
from typing import Any, Dict, List, Optional

import docx
from docx.oxml import OxmlElement
from docx.oxml.ns import qn

BASE_DIR = Path(__file__).resolve().parent.parent
TEMPLATES_DIR = Path(__file__).resolve().parent / "templates_docx"
COVER_TEMPLATE_PATH = BASE_DIR / "Bia GA THLX.docx"
NOTEBOOK_TEMPLATE_PATH = BASE_DIR / "Sổ tay GV_THLX_TT14.docx"

TEMPLATE_MAP = {
    "Bss": TEMPLATES_DIR / "GA THLX_Bss_TT17_235B trở đi.docx",
    "Bstd": TEMPLATES_DIR / "GA THLX_Bstd_TT17_107B.01 trở đi.docx",
    "C1": TEMPLATES_DIR / "GA THLX_C1_TT17_11C1 trở đi.docx",
}


def _nfc(s: str) -> str:
    return unicodedata.normalize("NFC", s)


def _replace_date_para(para: docx.text.paragraph.Paragraph, start_date: str, end_date: str) -> None:
    if not para.runs or not start_date or not end_date:
        return
    para.runs[0].text = f"Thực hiện từ ngày {start_date} đến ngày {end_date}"
    for r in para.runs[1:]:
        r.text = ""


def _replace_plate_para(para: docx.text.paragraph.Paragraph, plate: str) -> None:
    if not para.runs or not plate:
        return
    # Find run where 'Biển số' appears
    for idx, r in enumerate(para.runs):
        txt = _nfc(r.text)
        if "Biển số" in txt:
            new_txt = re.sub(r"Biển số[:\s…\.]+.*$", f"Biển số: {plate}", txt)
            r.text = new_txt
            for tail in para.runs[idx + 1 :]:
                tail.text = ""
            return
    # Fallback if 'Biển số' was split across runs
    full = _nfc(para.text)
    new_full = re.sub(r"Biển số[:\s…\.]+.*$", f"Biển số: {plate}", full)
    para.runs[0].text = new_full
    for r in para.runs[1:]:
        r.text = ""


def _replace_sign_para(para: docx.text.paragraph.Paragraph, day: str, month: str, year: str) -> None:
    if not para.runs or not day or not month or not year:
        return
    for idx, r in enumerate(para.runs):
        if "Ngày" in _nfc(r.text):
            r.text = f"Ngày {day} tháng {month} năm {year}"
            for tail in para.runs[idx + 1 :]:
                tail.text = ""
            return


def _replace_dotted_line(para: docx.text.paragraph.Paragraph, note: str) -> None:
    if not note:
        return
    if para.runs:
        para.runs[0].text = note
        for r in para.runs[1:]:
            r.text = ""
    else:
        para.add_run(note)


def sanitize_filename(name: str) -> str:
    return re.sub(r'[\\/:*?"<>|]+', "_", name).strip()


def format_school_year(khai_giang: Any, be_giang: Any) -> str:
    """Derive school year string from course start/end dates."""
    y1 = getattr(khai_giang, "year", None)
    y2 = getattr(be_giang, "year", None)
    if y1 and y2:
        return str(y1) if y1 == y2 else f"{y1} - {y2}"
    if y1 or y2:
        return str(y1 or y2)
    return ""


def build_cover_info(course_code: str, kc: Dict[str, Any], grp: Dict[str, Any]) -> Dict[str, str]:
    """Build cover page fields from course metadata and Phan xe teacher group."""
    return {
        "course_code": str(course_code or "").strip(),
        "plate": str(grp.get("plate", "") or "").strip(),
        "teacher": str(grp.get("teacher", "") or "").strip(),
        "school_year": format_school_year(kc.get("khai_giang"), kc.get("be_giang")),
    }


def _set_cover_para_preserving_indent(p_el: Any, new_text: str) -> None:
    """Keep leading whitespace runs (indent) and replace the text runs of a cover paragraph."""
    runs = p_el.findall(qn("w:r"))
    if not runs:
        return

    first_text_idx = None
    for idx, r in enumerate(runs):
        r_txt = "".join(t.text for t in r.findall(qn("w:t")) if t.text)
        if r_txt.strip():
            first_text_idx = idx
            break

    if first_text_idx is None:
        first_text_idx = 0

    for idx, r in enumerate(runs[first_text_idx:], start=first_text_idx):
        ts = r.findall(qn("w:t"))
        if idx == first_text_idx:
            if not ts:
                t_el = OxmlElement("w:t")
                r.append(t_el)
                ts = [t_el]
            ts[0].set(qn("xml:space"), "preserve")
            ts[0].text = new_text
            for extra_t in ts[1:]:
                extra_t.text = ""
        else:
            for t_el in ts:
                t_el.text = ""


def _fill_cover_paragraph(p_el: Any, cover_info: Dict[str, str]) -> None:
    full = _nfc("".join(t.text for t in p_el.iter(qn("w:t")) if t.text))
    if not full.strip():
        return

    course_code = cover_info.get("course_code", "").strip()
    plate = cover_info.get("plate", "").strip()
    teacher = cover_info.get("teacher", "").strip()
    school_year = cover_info.get("school_year", "").strip()

    if "Khóa:" in full and "Biển số xe:" in full:
        c_val = course_code or "………….."
        p_val = plate or "…..……..…..."
        _set_cover_para_preserving_indent(p_el, f"Khóa: {c_val}    Biển số xe: {p_val}")
    elif "Họ và tên giáo viên:" in full:
        t_val = teacher or "............................................"
        _set_cover_para_preserving_indent(p_el, f"Họ và tên giáo viên: {t_val}")
    elif "Năm học:" in full:
        y_val = school_year or "........................"
        _set_cover_para_preserving_indent(p_el, f"Năm học: {y_val}")


def _prepend_cover_page(
    doc: docx.document.Document,
    cover_info: Optional[Dict[str, str]],
    cover_path: Path = COVER_TEMPLATE_PATH,
) -> None:
    """Prepend Bia GA THLX.docx to the generated document with filled cover fields."""
    if not cover_info or not cover_path.exists():
        return

    cover_doc = docx.Document(io.BytesIO(cover_path.read_bytes()))
    cover_body = cover_doc.element.body

    for p_el in cover_body.iter(qn("w:p")):
        _fill_cover_paragraph(p_el, cover_info)

    cover_children = [
        copy.deepcopy(ch) for ch in cover_body if ch.tag != qn("w:sectPr")
    ]
    cover_sect = cover_body.find(qn("w:sectPr"))

    if cover_sect is not None:
        sect_copy = copy.deepcopy(cover_sect)
        if sect_copy.find(qn("w:type")) is None:
            sect_type = OxmlElement("w:type")
            sect_type.set(qn("w:val"), "nextPage")
            sect_copy.insert(0, sect_type)
        break_p = OxmlElement("w:p")
        p_pr = OxmlElement("w:pPr")
        p_pr.append(sect_copy)
        break_p.append(p_pr)
        cover_children.append(break_p)
    else:
        break_p = OxmlElement("w:p")
        r_el = OxmlElement("w:r")
        br_el = OxmlElement("w:br")
        br_el.set(qn("w:type"), "page")
        r_el.append(br_el)
        break_p.append(r_el)
        cover_children.append(break_p)

    target_body = doc.element.body
    for idx, el in enumerate(cover_children):
        target_body.insert(idx, el)


def generate_teacher_docx(
    course_type: str,
    lessons: List[Dict[str, Any]],
    out_path: Path,
    cover_info: Optional[Dict[str, str]] = None,
) -> Path:
    """
    Generate one merged .docx containing cover page (if available) + all 15/16 lesson plans
    for a single teacher, preserving 100% of original template text and formatting.
    """
    tpl_path = TEMPLATE_MAP.get(course_type)
    if not tpl_path or not tpl_path.exists():
        raise FileNotFoundError(f"Không tìm thấy file mẫu cho hạng '{course_type}': {tpl_path}")

    doc = docx.Document(str(tpl_path))
    para_map = {p._element: p for p in doc.paragraphs}
    table_map = {t._element: t for t in doc.tables}

    # Walk body elements in order, grouping each Giáo án by its 1x2 header table
    ga_idx = -1
    for child in doc.element.body:
        tag = child.tag.split("}")[-1]
        if tag == "tbl":
            tbl = table_map.get(child)
            if tbl is not None and len(tbl.rows) == 1 and len(tbl.columns) == 2:
                ga_idx += 1
                if ga_idx < len(lessons):
                    L = lessons[ga_idx]
                    for p in tbl.rows[0].cells[1].paragraphs:
                        if "Thực hiện" in _nfc(p.text):
                            _replace_date_para(p, L["start_date"], L["end_date"])
        elif tag == "p" and 0 <= ga_idx < len(lessons):
            p = para_map.get(child)
            if p is None:
                continue
            txt = _nfc(p.text)
            L = lessons[ga_idx]
            if "Biển số" in txt and L["plate"]:
                _replace_plate_para(p, L["plate"])
            elif "Trung tâm" in txt and "Ngày" in txt:
                _replace_sign_para(p, L["sign_day"], L["sign_month"], L["sign_year"])

    _prepend_cover_page(doc, cover_info)

    out_path.parent.mkdir(parents=True, exist_ok=True)
    doc.save(str(out_path))
    return out_path


def format_hang_label(course_type: str) -> str:
    """Map internal course type code to human-readable license class label."""
    mapping = {
        "Bss": "B (Số cơ khí)",
        "Bstd": "B (Số tự động)",
        "C1": "C1",
    }
    return mapping.get(course_type, str(course_type or "").strip())


def build_course_months(khai_giang: Any, be_giang: Any) -> List[str]:
    """Return inclusive list of 'M/YYYY' strings from khai_giang to be_giang."""
    if not khai_giang or not be_giang:
        return []
    y, m = khai_giang.year, khai_giang.month
    end_y, end_m = be_giang.year, be_giang.month
    months: List[str] = []
    while (y, m) <= (end_y, end_m):
        months.append(f"{m}/{y}")
        m += 1
        if m > 12:
            m = 1
            y += 1
    return months


def build_practice_months(
    lessons: Optional[List[Dict[str, Any]]],
    khai_giang: Any = None,
    be_giang: Any = None,
) -> List[str]:
    """Return sorted 'M/YYYY' strings only for months that have practical driving lessons."""
    ym_set = set()
    for ls in lessons or []:
        s_raw = str(ls.get("start_date", "") or "").strip()
        e_raw = str(ls.get("end_date", "") or "").strip()
        if not s_raw or not e_raw:
            continue
        try:
            sd = datetime.strptime(s_raw, "%d/%m/%Y").date()
            ed = datetime.strptime(e_raw, "%d/%m/%Y").date()
        except ValueError:
            continue
        if ed < sd:
            sd, ed = ed, sd
        y, m = sd.year, sd.month
        while (y, m) <= (ed.year, ed.month):
            ym_set.add((y, m))
            m += 1
            if m > 12:
                m = 1
                y += 1
    if ym_set:
        return [f"{m}/{y}" for y, m in sorted(ym_set)]
    return build_course_months(khai_giang, be_giang)


def build_notebook_info(
    course_code: str,
    kc: Dict[str, Any],
    grp: Dict[str, Any],
    lessons: Optional[List[Dict[str, Any]]] = None,
) -> Dict[str, Any]:
    """Build Sổ tay giáo viên metadata from KHDT course, Phan xe group, and practical lessons."""
    plate = str(grp.get("plate", "") or "").strip()
    code = str(course_code or "").strip()
    lop_label = f"{code} - {plate}" if plate else code
    return {
        "course_code": code,
        "lop": lop_label,
        "hang": format_hang_label(str(kc.get("course_type", "") or "")),
        "teacher": str(grp.get("teacher", "") or "").strip(),
        "plate": plate,
        "students": [str(s).strip() for s in grp.get("students", []) if str(s).strip()],
        "months": build_practice_months(lessons, kc.get("khai_giang"), kc.get("be_giang")),
    }


def _enforce_run_font_and_black(
    r_el: Any,
    font_name: Optional[str] = None,
    size_half_pts: Optional[int] = None,
) -> None:
    """Set run color to black (000000) and optionally enforce font family and size."""
    r_pr = r_el.find(qn("w:rPr"))
    if r_pr is None:
        r_pr = OxmlElement("w:rPr")
        r_el.insert(0, r_pr)

    if font_name:
        r_fonts = r_pr.find(qn("w:rFonts"))
        if r_fonts is None:
            r_fonts = OxmlElement("w:rFonts")
            r_pr.insert(0, r_fonts)
        for attr in ("w:ascii", "w:hAnsi", "w:cs", "w:eastAsia"):
            r_fonts.set(qn(attr), font_name)

    if size_half_pts is not None:
        for tag in ("w:sz", "w:szCs"):
            sz = r_pr.find(qn(tag))
            if sz is None:
                sz = OxmlElement(tag)
                r_pr.append(sz)
            sz.set(qn("w:val"), str(size_half_pts))

    color = r_pr.find(qn("w:color"))
    if color is None:
        color = OxmlElement("w:color")
        r_pr.append(color)
    color.set(qn("w:val"), "000000")


def _set_cell_text_preserving_style(
    cell_el: Any,
    text: str,
    font_name: Optional[str] = None,
    size_half_pts: Optional[int] = None,
) -> None:
    """Replace text in the first paragraph of a w:tc while keeping its run formatting."""
    paras = cell_el.findall(qn("w:p"))
    if not paras:
        return
    p_el = paras[0]
    runs = p_el.findall(qn("w:r"))
    if not runs:
        r_el = OxmlElement("w:r")
        t_el = OxmlElement("w:t")
        t_el.set(qn("xml:space"), "preserve")
        t_el.text = text
        r_el.append(t_el)
        p_el.append(r_el)
        _enforce_run_font_and_black(r_el, font_name=font_name, size_half_pts=size_half_pts)
        return
    ts = runs[0].findall(qn("w:t"))
    if not ts:
        t_el = OxmlElement("w:t")
        runs[0].append(t_el)
        ts = [t_el]
    ts[0].set(qn("xml:space"), "preserve")
    ts[0].text = text
    for extra in ts[1:]:
        extra.text = ""
    _enforce_run_font_and_black(runs[0], font_name=font_name, size_half_pts=size_half_pts)
    for r in runs[1:]:
        for t in r.findall(qn("w:t")):
            t.text = ""
        _enforce_run_font_and_black(r, font_name=font_name, size_half_pts=size_half_pts)


def _set_tc_width_dxa(tc_el: Any, width_dxa: int) -> None:
    tc_pr = tc_el.find(qn("w:tcPr"))
    if tc_pr is None:
        return
    tc_w = tc_pr.find(qn("w:tcW"))
    if tc_w is not None:
        tc_w.set(qn("w:w"), str(width_dxa))
        tc_w.set(qn("w:type"), "dxa")


def _fill_notebook_cover_and_intro(doc: docx.document.Document, info: Dict[str, Any]) -> None:
    """Fill cover table (Table 0) and Section I paragraphs in Sổ tay GV."""
    lop = info.get("lop", "")
    hang = info.get("hang", "")
    teacher = info.get("teacher", "")
    course_code = info.get("course_code", "")
    students = info.get("students", [])

    if doc.tables:
        t0 = doc.tables[0]
        if len(t0.rows) >= 2 and len(t0.rows[1].cells) >= 2:
            for p in t0.rows[1].cells[1].paragraphs:
                txt = _nfc(p.text).strip()
                if txt.startswith("Lớp:") and len(p.runs) >= 2:
                    p.runs[0].text = "Lớp: "
                    p.runs[1].text = lop
                    for r in p.runs[2:]:
                        r.text = ""
                elif txt.startswith("Hạng GPLX") and len(p.runs) >= 2:
                    p.runs[0].text = "Hạng GPLX: "
                    p.runs[1].text = hang
                    for r in p.runs[2:]:
                        r.text = ""
                elif txt.startswith("Họ và tên giáo viên:") and len(p.runs) >= 2:
                    p.runs[0].text = "Họ và tên giáo viên: "
                    p.runs[1].text = teacher
                    for r in p.runs[2:]:
                        r.text = ""
                elif (txt.startswith("Khoá:") or txt.startswith("Khóa:")) and len(p.runs) >= 2:
                    p.runs[0].text = "Khoá: "
                    p.runs[1].text = course_code
                    for r in p.runs[2:]:
                        r.text = ""

    for p in doc.paragraphs:
        txt = _nfc(p.text).strip()
        if not p.runs:
            continue
        if txt.startswith("1. Hạng giấy phép lái xe đào tạo:"):
            p.runs[0].text = f"1. Hạng giấy phép lái xe đào tạo: {hang}"
            for r in p.runs[1:]:
                r.text = ""
        elif txt.startswith("a) Sĩ số lớp học:"):
            p.runs[0].text = f"a) Sĩ số lớp học: {len(students)} học viên" if students else "a) Sĩ số lớp học: ……………."
            for r in p.runs[1:]:
                r.text = ""
        elif txt.startswith("b) Giáo viên:"):
            p.runs[0].text = f"b) Giáo viên: {teacher}"
            for r in p.runs[1:]:
                r.text = ""


def _fill_notebook_attendance_table(doc: docx.document.Document, info: Dict[str, Any]) -> None:
    """Populate month/year columns and student rows in Table 2 of Sổ tay GV."""
    if len(doc.tables) < 3:
        return
    tbl_el = doc.tables[2]._tbl
    trs = tbl_el.findall(qn("w:tr"))
    if len(trs) < 3:
        return

    months: List[str] = info.get("months", [])
    students: List[str] = info.get("students", [])

    # Adjust month blocks (each month = 4 week columns) when months list is provided
    if months:
        num_months = len(months)
        total_month_dxa = 6420  # 12 * 535 dxa in original template
        week_dxa = max(280, total_month_dxa // (4 * num_months))
        month_dxa = week_dxa * 4

        # Rebuild tblGrid
        tbl_grid = tbl_el.find(qn("w:tblGrid"))
        if tbl_grid is not None:
            cols = tbl_grid.findall(qn("w:gridCol"))
            if len(cols) >= 15:
                week_tpl = copy.deepcopy(cols[2])
                week_tpl.set(qn("w:w"), str(week_dxa))
                new_cols = [copy.deepcopy(cols[0]), copy.deepcopy(cols[1])]
                for _ in range(4 * num_months):
                    new_cols.append(copy.deepcopy(week_tpl))
                new_cols.append(copy.deepcopy(cols[-1]))
                for c in cols:
                    tbl_grid.remove(c)
                for c in new_cols:
                    tbl_grid.append(c)

        # Row 0: STT, Họ và tên, M month merged cells, Tổng số giờ nghỉ
        r0_tcs = trs[0].findall(qn("w:tc"))
        if len(r0_tcs) >= 6:
            month_tc_tpl = copy.deepcopy(r0_tcs[2])
            new_r0 = [copy.deepcopy(r0_tcs[0]), copy.deepcopy(r0_tcs[1])]
            for m_label in months:
                mc = copy.deepcopy(month_tc_tpl)
                _set_tc_width_dxa(mc, month_dxa)
                _set_cell_text_preserving_style(mc, m_label, font_name="Times New Roman", size_half_pts=26)
                new_r0.append(mc)
            new_r0.append(copy.deepcopy(r0_tcs[-1]))
            for tc in r0_tcs:
                trs[0].remove(tc)
            for tc in new_r0:
                trs[0].append(tc)

        # Row 1: STT, Họ và tên, 4*M week number cells (1..4), Tổng số giờ nghỉ
        r1_tcs = trs[1].findall(qn("w:tc"))
        if len(r1_tcs) >= 15:
            week_r1_tpls = [copy.deepcopy(r1_tcs[2 + i]) for i in range(4)]
            new_r1 = [copy.deepcopy(r1_tcs[0]), copy.deepcopy(r1_tcs[1])]
            for _ in range(num_months):
                for wt in week_r1_tpls:
                    wc = copy.deepcopy(wt)
                    _set_tc_width_dxa(wc, week_dxa)
                    new_r1.append(wc)
            new_r1.append(copy.deepcopy(r1_tcs[-1]))
            for tc in r1_tcs:
                trs[1].remove(tc)
            for tc in new_r1:
                trs[1].append(tc)

        # Data rows (Row 2+)
        for tr in trs[2:]:
            r_tcs = tr.findall(qn("w:tc"))
            if len(r_tcs) >= 15:
                cell_tpl = copy.deepcopy(r_tcs[2])
                _set_tc_width_dxa(cell_tpl, week_dxa)
                _set_cell_text_preserving_style(cell_tpl, "")
                new_r = [copy.deepcopy(r_tcs[0]), copy.deepcopy(r_tcs[1])]
                for _ in range(4 * num_months):
                    new_r.append(copy.deepcopy(cell_tpl))
                new_r.append(copy.deepcopy(r_tcs[-1]))
                for tc in r_tcs:
                    tr.remove(tc)
                for tc in new_r:
                    tr.append(tc)

    # Ensure enough data rows for all students
    data_trs = tbl_el.findall(qn("w:tr"))[2:]
    while len(data_trs) < len(students):
        extra_tr = copy.deepcopy(data_trs[-1])
        tbl_el.append(extra_tr)
        data_trs.append(extra_tr)

    # Fill STT and student names with uniform Times New Roman 13pt black
    for idx, tr in enumerate(data_trs):
        tcs = tr.findall(qn("w:tc"))
        if len(tcs) < 2:
            continue
        _set_cell_text_preserving_style(tcs[0], str(idx + 1), font_name="Times New Roman", size_half_pts=26)
        name = students[idx] if idx < len(students) else ""
        _set_cell_text_preserving_style(tcs[1], name, font_name="Times New Roman", size_half_pts=26)

    # Ensure every run in Table 2 is Times New Roman and black (000000)
    for r_el in tbl_el.iter(qn("w:r")):
        _enforce_run_font_and_black(r_el, font_name="Times New Roman", size_half_pts=26)


def generate_teacher_notebook_docx(
    info: Dict[str, Any],
    out_path: Path,
    template_path: Path = NOTEBOOK_TEMPLATE_PATH,
) -> Path:
    """Generate Sổ tay giáo viên (.docx) for one teacher and course."""
    if not template_path.exists():
        raise FileNotFoundError(f"Không tìm thấy mẫu Sổ tay giáo viên: {template_path}")

    doc = docx.Document(io.BytesIO(template_path.read_bytes()))
    _fill_notebook_cover_and_intro(doc, info)
    _fill_notebook_attendance_table(doc, info)

    # Ensure all runs in the document use black text color (000000)
    for r_el in doc.element.body.iter(qn("w:r")):
        _enforce_run_font_and_black(r_el)

    out_path.parent.mkdir(parents=True, exist_ok=True)
    doc.save(str(out_path))
    return out_path
