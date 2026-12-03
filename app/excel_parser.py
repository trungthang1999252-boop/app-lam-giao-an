import io
import re
import unicodedata
from datetime import date, datetime, timedelta
from pathlib import Path
from typing import Any, Dict, List, Optional, Tuple

import openpyxl


def nfc(s: Any) -> Any:
    return unicodedata.normalize("NFC", s) if isinstance(s, str) else s


def norm_name(s: Optional[str]) -> str:
    if not s:
        return ""
    return re.sub(r"\s+", " ", nfc(s).strip()).lower()


def fold_vi(s: Optional[str]) -> str:
    """Lowercase and strip Vietnamese diacritics for accent-insensitive matching."""
    if not s:
        return ""
    nfd = unicodedata.normalize("NFD", nfc(s).replace("đ", "d").replace("Đ", "D"))
    stripped = "".join(ch for ch in nfd if unicodedata.category(ch) != "Mn")
    return re.sub(r"\s+", " ", stripped.strip()).lower()


def normalize_course_code(sheet_name: str) -> str:
    """Normalize sheet names like '235_Tt17', '235B', '107 B.01_Tt17', '11 C1_ctm' -> '235B', '107B.01', '11C1'."""
    s = nfc(sheet_name).strip()
    s = re.sub(r"(_?Tt\d+|_?ctm)$", "", s, flags=re.IGNORECASE).strip()
    s = re.sub(r"\s+", "", s)
    if re.fullmatch(r"\d+", s):
        s = f"{s}B"
    return s.upper()


def load_workbook_safe(path: Path, data_only: bool = True) -> openpyxl.Workbook:
    data = path.read_bytes()
    return openpyxl.load_workbook(io.BytesIO(data), data_only=data_only)


def _to_date(val: Any) -> Optional[date]:
    if isinstance(val, datetime):
        return val.date()
    if isinstance(val, date):
        return val
    if isinstance(val, str):
        val = val.strip()
        for fmt in ("%Y-%m-%d", "%d/%m/%Y", "%d-%m-%Y"):
            try:
                return datetime.strptime(val, fmt).date()
            except ValueError:
                pass
    return None


def parse_multi_date_list(text: str) -> List[date]:
    """
    Parse strings like:
      '21,22,24/8/2026' -> [2026-08-21, 2026-08-22, 2026-08-24]
      '30,31/8-01/9/2026' -> [2026-08-30, 2026-08-31, 2026-09-01]
    """
    if not text or not isinstance(text, str):
        return []
    s = re.sub(r"\s+", "", nfc(text))
    m_yr = re.search(r"/(\d{4})$", s)
    if not m_yr:
        return []
    year = int(m_yr.group(1))
    body = s[: m_yr.start()]
    parsed_dates: List[date] = []
    for seg in body.split("-"):
        if "/" not in seg:
            continue
        days_part, month_part = seg.rsplit("/", 1)
        month = int(month_part)
        for d_str in days_part.split(","):
            if d_str.isdigit():
                parsed_dates.append(date(year, month, int(d_str)))
    return sorted(set(parsed_dates))


def parse_multi_date_str(text: str) -> Optional[Tuple[date, date]]:
    parsed_dates = parse_multi_date_list(text)
    if not parsed_dates:
        return None
    return parsed_dates[0], parsed_dates[-1]


def split_cumulative_ranges(
    entries: List[Tuple[date, float]], targets: List[float]
) -> List[Tuple[Optional[date], Optional[date], List[date]]]:
    """
    Split a chronological list of (date, hours) into consecutive chunks matching `targets`
    (e.g., [40, 32, 26] for 98h Bài tập lái tổng hợp).
    Returns (start_date, end_date, active_dates_list) for each chunk.
    """
    if not entries:
        return [(None, None, []) for _ in targets]

    ranges: List[Tuple[Optional[date], Optional[date], List[date]]] = []
    idx = 0
    rem_in_entry = entries[0][1]

    for target in targets:
        needed = float(target)
        start_d: Optional[date] = None
        end_d: Optional[date] = None
        chunk_dates: List[date] = []
        while needed > 1e-6 and idx < len(entries):
            cur_d, _ = entries[idx]
            if start_d is None:
                start_d = cur_d
            if cur_d not in chunk_dates:
                chunk_dates.append(cur_d)
            take = min(needed, rem_in_entry)
            end_d = cur_d
            needed -= take
            rem_in_entry -= take
            if rem_in_entry <= 1e-6:
                idx += 1
                if idx < len(entries):
                    rem_in_entry = entries[idx][1]
        ranges.append((start_d, end_d, chunk_dates))
    return ranges


def parse_phan_xe_workbook(phan_xe_path: Path) -> Dict[str, Dict[str, Any]]:
    """Parse all course sheets from Phan xe viet GA_B_TT 17.xlsx."""
    wb = load_workbook_safe(phan_xe_path, data_only=True)
    courses: Dict[str, Dict[str, Any]] = {}

    for sname in wb.sheetnames:
        ws = wb[sname]
        title = nfc(ws["A1"].value) or ""
        if "DANH SÁCH" not in title.upper() and sname.strip() == "1":
            continue

        code = normalize_course_code(sname)
        groups: List[Dict[str, Any]] = []
        cur: Optional[Dict[str, Any]] = None

        for r in range(6, ws.max_row + 1):
            a = ws.cell(r, 1).value
            b = nfc(ws.cell(r, 2).value)
            f = nfc(ws.cell(r, 6).value)
            if a == 1:
                if cur is not None:
                    groups.append(cur)
                cur = {
                    "stt": len(groups) + 1,
                    "plate": str(f).strip() if f else "",
                    "teacher": "",
                    "student_count": 0,
                    "students": [],
                }
            if cur is not None:
                if a == 2 and f:
                    cur["teacher"] = re.sub(r"\s+", " ", str(f).strip())
                if b:
                    cur["student_count"] += 1
                    cur["students"].append(str(b).strip())
        if cur is not None:
            groups.append(cur)

        if groups:
            courses[code] = {
                "sheet": sname,
                "code": code,
                "title": title,
                "khai_giang": _to_date(ws["C2"].value),
                "be_giang": _to_date(ws["C3"].value),
                "groups": groups,
            }
    return courses


def _detect_course_type(sheet_name: str, title: str) -> str:
    combined = f"{sheet_name} {title}".lower()
    if "b.01" in combined or "tự động" in combined or "bstd" in combined:
        return "Bstd"
    if "c1" in combined:
        return "C1"
    return "Bss"


def _canonical_prac_key(topic: str) -> str:
    t = norm_name(topic)
    if "tại chỗ không nổ máy" in t:
        return "tai_cho_khong_no"
    if "tại chỗ có nổ máy" in t:
        return "tai_cho_co_no"
    if "ca bin" in t or "cabin" in t:
        return "cabin"
    if "bãi phẳng" in t:
        return "bai_phang"
    if "hình số 3" in t or "chữ chi" in t:
        return "hinh_3_8_chu_chi"
    if "đường bằng" in t:
        return "duong_bang"
    if "đường dốc" in t or "quanh co" in t:
        return "duong_doc"
    if "đường phức tạp" in t:
        return "duong_phuc_tap"
    if "ban đêm" in t:
        return "ban_dem"
    if "có tải" in t:
        return "co_tai"
    if "cao tốc" in t:
        return "cao_toc"
    if "xe ô tô std" in t or "số tự động" in t or "xe ô tô chuyển" in t:
        return "xe_std"
    if "tổng hợp" in t:
        return "tong_hop"
    if "sát hạch" in t:
        return "on_luyen"
    return t


# Lesson definitions per course_type matching the exact order in the 3 .doc files
LESSON_DEFS: Dict[str, List[Dict[str, Any]]] = {
    "Bss": [
        {"ga": 1, "key": "tai_cho_khong_no", "title": "Tập lái tại chỗ không nổ máy", "hours": 1.25, "use_plate": "main"},
        {"ga": 2, "key": "tai_cho_co_no", "title": "Tập lái xe tại chỗ có nổ máy", "hours": 1.25, "use_plate": "main"},
        {"ga": 3, "key": "cabin", "title": "Tập lái trên cabin học lái xe ô tô", "hours": 10.0, "use_plate": "none"},
        {"ga": 4, "key": "bai_phang", "title": "Tập lái xe trong bãi phẳng", "hours": 24.0, "use_plate": "main"},
        {"ga": 5, "key": "hinh_3_8_chu_chi", "title": "Tập lái xe trong hình số 3, số 8 ghép; tiến lùi theo hình chữ chi", "hours": 28.0, "use_plate": "main"},
        {"ga": 6, "key": "duong_bang", "title": "Tập lái xe trên đường bằng", "hours": 20.0, "use_plate": "main"},
        {"ga": 7, "key": "duong_doc", "title": "Tập lái xe trên đường dốc, đường vòng quanh co", "hours": 32.0, "use_plate": "main"},
        {"ga": 8, "key": "duong_phuc_tap", "title": "Tập lái xe trên đường phức tạp", "hours": 74.0, "use_plate": "main"},
        {"ga": 9, "key": "ban_dem", "title": "Tập lái ban đêm", "hours": 30.0, "use_plate": "main"},
        {"ga": 10, "key": "co_tai", "title": "Tập lái xe có tải", "hours": 34.0, "use_plate": "main"},
        {"ga": 11, "key": "cao_toc", "title": "Tập lái xe trên đường cao tốc", "hours": 10.0, "use_plate": "main"},
        {"ga": 12, "key": "xe_std", "title": "Tập lái trên đường với xe ô tô chuyển số tự động", "hours": 20.0, "use_plate": "auto"},
        {"ga": 13, "key": "tong_hop_1", "title": "Bài tập lái tổng hợp", "hours": 40.0, "use_plate": "main"},
        {"ga": 14, "key": "tong_hop_2", "title": "Bài tập lái tổng hợp (tt)", "hours": 32.0, "use_plate": "main"},
        {"ga": 15, "key": "tong_hop_3", "title": "Bài tập lái tổng hợp (tt)", "hours": 26.0, "use_plate": "main"},
        {"ga": 16, "key": "on_luyen", "title": "Ôn luyện theo các nội dung sát hạch lái xe", "hours": 10.0, "use_plate": "main"},
    ],
    "Bstd": [
        {"ga": 1, "key": "tai_cho_khong_no", "title": "Tập lái tại chỗ không nổ máy", "hours": 1.25, "use_plate": "main"},
        {"ga": 2, "key": "tai_cho_co_no", "title": "Tập lái xe tại chỗ có nổ máy", "hours": 1.25, "use_plate": "main"},
        {"ga": 3, "key": "cabin", "title": "Tập lái trên cabin học lái xe ô tô", "hours": 10.0, "use_plate": "none"},
        {"ga": 4, "key": "bai_phang", "title": "Tập lái xe trong bãi phẳng", "hours": 24.0, "use_plate": "main"},
        {"ga": 5, "key": "hinh_3_8_chu_chi", "title": "Tập lái xe trong hình số 3, số 8 ghép; tiến lùi theo hình chữ chi", "hours": 28.0, "use_plate": "main"},
        {"ga": 6, "key": "duong_bang", "title": "Tập lái xe trên đường bằng", "hours": 20.0, "use_plate": "main"},
        {"ga": 7, "key": "duong_doc", "title": "Tập lái xe trên đường dốc, đường vòng quanh co", "hours": 24.0, "use_plate": "main"},
        {"ga": 8, "key": "duong_phuc_tap", "title": "Tập lái xe trên đường phức tạp", "hours": 40.0, "use_plate": "main"},
        {"ga": 9, "key": "ban_dem", "title": "Tập lái ban đêm", "hours": 30.0, "use_plate": "main"},
        {"ga": 10, "key": "co_tai", "title": "Tập lái xe có tải", "hours": 16.0, "use_plate": "main"},
        {"ga": 11, "key": "cao_toc", "title": "Tập lái xe trên đường cao tốc", "hours": 10.0, "use_plate": "main"},
        {"ga": 12, "key": "tong_hop_1", "title": "Bài tập lái tổng hợp", "hours": 40.0, "use_plate": "main"},
        {"ga": 13, "key": "tong_hop_2", "title": "Bài tập lái tổng hợp (tt)", "hours": 32.0, "use_plate": "main"},
        {"ga": 14, "key": "tong_hop_3", "title": "Bài tập lái tổng hợp (tt)", "hours": 26.0, "use_plate": "main"},
        {"ga": 15, "key": "on_luyen", "title": "Ôn luyện theo các nội dung sát hạch lái xe", "hours": 10.0, "use_plate": "main"},
    ],
    "C1": [
        {"ga": 1, "key": "tai_cho_khong_no", "title": "Tập lái tại chỗ không nổ máy", "hours": 1.5, "use_plate": "main"},
        {"ga": 2, "key": "tai_cho_co_no", "title": "Tập lái xe tại chỗ có nổ máy", "hours": 1.5, "use_plate": "main"},
        {"ga": 3, "key": "cabin", "title": "Tập lái trên cabin học lái xe ô tô", "hours": 12.0, "use_plate": "none"},
        {"ga": 4, "key": "bai_phang", "title": "Tập lái xe trong bãi phẳng", "hours": 24.0, "use_plate": "main"},
        {"ga": 5, "key": "hinh_3_8_chu_chi", "title": "Tập lái xe trong hình số 3, số 8 ghép; tiến lùi theo hình chữ chi", "hours": 30.0, "use_plate": "main"},
        {"ga": 6, "key": "duong_bang", "title": "Tập lái xe trên đường bằng", "hours": 24.0, "use_plate": "main"},
        {"ga": 7, "key": "duong_doc", "title": "Tập lái xe trên đường dốc, đường vòng quanh co", "hours": 40.0, "use_plate": "main"},
        {"ga": 8, "key": "duong_phuc_tap", "title": "Tập lái xe trên đường phức tạp", "hours": 80.0, "use_plate": "main"},
        {"ga": 9, "key": "ban_dem", "title": "Tập lái ban đêm", "hours": 24.0, "use_plate": "main"},
        {"ga": 10, "key": "co_tai", "title": "Tập lái xe có tải", "hours": 108.0, "use_plate": "main"},
        {"ga": 11, "key": "cao_toc", "title": "Tập lái xe trên đường cao tốc", "hours": 12.0, "use_plate": "main"},
        {"ga": 12, "key": "xe_std", "title": "Tập lái trên đường với xe ô tô số tự động", "hours": 24.0, "use_plate": "auto"},
        {"ga": 13, "key": "tong_hop_1", "title": "Bài tập lái tổng hợp", "hours": 48.0, "use_plate": "main"},
        {"ga": 14, "key": "tong_hop_2", "title": "Bài tập lái tổng hợp (tt)", "hours": 48.0, "use_plate": "main"},
        {"ga": 15, "key": "tong_hop_3", "title": "Bài tập lái tổng hợp (tt)", "hours": 36.0, "use_plate": "main"},
        {"ga": 16, "key": "on_luyen", "title": "Ôn luyện theo các nội dung sát hạch lái xe", "hours": 12.0, "use_plate": "main"},
    ],
}


def parse_khdt_workbook(khdt_path: Path) -> Dict[str, Dict[str, Any]]:
    """Parse all course sheets from KHDT Excel."""
    wb_f = load_workbook_safe(khdt_path, data_only=False)
    wb_v = load_workbook_safe(khdt_path, data_only=True)
    courses: Dict[str, Dict[str, Any]] = {}

    for sname in wb_f.sheetnames:
        ws_f = wb_f[sname]
        ws_v = wb_v[sname]
        title = nfc(ws_v["A1"].value) or sname
        code = normalize_course_code(sname)
        ctype = _detect_course_type(sname, title)
        khai_giang = _to_date(ws_v["F1"].value)
        be_giang = _to_date(ws_v["F2"].value)

        # Locate SUM rows in column E
        sum_rows = [
            r
            for r in range(1, ws_f.max_row + 1)
            if isinstance(ws_f.cell(r, 5).value, str) and "SUM" in ws_f.cell(r, 5).value.upper()
        ]
        if len(sum_rows) < 2:
            continue

        prac_start = sum_rows[0] + 1
        prac_end = sum_rows[1] - 1

        # Parse practice rows
        topic_entries: Dict[str, List[Tuple[date, float]]] = {}
        rest_dates = set()
        warnings: List[str] = []
        cur_date: Optional[date] = None
        last_topic: Optional[str] = None

        for r in range(prac_start, prac_end + 1):
            d_val = _to_date(ws_v.cell(r, 1).value)
            if d_val is not None:
                cur_date = d_val
            c_raw = nfc(ws_v.cell(r, 3).value)
            e_val = ws_v.cell(r, 5).value

            c_str = c_raw.strip() if isinstance(c_raw, str) else ""
            c_folded = fold_vi(c_str)
            if c_str in ('"', "''", "NT", "nt"):
                topic = last_topic
            elif not (isinstance(e_val, (int, float)) and e_val > 0) and (
                c_folded.startswith("nghi") or re.search(r"\bnghi\b", c_folded)
            ):
                if cur_date:
                    rest_dates.add(cur_date)
                continue
            elif c_str:
                topic = c_str
                last_topic = c_str
            else:
                topic = None

            if d_val is not None and not c_str and not isinstance(e_val, (int, float)):
                warnings.append(f"Ngày {d_val.strftime('%d/%m/%Y')} (hàng {r}) chưa có nội dung/giờ học.")

            if cur_date and topic and isinstance(e_val, (int, float)) and e_val > 0:
                if cur_date.weekday() == 6:
                    warnings.append(f"Chủ nhật {cur_date.strftime('%d/%m/%Y')} có xếp {e_val}h ({topic}).")
                key = _canonical_prac_key(topic)
                topic_entries.setdefault(key, []).append((cur_date, float(e_val)))

        # Compute base topic date ranges + active dates (including cumulative split for tong_hop)
        base_ranges: Dict[str, Tuple[Optional[date], Optional[date]]] = {}
        base_active_dates: Dict[str, List[date]] = {}
        for k, ents in topic_entries.items():
            if k == "tong_hop":
                targets = [48.0, 48.0, 36.0] if ctype == "C1" else [40.0, 32.0, 26.0]
                parts = split_cumulative_ranges(ents, targets)
                for p_idx, (s_d, e_d, c_dates) in enumerate(parts, start=1):
                    base_ranges[f"tong_hop_{p_idx}"] = (s_d, e_d)
                    base_active_dates[f"tong_hop_{p_idx}"] = c_dates
            else:
                d_list = sorted({d for d, _ in ents})
                base_ranges[k] = (d_list[0], d_list[-1])
                base_active_dates[k] = d_list

        # Parse sub-tables below prac_end
        cabin_by_teacher: Dict[str, Dict[str, Any]] = {}
        auto_by_teacher: Dict[str, Dict[str, Any]] = {}
        mode = None
        cur_cabin_date: Optional[date] = None
        cur_auto_plate: str = ""

        for r in range(prac_end + 1, ws_v.max_row + 1):
            a = nfc(ws_v.cell(r, 1).value)
            b = nfc(ws_v.cell(r, 2).value)
            c = nfc(ws_v.cell(r, 3).value)
            d = ws_v.cell(r, 4).value

            row_txt = " ".join(str(x) for x in (a, b, c) if x is not None).upper()
            if "LỊCH PHÂN TẬP CABIN" in row_txt:
                mode = "cabin"
                continue
            if "LỊCH PHÂN TẬP XE SỐ TỰ ĐỘNG" in row_txt:
                mode = "auto"
                continue
            if "LƯU Ý ĐỐI VỚI SỔ THEO DÕI" in row_txt or (c and "BIỂN SỐ" in str(c).upper()):
                mode = None
                continue

            if mode == "cabin":
                if str(a).strip() == "TT":
                    continue
                d_dt = _to_date(d)
                if d_dt is not None:
                    cur_cabin_date = d_dt
                if c and cur_cabin_date is not None:
                    tname = re.sub(r"\s+", " ", str(c).strip())
                    cabin_by_teacher[norm_name(tname)] = {
                        "teacher": tname,
                        "start": cur_cabin_date,
                        "end": cur_cabin_date,
                    }
            elif mode == "auto":
                if str(a).strip() == "TT":
                    continue
                if b:
                    cur_auto_plate = str(b).strip()
                if c and d:
                    tname = re.sub(r"\s+", " ", str(c).strip())
                    d_list = parse_multi_date_list(str(d))
                    if d_list:
                        auto_by_teacher[norm_name(tname)] = {
                            "teacher": tname,
                            "auto_plate": cur_auto_plate,
                            "start": d_list[0],
                            "end": d_list[-1],
                            "dates": d_list,
                            "raw": str(d).strip(),
                        }

        courses[code] = {
            "sheet": sname,
            "code": code,
            "title": title,
            "course_type": ctype,
            "khai_giang": khai_giang,
            "be_giang": be_giang,
            "duration_label": nfc(ws_v["G1"].value) or "",
            "prac_total": ws_v.cell(sum_rows[1], 5).value,
            "base_ranges": base_ranges,
            "base_active_dates": base_active_dates,
            "rest_dates": rest_dates,
            "cabin_by_teacher": cabin_by_teacher,
            "auto_by_teacher": auto_by_teacher,
            "warnings": warnings,
        }

    return courses


def _lookup_teacher_entry(mapping: Dict[str, Dict[str, Any]], teacher_name: str) -> Optional[Dict[str, Any]]:
    """Lookup teacher in cabin/auto sub-table by exact normalized name, with accent-folded fallback."""
    tkey = norm_name(teacher_name)
    if tkey in mapping:
        return mapping[tkey]
    tfold = fold_vi(teacher_name)
    for k, v in mapping.items():
        if fold_vi(k) == tfold:
            return v
    return None


def build_teacher_lesson_plan(
    khdt_course: Dict[str, Any],
    teacher_name: str,
    main_plate: str,
) -> Tuple[List[Dict[str, Any]], List[str]]:
    """Resolve exact dates, sign_date (start - 1 day), and plate for all GAs of one teacher."""
    ctype = khdt_course["course_type"]
    defs = LESSON_DEFS[ctype]
    base_ranges = khdt_course["base_ranges"]
    base_active_dates = khdt_course.get("base_active_dates", {})
    rest_dates = khdt_course.get("rest_dates", set())
    be_giang: Optional[date] = khdt_course.get("be_giang")
    khdt_final_end: Optional[date] = max((e for _, e in base_ranges.values() if e), default=None)
    hard_max_end: Optional[date] = (
        min(d for d in (khdt_final_end, be_giang) if d is not None)
        if (khdt_final_end is not None or be_giang is not None)
        else None
    )
    cabin_info = _lookup_teacher_entry(khdt_course["cabin_by_teacher"], teacher_name)
    auto_info = _lookup_teacher_entry(khdt_course["auto_by_teacher"], teacher_name)

    notes: List[str] = []
    if not cabin_info:
        notes.append("Chưa có tên trong bảng Lịch phân tập Cabin (dùng ngày Cabin trên TKB chính).")
    if ctype in ("Bss", "C1") and not auto_info:
        notes.append("Chưa có tên trong bảng Lịch phân tập xe số tự động (dùng ngày & biển số mặc định).")

    busy_special_dates = set()
    if cabin_info:
        busy_special_dates.add(cabin_info["start"])
    if auto_info:
        busy_special_dates.update(auto_info.get("dates", []))

    def _extend_end_date(end_d: date, add_days: int, extra_busy: set) -> date:
        """Advance end_d by `add_days` valid training days (never landing on rest_dates, Sundays, or busy dates, and never exceeding hard_max_end)."""
        last_valid = end_d
        cur = end_d
        added = 0
        while added < add_days:
            nxt = cur + timedelta(days=1)
            if hard_max_end and nxt > hard_max_end:
                break
            cur = nxt
            if cur in rest_dates or cur.weekday() == 6:
                continue
            if cur in extra_busy:
                continue
            last_valid = cur
            added += 1
        return last_valid

    lessons: List[Dict[str, Any]] = []
    for item in defs:
        key = item["key"]
        start_d, end_d = base_ranges.get(key, (None, None))
        active_dates = set(base_active_dates.get(key, []))
        source = "TKB chính" if not key.startswith("tong_hop") else "TKB chính (lũy kế)"
        plate = main_plate if item["use_plate"] == "main" else ""

        if key == "cabin" and cabin_info:
            start_d, end_d = cabin_info["start"], cabin_info["end"]
            active_dates = {start_d}
            source = "Lịch phân tập Cabin"
        elif key == "xe_std" and auto_info:
            start_d, end_d = auto_info["start"], auto_info["end"]
            active_dates = set(auto_info.get("dates", []))
            plate = auto_info["auto_plate"]
            source = f"Lịch xe TĐ ({auto_info['raw']})"

        # Shift end_date forward by exact number of overlapped training days (keep start_date, never land on rest_dates, never exceed khdt_final_end; cabin & xe_std stay fixed to KHDT)
        makeup_note = ""
        makeup_days = 0
        if start_d and end_d and key not in ("cabin", "xe_std"):
            overlap_days = sorted(d for d in active_dates if d in busy_special_dates)
            if overlap_days:
                orig_end_str = end_d.strftime("%d/%m/%Y")
                new_end_d = _extend_end_date(end_d, len(overlap_days), busy_special_dates)
                if new_end_d != end_d:
                    makeup_days = len(overlap_days)
                    end_d = new_end_d
                    hit_str = ", ".join(d.strftime("%d/%m") for d in overlap_days)
                    makeup_note = f"Bù +{makeup_days} ngày (trùng {hit_str}; KHDT cũ kết thúc {orig_end_str})"
                    notes.append(f"GA {item['ga']:02d}: {makeup_note} → {end_d.strftime('%d/%m/%Y')}")
                else:
                    hit_str = ", ".join(d.strftime("%d/%m") for d in overlap_days)
                    notes.append(
                        f"GA {item['ga']:02d}: Trùng {hit_str} nhưng giữ nguyên ngày kết thúc {orig_end_str} theo KHDT."
                    )
        elif key == "cabin" and cabin_info and auto_info:
            if cabin_info["start"] in set(auto_info.get("dates", [])):
                notes.append(
                    f"GA {item['ga']:02d}: Ngày Cabin ({end_d.strftime('%d/%m/%Y')}) trùng lịch Xe TĐ (giữ nguyên theo KHDT)."
                )

        sign_d = (start_d - timedelta(days=1)) if start_d else None
        lessons.append({
            "ga": item["ga"],
            "title": item["title"],
            "hours": item["hours"],
            "start_date": start_d.strftime("%d/%m/%Y") if start_d else "",
            "end_date": end_d.strftime("%d/%m/%Y") if end_d else "",
            "sign_date": sign_d.strftime("%d/%m/%Y") if sign_d else "",
            "sign_day": f"{sign_d.day:02d}" if sign_d else "",
            "sign_month": f"{sign_d.month:02d}" if sign_d else "",
            "sign_year": f"{sign_d.year}" if sign_d else "",
            "plate": plate,
            "source": source,
            "makeup_days": makeup_days,
            "makeup_note": makeup_note,
        })

    return lessons, notes
