import argparse
import json
import re
from datetime import datetime
from pathlib import Path
from zoneinfo import ZoneInfo

from openpyxl import load_workbook


ROOT = Path(__file__).resolve().parents[1]
DATA_DIR = ROOT / "data"
DEFAULT_EXCEL_FILE = DATA_DIR / "ANALISIS AKADEMIK SKBK 2026.xlsx"
OUTPUT_FILE = DATA_DIR / "dashboard-data.json"

SUBJECTS = [
    {"key": "bm", "code": "BM", "name": "Bahasa Melayu", "aliases": ["bahasa melayu", "bm"], "fallback_start": 3},
    {"key": "bi", "code": "BI", "name": "Bahasa Inggeris", "aliases": ["bahasa inggeris", "bi"], "fallback_start": 13},
    {"key": "sn", "code": "SN", "name": "Sains", "aliases": ["sains", "sn"], "fallback_start": 23},
    {"key": "mt", "code": "MT", "name": "Matematik", "aliases": ["matematik", "mt"], "fallback_start": 33},
]

CHECKPOINTS = [
    {"key": "tov", "label": "TOV"},
    {"key": "oti1", "label": "OTI1"},
    {"key": "oti2", "label": "OTI2"},
    {"key": "oti3", "label": "OTI3"},
    {"key": "etr", "label": "ETR"},
]


def main():
    args = parse_args()
    excel_file = Path(args.excel).resolve() if args.excel else DEFAULT_EXCEL_FILE
    output_file = Path(args.output).resolve() if args.output else OUTPUT_FILE

    if not excel_file.exists():
        raise FileNotFoundError(f"Excel file not found: {excel_file}")

    workbook = load_workbook(excel_file, read_only=False, data_only=True)
    sheet_names = [ws.title for ws in workbook.worksheets if clean_class_name(ws.title)]
    students = []
    warnings = []

    for sheet_name in sheet_names:
        ws = workbook[sheet_name]
        kelas = clean_class_name(sheet_name)
        parsed = parse_class_sheet(ws, sheet_name, kelas)
        if not parsed:
            warnings.append(f"Tiada murid dibaca pada tab {sheet_name}.")
        students.extend(parsed)

    students = remove_duplicates(students)
    students.sort(key=lambda s: (class_sort_key(s["kelas"]), s["sourceRow"], s["nama"]))
    for index, student in enumerate(students, start=1):
        student["bil"] = index

    payload = {
        "success": True,
        "message": f"{len(students)} murid dibaca daripada {len(sheet_names)} tab kelas.",
        "source": excel_file.name,
        "lastUpdated": datetime.now(ZoneInfo("Asia/Kuala_Lumpur")).strftime("%d/%m/%Y %H:%M"),
        "sheetNames": sheet_names,
        "warnings": warnings,
        "students": students,
        "summary": build_summary(students, sheet_names, warnings),
    }

    output_file.write_text(json.dumps(payload, ensure_ascii=False, separators=(",", ":")), encoding="utf-8")
    print(f"Wrote {output_file} ({len(students)} students)")


def parse_args():
    parser = argparse.ArgumentParser(description="Generate static dashboard JSON from the SKBK Excel workbook.")
    parser.add_argument("--excel", help="Path to the Excel file. Default: data/ANALISIS AKADEMIK SKBK 2026.xlsx")
    parser.add_argument("--output", help="Path to the output JSON. Default: data/dashboard-data.json")
    return parser.parse_args()


def parse_class_sheet(ws, sheet_name, kelas):
    result = []
    max_col = max(ws.max_column or 0, 90)
    sample_rows = [row_values(ws, r, max_col) for r in range(1, min(ws.max_row, 10) + 1)]
    column_map = detect_column_map(sample_rows)

    for r in range(1, ws.max_row + 1):
        row = row_values(ws, r, max_col)
        row_text = normalize(" ".join(row))
        if not row_text or is_trash_row(row_text):
            continue

        bil_index = find_bil_index(row)
        if bil_index < 0:
            continue

        combined = split_bil_and_name(row[bil_index])
        if combined["name"]:
            nama = clean_name(combined["name"])
        else:
            name_index = find_name_index(row, bil_index, column_map["first_subject_start"])
            nama = clean_name(row[name_index]) if name_index >= 0 else ""

        if not nama:
            continue

        bil_cell = ws.cell(row=r, column=bil_index + 1)
        student = make_student(row, kelas, nama, sheet_name, r, column_map, cell_background_hex(bil_cell))
        if is_valid_student(student):
            result.append(student)

    return result


def row_values(ws, row_number, max_col):
    values = []
    for c in range(1, max_col + 1):
        values.append(cell_text(ws.cell(row=row_number, column=c).value))
    return values


def cell_text(value):
    if value is None:
        return ""
    if isinstance(value, float) and value.is_integer():
        return str(int(value))
    return str(value).strip()


def detect_column_map(values):
    starts = {sub["key"]: sub["fallback_start"] for sub in SUBJECTS}

    for row in values[:8]:
        for c, raw in enumerate(row):
            cell = normalize(raw)
            if not cell:
                continue
            for sub in SUBJECTS:
                if c >= 2 and any(cell == alias or alias in cell for alias in sub["aliases"]):
                    starts[sub["key"]] = c + 1

    subject_starts = [int(v) for v in starts.values() if is_real_number(v)]
    return {
        "starts": starts,
        "first_subject_start": min(subject_starts) if subject_starts else 3,
    }


def make_student(row, kelas, nama, sheet_name, source_row, column_map, bil_color):
    student = {
        "bil": 0,
        "original_bil": parse_student_number(row[0]),
        "sheet": sheet_name,
        "sourceRow": source_row,
        "kelas": kelas,
        "nama": nama,
        "pindah": bool(re.search(r"\bPINDAH\b", nama, re.I)),
        "red_focus": is_red_color(bil_color),
        "missing_tp_count": 0,
        "missing_tp_detail": [],
        "data_points": 0,
    }

    for sub in SUBJECTS:
        for cp in CHECKPOINTS:
            student[f"{sub['key']}_{cp['key']}_markah"] = None
            student[f"{sub['key']}_{cp['key']}_tp"] = None

    for sub in SUBJECTS:
        fill_subject(student, row, sub, column_map["starts"][sub["key"]])

    calculate_student(student)
    return student


def fill_subject(student, row, subject, start_1_based):
    start = int(start_1_based) - 1
    for i, cp in enumerate(CHECKPOINTS):
        mark_key = f"{subject['key']}_{cp['key']}_markah"
        tp_key = f"{subject['key']}_{cp['key']}_tp"
        mark = parse_markah(row[start + (i * 2)] if start + (i * 2) < len(row) else "")
        tp_value = parse_tp(row[start + (i * 2) + 1] if start + (i * 2) + 1 < len(row) else "")

        student[mark_key] = mark
        student[tp_key] = tp_value

        if is_real_number(mark):
            student["data_points"] += 1
        if is_real_number(tp_value):
            student["data_points"] += 1
        if is_real_number(mark) and not is_real_number(tp_value):
            student["missing_tp_count"] += 1
            student["missing_tp_detail"].append(f"{subject['code']} {cp['label']}")


def calculate_student(student):
    for cp in CHECKPOINTS:
        marks = [student[f"{sub['key']}_{cp['key']}_markah"] for sub in SUBJECTS if is_real_number(student[f"{sub['key']}_{cp['key']}_markah"])]
        tps = [student[f"{sub['key']}_{cp['key']}_tp"] for sub in SUBJECTS if is_real_number(student[f"{sub['key']}_{cp['key']}_tp"])]
        student[f"avg_{cp['key']}_markah"] = average(marks)
        student[f"avg_{cp['key']}_tp"] = average(tps)
        student[f"grade_{cp['key']}"] = grade_from_mark(student[f"avg_{cp['key']}_markah"])

    student["status"] = get_student_status(student)
    student["fokus_subjek"] = get_focus_subject(student)
    student["tp_semak"] = ", ".join(student["missing_tp_detail"][:4]) if student["missing_tp_detail"] else "-"
    student["has_tov_data"] = has_tov_data(student)


def get_student_status(student):
    if student["pindah"]:
        return "Pindah"
    if student["red_focus"]:
        return "Murid Fokus"
    if student["data_points"] == 0:
        return "Data Tidak Lengkap"
    if not has_tov_data(student):
        return "Data TOV Kosong"
    return "Stabil"


def has_tov_data(student):
    return any(
        is_real_number(student[f"{sub['key']}_tov_markah"]) or is_real_number(student[f"{sub['key']}_tov_tp"])
        for sub in SUBJECTS
    )


def get_focus_subject(student):
    scored = []
    for sub in SUBJECTS:
        markah = student[f"{sub['key']}_tov_markah"]
        tp = student[f"{sub['key']}_tov_tp"]
        score = (20 if is_real_number(tp) and float(tp) <= 2 else 0) + (20 if is_real_number(markah) and float(markah) < 40 else 0)
        if is_real_number(markah) or is_real_number(tp):
            scored.append({"name": sub["name"], "markah": markah, "tp": tp, "score": score})

    if not scored:
        return "-"
    scored.sort(key=lambda x: (-x["score"], safe_number(x["markah"], 999)))
    return scored[0]["name"] if scored[0]["score"] > 0 else "Murid Fokus"


def build_summary(students, sheet_names, warnings):
    classes = sorted(unique([s["kelas"] for s in students if s["kelas"]]), key=class_sort_key)
    focus_students = sorted([s for s in students if s["red_focus"]], key=lambda s: (class_sort_key(s["kelas"]), s["sourceRow"]))

    return {
        "totalStudents": len(students),
        "totalClasses": len(classes),
        "totalSheets": len(sheet_names),
        "classes": classes,
        "subjectSummary": [build_subject_summary(students, sub) for sub in SUBJECTS],
        "classSummary": [
            {
                "kelas": kelas,
                "total": len([s for s in students if s["kelas"] == kelas]),
                "avgTovMark": average([s["avg_tov_markah"] for s in students if s["kelas"] == kelas and is_real_number(s["avg_tov_markah"])]),
                "focusCount": len([s for s in students if s["kelas"] == kelas and s["red_focus"]]),
            }
            for kelas in classes
        ],
        "focusStudents": focus_students,
        "bestStudents": sorted(
            [s for s in students if is_real_number(s["avg_tov_markah"])],
            key=lambda s: safe_number(s["avg_tov_markah"], 0),
            reverse=True,
        )[:10],
        "quality": {
            "redFocusCount": len(focus_students),
            "missingTpCells": sum(s["missing_tp_count"] for s in students),
            "warnings": warnings,
        },
        "avgTovMark": average([s["avg_tov_markah"] for s in students if is_real_number(s["avg_tov_markah"])]),
        "avgOti1Mark": average([s["avg_oti1_markah"] for s in students if is_real_number(s["avg_oti1_markah"])]),
        "avgOti2Mark": average([s["avg_oti2_markah"] for s in students if is_real_number(s["avg_oti2_markah"])]),
        "avgOti3Mark": average([s["avg_oti3_markah"] for s in students if is_real_number(s["avg_oti3_markah"])]),
        "avgEtrMark": average([s["avg_etr_markah"] for s in students if is_real_number(s["avg_etr_markah"])]),
    }


def build_subject_summary(students, sub):
    return {
        "key": sub["key"],
        "code": sub["code"],
        "name": sub["name"],
        "avgTovMark": average([s[f"{sub['key']}_tov_markah"] for s in students if is_real_number(s[f"{sub['key']}_tov_markah"])]),
        "avgOti1Mark": average([s[f"{sub['key']}_oti1_markah"] for s in students if is_real_number(s[f"{sub['key']}_oti1_markah"])]),
        "avgEtrMark": average([s[f"{sub['key']}_etr_markah"] for s in students if is_real_number(s[f"{sub['key']}_etr_markah"])]),
        "focusCount": len([s for s in students if s["red_focus"]]),
        "redFocusCount": len([s for s in students if s["red_focus"]]),
    }


def cell_background_hex(cell):
    fg = cell.fill.fgColor
    rgb = getattr(fg, "rgb", None)
    if isinstance(rgb, str) and re.fullmatch(r"[0-9A-Fa-f]{8}", rgb):
        return f"#{rgb[2:].lower()}"
    if isinstance(rgb, str) and re.fullmatch(r"[0-9A-Fa-f]{6}", rgb):
        return f"#{rgb.lower()}"
    return "#ffffff"


def is_red_color(color):
    match = re.match(r"^#([0-9a-f]{6})$", str(color or "").strip().lower())
    if not match:
        return False
    value = match.group(1)
    r = int(value[0:2], 16)
    g = int(value[2:4], 16)
    b = int(value[4:6], 16)
    return r >= 190 and r > g + 20 and r > b + 20


def is_valid_student(student):
    return bool(student["nama"] and student["kelas"] and not is_trash_name(student["nama"]) and student["data_points"] > 0)


def find_bil_index(row):
    for c in range(min(len(row), 3)):
        if is_student_number(row[c]):
            return c
    return -1


def find_name_index(row, bil_index, first_subject_start_1_based):
    start = bil_index + 1
    stop = max(start, min(len(row) - 1, int(first_subject_start_1_based) - 2))
    for c in range(start, stop + 1):
        if clean_name(row[c]):
            return c
    return -1


def split_bil_and_name(value):
    match = re.match(r"^(\d{1,2})\s+(.+)$", str(value or "").strip())
    return {"bil": int(match.group(1)), "name": match.group(2)} if match else {"bil": parse_student_number(value), "name": ""}


def parse_student_number(value):
    match = re.match(r"^(\d{1,2})(?:\s|$|[.)-])", str(value or "").strip())
    if not match:
        return None
    number = int(match.group(1))
    return number if 0 < number < 100 else None


def is_student_number(value):
    return parse_student_number(value) is not None


def clean_name(value):
    text = re.sub(r"\s+", " ", re.sub(r"^\d+\s*[.)\-:]*\s*", "", str(value or "").strip()))
    if not text or len(text) < 3 or text.isdigit() or not re.search(r"[A-Za-z]", text) or is_trash_name(text):
        return ""
    return text.upper()


def is_trash_name(value):
    text = normalize(value)
    bad = {"nama", "nama murid", "murid", "kelas", "bil", "gred", "markah", "tov", "oti", "etr", "tp", "jumlah", "purata", "rumusan", "analisis"}
    return text in bad


def is_trash_row(text):
    return any(
        item in text
        for item in ["jumlah tahap", "jumlah tp", "jumlah murid", "jumlah keseluruhan", "tahap penguasaan", "mata pelajaran", "analisis kelas", "senarai murid"]
    )


def clean_class_name(value):
    text = re.sub(r"\s+", " ", str(value or "").upper()).strip()
    if not text or re.match(r"^(DATA|ANALISIS|RUMUSAN|SENARAI)\b", text):
        return ""
    exact = re.search(r"\b([1-6])\s*(CERDIK|BIJAK|PINTAR|ARIF|BESTARI|GIGIH|JUJUR|AMANAH|RAJIN|IKHLAS|DINAMIK|KREATIF|CEKAP|GEMILANG|MAJU|SUKSES|INOVATIF)\b", text)
    if exact:
        return f"{exact.group(1)} {exact.group(2)}"
    flexible = re.match(r"^([1-6])\s+([A-Z]{3,20})$", text)
    if flexible and flexible.group(2) not in {"DATA", "ANALISIS", "RUMUSAN", "MARKAH", "MURID", "KELAS"}:
        return f"{flexible.group(1)} {flexible.group(2)}"
    return ""


def parse_markah(value):
    text = str(value if value is not None else "").strip().replace("%", "").replace(",", "")
    if not re.match(r"^-?\d+(\.\d+)?$", text):
        return None
    number = float(text)
    if number < 0 or number > 100:
        return None
    return int(number) if number.is_integer() else number


def parse_tp(value):
    text = str(value if value is not None else "").strip()
    if not text:
        return None
    match = re.search(r"\b(?:TP|TAHAP)\s*[:\-]?\s*([1-6])\b", text, re.I)
    if match:
        return int(match.group(1))
    if re.match(r"^[1-6](\.0+)?$", text):
        return int(float(text))
    return None


def grade_from_mark(mark):
    if not is_real_number(mark):
        return "-"
    number = float(mark)
    if number >= 90:
        return "A"
    if number >= 75:
        return "B"
    if number >= 60:
        return "C"
    if number >= 45:
        return "D"
    if number >= 31:
        return "E"
    return "G"


def average(values):
    clean = [float(v) for v in values if is_real_number(v)]
    if not clean:
        return None
    value = round(sum(clean) / len(clean), 2)
    return int(value) if float(value).is_integer() else value


def is_real_number(value):
    if value is None or value == "":
        return False
    try:
        float(value)
        return True
    except (TypeError, ValueError):
        return False


def safe_number(value, fallback):
    return float(value) if is_real_number(value) else fallback


def normalize(value):
    return re.sub(r"\s+", " ", re.sub(r"[()_\-/\\:|.,]", " ", str(value or "").lower())).strip()


def unique(values):
    seen = set()
    output = []
    for value in values:
        if value and value not in seen:
            seen.add(value)
            output.append(value)
    return output


def remove_duplicates(students):
    by_key = {}
    for student in students:
        key = normalize(f"{student['kelas']} {re.sub(r'\\bPINDAH\\b', '', student['nama'])}")
        if key not in by_key or student["data_points"] > by_key[key]["data_points"]:
            by_key[key] = student
    return list(by_key.values())


def class_sort_key(kelas):
    match = re.match(r"^(\d+)\s+(.+)$", str(kelas or ""))
    return (int(match.group(1)), match.group(2)) if match else (99, str(kelas or ""))


if __name__ == "__main__":
    main()
