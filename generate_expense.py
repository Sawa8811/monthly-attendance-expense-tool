#!/usr/bin/env python3
from __future__ import annotations

import argparse
import calendar
import json
import re
import shutil
import subprocess
import sys
import tempfile
from dataclasses import dataclass
from datetime import datetime
from pathlib import Path

from openpyxl import load_workbook
from openpyxl.styles import PatternFill
from PIL import Image
from pypdf import PdfReader


ROOT = Path(__file__).resolve().parent
SETTINGS_PATH = ROOT / "settings.json"
WEEKEND_FILL = PatternFill(fill_type="solid", fgColor="D9D9D9")
ABSENCE_FILL = PatternFill(fill_type="solid", fgColor="BFBFBF")
CLEAR_FILL = PatternFill(fill_type=None)


@dataclass(frozen=True)
class Attendance:
    year: int
    month: int
    work_days: list[int]


def load_settings() -> dict:
    with SETTINGS_PATH.open("r", encoding="utf-8") as f:
        return json.load(f)


def infer_year_month(pdf_path: Path, fallback: datetime | None = None) -> tuple[int, int]:
    text = pdf_path.stem
    year_match = re.search(r"(20\d{2})", text)
    month_match = re.search(r"(\d{1,2})月", text)
    if year_match and month_match:
        return int(year_match.group(1)), int(month_match.group(1))
    if fallback:
        return fallback.year, fallback.month
    raise ValueError("PDFファイル名から年月を判定できません。例: 何京澤-5月作業実績表2026.pdf")


def extract_text_work_days(pdf_path: Path) -> list[int]:
    reader = PdfReader(str(pdf_path))
    text = "\n".join(page.extract_text() or "" for page in reader.pages)
    work_days: list[int] = []
    for line in text.splitlines():
        if re.search(r"\b9\s*:\s*00\b", line) or re.search(r"\b\d{1,2}\s*:\s*\d{2}\b", line):
            m = re.match(r"\s*(\d{1,2})\b", line)
            if m:
                work_days.append(int(m.group(1)))
    return sorted(set(work_days))


def render_pdf_thumbnail(pdf_path: Path, out_dir: Path) -> Path:
    subprocess.run(
        ["qlmanage", "-t", "-s", "1800", "-o", str(out_dir), str(pdf_path)],
        check=True,
        stdout=subprocess.DEVNULL,
        stderr=subprocess.DEVNULL,
    )
    png = out_dir / f"{pdf_path.name}.png"
    if not png.exists():
        candidates = sorted(out_dir.glob("*.png"), key=lambda p: p.stat().st_mtime, reverse=True)
        if not candidates:
            raise RuntimeError("PDFを画像化できませんでした。")
        png = candidates[0]
    return png


def dark_pixel_count(img: Image.Image, x1: int, y1: int, x2: int, y2: int) -> int:
    crop = img.crop((x1, y1, x2, y2)).convert("L")
    pixels = crop.get_flattened_data() if hasattr(crop, "get_flattened_data") else crop.getdata()
    return sum(1 for px in pixels if px < 110)


def find_line_centers(scores: list[int], threshold: int, min_gap: int = 4) -> list[int]:
    centers: list[int] = []
    start: int | None = None
    for i, score in enumerate(scores):
        if score >= threshold and start is None:
            start = i
        elif score < threshold and start is not None:
            if i - start >= 1:
                center = (start + i - 1) // 2
                if not centers or center - centers[-1] >= min_gap:
                    centers.append(center)
            start = None
    if start is not None:
        centers.append((start + len(scores) - 1) // 2)
    return centers


def find_attendance_table_start(horizontal: list[int]) -> int:
    best: tuple[int, int] | None = None
    for index in range(len(horizontal) - 33):
        header_height = horizontal[index + 1] - horizontal[index]
        row_heights = [
            horizontal[j + 1] - horizontal[j]
            for j in range(index + 2, min(index + 33, len(horizontal) - 1))
        ]
        regular_rows = sum(35 <= height <= 50 for height in row_heights[:31])
        if 15 <= header_height <= 28:
            score = regular_rows
            if best is None or score > best[0]:
                best = (score, index)
    if best is None or best[0] < 25:
        raise RuntimeError("作業実績表の明細行を検出できませんでした。PDFの形式が変わった可能性があります。")
    return best[1]


def extract_image_work_days(image_path: Path) -> list[int]:
    img = Image.open(image_path).convert("L")
    w, h = img.size

    row_scores = []
    scan_x1, scan_x2 = int(w * 0.03), int(w * 0.92)
    for y in range(int(h * 0.15), int(h * 0.96)):
        row = img.crop((scan_x1, y, scan_x2, y + 1))
        pixels = row.get_flattened_data() if hasattr(row, "get_flattened_data") else row.getdata()
        row_scores.append(sum(1 for px in pixels if px < 90))
    horizontal = [y + int(h * 0.15) for y in find_line_centers(row_scores, int((scan_x2 - scan_x1) * 0.45))]
    if len(horizontal) < 30:
        raise RuntimeError("作業実績表の横罫線を検出できませんでした。PDFの形式が変わった可能性があります。")

    table_start = find_attendance_table_start(horizontal)
    day_lines = horizontal[table_start + 2 :]
    table_top = horizontal[table_start]
    table_bottom = day_lines[min(31, len(day_lines) - 1)]
    col_scores = []
    for x in range(scan_x1, scan_x2):
        col = img.crop((x, table_top, x + 1, table_bottom))
        pixels = col.get_flattened_data() if hasattr(col, "get_flattened_data") else col.getdata()
        col_scores.append(sum(1 for px in pixels if px < 90))
    vertical = [x + scan_x1 for x in find_line_centers(col_scores, int((table_bottom - table_top) * 0.50))]
    if len(vertical) < 5:
        raise RuntimeError("作業実績表の縦罫線を検出できませんでした。PDFの形式が変わった可能性があります。")

    usable_rows = min(31, len(day_lines) - 1)
    start_x1 = vertical[1] + 4
    start_x2 = vertical[2] - 4
    end_x1 = vertical[2] + 4
    end_x2 = vertical[3] - 4

    work_days: list[int] = []
    for index in range(usable_rows):
        day = index + 1
        y1 = day_lines[index] + 4
        y2 = day_lines[index + 1] - 4
        start_ink = dark_pixel_count(img, start_x1, y1, start_x2, y2)
        start_area = max(1, (start_x2 - start_x1) * (y2 - y1))
        end_ink = dark_pixel_count(img, end_x1, y1, end_x2, y2)
        end_area = max(1, (end_x2 - end_x1) * (y2 - y1))
        if start_ink / start_area > 0.012 and end_ink / end_area > 0.012:
            work_days.append(day)
    return work_days


def extract_attendance(pdf_path: Path, year: int, month: int) -> Attendance:
    work_days = extract_text_work_days(pdf_path)
    if not work_days:
        with tempfile.TemporaryDirectory() as tmp:
            image = render_pdf_thumbnail(pdf_path, Path(tmp))
            work_days = extract_image_work_days(image)
    max_day = calendar.monthrange(year, month)[1]
    work_days = [day for day in sorted(set(work_days)) if 1 <= day <= max_day]
    if not work_days:
        raise RuntimeError("出勤日を検出できませんでした。")
    return Attendance(year=year, month=month, work_days=work_days)


def update_workbook(attendance: Attendance, settings: dict, output_path: Path) -> None:
    template_path = Path(settings["template_path"]).expanduser()
    if not template_path.exists():
        raise FileNotFoundError(f"テンプレートが見つかりません: {template_path}")

    output_path.parent.mkdir(parents=True, exist_ok=True)
    shutil.copy2(template_path, output_path)

    wb = load_workbook(output_path)
    ws = wb[settings.get("traffic_sheet", "交通費申請")]
    expense_ws = wb[settings.get("expense_sheet", "経費申請")]

    first_day = datetime(attendance.year, attendance.month, 1)
    ws["B1"] = first_day
    ws["A11"] = first_day
    expense_ws["A1"] = first_day

    max_day = calendar.monthrange(attendance.year, attendance.month)[1]
    work_set = set(attendance.work_days)
    first_workday = min(attendance.work_days)
    use_pass = len(attendance.work_days) >= int(settings.get("commuter_pass_threshold", 12))

    for offset in range(31):
        day = offset + 1
        row = 11 + offset
        for col in range(4, 8):
            ws.cell(row, col).value = None
            ws.cell(row, col).fill = CLEAR_FILL
        if day > max_day:
            continue

        is_weekend = datetime(attendance.year, attendance.month, day).weekday() >= 5
        ws.cell(row, 1).fill = WEEKEND_FILL if is_weekend else PatternFill(fill_type=None)
        ws.cell(row, 2).fill = WEEKEND_FILL if is_weekend else PatternFill(fill_type=None)

        status = "出勤" if day in work_set else ("休み" if not is_weekend else None)
        ws.cell(row, 4).value = status
        if status == "休み":
            for col in range(5, 8):
                ws.cell(row, col).fill = ABSENCE_FILL

        if use_pass and day == first_workday:
            ws.cell(row, 5).value = settings["from_station"]
            ws.cell(row, 6).value = settings["to_station"]
            ws.cell(row, 7).value = int(settings["monthly_pass_amount"])

    wb.save(output_path)


def main() -> int:
    parser = argparse.ArgumentParser(description="作業実績PDFから月経費Excelを自動生成します。")
    parser.add_argument("pdf", type=Path, help="作業実績表PDF")
    parser.add_argument("--template", type=Path, help="使用するExcelテンプレート")
    parser.add_argument("--output", type=Path, help="出力先xlsx")
    args = parser.parse_args()

    settings = load_settings()
    if args.template:
        settings["template_path"] = str(args.template)

    template_date = None
    try:
        wb = load_workbook(settings["template_path"], data_only=False, read_only=True)
        template_date = wb[settings.get("traffic_sheet", "交通費申請")]["B1"].value
    except Exception:
        template_date = None

    year, month = infer_year_month(args.pdf, template_date if isinstance(template_date, datetime) else None)
    attendance = extract_attendance(args.pdf, year, month)

    output = args.output
    if output is None:
        output_dir = Path(settings.get("output_dir", ROOT / "output")).expanduser()
        output = output_dir / f"【{month:02d}月経費-{settings.get('name', '出力')}】.xlsx"

    update_workbook(attendance, settings, output)
    print(f"出勤日: {', '.join(str(d) for d in attendance.work_days)}")
    print(f"出勤日数: {len(attendance.work_days)}")
    print(f"出力: {output}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
