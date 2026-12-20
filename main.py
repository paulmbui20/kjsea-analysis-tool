"""Create a ranked KJSEA workbook and CSV from learner result PDFs.

Run with: uv run --project analysis-tool analysis-tool/main.py
"""

from __future__ import annotations

import argparse
import csv
import math
import re
import sys
from collections import Counter
from dataclasses import dataclass
from pathlib import Path

from openpyxl import load_workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from pypdf import PdfReader

LEVEL_POINTS = {
    "EE1": 8,
    "EE2": 7,
    "ME1": 6,
    "ME2": 5,
    "AE1": 4,
    "AE2": 3,
    "BE1": 2,
    "BE2": 1,
}
LEVEL_ORDER = tuple(LEVEL_POINTS)
LEVEL_GROUPS = {
    "EE": ("EE1", "EE2"),
    "ME": ("ME1", "ME2"),
    "AE": ("AE1", "AE2"),
    "BE": ("BE1", "BE2"),
}
SUBJECTS = (
    ("901", "English", "eng"),
    ("902", "Kiswahili", "kisw"),
    ("903", "Mathematics", "maths"),
    ("905", "Integrated Science", "int/scie"),
    ("906", "Agriculture", "agri"),
    ("907", "Social Studies", "ss"),
    ("908", "Christian Religious Education", "cre"),
    ("911", "Creative Arts & Sports", "cas"),
    ("912", "Pre-Technical Studies", "pretech"),
)
PATHWAYS = (
    ("Arts & Sports Pathway", "ARTS & SPORTS"),
    ("Social Science Pathway", "SOCIAL SCEINCES"),
    ("STEM Pathway", "STEM"),
)
SUBJECT_CODES = {code: name for code, name, _ in SUBJECTS}
LEVEL_PATTERN = "|".join(LEVEL_ORDER)


@dataclass
class Learner:
    assessment_number: str
    name: str
    gender: str
    levels: dict[str, str]
    points: dict[str, int]
    pathways: tuple[str, str, str]
    total: int
    rank: int = 0


def extract_learner(pdf_path: Path) -> Learner:
    try:
        text = "\n".join(
            page.extract_text(extraction_mode="layout") or ""
            for page in PdfReader(pdf_path).pages
        )
    except Exception as exc:  # report the source filename in the actionable error
        raise ValueError(f"Could not read {pdf_path.name}: {exc}") from exc

    assessment_match = re.search(
        r"Assessment\s*(?:Number)?\s+([A-Z]\d{6,})\b", text, re.I
    )
    name_match = re.search(r"Full\s+Name\s+([^\r\n]+)", text, re.I)
    gender_match = re.search(r"Gender\s+([MF])\b", text, re.I)
    if not (assessment_match and name_match and gender_match):
        raise ValueError(
            f"Missing assessment number, full name, or gender in {pdf_path.name}"
        )

    subjects: dict[str, tuple[str, int]] = {}
    subject_re = re.compile(
        rf"^\s*(901|902|903|905|906|907|908|911|912)\s+(.+?)\s+({LEVEL_PATTERN})\s+(\d+)\s+",
        re.M,
    )
    for match in subject_re.finditer(text):
        code, printed_name, level, points_text = match.groups()
        if code in subjects:
            raise ValueError(f"Duplicate subject code {code} in {pdf_path.name}")
        expected_name = SUBJECT_CODES[code].casefold()
        if printed_name.strip().casefold() != expected_name:
            raise ValueError(
                f"Unexpected subject name for code {code} in {pdf_path.name}: {printed_name.strip()!r}"
            )
        points = int(points_text)
        if LEVEL_POINTS[level] != points:
            raise ValueError(
                f"Score/level mismatch in {pdf_path.name}: {code} has {level} and {points}"
            )
        subjects[code] = (level, points)

    expected_codes = set(SUBJECT_CODES)
    if set(subjects) != expected_codes:
        missing = sorted(expected_codes - set(subjects))
        extra = sorted(set(subjects) - expected_codes)
        raise ValueError(
            f"Incomplete subject results in {pdf_path.name}; missing={missing}, unexpected={extra}"
        )

    pathways_section = text.split("PATHWAYS", 1)
    if len(pathways_section) != 2:
        raise ValueError(f"Missing PATHWAYS section in {pdf_path.name}")
    pathway_values = re.findall(r"(?<!\d)(\d+\.\d{4})(?!\d)", pathways_section[1])
    if len(pathway_values) != 3:
        raise ValueError(
            f"Expected three pathway values in {pdf_path.name}, found {len(pathway_values)}"
        )

    levels = {SUBJECT_CODES[code]: subjects[code][0] for code in SUBJECT_CODES}
    points = {SUBJECT_CODES[code]: subjects[code][1] for code in SUBJECT_CODES}
    return Learner(
        assessment_number=assessment_match.group(1).upper(),
        name=" ".join(name_match.group(1).split()).upper(),
        gender=gender_match.group(1).upper(),
        levels=levels,
        points=points,
        pathways=tuple(pathway_values),  # preserve the four-decimal PDF text
        total=sum(points.values()),
    )


def collect_learners(input_dir: Path) -> list[Learner]:
    pdfs = sorted(input_dir.glob("*.pdf"), key=lambda path: path.name.casefold())
    if not pdfs:
        raise ValueError(f"No PDF result files found in {input_dir}")
    learners = [extract_learner(path) for path in pdfs]
    ids = [learner.assessment_number for learner in learners]
    if len(ids) != len(set(ids)):
        duplicates = sorted(
            number for number, count in Counter(ids).items() if count > 1
        )
        raise ValueError(f"Duplicate assessment numbers: {duplicates}")

    learners.sort(
        key=lambda learner: (-learner.total, learner.name, learner.assessment_number)
    )
    previous_total: int | None = None
    current_rank = 0
    for index, learner in enumerate(learners, start=1):
        if learner.total != previous_total:
            current_rank = index
            previous_total = learner.total
        learner.rank = current_rank
    return learners


def average_level(average_points: float) -> str:
    """Map an average to the nearest whole KNEC point level (half rounds up)."""
    rounded = math.floor(average_points + 0.5)
    rounded = min(8, max(1, rounded))
    return next(level for level, points in LEVEL_POINTS.items() if points == rounded)


def column_layout() -> tuple[list[str], dict[str, int], int, tuple[int, int, int]]:
    headers = ["Rank", "Assessment Number", "Full Name", "Gender"]
    subject_columns: dict[str, int] = {}
    col = 5
    for _, subject, _ in SUBJECTS:
        subject_columns[subject] = col
        headers.extend(["Points", "Performance Level"])
        col += 2
    total_col = col
    headers.append("Total Points")
    pathway_cols = (total_col + 1, total_col + 2, total_col + 3)
    headers.extend(label for _, label in PATHWAYS)
    return headers, subject_columns, total_col, pathway_cols


def learner_values(learner: Learner) -> list[object]:
    values: list[object] = [
        learner.rank,
        learner.assessment_number,
        learner.name,
        learner.gender,
    ]
    for _, subject, _ in SUBJECTS:
        values.extend([learner.points[subject], learner.levels[subject]])
    values.append(learner.total)
    values.extend(learner.pathways)
    return values


def build_summary(
    learners: list[Learner],
) -> tuple[list[list[object]], list[list[object]], list[list[object]]]:
    count = len(learners)
    tallies: list[list[object]] = []
    for level in LEVEL_ORDER:
        tallies.append(
            [
                level,
                *[
                    sum(learner.levels[name] == level for learner in learners)
                    for _, name, _ in SUBJECTS
                ],
            ]
        )
    for group, members in LEVEL_GROUPS.items():
        tallies.append(
            [
                f"TOTAL {group}'S",
                *[
                    sum(learner.levels[name] in members for learner in learners)
                    for _, name, _ in SUBJECTS
                ],
            ]
        )
    tallies.append(
        [
            "TOTAL LEARNERS",
            *[
                sum(1 for learner in learners if learner.levels[name] in LEVEL_POINTS)
                for _, name, _ in SUBJECTS
            ],
        ]
    )

    subject_summary: list[list[object]] = []
    for _, subject, _ in SUBJECTS:
        subject_sum = sum(learner.points[subject] for learner in learners)
        average_points = subject_sum / count
        subject_summary.append(
            [subject, subject_sum, average_points, average_level(average_points)]
        )

    all_points = sum(learner.total for learner in learners)
    average_total = all_points / count
    average_per_subject = average_total / len(SUBJECTS)
    class_summary = [
        ["Total Points", all_points],
        ["Average Total Points", average_total],
        ["Average Performance Level", average_level(average_per_subject)],
    ]
    return tallies, subject_summary, class_summary


def create_csv(
    path: Path,
    learners: list[Learner],
    tallies: list[list[object]],
    subject_summary: list[list[object]],
    class_summary: list[list[object]],
) -> None:
    headers, _, _, _ = column_layout()
    groups = [
        "LEARNER DETAILS",
        "",
        "",
        "",
        *[label for _, name, _ in SUBJECTS for label in (name.upper(), "")],
        "TOTAL POINTS",
        *[label for label, _ in PATHWAYS],
    ]
    rows: list[list[object]] = [groups, headers]
    rows.extend(learner_values(learner) for learner in learners)
    rows.extend(
        [
            [],
            ["PERFORMANCE LEVEL ANALYSIS"],
            ["Performance Level", *[name for _, name, _ in SUBJECTS]],
            *tallies,
            [],
            ["SUBJECT POINTS SUMMARY"],
            ["Subject", "Sum Points", "Average Points", "Average Performance Level"],
            *subject_summary,
            [],
            ["CLASS TOTAL POINTS SUMMARY"],
            ["Metric", "Value"],
            *class_summary,
            [],
            ["PERFORMANCE LEVEL POINTS"],
            ["Performance Level", "Points"],
            *[[level, points] for level, points in LEVEL_POINTS.items()],
        ]
    )
    path.parent.mkdir(parents=True, exist_ok=True)
    with path.open("w", newline="", encoding="utf-8-sig") as stream:
        writer = csv.writer(stream)
        writer.writerows(rows)


def create_workbook(
    path: Path,
    template_path: Path,
    learners: list[Learner],
    tallies: list[list[object]],
    subject_summary: list[list[object]],
    class_summary: list[list[object]],
) -> None:
    if not template_path.exists():
        raise ValueError(f"Excel template not found: {template_path}")
    workbook = load_workbook(template_path)
    sheet = workbook.active
    sheet.title = "KJSEA Analysis"
    if sheet.max_row:
        sheet.delete_rows(1, sheet.max_row)

    headers, subject_columns, total_col, pathway_cols = column_layout()
    last_col = pathway_cols[-1]
    last_letter = get_column_letter(last_col)
    detail_start, header_row = 3, 2
    detail_end = detail_start + len(learners) - 1

    sheet.merge_cells(start_row=1, start_column=1, end_row=1, end_column=4)
    sheet.cell(1, 1, "LEARNER DETAILS")
    for _, subject, _ in SUBJECTS:
        start_col = subject_columns[subject]
        sheet.merge_cells(
            start_row=1, start_column=start_col, end_row=1, end_column=start_col + 1
        )
        sheet.cell(1, start_col, subject.upper())
    sheet.merge_cells(
        start_row=1, start_column=total_col, end_row=2, end_column=total_col
    )
    sheet.cell(1, total_col, "TOTAL POINTS")
    sheet.merge_cells(
        start_row=1,
        start_column=pathway_cols[0],
        end_row=1,
        end_column=pathway_cols[-1],
    )
    sheet.cell(1, pathway_cols[0], "PATHWAY VALUES")

    fixed_headers = ["Rank", "Assessment Number", "Full Name", "Gender"]
    for col, value in enumerate(fixed_headers, 1):
        sheet.cell(header_row, col, value)
    for _, subject, _ in SUBJECTS:
        first = subject_columns[subject]
        sheet.cell(header_row, first, "Points")
        sheet.cell(header_row, first + 1, "Performance Level")
    for index, (label, _) in enumerate(PATHWAYS):
        sheet.cell(header_row, pathway_cols[index], label)

    for row_no, learner in enumerate(learners, start=detail_start):
        for col_no, value in enumerate(learner_values(learner), start=1):
            sheet.cell(row_no, col_no, value)

    blank_row = detail_end + 1
    tally_title_row = detail_end + 2
    tally_header_row = tally_title_row + 1
    tally_start = tally_header_row + 1
    tally_end = tally_start + len(tallies) - 1
    sheet.cell(tally_title_row, 1, "PERFORMANCE LEVEL ANALYSIS")
    sheet.cell(tally_header_row, 1, "Performance Level")
    for col, (_, subject, _) in enumerate(SUBJECTS, start=2):
        sheet.cell(tally_header_row, col, subject)
    for row_no, row in enumerate(tallies, start=tally_start):
        for col_no, value in enumerate(row, start=1):
            sheet.cell(row_no, col_no, value)

    subject_title_row = tally_end + 2
    subject_header_row = subject_title_row + 1
    subject_start = subject_header_row + 1
    sheet.cell(subject_title_row, 1, "SUBJECT POINTS SUMMARY")
    for col, value in enumerate(
        ["Subject", "Sum Points", "Average Points", "Average Performance Level"],
        start=1,
    ):
        sheet.cell(subject_header_row, col, value)
    for row_no, row in enumerate(subject_summary, start=subject_start):
        for col_no, value in enumerate(row, start=1):
            sheet.cell(row_no, col_no, value)

    class_title_row = subject_start + len(subject_summary) + 1
    class_header_row = class_title_row + 1
    sheet.cell(class_title_row, 1, "CLASS TOTAL POINTS SUMMARY")
    sheet.cell(class_header_row, 1, "Metric")
    sheet.cell(class_header_row, 2, "Value")
    for row_no, row in enumerate(class_summary, start=class_header_row + 1):
        sheet.cell(row_no, 1, row[0])
        sheet.cell(row_no, 2, row[1])

    points_title_row = class_header_row + len(class_summary) + 2
    points_header_row = points_title_row + 1
    points_start_row = points_header_row + 1
    sheet.cell(points_title_row, 1, "PERFORMANCE LEVEL POINTS")
    sheet.cell(points_header_row, 1, "Performance Level")
    sheet.cell(points_header_row, 2, "Points")
    for row_no, (level, points) in enumerate(
        LEVEL_POINTS.items(), start=points_start_row
    ):
        sheet.cell(row_no, 1, level)
        sheet.cell(row_no, 2, points)

    navy = "233B50"
    blue = "336B87"
    pale = "DCE6F1"
    light = "EAF0F6"
    white = "FFFFFF"
    ink = "233B50"
    thin_blue = Side(style="thin", color="B7C9D6")
    subtotal_fill = PatternFill("solid", fgColor="DCE6F1")
    for row in sheet.iter_rows(
        min_row=1,
        max_row=class_header_row + len(class_summary),
        min_col=1,
        max_col=last_col,
    ):
        for cell in row:
            cell.font = Font(name="Arial", size=10, color="1F2937")
            cell.alignment = Alignment(vertical="center")

    for cell in sheet[1][:last_col]:
        cell.fill = PatternFill("solid", fgColor=navy)
        cell.font = Font(name="Arial", size=10, bold=True, color=white)
        cell.alignment = Alignment(
            horizontal="center", vertical="center", wrap_text=True
        )
    for cell in sheet[2][:last_col]:
        cell.fill = PatternFill("solid", fgColor=blue)
        cell.font = Font(name="Arial", size=9, bold=True, color=white)
        cell.alignment = Alignment(
            horizontal="center", vertical="center", wrap_text=True
        )
    for row_no in range(detail_start, detail_end + 1):
        for col_no in range(1, last_col + 1):
            cell = sheet.cell(row_no, col_no)
            if row_no % 2 == 0:
                cell.fill = PatternFill("solid", fgColor="F6F9FC")
            cell.border = Border(bottom=Side(style="hair", color="D9E2EA"))
        for col_no in range(5, total_col + 1):
            sheet.cell(row_no, col_no).alignment = Alignment(
                horizontal="center", vertical="center"
            )
        sheet.cell(row_no, 1).alignment = Alignment(
            horizontal="center", vertical="center"
        )
        sheet.cell(row_no, 2).alignment = Alignment(
            horizontal="center", vertical="center"
        )
        sheet.cell(row_no, 4).alignment = Alignment(
            horizontal="center", vertical="center"
        )
        for col_no in range(total_col + 1, last_col + 1):
            sheet.cell(row_no, col_no).alignment = Alignment(
                horizontal="center", vertical="center"
            )
    for col in range(1, last_col + 1):
        sheet.cell(detail_end, col).border = Border(
            bottom=Side(style="medium", color=navy)
        )

    for title_row in (
        tally_title_row,
        subject_title_row,
        class_title_row,
        points_title_row,
    ):
        for cell in sheet[title_row][
            : max(10, last_col if title_row == tally_title_row else 4)
        ]:
            cell.fill = PatternFill("solid", fgColor=navy)
        sheet.cell(title_row, 1).font = Font(
            name="Arial", size=10, bold=True, color=white
        )
        sheet.cell(title_row, 1).alignment = Alignment(vertical="center")
    for header in (
        tally_header_row,
        subject_header_row,
        class_header_row,
        points_header_row,
    ):
        width = (
            10
            if header == tally_header_row
            else (4 if header == subject_header_row else 2)
        )
        for cell in sheet[header][:width]:
            cell.fill = PatternFill("solid", fgColor=blue)
            cell.font = Font(name="Arial", size=9, bold=True, color=white)
            cell.alignment = Alignment(
                horizontal="center", vertical="center", wrap_text=True
            )
            cell.border = Border(bottom=thin_blue)

    for row_no in range(tally_start, tally_end + 1):
        label = sheet.cell(row_no, 1).value
        if str(label).startswith("TOTAL "):
            for cell in sheet[row_no][:10]:
                cell.fill = subtotal_fill
                cell.font = Font(name="Arial", size=10, bold=True, color=ink)
    for row_no in range(subject_start, subject_start + len(subject_summary)):
        sheet.cell(row_no, 3).number_format = "0.00"
        for cell in sheet[row_no][:4]:
            cell.border = Border(bottom=Side(style="hair", color="D9E2EA"))
    for row_no in range(
        class_header_row + 1, class_header_row + 1 + len(class_summary)
    ):
        sheet.cell(row_no, 2).number_format = (
            "0.00" if row_no == class_header_row + 2 else "0.00"
        )
        sheet.cell(row_no, 2).alignment = Alignment(
            horizontal="right", vertical="center"
        )
        sheet.cell(row_no, 1).font = Font(
            name="Arial", size=10, bold=row_no == class_header_row + 1, color=ink
        )

    widths = {1: 8, 2: 20, 3: 30, 4: 9}
    for subject_index, (_, subject, _) in enumerate(SUBJECTS):
        col = subject_columns[subject]
        widths[col] = 10
        widths[col + 1] = 15
    widths[total_col] = 13
    widths[pathway_cols[0]] = 17
    widths[pathway_cols[1]] = 19
    widths[pathway_cols[2]] = 12
    for col_no, width in widths.items():
        sheet.column_dimensions[get_column_letter(col_no)].width = width
    for row_no in range(1, points_start_row + len(LEVEL_POINTS) - 1 + 1):
        sheet.row_dimensions[row_no].height = 18
    sheet.row_dimensions[1].height = 30
    sheet.row_dimensions[2].height = 30
    sheet.row_dimensions[blank_row].height = 7
    sheet.freeze_panes = "E3"
    sheet.auto_filter.ref = f"A2:{last_letter}{detail_end}"
    sheet.sheet_view.showGridLines = False
    sheet.sheet_properties.pageSetUpPr.fitToPage = True
    sheet.page_setup.orientation = "landscape"
    sheet.page_setup.fitToWidth = 1
    sheet.page_setup.fitToHeight = 0
    sheet.print_title_rows = "1:2"
    sheet.sheet_properties.tabColor = navy
    workbook.calculation.fullCalcOnLoad = True
    workbook.calculation.forceFullCalc = True
    workbook.calculation.calcMode = "auto"
    path.parent.mkdir(parents=True, exist_ok=True)
    workbook.save(path)


def verify_outputs(
    learners: list[Learner],
    tallies: list[list[object]],
    subject_summary: list[list[object]],
    class_summary: list[list[object]],
) -> None:
    count = len(learners)
    if any(
        sum(row[index] for row in tallies if row[0] in LEVEL_ORDER) != count
        for index in range(1, len(SUBJECTS) + 1)
    ):
        raise ValueError(
            "At least one subject's performance-level counts do not add up to the learner count"
        )
    if sum(learner.total for learner in learners) != sum(
        sum(learner.points.values()) for learner in learners
    ):
        raise ValueError("Class total points do not reconcile to subject points")
    if [learner.total for learner in learners] != sorted(
        (learner.total for learner in learners), reverse=True
    ):
        raise ValueError("Learners are not sorted by descending total points")
    if sum(row[1] for row in subject_summary) != class_summary[0][1]:
        raise ValueError("Subject point sums do not reconcile to the class total")


def main() -> int:
    parser = argparse.ArgumentParser(
        description="Analyze KJSEA result PDFs and create a ranked workbook and CSV."
    )
    parser.add_argument(
        "--input-dir",
        type=Path,
        default=Path(__file__).resolve().parent.parent,
        help="Folder containing learner PDFs and the supplied templates.",
    )
    parser.add_argument(
        "--output-dir",
        type=Path,
        default=None,
        help="Output folder (default: INPUT_DIR/results).",
    )
    parser.add_argument(
        "--template-xlsx",
        type=Path,
        default=None,
        help="Excel template path (default: LEANERS KJSEA.xlsx in input folder).",
    )
    args = parser.parse_args()

    input_dir = args.input_dir.resolve()
    output_dir = (args.output_dir or input_dir / "results").resolve()
    template = (args.template_xlsx or input_dir / "LEANERS KJSEA.xlsx").resolve()
    try:
        learners = collect_learners(input_dir)
        tallies, subject_summary, class_summary = build_summary(learners)
        verify_outputs(learners, tallies, subject_summary, class_summary)
        create_workbook(
            output_dir / "KJSEA_Analysis.xlsx",
            template,
            learners,
            tallies,
            subject_summary,
            class_summary,
        )
        create_csv(
            output_dir / "KJSEA_Analysis.csv",
            learners,
            tallies,
            subject_summary,
            class_summary,
        )
    except Exception as exc:
        print(f"ERROR: {exc}", file=sys.stderr)
        return 1

    print(f"Analyzed {len(learners)} learners.")
    print(f"Total class points: {class_summary[0][1]}")
    print(f"Average total points: {class_summary[1][1]:.2f}")
    print(f"Average performance level: {class_summary[2][1]}")
    print(f"Workbook: {output_dir / 'KJSEA_Analysis.xlsx'}")
    print(f"CSV: {output_dir / 'KJSEA_Analysis.csv'}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
