import argparse
import re
import sys
from pathlib import Path
from typing import Iterable, Optional

import pandas as pd
from openpyxl import Workbook
from openpyxl.formatting.rule import CellIsRule, FormulaRule
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter


NAVY = "1F3864"
SLATE = "2F5597"
ZEBRA = "F5F7FA"
BORDER = "D0D7DE"
GREEN = "C6EFCE"
RED = "FFC7CE"

ID_HEADERS = ("employee code hr", "employee id", "employee_code_hr")
NUMERIC_INVALID = {"", "-", "n/a", "na", "null", "none", "#n/a", "nan"}


def normalize_id(value):
    if value is None or pd.isna(value):
        return ""
    text = str(value).strip().upper()
    return re.sub(r"\s+", "", text)


def key(value):
    return re.sub(r"[^a-z0-9]", "", str(value).strip().lower())


def clean_numeric(value):
    if value is None or pd.isna(value):
        return None
    if isinstance(value, str) and value.strip().lower() in NUMERIC_INVALID:
        return None
    try:
        text = str(value).strip().replace(",", ".")
        number = float(text)
        return None if pd.isna(number) else number
    except (TypeError, ValueError):
        return None


def find_column(columns: Iterable[str], candidates: Iterable[str]) -> Optional[str]:
    candidates_key = {key(item) for item in candidates}
    for column in columns:
        if key(column) in candidates_key:
            return column
    return None


def find_id_column(columns: Iterable[str]) -> Optional[str]:
    for column in columns:
        column_key = key(column)
        if column_key in {key(item) for item in ID_HEADERS}:
            return column
    return None


def read_excel(path: Path, sheet_name, header=0):
    frame = pd.read_excel(path, sheet_name=sheet_name, header=header)
    frame.columns = [str(column).strip() for column in frame.columns]
    return frame


def get_duplicate_ids(frame: pd.DataFrame, id_column: str, source: str):
    rows = []
    counts = frame.loc[frame[id_column].notna(), id_column].value_counts()
    duplicate_ids = counts[counts > 1].index.tolist()
    for employee_id in duplicate_ids:
        normalized = normalize_id(employee_id)
        if normalized:
            matching = frame[frame[id_column].map(normalize_id) == normalized]
            for _, row in matching.iterrows():
                rows.append({
                    "Jenis Selisih": f"Duplikat ID - {source}",
                    "Employee Code HR": normalized,
                    "Nama": row.get("Nama", ""),
                    "Sumber": source,
                    "Keterangan": f"Jumlah baris: {len(matching)}",
                })
    return duplicate_ids, rows


def add_value(row, column_name, candidates):
    column = find_column(row.index, candidates)
    return row[column] if column else None


def build_sheet(workbook: Workbook, title: str, headers, rows):
    sheet = workbook.active if workbook.sheetnames == ["Sheet"] and title == "Summary" else workbook.create_sheet(title)
    sheet.title = title
    sheet.append(list(headers))
    for row in rows:
        sheet.append(list(row))
    return sheet


def style_sheet(sheet, header_rows=(1,), freeze="A2", filter_ref=None):
    sheet.freeze_panes = freeze
    if filter_ref:
        sheet.auto_filter.ref = filter_ref
    for row_number in header_rows:
        for cell in sheet[row_number]:
            cell.fill = PatternFill("solid", fgColor=NAVY)
            cell.font = Font(bold=True, color="FFFFFF")
            cell.alignment = Alignment(wrap_text=True, vertical="center")
    sheet.row_dimensions[1].height = 30
    thin = Side(style="thin", color=BORDER)
    border = Border(left=thin, right=thin, top=thin, bottom=thin)
    for row in sheet.iter_rows(min_row=1, max_row=sheet.max_row, max_col=sheet.max_column):
        for cell in row:
            cell.border = border
            cell.alignment = Alignment(vertical="top", wrap_text=cell.row == 1)
            if cell.row > 1 and cell.row % 2 == 0:
                cell.fill = PatternFill("solid", fgColor=ZEBRA)
    for column_cells in sheet.columns:
        width = 12
        for cell in column_cells:
            if cell.value is not None:
                width = min(45, max(width, len(str(cell.value)) + 2))
        sheet.column_dimensions[get_column_letter(column_cells[0].column)].width = width


def first_existing_file(directory: Path, patterns):
    for pattern in patterns:
        matches = sorted(directory.glob(pattern), key=lambda path: path.name.lower())
        if matches:
            return matches[0]
    return None


def process(hr_path: Path, ts_path: Path, output_path: Path, month: str):
    hr = read_excel(hr_path, "Data Karyawan")
    hr_id = find_id_column(hr.columns)
    if hr_id is None:
        raise ValueError("Kolom Employee Code HR/Employee ID tidak ditemukan pada sheet Data Karyawan")

    hr = hr.copy()
    hr["_id"] = hr[hr_id].map(normalize_id)
    hr = hr[hr["_id"] != ""].copy()

    ts_frames = {}
    xls = pd.ExcelFile(ts_path)
    sheet_names = xls.sheet_names
    monthly_sheet = next((s for s in sheet_names if "50" in s and "monthly" in s.lower()), None)
    sst_sheet = next((s for s in sheet_names if "40" in s and "sst" in s.lower()), None)
    gkm_sheet = next((s for s in sheet_names if "10" in s and ("gkm" in s.lower() or "sign" in s.lower())), None)
    if not all((monthly_sheet, sst_sheet, gkm_sheet)):
        raise ValueError("Sheet TS harus memuat 50 Monthly, 40 SST, dan 10 SIGN RATE GKM")

    for output_name, sheet_name, header in (
        ("monthly", monthly_sheet, 0),
        ("sst", sst_sheet, 3),
        ("gkm", gkm_sheet, 0),
    ):
        frame = read_excel(ts_path, sheet_name, header)
        ts_id = find_id_column(frame.columns)
        if ts_id is None:
            raise ValueError(f"Kolom Employee Code HR/Employee ID tidak ditemukan pada sheet {sheet_name}")
        frame["_id"] = frame[ts_id].map(normalize_id)
        ts_frames[output_name] = frame[frame["_id"] != ""].copy()

    hr_dup_ids, hr_dup_rows = get_duplicate_ids(hr, "_id", "HR")
    ts_dup_ids = set()
    ts_dup_rows = []
    for source, frame in ts_frames.items():
        ids, rows = get_duplicate_ids(frame, "_id", f"TS {source.upper()}")
        ts_dup_ids.update(normalize_id(item) for item in ids)
        ts_dup_rows.extend(rows)

    monthly = ts_frames["monthly"]
    sst = ts_frames["sst"]
    gkm = ts_frames["gkm"]

    def get_unique_value(frame, employee_id, candidates):
        if not employee_id:
            return None
        subset = frame[frame["_id"] == employee_id]
        if subset.empty:
            return None
        if len(subset) > 1:
            return None
        row = subset.iloc[0]
        column = find_column(row.index, candidates)
        return row[column] if column else None

    headers = [
        "Employee Code HR", "Nama", "Service center code", "Wilayah", "Zona New",
        "Wilayah New", "Nama Cabang Standar", "Jobdesk", "TS 50 Monthly",
        "TS 40 SST", "TS 10 GKM", "NPS", "Penilaian Kinerja",
        "Bonus Efisiensi", "Bonus Penilaian Kinerja", "Double Job?",
        "Tambahan 10%", "Total Nilai TS", "Status Match",
        "Gatekeeper Cabang", "Bonus KPI",
    ]

    master_rows = []
    unmatched_hr = []
    unmatched_ts = []
    ts_all_ids = set(monthly["_id"]) | set(sst["_id"]) | set(gkm["_id"])
    hr_all_ids = set(hr["_id"])

    branch_counts = hr.groupby(
        hr.apply(
            lambda row: normalize_id(str(add_value(row, "SC", ("Service center code", "SC Code", "Kode Cabang")) or "")),
            axis=1,
        )
    ).size().to_dict()

    for employee_id in sorted(hr["_id"].unique()):
        subset = hr[hr["_id"] == employee_id]
        row = subset.iloc[0]
        duplicate_hr = len(subset) > 1

        name = add_value(row, "Nama", ("Nama", "Nama Karyawan", "Nama Lengkap"))
        sc_code = add_value(row, "SC", ("Service center code", "SC Code", "Kode Cabang"))
        wilayah = add_value(row, "Wilayah", ("Wilayah",))
        zona = add_value(row, "Zona", ("Zona New", "Zona"))
        wilayah_new = add_value(row, "Wilayah New", ("Wilayah New",))
        branch_name = add_value(row, "Nama Cabang", ("Nama Cabang Standar", "Nama Cabang", "Cabang"))
        jobdesk = add_value(row, "Jobdesk", ("Jobdesk", "Posisi", "Jabatan"))
        nps = clean_numeric(add_value(row, "NPS", ("NPS", "NPS %")))
        performance = clean_numeric(add_value(row, "Penilaian", ("Penilaian Kinerja", "Penilaian")))
        efficiency_bonus = clean_numeric(add_value(row, "Bonus Efisiensi", ("Bonus Efisiensi",)))
        performance_bonus = clean_numeric(add_value(row, "Bonus Penilaian", ("Bonus Penilaian Kinerja",)))

        monthly_value = get_unique_value(monthly, employee_id, ("50 Monthly", "Monthly", "Nilai"))
        sst_value = get_unique_value(sst, employee_id, ("40 SST", "SST", "Nilai"))
        gkm_value = get_unique_value(gkm, employee_id, ("10 SIGN RATE GKM", "10 GKM", "GKM", "Sign Rate"))

        is_monthly_present = employee_id in set(monthly["_id"])
        is_sst_present = employee_id in set(sst["_id"])
        is_gkm_present = employee_id in set(gkm["_id"])
        matched = is_monthly_present and is_sst_present and is_gkm_present
        duplicate_ts = employee_id in ts_dup_ids
        status = "Match" if matched and not duplicate_hr and not duplicate_ts else (
            "Duplikat ID" if duplicate_hr or duplicate_ts else "Belum Ada di TS"
        )

        double_job = "Ya" if isinstance(jobdesk, str) and "," in jobdesk else "Tidak"
        branch_employee_count = branch_counts.get(normalize_id(sc_code or ""), 0)
        additional_multiplier = (
            1.1
            if double_job == "Ya"
            and "leader" not in str(jobdesk).lower()
            and branch_employee_count <= 3
            else 1.0
        )

        values = [
            employee_id, name, sc_code, wilayah, zona, wilayah_new, branch_name,
            jobdesk, clean_numeric(monthly_value), clean_numeric(sst_value),
            clean_numeric(gkm_value), nps, performance, efficiency_bonus,
            performance_bonus, double_job, additional_multiplier, None, status,
            None, None,
        ]
        master_rows.append(values)

        if status != "Match":
            unmatched_hr.append({
                "Jenis Selisih": "HR Tidak Lengkap di TS" if employee_id in hr_all_ids and status != "Duplikat ID" else status,
                "Employee Code HR": employee_id,
                "Nama": name,
                "Sumber": "HR",
                "Keterangan": "Tidak ada/duplikat pada satu atau lebih sheet TS",
            })

    for employee_id in sorted(ts_all_ids - hr_all_ids):
        unmatched_ts.append({
            "Jenis Selisih": "TS Tidak Ada di HR",
            "Employee Code HR": normalize_id(employee_id),
            "Nama": "",
            "Sumber": "TS",
            "Keterangan": "ID TS tidak ditemukan pada Data Karyawan",
        })

    output_path.parent.mkdir(parents=True, exist_ok=True)
    workbook = Workbook()
    summary = workbook.active
    summary.title = "Summary"
    total_hr = len(hr)
    match_count = sum(1 for row in master_rows if row[18] == "Match")
    difference_count = len(unmatched_hr) + len(unmatched_ts) + len(hr_dup_rows) + len(ts_dup_rows)
    duplicate_list = sorted(set(normalize_id(item) for item in hr_dup_ids) | ts_dup_ids)

    summary.append(["Metrik", "Nilai"])
    summary.append(["Periode", month])
    summary.append(["Total HR", '=COUNTA(\'Master HR & TS\'!A:A)-1'])
    summary.append(["Jumlah Match", '=COUNTIF(\'Master HR & TS\'!S:S,"Match")'])
    summary.append(["Jumlah Selisih", '=COUNTA(\'Selisih Data\'!A:A)-1'])
    summary.append(["Jumlah ID Duplikat", len(duplicate_list)])
    summary.append(["Daftar ID Duplikat", ", ".join(duplicate_list) if duplicate_list else "-"])
    summary.append(["Generated", pd.Timestamp.now().strftime("%Y-%m-%d %H:%M:%S")])

    master = build_sheet(workbook, "Master HR & TS", headers, [])
    for row in master_rows:
        master.append(row)

    for excel_row in range(2, master.max_row + 1):
        # I=50, J=40, K=10; total is R.
        master.cell(excel_row, 18).value = (
            f'=IF(COUNT(I{excel_row}:K{excel_row})=0,"",'
            f'SUM(I{excel_row}:K{excel_row}))'
        )
        master.cell(excel_row, 20).value = (
            f'=IF(AND(L{excel_row}>=97,M{excel_row}>=85),"Lulus","Tidak Lulus")'
        )
        master.cell(excel_row, 21).value = (
            f'=IF(T{excel_row}="Lulus",(N{excel_row}*80%)+(O{excel_row}*20%),0)'
        )

    difference_headers = ["Jenis Selisih", "Employee Code HR", "Nama", "Sumber", "Keterangan"]
    difference_rows = hr_dup_rows + ts_dup_rows + unmatched_hr + unmatched_ts
    differences = build_sheet(workbook, "Selisih Data", difference_headers, [
        [row["Jenis Selisih"], row["Employee Code HR"], row["Nama"], row["Sumber"], row["Keterangan"]]
        for row in difference_rows
    ])

    style_sheet(summary, freeze="A2", filter_ref=f"A1:B{summary.max_row}")
    style_sheet(master, freeze="A2", filter_ref=f"A1:U{master.max_row}")
    style_sheet(difference_headers and differences, freeze="A2", filter_ref=f"A1:E{differences.max_row}")

    status_col = "S"
    master.conditional_formatting.add(
        f"{status_col}2:{status_col}{master.max_row}",
        FormulaRule(formula=[f'{status_col}2="Match"'], fill=PatternFill("solid", fgColor=GREEN)),
    )
    master.conditional_formatting.add(
        f"{status_col}2:{status_col}{master.max_row}",
        FormulaRule(formula=[f'{status_col}2="Belum Ada di TS"'], fill=PatternFill("solid", fgColor=RED)),
    )
    master.conditional_formatting.add(
        f"R2:R{master.max_row}",
        CellIsRule(
            operator="lessThan", formula=["50"], fill=PatternFill("solid", fgColor=RED)
        ),
    )

    workbook.save(output_path)

    print("=== Ringkasan KPI V8.6 ===")
    print(f"Total HR: {total_hr}")
    print(f"Jumlah Match: {match_count}")
    print(f"Jumlah Selisih: {difference_count}")
    print("Daftar ID Duplikat:")
    if duplicate_list:
        for employee_id in duplicate_list:
            print(f"- {employee_id}")
    else:
        print("- Tidak ada")
    print(f"Output: {output_path}")


def infer_month(hr_path: Path):
    match = re.search(r"(20\d{2}[._-]?\d{2})", hr_path.name)
    if match:
        return match.group(1).replace("_", "-").replace(".", "-")
    return "Periode Berjalan"


def parse_args():
    parser = argparse.ArgumentParser(description="Automasi penggabungan KPI V8.6")
    parser.add_argument("--month", help="Nama periode, contoh 2026-01")
    parser.add_argument("--hr", type=Path, help="Path file Data Karyawan")
    parser.add_argument("--ts", type=Path, help="Path file KPI TS")
    parser.add_argument("--output", type=Path, help="Path file Excel hasil")
    return parser.parse_args()


def main():
    args = parse_args()
    root = Path(__file__).resolve().parents[1]
    raw_dir = root / "data_raw"
    output_dir = root / "output"

    hr_path = args.hr or first_existing_file(raw_dir, ("Data Karyawan*.xlsx", "*Karyawan*.xlsx"))
    ts_path = args.ts or first_existing_file(raw_dir, ("KPI TS*.xlsx", "*TS*.xlsx"))
    if hr_path and not hr_path.is_absolute():
        hr_path = root / hr_path
    if ts_path and not ts_path.is_absolute():
        ts_path = root / ts_path

    if hr_path is None or ts_path is None:
        print("Error: File input tidak ditemukan di data_raw/")
        if hr_path is None:
            print("- Cari file dengan pola: Data Karyawan*.xlsx")
        if ts_path is None:
            print("- Cari file dengan pola: KPI TS*.xlsx")
        sys.exit(1)

    month = args.month or infer_month(hr_path)
    output_path = args.output or output_dir / f"Master_HR_TS_KPI_V8.6_{month}.xlsx"
    if not output_path.is_absolute():
        output_path = root / output_path

    try:
        process(hr_path, ts_path, output_path, month)
    except Exception as exc:
        print(f"Error: {exc}", file=sys.stderr)
        sys.exit(1)


if __name__ == "__main__":
    main()
