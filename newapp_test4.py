"""Weekly Update Report Tool — notebook v5 Streamlit adaptation.
Run locally: python -m streamlit run newapp.py

UPDATED V5 change map (search for "UPDATED V5"):
1. Four uploads: Students, Adults, full-year All, Program Schedule with Attendance Counts.
2. Editable exclusive cutoff date and optional per-site allowed grade ranges.
3. Program-row attendance rule, duplicate-name review, and full-year schedule source.
4. ID normalization, EBOCES rules, grade validation, and grant-specific sorting.
5. Arial Narrow 10, summary colors, site highlights, and bold Total rows.

The notebook is unchanged. No uploads are written to disk by this app.
"""
import hashlib
import io
import re
import unicodedata
from copy import copy
from datetime import date, datetime, time
from numbers import Real

import numpy as np
import pandas as pd
from openpyxl import load_workbook
from openpyxl.styles import PatternFill

def read_table(workbook_bytes, sheet_name, required):
    """Detect a report header by labels, including header-only reports."""
    raw = pd.read_excel(io.BytesIO(workbook_bytes), sheet_name=sheet_name, header=None)
    text = raw.apply(lambda col: col.astype("string").str.strip())
    matches = pd.Series(True, index=raw.index)
    for label in required:
        matches &= text.eq(label).any(axis=1)
    if not matches.any():
        raise ValueError(f"Cannot find headers {required} in '{sheet_name}'.")
    header_row = matches[matches].index[0]
    headers = raw.iloc[header_row].map(lambda v: v.strip() if isinstance(v, str) else v)
    df = raw.iloc[header_row + 1:].copy()
    df.columns = headers
    df.columns.name = None
    df = df.loc[:, df.columns.notna() & (df.columns != "")]
    if df.columns.duplicated().any():
        raise ValueError(f"Duplicate headers in '{sheet_name}'.")
    return df.reset_index(drop=True)

def get_site_master(students_bytes):
    hours = read_table(students_bytes, 'Participant Attendance Hours', ['Site', 'Institution'])
    sites = hours['Site'].astype('string').str.strip()
    valid = sites.notna() & sites.ne('') & ~sites.str.lower().isin(['nan', 'total', 'subtotal'])
    result = sites.loc[valid].drop_duplicates().rename('Site').to_frame().reset_index(drop=True)
    if result.empty:
        raise ValueError('No sites found in student Participant Attendance Hours.')
    return result

def clean_session_rows(df, site_master, report_name):
    """Normalize merge keys and check grant sites without editing uploads."""
    for col in ["Site", "Activity", "Session"]:
        df[col] = df[col].astype("string").str.strip()
    df = df.loc[
        df["Site"].notna() & df["Site"].ne("")
        & ~df["Site"].str.lower().isin(["total", "subtotal", "average"])
    ].copy()
    unexpected = set(df["Site"]) - set(site_master["Site"])
    if unexpected:
        raise ValueError(f"Sites missing from master list in {report_name}: {unexpected}")
    return df.reset_index(drop=True)

def clean_sheet_name(name):
    name = str(name).strip()
    for character in [':', '/', '\\', '?', '*', '[', ']']:
        name = name.replace(character, '')
    return name.strip("'")[:31] or 'Sheet'

# UPDATED V5: shared input helpers for the interface and report pipeline.
def clean_text(series):
    return series.astype("string").str.strip()

def is_missing(series):
    text = clean_text(series)

    return (
        text.isna()
        | text.str.lower().isin(
            ["", "not entered", "nan", "none"]
        )
    )

def normalize_id(value):
    if pd.isna(value):
        return pd.NA

    # Normalize characters such as full-width digits.
    text = unicodedata.normalize(
        "NFKC",
        str(value),
    ).strip()

    # Remove Excel's decimal suffix before removing punctuation.
    # Example: 123456.0 becomes 123456.
    if re.fullmatch(r"[0-9]+\.0+", text):
        text = text.split(".")[0]

    # Remove punctuation, symbols, spaces, and invisible formatting.
    # Keep letters so incorrectly entered IDs remain invalid.
    return "".join(
        char
        for char in text
        if not (
            char.isspace()
            or unicodedata.category(char)[0] in ("P", "S")
            or unicodedata.category(char) == "Cf"
        )
    )

def grade_to_number(value):
    """Group grades into Pre-K, KG, grades 1–12, or above 12."""
    if pd.isna(value):
        return pd.NA

    text = str(value).strip().upper()

    # Treat all levels below kindergarten as Pre-K.
    if text in {
        "IT",
        "PR",
        "PK",
        "TK",
        "PREK",
        "PRE-K",
        "PRE-KINDERGARTEN",
    }:
        return -1

    if text in {"KG", "K", "KINDERGARTEN"}:
        return 0

    # PS means Postsecondary.
    if text == "PS":
        return 13

    # UG and AE are handled separately below.
    if text in {"UG", "AE"}:
        return pd.NA

    # Handles values such as 1, "01", and "1.0".
    number = pd.to_numeric(text, errors="coerce")

    if pd.notna(number) and number % 1 == 0:
        if 0 <= number <= 12:
            return int(number)

        if number > 12:
            return 13

    return pd.NA

def clean_session_time(value):
    """Remove the artificial date and retain a consistent time value."""
    if pd.isna(value):
        return pd.NA

    if isinstance(value, time):
        return value.strftime("%H:%M:%S")

    # Handle Excel time values stored as fractions of a day
    if isinstance(value, Real):
        if 0 <= value < 1:
            seconds = int(round(float(value) * 86400)) % 86400
            return (
                f"{seconds // 3600:02d}:"
                f"{seconds % 3600 // 60:02d}:"
                f"{seconds % 60:02d}"
            )
        raise ValueError(f"Unexpected numeric session time: {value}")

    text = str(value).strip()

    if text.lower() in ["", "nan", "none", "not entered", "-"]:
        return pd.NA

    parsed = pd.to_datetime(text, errors="coerce")

    if pd.isna(parsed):
        raise ValueError(f"Cannot read session time: {value}")

    return parsed.strftime("%H:%M:%S")

def load_demographics(students_bytes):
    frame = read_table(students_bytes, "Participant Demographics", ["Site", "Date Of Birth", "Grade Level"])
    required = ["Institution", "Site", "Last Name", "First Name", "ParticipantID",
                "State ParticipantID", "Date Of Birth", "Grade Level", "Gender"]
    missing = [name for name in required if name not in frame.columns]
    if missing:
        raise ValueError(f"Missing demographics columns: {missing}")
    identity = frame[["Last Name", "First Name", "ParticipantID"]].apply(
        lambda col: clean_text(col).fillna("").ne("")
    ).any(axis=1)
    return frame.loc[identity].reset_index(drop=True)


def get_institution(students_bytes, demographics):
    # Keep a display label; report rules compare normalized names separately.
    values = clean_text(demographics["Institution"])
    if demographics.empty:
        hours = read_table(students_bytes, "Participant Attendance Hours", ["Site", "Institution"])
        values = clean_text(hours["Institution"])
    labels = values.loc[~is_missing(values)].str.replace(r"\s+", " ", regex=True)
    normalized = labels.str.casefold().drop_duplicates()
    if len(normalized) > 1:
        raise ValueError("The Students workbook contains multiple institutions; process one grant at a time.")
    if labels.empty:
        raise ValueError("Cannot determine the institution from the Students workbook.")
    return str(labels.iloc[0])


def grade_label(value):
    if pd.isna(value):
        return "-"
    value = int(value)
    return {-1: "Pre-K", 0: "KG", 13: "Above grade 12"}.get(value, str(value))


def get_grade_profile(demographics, sites):
    """Observed values are suggestions, not enabled validation rules."""
    profile = {}
    for site in sites:
        grades = demographics.loc[clean_text(demographics["Site"]).eq(site), "Grade Level"]
        numbers = grades.map(grade_to_number).astype("Int64")
        valid_bounds = numbers.loc[numbers.between(-1, 12).fillna(False)].dropna()
        observed = numbers.dropna()
        observed_text = (
            f"{grade_label(observed.min())}–{grade_label(observed.max())}"
            if not observed.empty else "No comparable grades recorded"
        )
        raw = clean_text(grades)
        labels = raw.loc[~is_missing(raw)].drop_duplicates().tolist()
        profile[site] = {
            "observed": observed_text,
            "labels": ", ".join(str(value) for value in labels) or "None",
            "minimum": grade_label(valid_bounds.min()) if not valid_bounds.empty else "Pre-K",
            "maximum": grade_label(valid_bounds.max()) if not valid_bounds.empty else "12",
        }
    return profile


def validate_unique(frame, keys, description):
    duplicates = frame.duplicated(keys, keep=False)
    if duplicates.any():
        examples = frame.loc[duplicates, keys].head(5).astype(str).agg(" / ".join, axis=1)
        raise ValueError(f"Conflicting duplicate sessions in {description}: {'; '.join(examples)}")

# UPDATED V5: notebook cell 38 formatting, including explicit cutoff-column arguments.
def apply_missing_highlights(
    output_filename,
    total_missing_rows,
    flag_cols,
    young_dob_rows,
    staff_missing_rows=None,
    staff_flag_cols=None,
    site_tables=None,
    *,
    cutoff_missing_col=None,
    cutoff_pct_col=None,
):
    red_fill = PatternFill(
        fill_type="solid",
        fgColor="FF9999",
    )

    blue_fill = PatternFill(
        fill_type="solid",
        fgColor="9999FF",
    )

    wb = load_workbook(output_filename)

    # 1. Apply Arial Narrow, size 10, to every worksheet.
    # Preserve existing font colors, bold, italics, etc.
    # Highlight manual-review messages wherever they appear.
    for ws in wb.worksheets:
        for row in ws.iter_rows():
            for cell in row:
                font = copy(cell.font)
                font.name = "Arial Narrow"
                font.sz = 10
                font.scheme = None
                cell.font = font

                text = (
                    ""
                    if cell.value is None
                    else str(cell.value).strip()
                )

                if (
                    text.startswith("Check AS21")
                    or text == "NA due to duplicated session names"
                ):
                    cell.fill = red_fill

    # 2. Red font for nonzero missing-information summary counts.
    # No cell fill is added to these summary values.
    summary_columns_by_sheet = {
        "Missing Student Summary": [
            "DOB_missing",
            "ParticipantID_missing",
            "Grade Level_missing",
            "Gender_missing",
        ],
        "Missing Staff Summary": [
            "Staff Type",
            "Employment Type",
            "Funded by 21st CCLC",
        ],
    }

    for sheet_name, column_names in summary_columns_by_sheet.items():
        ws = wb[sheet_name]

        headers = {
            cell.value: cell.column
            for cell in ws[1]
        }

        for column_name in column_names:
            if column_name not in headers:
                continue

            col_idx = headers[column_name]

            for row_idx in range(2, ws.max_row + 1):
                cell = ws.cell(row_idx, col_idx)

                try:
                    number = float(cell.value)
                    nonzero = (
                        number == number
                        and number != 0
                    )
                except (TypeError, ValueError):
                    nonzero = False

                if nonzero:
                    font = copy(cell.font)
                    font.color = "FF0000"
                    cell.font = font

    # 3. Student required-information pull-outs.
    flag_to_original = {
        flag: flag.removesuffix("_missing")
        for flag in flag_cols
        if flag.endswith("_missing")
        and flag != "State ParticipantID_missing"
    }

    for site, group in total_missing_rows.groupby("Site"):
        ws = wb[
            clean_sheet_name("Missing - " + str(site))
        ]

        headers = {
            cell.value: cell.column
            for cell in ws[1]
        }

        for row_idx, (_, record) in enumerate(
            group.iterrows(),
            start=2,
        ):
            for flag_col, original_col in flag_to_original.items():
                if (
                    original_col in headers
                    and record.get(flag_col, 0) == 1
                ):
                    ws.cell(
                        row_idx,
                        headers[original_col],
                    ).fill = red_fill

    # 4. Staff required-information pull-out.
    if (
        staff_missing_rows is not None
        and staff_flag_cols is not None
    ):
        ws = wb["Pull out - Missing Staff Info"]

        headers = {
            cell.value: cell.column
            for cell in ws[1]
        }

        staff_mapping = {
            "Staff Type_missing": "Staff Type",
            "Employment Type_missing": "Compensation Type",
            "Funded by 21st CCLC_missing": "Funder",
        }

        for row_idx, (_, record) in enumerate(
            staff_missing_rows.iterrows(),
            start=2,
        ):
            for flag_col in staff_flag_cols:
                original_col = staff_mapping[flag_col]

                if (
                    original_col in headers
                    and record.get(flag_col, 0) == 1
                ):
                    ws.cell(
                        row_idx,
                        headers[original_col],
                    ).fill = red_fill

    # 5. Atypical DOB/age review.
    ws = wb["DOB - Atypical Age Check"]

    headers = {
        cell.value: cell.column
        for cell in ws[1]
    }

    if "Date Of Birth" in headers:
        for row_idx in range(2, ws.max_row + 1):
            ws.cell(
                row_idx,
                headers["Date Of Birth"],
            ).fill = blue_fill

    # 6. Site summary tables.
    if site_tables is not None:
        attendance_groups = [
            (
                cutoff_missing_col,
                cutoff_pct_col,
            ),
            (
                "Days Missing Attendance to Date",
                "Missing Attendance (%)",
            ),
        ]

        for site_name in site_tables:
            ws = wb[clean_sheet_name(site_name)]

            headers = {
                cell.value: cell.column
                for cell in ws[1]
            }

            for row in ws.iter_rows(min_row=2):
                row_idx = row[0].row

                for cell in row:
                    column_name = ws.cell(
                        1,
                        cell.column,
                    ).value

                    text = (
                        ""
                        if cell.value is None
                        else str(cell.value).strip()
                    )

                    # Existing cell-highlighting rules.
                    blank = (
                        text in ["", "-"]
                        and column_name
                        != "Dates Missing Attendance"
                    )

                    unassigned = (
                        column_name in [
                            "Staff Assigned",
                            "Partner Assigned",
                        ]
                        and text.upper() == "N"
                    )

                    zero_enrolled = (
                        column_name == "Enrolled Participant"
                        and text in ["0", "0.0"]
                    )

                    if blank or unassigned or zero_enrolled:
                        cell.fill = red_fill

                    # Additional red-font rules.
                    red_font = False

                    if column_name in [
                        "Enrolled Participant",
                        "Average Daily Attendance",
                    ]:
                        missing_value = text.upper() in [
                            "",
                            "-",
                            "NA",
                            "N/A",
                            "NAN",
                            "NONE",
                            "<NA>",
                        ]

                        try:
                            zero_value = float(text) == 0
                        except (TypeError, ValueError):
                            zero_value = False

                        red_font = missing_value or zero_value

                    elif column_name in [
                        "Staff Assigned",
                        "Partner Assigned",
                    ]:
                        red_font = text.upper() == "N"

                    if red_font:
                        font = copy(cell.font)
                        font.color = "FF0000"
                        cell.font = font

                # Keep attendance highlighting separate for each period.
                # Do not add font-color changes to attendance fields.
                for count_name, percentage_name in attendance_groups:
                    count = ws.cell(
                        row_idx,
                        headers[count_name],
                    ).value

                    pct = ws.cell(
                        row_idx,
                        headers[percentage_name],
                    ).value

                    try:
                        has_missing = float(count) > 0
                    except (TypeError, ValueError):
                        has_missing = False

                    if has_missing or str(pct) == "100%":
                        ws.cell(
                            row_idx,
                            headers[count_name],
                        ).fill = red_fill

                        ws.cell(
                            row_idx,
                            headers[percentage_name],
                        ).fill = red_fill

                        # Dates column lists all to-date missing dates.
                        if count_name == "Days Missing Attendance to Date":
                            ws.cell(
                                row_idx,
                                headers["Dates Missing Attendance"],
                            ).fill = red_fill

            # Session date display and column widths.
            for column_name in [
                "Session Start Date",
                "Session End Date",
            ]:
                col_idx = headers[column_name]

                ws.column_dimensions[
                    ws.cell(1, col_idx).column_letter
                ].width = 18

                for row_idx in range(2, ws.max_row + 1):
                    ws.cell(
                        row_idx,
                        col_idx,
                    ).number_format = "mm/dd/yyyy"

    
        # Bold Total rows in the four summary sheets.
    summary_sheets = [
        "Student Summary Statistics",
        "Family Component Summary",
        "Missing Student Summary",
        "Missing Staff Summary",
    ]

    for sheet_name in summary_sheets:
        ws = wb[sheet_name]

        for row in ws.iter_rows(min_row=2):
            label = str(row[0].value or "").strip().lower()

            if label == "total":
                for cell in row:
                    font = copy(cell.font)
                    font.bold = True
                    cell.font = font
                    
    if isinstance(output_filename, io.BytesIO):
        output_filename.seek(0)
        output_filename.truncate(0)
    wb.save(output_filename)
    wb.close()


# UPDATED V5: four-workbook API; cutoff and optional grade ranges are explicit inputs.
def build_report(students_bytes, adults_bytes, all_bytes, target_values, progress=None,
                 *, program_schedule_bytes, cutoff_date, site_grade_ranges=None):
    """Return XLSX bytes from four uploads; no notebook state or local paths required."""
    if progress is None:
        progress = lambda message: None
    if not all((students_bytes, adults_bytes, all_bytes, program_schedule_bytes)):
        raise ValueError("Upload Students, Adults, full-year All, and Program Schedule workbooks.")
    cutoff_date = pd.Timestamp(cutoff_date)
    if pd.isna(cutoff_date):
        raise ValueError("Choose a valid cutoff date.")
    if cutoff_date.tzinfo is not None:
        cutoff_date = cutoff_date.tz_convert("America/New_York").tz_localize(None)
    cutoff_date = cutoff_date.normalize()
    site_grade_ranges = dict(site_grade_ranges or {})

    def notebook_notice(*items):
        progress(" ".join(str(item) for item in items))

    site_master = get_site_master(students_bytes)
    if len(site_master) != len(target_values):
        raise ValueError("Number of targets must match the site list.")
    if any(value <= 0 for value in target_values):
        raise ValueError("Targets must be positive.")
    site_master["Target # of students served"] = target_values

    progress("Processing Student Summary Statistics…")

    hour_sheet = next((name for name in pd.ExcelFile(io.BytesIO(students_bytes)).sheet_names if "Participants By Hour Band" in name), None)
    if hour_sheet is None:
        raise ValueError("Participants By Hour Band sheet not found.")
    df_part_by_hour = read_table(students_bytes, hour_sheet, ["Site", "Registered Youth"])

    site_names = df_part_by_hour['Site'].astype('string').str.strip()
    valid_site = site_names.notna() & site_names.ne('') & ~site_names.str.lower().isin(['nan', 'subtotal', 'total'])
    df_part_by_hour = df_part_by_hour.loc[valid_site].copy()
    df_part_by_hour['Site'] = site_names.loc[valid_site]
    df_part_by_hour = df_part_by_hour.reset_index(drop=True)

    unexpected_sites = set(df_part_by_hour["Site"]) - set(site_master["Site"])
    if unexpected_sites:
        raise ValueError(f"Hour-band sites missing from master list: {unexpected_sites}")

    daily_site_att = read_table(students_bytes, "Daily Site Attendance Summary", ["Site"])
    daily_site_att["Site"] = daily_site_att["Site"].astype("string").str.strip()
    daily_site_att = daily_site_att.loc[daily_site_att["Site"].isin(site_master["Site"])].copy()
    if daily_site_att["Site"].duplicated().any():
        raise ValueError("Duplicate sites found in daily attendance.")

    from datetime import datetime, date
    date_cols = [col for col in daily_site_att.columns if isinstance(col, (pd.Timestamp, datetime, date))]
    if daily_site_att.empty:
        daily_site_att['Total'] = pd.Series(dtype='Int64')
    else:
        if not date_cols:
            raise ValueError('No date columns found in daily attendance.')
        daily_values = daily_site_att[date_cols].apply(pd.to_numeric, errors='coerce')
        daily_site_att['Total'] = daily_values.mean(axis=1).round().astype('Int64')
    daily_site_att = daily_site_att[['Site', 'Total']]

    all_cols = ['0 Hours', 'Less Than 15 Hours', '15-44 Hours', '45-89 Hours', '90-179 Hours', '180-269 Hours', '270+ Hours']
    served_cols = ['Less Than 15 Hours', '15-44 Hours', '45-89 Hours', '90-179 Hours', '180-269 Hours', '270+ Hours']
    plus15_cols = ['15-44 Hours', '45-89 Hours', '90-179 Hours', '180-269 Hours', '270+ Hours']
    plus90_cols = ['90-179 Hours', '180-269 Hours', '270+ Hours']
    existing_cols = df_part_by_hour.columns.tolist()
    all_cols = [c for c in all_cols if c in existing_cols]
    served_cols = [c for c in served_cols if c in existing_cols]
    plus15_cols = [c for c in plus15_cols if c in existing_cols]
    plus90_cols = [c for c in plus90_cols if c in existing_cols]
    df_part_by_hour[all_cols] = df_part_by_hour[all_cols].apply(pd.to_numeric, errors='coerce').fillna(0)
    df_part_by_hour['Registered Youth'] = pd.to_numeric(df_part_by_hour['Registered Youth'], errors='coerce').fillna(0)
    df_totals = pd.DataFrame({'Site': df_part_by_hour['Site'], 'Total # Enrolled': df_part_by_hour['Registered Youth'], 'Total # Served': df_part_by_hour[served_cols].sum(axis=1), 'Total # 15+': df_part_by_hour[plus15_cols].sum(axis=1), 'Total # 90+': df_part_by_hour[plus90_cols].sum(axis=1)})
    df_totals = site_master[['Site', 'Target # of students served']].merge(df_totals, on='Site', how='left', validate='one_to_one')

    daily_site_att['Total'] = daily_site_att['Total'].astype('Int64')
    daily_site_att = daily_site_att.rename(columns={'Total': 'Avg. # of Students Per Day'})
    df_totals = df_totals.merge(daily_site_att[['Site', 'Avg. # of Students Per Day']], on='Site', how='left', validate='one_to_one')

    df_totals = df_totals.rename(columns={'Site': 'School'})
    df_totals = df_totals[['School', 'Target # of students served', 'Total # Enrolled', 'Total # Served', 'Avg. # of Students Per Day', 'Total # 15+', 'Total # 90+']]
    total_row = df_totals.iloc[:, 1:].sum(min_count=1).to_frame().T
    total_row.insert(0, 'School', 'Total')
    if df_totals['Avg. # of Students Per Day'].isna().any():
        total_row['Avg. # of Students Per Day'] = pd.NA
    df_totals = pd.concat([df_totals, total_row], ignore_index=True)

    for hours in [15, 90]:
        count_col = f'Total # {hours}+'
        display_col = f'# of students {hours}+ hrs total (% of Target)'
        if count_col in df_totals.columns:
            counts = pd.to_numeric(df_totals[count_col], errors='coerce').astype('Int64')
            targets = pd.to_numeric(df_totals['Target # of students served'], errors='coerce').astype('Float64')
            percentages = counts.div(targets.where(targets > 0)).mul(100).round().astype('Int64')
            df_totals[display_col] = counts.astype('string').fillna('-') + ' (' + percentages.astype('string').fillna('-') + '%)'
            df_totals.loc[counts.isna(), display_col] = '-'
        elif display_col not in df_totals.columns:
            raise ValueError(f'Missing {count_col}. Rerun the student-count cells first.')
    df_totals = df_totals.drop(columns=['Total # 15+', 'Total # 90+'], errors='ignore').reset_index(drop=True)
    count_columns = ['Target # of students served', 'Total # Enrolled', 'Total # Served', 'Avg. # of Students Per Day']
    for col in count_columns:
        df_totals[col] = pd.to_numeric(df_totals[col], errors='coerce').astype('Int64')

    progress("Processing Family Component…")

    df_hours = pd.read_excel(io.BytesIO(adults_bytes), sheet_name='Participant Attendance Hours', header=None)
    header_text = df_hours.apply(lambda col: col.astype('string').str.strip())
    header_matches = header_text.eq('Site').any(axis=1) & header_text.eq('Participant Id').any(axis=1) & header_text.eq('Hours Present').any(axis=1)
    if not header_matches.any():
        raise ValueError('Cannot find Site, Participant Id, and Hours Present headers.')
    header_row = header_matches[header_matches].index[0]
    df_hours.columns = header_text.iloc[header_row]
    df_hours = df_hours.iloc[header_row + 1:].reset_index(drop=True)
    df_hours.columns.name = None

    df_hours['Site'] = df_hours['Site'].astype('string').str.strip()
    df_hours['Hours Present'] = pd.to_numeric(df_hours['Hours Present'], errors='coerce')
    df_hours['Participant Id'] = df_hours['Participant Id'].astype('string').str.strip().str.replace('\\.0$', '', regex=True)
    valid_id = df_hours['Participant Id'].notna() & df_hours['Participant Id'].ne('') & ~df_hours['Participant Id'].str.lower().isin(['nan', 'none'])
    df_active = df_hours.loc[(df_hours['Hours Present'] > 0) & valid_id & df_hours['Participant Id'].str.len().ne(9)].copy()
    if df_active['Site'].isna().any() or df_active['Site'].eq('').any():
        raise ValueError('An adult with attendance has no Site.')
    unexpected_sites = set(df_active['Site']) - set(site_master['Site'])
    if unexpected_sites:
        raise ValueError(f'Adult sites missing from master list: {unexpected_sites}')

    result = df_active.groupby('Site')['Participant Id'].nunique().reset_index(name='Parents Served (Total)')
    result = site_master[['Site']].merge(result, on='Site', how='left', validate='one_to_one')
    result['Parents Served (Total)'] = result['Parents Served (Total)'].fillna(0).astype(int)
    result.loc[len(result)] = {'Site': 'Total', 'Parents Served (Total)': result['Parents Served (Total)'].sum()}

    # UPDATED V5: demographic ID and grade rules (notebook cells 21–24).
    progress("Processing Participant Demographics…")
    df_part_demo = load_demographics(students_bytes)
    # Flag missing required demographic information


    all_missing_flags = df_part_demo.copy()


    # --------------------------------------------------
    # 1. Detect the grant
    # --------------------------------------------------

    # Reuse the same grant detection as the interface, including header-only demographics.
    institution_label = get_institution(students_bytes, df_part_demo)
    is_eboces = institution_label.casefold() == "eastern suffolk boces 8084"

    # --------------------------------------------------
    # 2. Clean site names and IDs
    # --------------------------------------------------


    all_missing_flags["Site"] = clean_text(
        all_missing_flags["Site"]
    )

    all_missing_flags.loc[
        is_missing(all_missing_flags["Site"]),
        "Site",
    ] = pd.NA

    for col in [
        "ParticipantID",
        "State ParticipantID",
    ]:
        all_missing_flags[col] = (
            all_missing_flags[col]
            .map(normalize_id)
            .astype("string")
        )


    # --------------------------------------------------
    # 3. Missing or unparseable DOB
    # --------------------------------------------------

    dob_parsed = pd.to_datetime(
        all_missing_flags["Date Of Birth"],
        errors="coerce",
    )

    all_missing_flags["Date Of Birth_missing"] = (
        dob_parsed.isna().astype(int)
    )


    # --------------------------------------------------
    # 4. ParticipantID validation
    # --------------------------------------------------

    # EBOCES 8084: exactly six digits.
    # Other grants: nine digits starting with 1 or 2.
    participant_pattern = (
        r"[0-9]{6}"
        if is_eboces
        else r"[12][0-9]{8}"
    )

    all_missing_flags["ParticipantID_missing"] = (
        ~all_missing_flags["ParticipantID"].str.fullmatch(
            participant_pattern,
            na=False,
        )
    ).astype(int)


    # --------------------------------------------------
    # 5. State ParticipantID validation
    # --------------------------------------------------

    # Exactly ten digits.
    # Counted in the summary for all grants.
    # Used to trigger ID pull-outs only for EBOCES 8084.
    all_missing_flags["State ParticipantID_missing"] = (
        ~all_missing_flags["State ParticipantID"].str.fullmatch(
            r"[0-9]{10}",
            na=False,
        )
    ).astype(int)


    # --------------------------------------------------
    # 6. Grade-level validation
    # --------------------------------------------------


    grade_text = clean_text(
        all_missing_flags["Grade Level"]
    ).str.upper()

    is_ungraded = grade_text.eq("UG").fillna(False)
    is_adult_education = grade_text.eq("AE").fillna(False)

    grade_numbers = (
        all_missing_flags["Grade Level"]
        .map(grade_to_number)
        .astype("Int64")
    )

    # Default: flag missing grades.
    # Site-specific range checks are optional.
    all_missing_flags["Grade Level_missing"] = (
        is_missing(
            all_missing_flags["Grade Level"]
        ).astype(int)
    )

    for site, allowed_range in site_grade_ranges.items():
        if allowed_range is None:
            continue

        if site not in set(site_master["Site"]):
            raise ValueError(
                f"Grade-range site not found in site master: {site}"
            )

        if (
            not isinstance(allowed_range, (tuple, list))
            or len(allowed_range) != 2
        ):
            raise ValueError(
                f"Provide (minimum, maximum) grades for {site}."
            )

        minimum = grade_to_number(allowed_range[0])
        maximum = grade_to_number(allowed_range[1])

        # Configured bounds must be between Pre-K and grade 12.
        if (
            pd.isna(minimum)
            or pd.isna(maximum)
            or minimum < -1
            or maximum > 12
            or minimum > maximum
        ):
            raise ValueError(
                f"Invalid grade range for {site}: {allowed_range}. "
                "Use PreK, KG, or grades 1–12."
            )

        site_mask = (
            all_missing_flags["Site"]
            .eq(site)
            .fillna(False)
        )

        # With a configured range, unknown grades also require review.
        outside_range = (
            grade_numbers.isna()
            | grade_numbers.lt(minimum)
            | grade_numbers.gt(maximum)
        ).fillna(False)

        all_missing_flags.loc[
            site_mask & outside_range & ~is_ungraded,
            "Grade Level_missing",
        ] = 1

    # UG: disregard for grade-level validation.
    # Other demographic checks still apply to these students.
    all_missing_flags.loc[
        is_ungraded,
        "Grade Level_missing",
    ] = 0

    # AE: always flag as potentially misclassified adult participants.
    all_missing_flags.loc[
        is_adult_education,
        "Grade Level_missing",
    ] = 1


    # --------------------------------------------------
    # 7. Gender validation
    # --------------------------------------------------

    all_missing_flags["Gender_missing"] = (
        ~clean_text(all_missing_flags["Gender"])
        .str.lower()
        .isin(["male", "female", "non-binary"])
    ).astype(int)


    notebook_notice(
        "Participant ID rule:",
        (
            "6 digits — Eastern Suffolk BOCES 8084"
            if is_eboces
            else "9 digits starting with 1 or 2"
        ),
    )

    notebook_notice(
        "Grade-level records flagged:",
        int(all_missing_flags["Grade Level_missing"].sum()),
    )

    # Flag unusual age for grade
    # Allow for students who are up to 3 years older or younger than typical for their grade;
    # Allow for students 1-9 years old for PK/KG

    report_date = pd.Timestamp.now("America/New_York").normalize().tz_localize(None)
    age_tolerance = 3

    grade_text = clean_text(
        all_missing_flags["Grade Level"]
    ).str.upper()

    grade_number = pd.to_numeric(grade_text, errors="coerce")

    # Recognize PK and kindergarten labels
    is_pk_kg = grade_text.isin([
        "PK", "PRE-K", "PREK", "PRE-KINDERGARTEN",
        "K", "KG", "KN", "KINDERGARTEN"
    ]) | grade_number.eq(0)

    # Apply typical-age screening only to Grades 1–12
    recognized_grade = (
        grade_number.between(1, 12)
        & grade_number.mod(1).eq(0)
    ).fillna(False)

    typical_age = (grade_number + 5).where(recognized_grade)

    # Age in completed years
    birthday_not_reached = (
        (dob_parsed.dt.month > report_date.month)
        | (
            (dob_parsed.dt.month == report_date.month)
            & (dob_parsed.dt.day > report_date.day)
        )
    )

    age = (
        report_date.year
        - dob_parsed.dt.year
        - birthday_not_reached.astype(int)
    )

    # PK/KG: allow ages 1–9 inclusive
    pk_kg_mismatch = (
        is_pk_kg
        & dob_parsed.notna()
        & (age.lt(1) | age.gt(9))
    ).fillna(False)

    # Grades 1–12: allow typical age ±3 inclusive
    age_grade_mismatch = (
        recognized_grade
        & dob_parsed.notna()
        & (age - typical_age).abs().gt(age_tolerance)
    ).fillna(False)

    future_dob = dob_parsed.gt(report_date)

    all_missing_flags["DOB_age_grade_review"] = (
        pk_kg_mismatch | age_grade_mismatch | future_dob
    ).astype(int)

    dob_review_details = pd.DataFrame({
        "Age at Report Date": age.astype("Int64"),
        "Typical Age for Grade": typical_age.astype("Int64"),
        "Review Reason": np.select(
            [
                future_dob.to_numpy(dtype=bool),
                pk_kg_mismatch.to_numpy(dtype=bool),
                age_grade_mismatch.to_numpy(dtype=bool),
            ],
            [
                "DOB is in the future",
                "PK/KG age outside 1–9 years",
                "Age more than 3 years from typical grade age",
            ],
            default=""
        ),
    })

    unrecognized_grades = grade_text.loc[
        ~recognized_grade
        & ~is_pk_kg
        & ~is_missing(all_missing_flags["Grade Level"])
    ].drop_duplicates().tolist()

    notebook_notice("Grades not included in age screening:", unrecognized_grades)
    notebook_notice(
        "DOB review records:",
        all_missing_flags["DOB_age_grade_review"].sum()
    )

    # Create Missing Student Summary
    summary_flags = [
        "Date Of Birth_missing",
        "ParticipantID_missing",
        "Grade Level_missing",
        "Gender_missing",
        "State ParticipantID_missing",
    ]

    unexpected_sites = (
        set(all_missing_flags["Site"].dropna())
        - set(site_master["Site"])
    )

    if unexpected_sites:
        raise ValueError(
            f"Demographics sites missing from master list: {unexpected_sites}"
        )

    missing_summary = (
        all_missing_flags.groupby("Site")[summary_flags]
        .sum()
        .reset_index()
    )

    missing_summary = site_master[["Site"]].merge(
        missing_summary,
        on="Site",
        how="left",
        validate="one_to_one"
    )

    missing_summary[summary_flags] = (
        missing_summary[summary_flags].fillna(0).astype(int)
    )

    total_row = {"Site": "Total"}
    total_row.update(missing_summary[summary_flags].sum().to_dict())

    missing_summary = pd.concat(
        [missing_summary, pd.DataFrame([total_row])],
        ignore_index=True
    )

    missing_summary = missing_summary.rename(columns={
        "Date Of Birth_missing": "DOB_missing",
        "State ParticipantID_missing":
            "10digit_State ParticipantID_missing",
    })


    # Create student pull-outs
    flag_cols = [
        "Date Of Birth_missing",
        "Grade Level_missing",
        "Gender_missing",
    ]

    # UPDATED V5: EBOCES uses State ParticipantID to trigger ID pull-outs.
    flag_cols.append("State ParticipantID_missing" if is_eboces else "ParticipantID_missing")

    total_missing_rows = all_missing_flags.loc[
        all_missing_flags[flag_cols].sum(axis=1) > 0
    ].copy()

    missing_site_rows = all_missing_flags.loc[
        all_missing_flags["Site"].isna()
    ].copy()

    review_mask = all_missing_flags["DOB_age_grade_review"].eq(1)

    young_dob_rows = all_missing_flags.loc[review_mask].copy()

    young_dob_rows = young_dob_rows.join(
        dob_review_details.loc[review_mask]
    )

    young_dob_rows = (
        young_dob_rows
        .sort_values(
            "Site",
            na_position="last",
            kind="stable",
        )
        .reset_index(drop=True)
    )

    notebook_notice(f"Required-info review records: {len(total_missing_rows)}")
    notebook_notice(f"Records without a site: {len(missing_site_rows)}")
    notebook_notice(f"DOB/grade review records: {len(young_dob_rows)}")

    progress("Processing Staff Details…")

    df_staff = pd.read_excel(io.BytesIO(all_bytes), sheet_name='Staff Details', header=None)
    header_text = df_staff.apply(lambda col: col.astype('string').str.strip())
    header_matches = header_text.eq('Site').any(axis=1) & header_text.eq('Staff Type').any(axis=1) & header_text.eq('Compensation Type').any(axis=1)
    if not header_matches.any():
        raise ValueError('Cannot find the Staff Details header row.')
    header_row = header_matches[header_matches].index[0]
    df_staff.columns = header_text.iloc[header_row]
    df_staff = df_staff.iloc[header_row + 1:].reset_index(drop=True)
    df_staff.columns.name = None
    required_columns = ['Site', 'Email Address', 'First Name', 'Last Name', 'Staff Type', 'Compensation Type', 'Funder']
    missing_columns = [col for col in required_columns if col not in df_staff.columns]
    if missing_columns:
        raise ValueError(f'Missing staff columns: {missing_columns}')

    df = df_staff.copy()
    text_columns = ['Site', 'Email Address', 'First Name', 'Last Name', 'Staff Type', 'Compensation Type', 'Funder']
    for col in text_columns:
        df[col] = df[col].astype('string').str.strip().fillna('')
        df.loc[df[col].str.lower().isin(['nan', 'none', 'not entered']), col] = ''
    has_identity = df[['Email Address', 'First Name', 'Last Name']].ne('').any(axis=1)
    df = df.loc[has_identity].copy()
    if df['Site'].eq('').any():
        raise ValueError('A staff record has no Site assigned.')
    unexpected_sites = set(df['Site']) - set(site_master['Site'])
    if unexpected_sites:
        raise ValueError(f'Staff sites missing from master list: {unexpected_sites}')
    email = df['Email Address'].str.lower()
    name_id = df['First Name'].str.lower() + '|' + df['Last Name'].str.lower()
    df['_staff_id'] = np.where(email.ne(''), 'email:' + email, 'name:' + name_id)
    df = df.drop_duplicates(subset=['Site', '_staff_id']).copy()
    staff_type = df['Staff Type'].str.lower()
    comp_type = df['Compensation Type'].str.lower()
    funder = df['Funder']
    df['Staff Type_missing'] = staff_type.isin(['', 'other']).astype(int)
    df['Employment Type_missing'] = (~comp_type.isin(['paid', 'volunteer'])).astype(int)
    is_volunteer = comp_type.eq('volunteer')
    funder_blank = funder.eq('')
    funder_not_21cclc = ~funder.str.contains('21', case=False, na=False)
    df['Funded by 21st CCLC_missing'] = (~is_volunteer & funder_blank | ~funder_blank & funder_not_21cclc).astype(int)
    staff_flag_cols = ['Staff Type_missing', 'Employment Type_missing', 'Funded by 21st CCLC_missing']
    staff_missing_rows = df.loc[df[staff_flag_cols].sum(axis=1) > 0].copy()

    staff_missing_summary = df.groupby('Site').agg(**{'# of Active Program Staff': ('_staff_id', 'nunique'), 'Staff Type': ('Staff Type_missing', 'sum'), 'Employment Type': ('Employment Type_missing', 'sum'), 'Funded by 21st CCLC': ('Funded by 21st CCLC_missing', 'sum')}).reset_index()
    staff_missing_summary = site_master[['Site']].merge(staff_missing_summary, on='Site', how='left', validate='one_to_one')
    summary_columns = ['# of Active Program Staff', 'Staff Type', 'Employment Type', 'Funded by 21st CCLC']
    staff_missing_summary[summary_columns] = staff_missing_summary[summary_columns].fillna(0).astype(int)
    total_row = {'Site': 'Total'}
    total_row.update(staff_missing_summary[summary_columns].sum().to_dict())
    staff_missing_summary = pd.concat([staff_missing_summary, pd.DataFrame([total_row])], ignore_index=True)

    # UPDATED V5: full-year master plus Program Schedule occurrence counts.
    progress("Reading Full-Year Session Reports…")
    # 1. Load session reports and detect their header rows

    def read_session_report(sheet_name):
        raw = pd.read_excel(
            io.BytesIO(all_bytes),
            sheet_name=sheet_name,
            header=None,
        )

        header_text = raw.apply(
            lambda col: col.astype("string").str.strip()
        )

        header_matches = (
            header_text.eq("Site").any(axis=1)
            & header_text.eq("Activity").any(axis=1)
            & header_text.eq("Session").any(axis=1)
        )

        if not header_matches.any():
            raise ValueError(
                f"Cannot find Site, Activity, and Session headers "
                f"in '{sheet_name}'."
            )

        header_row = header_matches[header_matches].index[0]

        headers = raw.iloc[header_row].map(
            lambda value: value.strip()
            if isinstance(value, str)
            else value
        )

        df = raw.iloc[header_row + 1:].copy()
        df.columns = headers
        df.columns.name = None

        # Remove columns without headers
        df = df.loc[
            :,
            df.columns.notna() & (df.columns != ""),
        ]

        if df.columns.duplicated().any():
            duplicated_headers = (
                df.columns[df.columns.duplicated()]
                .tolist()
            )

            raise ValueError(
                f"Duplicate headers in '{sheet_name}': "
                f"{duplicated_headers}"
            )

        # Clean common session identifiers
        for col in ["Site", "Activity", "Session"]:
            df[col] = (
                df[col]
                .astype("string")
                .str.strip()
            )

        # Remove blank, total, and subtotal rows
        df = df.loc[
            df["Site"].notna()
            & df["Site"].ne("")
            & ~df["Site"].str.lower().isin(
                ["total", "subtotal", "average"]
            )
        ].copy()

        unexpected_sites = (
            set(df["Site"])
            - set(site_master["Site"])
        )

        if unexpected_sites:
            raise ValueError(
                f"Sites missing from the master list in "
                f"'{sheet_name}': {unexpected_sites}"
            )

        return df.reset_index(drop=True)


    df_act = read_session_report(
        "Activity-Session Details"
    )

    df_enr = read_session_report(
        "Session Enrollment by Session"
    )

    df_att = read_session_report(
        "Daily Activity Attendance Summa"
    )

    notebook_notice("Activity/session rows:", len(df_act))
    notebook_notice("Enrollment rows:", len(df_enr))
    notebook_notice("Attendance rows:", len(df_att))

    # 2. Prepare Activity-Session Details


    cols_act = [
        "Site",
        "Activity",
        "Session",
        "Session Start Date",
        "Session End Date",
        "Session Start Time",
        "Session End Time",
        "Days Scheduled",
        "Designated Staff",
        "Partners",
    ]

    missing_cols = [
        col for col in cols_act
        if col not in df_act.columns
    ]

    if missing_cols:
        raise ValueError(
            f"Missing Activity-Session Details columns: {missing_cols}"
        )

    df_act = df_act[cols_act].copy()

    for col in ["Session Start Date", "Session End Date"]:
        df_act[col] = pd.to_datetime(
            df_act[col], errors="coerce"
        ).dt.normalize()

    for col in ["Session Start Time", "Session End Time"]:
        df_act[col] = df_act[col].map(clean_session_time).astype("string")

    df_act["Days Scheduled"] = pd.to_numeric(
        df_act["Days Scheduled"], errors="coerce"
    ).astype("Int64")

    df_act = df_act.rename(columns={
        "Designated Staff": "Staff Assigned",
        "Partners": "Partner",
    })

    for col in ["Staff Assigned", "Partner"]:
        df_act[col] = df_act[col].astype("string").str.strip()

        df_act.loc[
            df_act[col].str.lower().isin(
                ["", "not entered", "nan", "none"]
            ),
            col
        ] = pd.NA

    df_act["Partner Assigned"] = np.where(
        df_act["Partner"].notna(), "Y", "N"
    )

    df_act["Staff Assigned"] = np.where(
        df_act["Staff Assigned"].notna(), "Y", "N"
    )

    df_act = df_act.drop_duplicates().reset_index(drop=True)

    today = (
        pd.Timestamp.now("America/New_York")
        .normalize()
        .tz_localize(None)
    )


    # 3. Prepare Session Enrollment by Session

    cols_enr = [
        "Site",
        "Activity",
        "Session",
        "Enrolled Count",
    ]

    missing_cols = [
        col for col in cols_enr
        if col not in df_enr.columns
    ]

    if missing_cols:
        raise ValueError(
            "Missing columns from Session Enrollment by Session: "
            f"{missing_cols}"
        )

    df_enr = df_enr[cols_enr].copy()

    df_enr["Enrolled Count"] = pd.to_numeric(
        df_enr["Enrolled Count"],
        errors="coerce",
    )

    df_enr = df_enr.rename(columns={
        "Enrolled Count":
            "Enrolled Participant",
    })

    # Remove completely identical rows
    df_enr = (
        df_enr
        .drop_duplicates()
        .reset_index(drop=True)
    )


    # 4. Prepare Daily Activity Attendance Summary

    cols_att = [
        "Site",
        "Activity",
        "Session",
        "Total",
    ]

    missing_cols = [
        col for col in cols_att
        if col not in df_att.columns
    ]

    if missing_cols:
        raise ValueError(
            "Missing columns from Daily Activity Attendance Summary: "
            f"{missing_cols}"
        )

    df_att = df_att[cols_att].copy()

    # Handle numeric values and text such as "Average: 12.5"
    attendance_text = (
        df_att["Total"]
        .astype("string")
        .str.replace(
            r"(?i)^average\s*:\s*",
            "",
            regex=True,
        )
        .str.strip()
    )

    df_att["Total"] = (
        pd.to_numeric(
            attendance_text,
            errors="coerce",
        )
        .round()
        .astype("Int64")
    )

    df_att = df_att.rename(columns={
        "Total":
            "Average Daily Attendance",
    })

    # Remove completely identical rows
    df_att = (
        df_att
        .drop_duplicates()
        .reset_index(drop=True)
    )


    # 5. Validate full-year sessions and reconcile enrollment

    base_keys = ["Site", "Activity", "Session"]
    session_keys = base_keys + [
        "Session Start Date",
        "Session Start Time",
    ]

    sites = site_master["Site"].dropna().drop_duplicates().tolist()

    cutoff_date = pd.Timestamp(cutoff_date).normalize()
    cutoff_label = cutoff_date.strftime("%m-%d-%Y")

    cutoff_scheduled_col = f"Days Scheduled before {cutoff_label}"
    cutoff_missing_col = f"Days Missing Attendance before {cutoff_label}"
    cutoff_pct_col = f"Missing Attendance (%) before {cutoff_label}"


    # These reports do not contain session dates or times.
    df_enr = df_enr.drop_duplicates().reset_index(drop=True)
    df_att = df_att.drop_duplicates().reset_index(drop=True)

    validate_unique(
        df_enr,
        base_keys,
        "Session Enrollment by Session",
    )
    validate_unique(
        df_att,
        base_keys,
        "Daily Activity Attendance Summary",
    )

    # Every enrollment/attendance session should exist in the full-year master.
    for report_name, report_df in [
        ("Session Enrollment by Session", df_enr),
        ("Daily Activity Attendance Summary", df_att),
    ]:
        unmatched = report_df.merge(
            df_act[base_keys].drop_duplicates(),
            on=base_keys,
            how="left",
            indicator=True,
        )

        unmatched = unmatched.loc[
            unmatched["_merge"].eq("left_only"),
            base_keys,
        ]

        if not unmatched.empty:
            pass  # Notebook preview is omitted in Streamlit.
            raise ValueError(
                f"{report_name} has sessions absent from "
                "Activity-Session Details."
            )

    # Missing enrollment rows mean zero enrollment.
    # Invalid entered counts must be reviewed rather than converted to zero.
    counts = pd.to_numeric(
        df_enr["Enrolled Participant"],
        errors="coerce",
    )

    invalid = (
        counts.isna()
        | counts.lt(0)
        | counts.mod(1).ne(0)
    )

    if invalid.any():
        pass  # Notebook preview is omitted in Streamlit.
        raise ValueError(
            "Invalid enrolled counts in Session Enrollment by Session."
        )

    df_enr["Enrolled Participant"] = counts.astype("Int64")

    df_act = df_act.merge(
        df_enr,
        on=base_keys,
        how="left",
        validate="many_to_one",
    )

    df_act["Enrolled Participant"] = (
        df_act["Enrolled Participant"]
        .fillna(0)
        .astype("Int64")
    )

    df_act = df_act.reset_index(drop=True)
    df_act["_session_id"] = np.arange(len(df_act))

    notebook_notice("Sessions with zero enrollment:")


    progress("Counting Program Schedule Attendance…")
    # 6. Count attendance only for unique Site / Activity / Session names

    site_tables = {}
    program_summary = pd.DataFrame()

    duplicate_message = "NA due to duplicated session names"


    # A. Identify duplicated session names in the master list.
    # keep=False flags EVERY record belonging to a duplicated combination.
    df_act["_duplicated_session_name"] = df_act.duplicated(
        base_keys,
        keep=False,
    )

    duplicate_sessions = df_act.loc[
        df_act["_duplicated_session_name"]
    ].copy()

    review_columns = base_keys + [
        "Session Start Date",
        "Session End Date",
        "Session Start Time",
        "Session End Time",
    ]

    attendance_date_review = (
        duplicate_sessions[review_columns].copy()
    )

    attendance_date_review["Review Reason"] = duplicate_message

    attendance_date_review = (
        attendance_date_review
        .sort_values(
            base_keys + [
                "Session Start Date",
                "Session Start Time",
            ],
            na_position="last",
        )
        .reset_index(drop=True)
    )


    # B. Read the Program Schedule.
    # Headers are in Excel row 3.
    count_cols = [
        "Count Enrolled",
        "Count Present",
        "Count Excused",
        "Count Unexcused",
    ]

    required = base_keys + [
        "Date",
        "StartTime",
    ] + count_cols

    df_program = pd.read_excel(
        io.BytesIO(program_schedule_bytes),
        header=2,
    )

    df_program = (
        df_program[required]
        .dropna(how="all")
        .copy()
    )

    for col in base_keys:
        df_program[col] = (
            df_program[col]
            .astype("string")
            .str.strip()
        )


    # C. Exclude ALL program rows with duplicated master-session names.
    duplicate_keys = (
        duplicate_sessions[base_keys].drop_duplicates()
    )

    df_program = df_program.merge(
        duplicate_keys.assign(_exclude=True),
        on=base_keys,
        how="left",
    )

    excluded_rows = int(
        df_program["_exclude"].eq(True).sum()
    )

    df_program = df_program.loc[
        ~df_program["_exclude"].eq(True)
    ].drop(columns="_exclude")


    # D. Validate the remaining program rows.
    df_program["Date"] = pd.to_datetime(
        df_program["Date"],
        errors="coerce",
    ).dt.normalize()

    df_program["StartTime"] = (
        df_program["StartTime"]
        .map(clean_session_time)
        .astype("string")
    )

    invalid = (
        df_program[
            base_keys + ["Date", "StartTime"]
        ].isna().any(axis=1)
        | df_program[base_keys].eq("").any(axis=1)
    )

    if invalid.any():
        pass  # Notebook preview is omitted in Streamlit.
        raise ValueError(
            "Review missing session names, dates, or start times."
        )

    counts = df_program[count_cols].apply(
        pd.to_numeric,
        errors="coerce",
    )

    invalid = (
        counts.isna()
        | counts.lt(0)
        | counts.mod(1).ne(0)
    ).any(axis=1)

    if invalid.any():
        pass  # Notebook preview is omitted in Streamlit.
        raise ValueError(
            "Counts must be nonnegative whole numbers."
        )

    df_program[count_cols] = counts.astype("Int64")

    # Check repeated occurrences in the report.
    # This is separate from duplicated session names in the master.
    validate_unique(
        df_program,
        base_keys + ["Date", "StartTime"],
        "Program Schedule occurrences",
    )


    # E. Match unique names directly to the master.
    unique_sessions = df_act.loc[
        ~df_act["_duplicated_session_name"]
    ]

    matched = df_program.merge(
        unique_sessions[
            base_keys + [
                "_session_id",
                "Enrolled Participant",
            ]
        ],
        on=base_keys,
        how="left",
        validate="many_to_one",
        indicator=True,
    )

    unmatched = matched.loc[
        matched["_merge"].eq("left_only")
    ]

    if not unmatched.empty:
        pass  # Notebook preview is omitted in Streamlit.
        raise ValueError(
            "Program Schedule names are absent from "
            "Activity-Session Details."
        )

    matched = matched.drop(columns="_merge")

    # Zero enrollment with recorded attendance is allowed.
    # The previous enrollment-conflict check has been removed.

    matched["_session_id"] = (
        matched["_session_id"].astype(int)
    )


    # F. Identify missing attendance and apply the cutoff.

    attendance_total = matched[
        [
            "Count Present",
            "Count Excused",
            "Count Unexcused",
        ]
    ].sum(axis=1)

    # Missing attendance requires BOTH:
    # 1. Count Enrolled > 0 for this scheduled occurrence.
    # 2. Present + Excused + Unexcused == 0.
    matched["_missing"] = (
        matched["Count Enrolled"].gt(0)
        & attendance_total.eq(0)
    )

    matched["_before_cutoff"] = (
        matched["Date"].lt(cutoff_date)
    )

    matched = matched.sort_values(
        ["_session_id", "Date", "StartTime"]
    )


    # G. Summarize only the uniquely named sessions.
    summary_rows = []

    for session_id, group in matched.groupby(
        "_session_id",
        sort=False,
    ):
        missing = group.loc[group["_missing"]]

        before = group.loc[
            group["_before_cutoff"]
        ]

        summary_rows.append({
            "_session_id": session_id,

            # Every program-report occurrence remains scheduled,
            # including occurrences with zero enrollment.
            "Days Scheduled to Date": len(group),

            "Days Missing Attendance to Date": len(missing),

            cutoff_scheduled_col: len(before),

            cutoff_missing_col: int(
                before["_missing"].sum()
            ),

            "Dates Missing Attendance": (
                "; ".join(
                    missing["Date"]
                    .dt.strftime("%m/%d/%Y")
                    .drop_duplicates()
                )
                or "-"
            ),
        })

    program_summary = pd.DataFrame(
        summary_rows,
        columns=[
            "_session_id",
            "Days Scheduled to Date",
            "Days Missing Attendance to Date",
            cutoff_scheduled_col,
            cutoff_missing_col,
            "Dates Missing Attendance",
        ],
    ).astype({"_session_id": "int64"})


    notebook_notice(
        "Scheduled occurrences counted:",
        len(matched),
    )

    notebook_notice(
        "Missing-attendance occurrences counted:",
        int(matched["_missing"].sum()),
    )

    notebook_notice(
        "Program rows excluded for duplicated session names:",
        excluded_rows,
    )

    notebook_notice(
        "Master sessions flagged for review:",
        len(attendance_date_review),
    )


    if not attendance_date_review.empty:
        pass  # Notebook preview is omitted in Streamlit.


    progress("Building Site Summary Tables…")
    # 7. Build site summaries from the full-year session master

    site_tables = {}

    manual_check = "Check AS21 - no enrollment"
    missing_schedule_check = (
        "Check AS21 - absent from Program Schedule"
    )

    output_columns = [
        "Site",
        "Activity",
        "Session",
        "Days Scheduled",
        "Enrolled Participant",
        "Average Daily Attendance",
        cutoff_pct_col,
        "Staff Assigned",
        "Partner Assigned",
        cutoff_scheduled_col,
        cutoff_missing_col,
        "Days Scheduled to Date",
        "Days Missing Attendance to Date",
        "Missing Attendance (%)",
        "Dates Missing Attendance",
        "Session Start Date",
        "Session End Date",
        "Session Start Time",
        "Session End Time",
        "Partner",
    ]


    def percentage(numerator, denominator):
        numerator = pd.to_numeric(
            numerator,
            errors="coerce",
        )
        denominator = pd.to_numeric(
            denominator,
            errors="coerce",
        )

        return (
            numerator
            .div(denominator.where(denominator.gt(0)))
            .mul(100)
            .round()
            .astype("Int64")
            .astype("string")
            .add("%")
            .fillna("-")
        )


    for site in sites:
        # Enrollment was already merged into df_act in Block 5.
        merged_site = df_act.loc[
            df_act["Site"].eq(site)
        ].copy()

        # Add daily attendance averages.
        merged_site = merged_site.merge(
            df_att,
            on=base_keys,
            how="left",
            validate="many_to_one",
        )

        # Add program-schedule counts from Block 6.
        merged_site = merged_site.merge(
            program_summary,
            on="_session_id",
            how="left",
            validate="one_to_one",
        )

        # Exclude future sessions without program-report occurrences.
        has_program_rows = (
            merged_site["Days Scheduled to Date"].notna()
        )

        merged_site = merged_site.loc[
            merged_site["Session Start Date"].isna()
            | merged_site["Session Start Date"].le(today)
            | has_program_rows
        ].copy()

        has_program_rows = (
            merged_site["Days Scheduled to Date"].notna()
        )

        zero_enrollment = (
            merged_site["Enrolled Participant"].eq(0)
        )

        full_year_zero = (
            merged_site["Days Scheduled"]
            .eq(0)
            .fillna(False)
        )

        # Sessions starting on/after the cutoff have no earlier occurrences.
        before_start = (
            merged_site["Session Start Date"]
            .ge(cutoff_date)
            .fillna(False)
        )

        count_columns = [
            cutoff_scheduled_col,
            cutoff_missing_col,
            "Days Scheduled to Date",
            "Days Missing Attendance to Date",
        ]

        for col in count_columns:
            merged_site[col] = pd.to_numeric(
                merged_site[col],
                errors="coerce",
            ).astype("Int64")

        merged_site[cutoff_pct_col] = percentage(
            merged_site[cutoff_missing_col],
            merged_site[cutoff_scheduled_col],
        )

        merged_site["Missing Attendance (%)"] = percentage(
            merged_site["Days Missing Attendance to Date"],
            merged_site["Days Scheduled to Date"],
        )

        # Positive enrollment but no program-report occurrences:
        # counts require manual review.
        needs_schedule_check = (
            ~has_program_rows
            & ~zero_enrollment
            & ~full_year_zero
        )

        # Zero enrollment and no program-report occurrences:
        # counts/dates require manual review; percentage receives a 100% warning.
        zero_enrollment_review = (
            zero_enrollment
            & ~has_program_rows
            & ~full_year_zero
        )

        # No full-year scheduled occurrences and no program rows.
        no_scheduled_occurrences = (
            ~has_program_rows
            & full_year_zero
        )

        for col in count_columns:
            merged_site[col] = merged_site[col].astype(object)

            merged_site.loc[
                needs_schedule_check,
                col,
            ] = missing_schedule_check

            merged_site.loc[
                zero_enrollment_review,
                col,
            ] = manual_check

            merged_site.loc[
                no_scheduled_occurrences,
                col,
            ] = 0

        merged_site.loc[
            needs_schedule_check,
            "Dates Missing Attendance",
        ] = missing_schedule_check

        merged_site.loc[
            zero_enrollment_review,
            "Dates Missing Attendance",
        ] = manual_check

        merged_site.loc[
            zero_enrollment_review,
            "Missing Attendance (%)",
        ] = "100%"

        merged_site.loc[
            zero_enrollment_review & ~before_start,
            cutoff_pct_col,
        ] = "100%"

        # No occurrences before the cutoff if the session has not started.
        for col in [
            cutoff_scheduled_col,
            cutoff_missing_col,
        ]:
            merged_site.loc[before_start, col] = 0

        merged_site.loc[
            before_start,
            cutoff_pct_col,
        ] = "-"

        merged_site.loc[
            no_scheduled_occurrences,
            "Dates Missing Attendance",
        ] = "-"

        merged_site.loc[
            no_scheduled_occurrences,
            [cutoff_pct_col, "Missing Attendance (%)"],
        ] = "-"

        # Duplicated session names override all other attendance results.
        duplicate_mask = (
            merged_site["_duplicated_session_name"]
            .fillna(False)
        )

        attendance_columns = [
            cutoff_scheduled_col,
            cutoff_missing_col,
            cutoff_pct_col,
            "Days Scheduled to Date",
            "Days Missing Attendance to Date",
            "Missing Attendance (%)",
            "Dates Missing Attendance",
        ]

        for col in attendance_columns:
            merged_site[col] = merged_site[col].astype(object)

            merged_site.loc[
                duplicate_mask,
                col,
            ] = duplicate_message

        # Sort before converting dates to display strings.
        # EBOCES: Activity, then Session.
        # Other grants: Session, then start date/time.
        sort_columns = (
            [
                "Activity",
                "Session",
                "Session Start Date",
                "Session Start Time",
            ]
            if is_eboces
            else [
                "Session",
                "Session Start Date",
                "Session Start Time",
            ]
        )

        merged_site = (
            merged_site
            .sort_values(
                sort_columns,
                na_position="last",
                kind="stable",
            )
            .reset_index(drop=True)
        )

        for col in [
            "Session Start Date",
            "Session End Date",
        ]:
            merged_site[col] = (
                merged_site[col].dt.strftime("%m/%d/%Y")
            )

        for col in [
            "Session Start Time",
            "Session End Time",
        ]:
            merged_site[col] = merged_site[col].map(
                lambda value: (
                    datetime.strptime(value, "%H:%M:%S")
                    .strftime("%I:%M:%S %p")
                    .lstrip("0")
                )
                if pd.notna(value)
                else "-"
            )

        merged_site = (
            merged_site[output_columns].astype(object)
        )

        site_tables[site] = merged_site.where(
            merged_site.notna(),
            "-",
        )


    for site_name, final_df in site_tables.items():
        notebook_notice(
            f"Site: {site_name} "
            f"({len(final_df)} sessions)"
        )
        pass  # Notebook preview is omitted in Streamlit.


    progress("Writing Excel Report…")
    output_filename = io.BytesIO()

    internal_columns = {'DOB_too_young', 'DOB_age_grade_review', '_staff_id'}
    hide_cols = {'Race/Ethnicity', 'English Learner Status', 'Lunch Status', 'Special Education Status', 'IDEA Disability Type'}
    student_display_cols = [col for col in total_missing_rows.columns if not col.endswith('_missing') and col not in internal_columns and (col not in hide_cols)]
    dob_display_cols = [col for col in young_dob_rows.columns if not col.endswith('_missing') and col not in internal_columns]
    staff_display_cols = [col for col in staff_missing_rows.columns if not col.endswith('_missing') and col not in internal_columns]
    # UPDATED V5: reserve Attendance Date Review in sheet-name collision checks.
    sheet_names = ['Attendance Date Review', 'Student Summary Statistics', 'Family Component Summary', 'Missing Student Summary', 'DOB - Atypical Age Check', 'Missing Staff Summary', 'Pull out - Missing Staff Info']
    if not missing_site_rows.empty:
        sheet_names.append('Pull out - Missing Site Info')
    sheet_names += [clean_sheet_name('Missing - ' + str(site)) for site in total_missing_rows['Site'].dropna().unique()]
    sheet_names += [clean_sheet_name(site) for site in site_tables]
    if len(sheet_names) != len(set((name.lower() for name in sheet_names))):
        raise ValueError('Some output sheet names become identical after cleaning or truncation. Resolve the names before exporting.')
    with pd.ExcelWriter(output_filename, engine='openpyxl') as writer:
        df_totals.to_excel(writer, sheet_name='Student Summary Statistics', index=False)
        result.to_excel(writer, sheet_name='Family Component Summary', index=False)
        missing_summary.to_excel(writer, sheet_name='Missing Student Summary', index=False)
        if not missing_site_rows.empty:
            missing_site_display_cols = [col for col in missing_site_rows.columns if not col.endswith('_missing') and col not in internal_columns and (col not in hide_cols)]
            missing_site_rows[missing_site_display_cols].to_excel(writer, sheet_name='Pull out - Missing Site Info', index=False)
        for site, group in total_missing_rows.groupby('Site'):
            group[student_display_cols].to_excel(writer, sheet_name=clean_sheet_name('Missing - ' + str(site)), index=False)
        young_dob_rows[dob_display_cols].to_excel(writer, sheet_name='DOB - Atypical Age Check', index=False)
        staff_missing_summary.to_excel(writer, sheet_name='Missing Staff Summary', index=False)
        staff_missing_rows[staff_display_cols].to_excel(writer, sheet_name='Pull out - Missing Staff Info', index=False)
        for site_name, final_df in site_tables.items():
            final_df.to_excel(writer, sheet_name=clean_sheet_name(site_name), index=False)
        # UPDATED V5 START: export duplicated master-session names (notebook cell 39).
        attendance_date_review.to_excel(writer, sheet_name="Attendance Date Review", index=False)
        # UPDATED V5 END: attendance-date review export.
    apply_missing_highlights(output_filename, total_missing_rows, flag_cols, young_dob_rows, staff_missing_rows=staff_missing_rows, staff_flag_cols=staff_flag_cols, site_tables=site_tables, cutoff_missing_col=cutoff_missing_col, cutoff_pct_col=cutoff_pct_col)

    # Percentage font colors, without requiring notebook Styler/Jinja2.
    output_filename.seek(0)
    wb = load_workbook(output_filename)
    ws = wb['Student Summary Statistics']
    headers = {cell.value: cell.column for cell in ws[1]}
    col = headers['# of students 15+ hrs total (% of Target)']
    for row in range(2, ws.max_row + 1):
        cell = ws.cell(row, col)
        try:
            pct = int(str(cell.value).split('(')[1].replace('%)', '').strip())
        except (ValueError, IndexError):
            continue
        font = copy(cell.font)
        font.color = '008000' if pct >= 100 else 'FF0000'
        cell.font = font
    final_buffer = io.BytesIO()
    wb.save(final_buffer)
    wb.close()
    return final_buffer.getvalue()


# UPDATED V5: redesigned Streamlit inputs and report invalidation.
def main():
    import streamlit as st

    st.set_page_config(page_title="Weekly Update Report Tool", page_icon="📊", layout="wide")
    st.title("📊 Weekly Update Report Tool")
    st.markdown("Upload four Excel workbooks, confirm site targets and optional grade rules, then download your weekly report.")

    st.subheader("Step 1 · Upload Your Excel Files")
    columns = st.columns(2)
    with columns[0]:
        students_file = st.file_uploader("🎒 Students — full program year", type=["xlsx"], key="students_v5")
        adults_file = st.file_uploader("👪 Adults — full program year", type=["xlsx"], key="adults_v5")
    with columns[1]:
        all_file = st.file_uploader("📋 All / Grant Level — full program year", type=["xlsx"], key="all_v5")
        program_file = st.file_uploader("📅 Program Schedule with Attendance Counts — to date", type=["xlsx"], key="program_v5")
    st.caption("Use the same institution and academic year for all files. The Students, Adults, and Program Schedule exports should cover the same reporting period to date. Export All / Grant Level for the full program year: its Activity-Session Details tab supplies full-year Days Scheduled.")

    students_bytes = students_file.getvalue() if students_file is not None else None
    adults_bytes = adults_file.getvalue() if adults_file is not None else None
    all_bytes = all_file.getvalue() if all_file is not None else None
    program_schedule_bytes = program_file.getvalue() if program_file is not None else None

    # A new or changed upload immediately hides a previously generated report,
    # including when a malformed file prevents the remaining inputs from loading.
    upload_hash = hashlib.sha256()
    for value in (students_bytes, adults_bytes, all_bytes, program_schedule_bytes):
        upload_hash.update(hashlib.sha256(value or b"").digest())
    upload_key = upload_hash.hexdigest()
    if st.session_state.get("report_upload_key") != upload_key:
        for key in ("output_bytes", "report_input_key", "output_filename", "report_upload_key"):
            st.session_state.pop(key, None)

    @st.cache_data(show_spinner=False)
    def inspect_students(data):
        master = get_site_master(data)
        demographics = load_demographics(data)
        institution = get_institution(data, demographics)
        profile = get_grade_profile(demographics, master["Site"].tolist())
        return master, institution, profile

    st.divider()
    st.subheader("Step 2 · Confirm Targets and Optional Grade Ranges")
    st.caption("Sites come from Participant Attendance Hours, including placeholder sites. Observed grades are suggestions. Leave grade checks off to flag only missing grades and AE (Adult Education); UG is exempt from grade validation.")
    target_values = []
    site_grade_ranges = {}
    sites_ready = False
    detected_institution = None
    if students_bytes is not None:
        try:
            master, detected_institution, grade_profile = inspect_students(students_bytes)
        except Exception as exc:
            st.error(f"Could not read the Students file: {exc}")
        else:
            st.info(f"Detected institution: {detected_institution}")
            if detected_institution.casefold() == "eastern suffolk boces 8084":
                st.caption("EBOCES 8084: ParticipantID is checked for 6 digits in the summary. State ParticipantID is checked for 10 digits to trigger ID pull-outs.")
            grade_options = ["Pre-K", "KG"] + [str(value) for value in range(1, 13)]
            for site in master["Site"]:
                profile = grade_profile[site]
                # Scope controls to the institution and site, keeping choices on reruns.
                scope = hashlib.sha256(f"{detected_institution.casefold()}|{site}".encode()).hexdigest()[:20]
                with st.expander(str(site), expanded=True):
                    st.caption(f"Observed grade range: {profile['observed']} · Recorded labels: {profile['labels']}")
                    controls = st.columns(3)
                    with controls[0]:
                        target = st.number_input("Target # of students served", min_value=1, value=100, step=1, key=f"target_v5:{scope}")
                    enabled = st.checkbox("Check allowed grade range for this site", value=False, key=f"grade_check_v5:{scope}")
                    with controls[1]:
                        minimum = st.selectbox("Minimum allowed grade", grade_options, index=grade_options.index(profile["minimum"]), disabled=not enabled, key=f"grade_min_v5:{scope}")
                    with controls[2]:
                        maximum = st.selectbox("Maximum allowed grade", grade_options, index=grade_options.index(profile["maximum"]), disabled=not enabled, key=f"grade_max_v5:{scope}")
                    target_values.append(int(target))
                    if enabled:
                        site_grade_ranges[site] = (minimum, maximum)
                        if grade_to_number(minimum) > grade_to_number(maximum):
                            st.error(f"{site}: minimum grade must not exceed maximum grade.")
            sites_ready = all(grade_to_number(bounds[0]) <= grade_to_number(bounds[1]) for bounds in site_grade_ranges.values())
    else:
        st.info("Upload the Students workbook to populate site targets and observed grade ranges.")

    st.divider()
    st.subheader("Step 3 · Choose the Attendance Cutoff")
    today = pd.Timestamp.now("America/New_York").normalize().tz_localize(None)
    last_friday = (today - pd.Timedelta(days=(today.weekday() - 4) % 7)).date()
    cutoff_date = st.date_input("Count attendance strictly before this date", value=last_friday, key="cutoff_date_v5")
    st.caption("The cutoff date itself is excluded. The report also retains all to-date counts and all to-date missing dates. An occurrence is missing attendance only when Count Enrolled > 0 and Present + Excused + Unexcused = 0.")
    output_label = st.text_input("Institution name for the download filename", value=detected_institution or "Institution", key=f"institution_filename_v5:{detected_institution or 'pending'}")
    st.caption("The institution detected from the upload controls report rules; this name only labels the downloaded file.")

    ready = (sites_ready and cutoff_date is not None and all(value is not None for value in (students_bytes, adults_bytes, all_bytes, program_schedule_bytes)))
    fingerprint = hashlib.sha256()
    fingerprint.update(upload_key.encode())
    fingerprint.update(repr((output_label, target_values, str(cutoff_date), sorted(site_grade_ranges.items()))).encode())
    current_key = fingerprint.hexdigest()
    if st.session_state.get("report_input_key") != current_key:
        for key in ("output_bytes", "report_input_key", "output_filename", "report_upload_key"):
            st.session_state.pop(key, None)

    st.divider()
    st.subheader("Step 4 · Generate Report")
    st.caption("Duplicated Site / Activity / Session names appear in Attendance Date Review. Their program-schedule counts are excluded, and their attendance fields display NA due to duplicated session names.")
    if not ready:
        st.warning("Upload all four .xlsx files and check the site inputs before generating.")
    if st.button("🚀 Generate Report", disabled=not ready, type="primary"):
        st.session_state.pop("output_bytes", None)
        stage = ["Reading uploaded workbooks"]
        with st.status("Running pipeline…", expanded=True) as status:
            def progress(message):
                stage[0] = message
                st.write(message)
            try:
                data = build_report(
                    students_bytes, adults_bytes, all_bytes, target_values,
                    progress=progress, program_schedule_bytes=program_schedule_bytes,
                    cutoff_date=cutoff_date, site_grade_ranges=site_grade_ranges,
                )
                st.session_state.output_bytes = data
                safe_label = re.sub(r'[\\/:*?"<>|]', '_', output_label.strip()).replace(' ', '_') or "Institution"
                date_str = today.strftime("%Y%m%d")
                st.session_state.output_filename = f"WeeklyUpdates_{safe_label}_{date_str}.xlsx"
                st.session_state.report_input_key = current_key
                st.session_state.report_upload_key = upload_key
                status.update(label="✅ Report ready!", state="complete")
            except Exception as exc:
                status.update(label="❌ Report could not be generated", state="error")
                st.error(f"{stage[0]}: {exc}")
                st.caption("Check the named input report and its headers. No report was generated from these inputs.")

    if st.session_state.get("output_bytes") is not None:
        st.success("Your weekly report is ready.")
        st.download_button("⬇️ Download report", data=st.session_state.output_bytes,
                           file_name=st.session_state.output_filename,
                           mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                           type="primary")


if __name__ == "__main__":
    main()
