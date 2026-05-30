#!/usr/bin/env python3
"""
Cattle Insurance Policy Report Generator
Generates 3 Excel reports from large CSV data

Usage: python report_generator.py <input_csv_file> [date_filter for report3 e.g. 2026-04-08]
"""

import pandas as pd
import numpy as np
import sys
import os
from datetime import datetime
from openpyxl import Workbook
from openpyxl.styles import PatternFill, Font, Alignment, Border, Side
from openpyxl.utils import get_column_letter

# ============================================================
# POLICY STATUS DISPLAY NAMES -> possible CSV values
# Adjust if your data has different spellings
# ============================================================
STATUS_DISPLAY_NAMES = [
    'CM policy generated',
    'Revert by agent (Pending with doctor)',
    'Policy rejected by district',
    'Photo pending with agent',
    'Pull back (Pending with doctor)',
    'Revert by district',
    'Pending with district',
]

STATUS_CSV_VALUES = {
    'CM policy generated':                    'CM policy generated',
    'Revert by agent (Pending with doctor)':  'Reverted by agent )',
    'Policy rejected by district':            'Policy rejected by district',
    'Photo pending with agent':               'Photo pending',
    'Pull back (Pending with doctor)':        'Pulled back by doctor',
    'Revert by district':                     'Reverted by district',
    'Pending with district':                  'Pending with district',
}

# ============================================================
# COLOUR CONSTANTS
# ============================================================
C_RED       = "FF0000"
C_YELLOW    = "FFFF00"
C_GREEN     = "92D050"
C_DARK_GREEN= "375623"
C_BLUE_HDR  = "1F4E79"
C_LIGHT_HDR = "2E75B6"
C_ORANGE    = "FF6600"
C_WHITE     = "FFFFFF"
C_BLACK     = "000000"
C_TOTAL_BG  = "C6EFCE"
C_GREY      = "D9D9D9"

def _fill(hex_color):
    return PatternFill(start_color=hex_color, end_color=hex_color, fill_type="solid")

def _font(color=C_BLACK, bold=False, size=10, name="Arial"):
    return Font(color=color, bold=bold, size=size, name=name)

def _border():
    t = Side(style='thin')
    return Border(left=t, right=t, top=t, bottom=t)

def _align(h='center', v='center', wrap=True):
    return Alignment(horizontal=h, vertical=v, wrap_text=wrap)

BORDER = _border()


# ============================================================
# HELPERS
# ============================================================

def auto_col_width(ws, min_w=8, max_w=35):
    for col in ws.columns:
        best = min_w
        for cell in col:
            if cell.value is not None:
                best = max(best, len(str(cell.value)) + 2)
        ws.column_dimensions[get_column_letter(col[0].column)].width = min(best, max_w)


def style_header(cell, text=None, bg=C_BLUE_HDR):
    if text is not None:
        cell.value = text
    cell.fill = _fill(bg)
    cell.font = _font(C_WHITE, bold=True, size=10)
    cell.alignment = _align()
    cell.border = BORDER


def style_total(cell):
    cell.fill = _fill(C_TOTAL_BG)
    cell.font = _font(bold=True)
    cell.alignment = _align()
    cell.border = BORDER


def style_data(cell, bg=None):
    if bg:
        cell.fill = _fill(bg)
    cell.alignment = _align()
    cell.border = BORDER
    cell.font = _font()


def get_status_color(col_name, value):
    """Return fill color based on column and value for report 1 & 2."""
    if col_name in ('CM policy generated', 'Total Fit Cattle', 'Unique Surveyor'):
        return C_GREEN if value > 0 else C_GREY
    if col_name == 'Total Cattle':
        return None  # default
    # Pending/rejection columns → red if non-zero
    return C_RED if value > 0 else None


# ============================================================
# DATA LOADING
# ============================================================

def load_csv(filepath):
    print(f"[INFO] Loading {filepath} …")
    chunks = []
    total = 0
    for chunk in pd.read_csv(
        filepath,
        chunksize=200_000,
        dtype=str,          # read everything as string first
        low_memory=False,
        encoding='utf-8',
        on_bad_lines='warn',
    ):
        chunks.append(chunk)
        total += len(chunk)
        print(f"  Loaded {total:,} rows …", end='\r')
    print(f"\n[INFO] Total rows loaded: {total:,}")
    df = pd.concat(chunks, ignore_index=True)

    # Strip whitespace from all string columns
    str_cols = df.select_dtypes(include='object').columns
    df[str_cols] = df[str_cols].apply(lambda c: c.str.strip())

    # Normalise key columns
    df['district']     = df['district'].fillna('Unknown')
    df['policystatus'] = df['policystatus'].fillna('')
    df['drstatus']     = df['drstatus'].fillna('')
    df['agentstatus']  = df['agentstatus'].fillna('')
    df['policyno']     = df['policyno'].fillna('')
    df['agentssoid']   = df['agentssoid'].fillna('')
    df['drssoid']      = df['drssoid'].fillna('')
    df['drname']       = df['drname'].fillna('')
    df['drmobno']      = df['drmobno'].fillna('')

    # Parse dates
    for col in ('drworkdate', 'agentsurveyeddate', 'policystartdate'):
        if col in df.columns:
            df[col] = pd.to_datetime(df[col], errors='coerce').dt.date

    return df


def apply_fit_filters(df):
    """Three base filters that define 'fit/completed' cattle."""
    mask = (
        (df['drstatus'] == 'My Concern cattle is fit') &
        (df['agentstatus'] == 'Photo Completed') &
        (df['policyno'] != '') &
        (df['policyno'] != '0')
    )
    return df[mask]


def map_status(series):
    """Map raw policystatus values to display names."""
    rev = {v: k for k, v in STATUS_CSV_VALUES.items()}
    return series.map(rev).fillna(series)  # keep original if no mapping


# ============================================================
# REPORT 1 — District-wise summary
# ============================================================

def build_report1(wb, df):
    ws = wb.create_sheet("Report 1 - District Summary")

    # ── Columns ──────────────────────────────────────────────
    headers = (
        ['District', 'Unique Surveyor', 'CM policy generated',
         'Revert by agent\n(Pending with doctor)', 'Policy rejected\nby district',
         'Photo pending\nwith agent', 'Pull back\n(Pending with doctor)',
         'Revert by\ndistrict', 'Pending with\ndistrict',
         'Total Fit Cattle', 'Total Cattle']
    )

    # ── Compute per district ──────────────────────────────────
    districts = sorted(df['district'].unique())
    rows = []
    for dist in districts:
        sub = df[df['district'] == dist]
        sub_fit = apply_fit_filters(sub)

        row = {'District': dist}
        row['Unique Surveyor']   = sub['agentssoid'].nunique()
        row['Total Cattle']      = len(sub)
        row['Total Fit Cattle']  = len(sub_fit)

        for disp, csv_val in STATUS_CSV_VALUES.items():
            row[disp] = (sub['policystatus'] == csv_val).sum()

        rows.append(row)

    data_df = pd.DataFrame(rows)

    # ── Totals row ────────────────────────────────────────────
    total_row = {'District': 'Total'}
    for col in data_df.columns[1:]:
        total_row[col] = data_df[col].sum() if col != 'Unique Surveyor' \
                         else df['agentssoid'].nunique()
    rows_with_total = [total_row] + rows

    # ── Write to sheet ────────────────────────────────────────
    ws.row_dimensions[1].height = 40
    ws.freeze_panes = 'A2'

    # Header
    for ci, h in enumerate(headers, 1):
        c = ws.cell(row=1, column=ci)
        display = h.replace('\n', ' ')
        style_header(c, h)

    col_keys = [
        'District', 'Unique Surveyor',
        'CM policy generated',
        'Revert by agent (Pending with doctor)',
        'Policy rejected by district',
        'Photo pending with agent',
        'Pull back (Pending with doctor)',
        'Revert by district',
        'Pending with district',
        'Total Fit Cattle', 'Total Cattle'
    ]

    for ri, row in enumerate(rows_with_total, 2):
        is_total = (ri == 2)
        for ci, key in enumerate(col_keys, 1):
            c = ws.cell(row=ri, column=ci, value=row.get(key, 0))
            if is_total:
                style_total(c)
                if ci == 1:
                    c.fill = _fill(C_GREEN)
                    c.font = _font(C_WHITE, bold=True)
            else:
                val = row.get(key, 0)
                if ci == 1:
                    c.fill = _fill(C_LIGHT_HDR)
                    c.font = _font(C_WHITE, bold=True)
                    c.alignment = _align(h='left')
                    c.border = BORDER
                elif key in ('Total Fit Cattle', 'Total Cattle', 'Unique Surveyor'):
                    style_data(c)
                else:
                    bg = C_RED if val > 0 else None
                    if key == 'CM policy generated':
                        bg = C_GREEN if val > 0 else None
                    style_data(c, bg=bg)
                    if bg:
                        c.font = _font(C_WHITE if bg == C_RED else C_BLACK)

    auto_col_width(ws)
    ws.column_dimensions['A'].width = 22
    print(f"[INFO] Report 1 done — {len(districts)} districts")


# ============================================================
# REPORT 2 — Date + District summary
# ============================================================

def build_report2(wb, df):
    ws = wb.create_sheet("Report 2 - Date District")

    date_col = 'drworkdate' if 'drworkdate' in df.columns else 'agentsurveyeddate'
    df2 = df.copy()
    df2['_date'] = df2[date_col]
    df2 = df2[df2['_date'].notna()]

    headers = (
        ['Date', 'District', 'Unique Surveyor', 'CM policy generated',
         'Revert by agent\n(Pending with doctor)', 'Policy rejected\nby district',
         'Photo pending\nwith agent', 'Pull back\n(Pending with doctor)',
         'Revert by\ndistrict', 'Pending with\ndistrict',
         'Total Fit Cattle', 'Total Cattle']
    )
    col_keys = [
        '_date', 'district', 'Unique Surveyor',
        'CM policy generated',
        'Revert by agent (Pending with doctor)',
        'Policy rejected by district',
        'Photo pending with agent',
        'Pull back (Pending with doctor)',
        'Revert by district',
        'Pending with district',
        'Total Fit Cattle', 'Total Cattle'
    ]

    ws.row_dimensions[1].height = 40
    ws.freeze_panes = 'A2'
    for ci, h in enumerate(headers, 1):
        style_header(ws.cell(row=1, column=ci), h)

    dates = sorted(df2['_date'].unique())
    ri = 2
    for dt in dates:
        sub_date = df2[df2['_date'] == dt]
        districts = sorted(sub_date['district'].unique())

        # Date-level total row
        dt_fit = apply_fit_filters(sub_date)
        dt_total_row = {
            '_date': str(dt), 'district': '— Total —',
            'Unique Surveyor': sub_date['agentssoid'].nunique(),
            'Total Cattle': len(sub_date),
            'Total Fit Cattle': len(dt_fit),
        }
        for disp, csv_val in STATUS_CSV_VALUES.items():
            dt_total_row[disp] = (sub_date['policystatus'] == csv_val).sum()

        # Write date total
        for ci, key in enumerate(col_keys, 1):
            c = ws.cell(row=ri, column=ci, value=dt_total_row.get(key, 0))
            style_total(c)
            if ci <= 2:
                c.fill = _fill(C_BLUE_HDR)
                c.font = _font(C_WHITE, bold=True)
                c.alignment = _align(h='center' if ci == 1 else 'left')
        ri += 1

        # Per district rows
        for dist in districts:
            sub = sub_date[sub_date['district'] == dist]
            sub_fit = apply_fit_filters(sub)
            row = {
                '_date': str(dt), 'district': dist,
                'Unique Surveyor': sub['agentssoid'].nunique(),
                'Total Cattle': len(sub),
                'Total Fit Cattle': len(sub_fit),
            }
            for disp, csv_val in STATUS_CSV_VALUES.items():
                row[disp] = (sub['policystatus'] == csv_val).sum()

            for ci, key in enumerate(col_keys, 1):
                val = row.get(key, 0)
                c = ws.cell(row=ri, column=ci, value=val)
                if ci == 1:
                    c.fill = _fill(C_GREY)
                    c.font = _font(bold=False)
                    c.alignment = _align()
                    c.border = BORDER
                elif ci == 2:
                    c.fill = _fill(C_LIGHT_HDR)
                    c.font = _font(C_WHITE)
                    c.alignment = _align(h='left')
                    c.border = BORDER
                else:
                    if key == 'CM policy generated':
                        bg = C_GREEN if val > 0 else None
                    elif key in ('Total Fit Cattle', 'Total Cattle', 'Unique Surveyor'):
                        bg = None
                    else:
                        bg = C_RED if val > 0 else None
                    style_data(c, bg=bg)
                    if bg:
                        c.font = _font(C_WHITE if bg == C_RED else C_BLACK)
            ri += 1

    auto_col_width(ws)
    ws.column_dimensions['A'].width = 14
    ws.column_dimensions['B'].width = 22
    print(f"[INFO] Report 2 done — {len(dates)} dates")


# ============================================================
# REPORT 3 — Doctor-level performance (mirrors the SQL query)
# ============================================================

def build_report3(wb, df, date_filter=None):
    ws = wb.create_sheet("Report 3 - Doctor Performance")

    # fitcattle = 1 if drstatus == 'My Concern cattle is fit'
    df3 = df.copy()
    date_col = 'drworkdate'
    df3['_date'] = df3[date_col]
    df3 = df3[df3['_date'].notna()]

    if date_filter:
        df3 = df3[df3['_date'] == pd.to_datetime(date_filter).date()]
        print(f"[INFO] Report 3 filtered to date: {date_filter}")

    df3['fitcattle'] = (df3['drstatus'] == 'My Concern cattle is fit').astype(int)

    # Inner aggregation: sum fitcattle per date+district+drssoid
    inner = (
        df3.groupby(['_date', 'district', 'drssoid'])
        .agg(cattle_count=('fitcattle', 'sum'))
        .reset_index()
    )

    # DR lookup
    dr_lookup = (
        df3.groupby('drssoid')
        .agg(drname=('drname', 'first'), drmobno=('drmobno', 'first'))
        .reset_index()
    )

    # Outer aggregation: average cattle count per date+district+drssoid
    # (matches SQL: round(sum(CattleCount) / count(distinct Date), 2))
    outer = (
        inner.groupby(['_date', 'district', 'drssoid'])
        .agg(total_cattle=('cattle_count', 'sum'), date_count=('_date', 'count'))
        .reset_index()
    )
    outer['avg_cattle'] = (outer['total_cattle'] / outer['date_count']).round(2)
    outer['gt_50'] = (outer['avg_cattle'] > 50).astype(int)
    outer['gt_20'] = (outer['avg_cattle'] > 20).astype(int)
    outer['gt_10'] = (outer['avg_cattle'] > 10).astype(int)
    outer['lt_10'] = (outer['avg_cattle'] < 10).astype(int)

    # Merge dr info
    result = outer.merge(dr_lookup, on='drssoid', how='left')
    result = result.sort_values('avg_cattle', ascending=False).reset_index(drop=True)

    headers = [
        'Date', 'District', 'Dr SSO ID', 'Doctor Name', 'Doctor Mobile',
        'Avg Cattle Count', '>50', '>20', '>10', '<10'
    ]
    col_keys = [
        '_date', 'district', 'drssoid', 'drname', 'drmobno',
        'avg_cattle', 'gt_50', 'gt_20', 'gt_10', 'lt_10'
    ]

    ws.row_dimensions[1].height = 35
    ws.freeze_panes = 'A2'
    for ci, h in enumerate(headers, 1):
        style_header(ws.cell(row=1, column=ci), h)

    flag_colors = {
        'gt_50': C_DARK_GREEN,
        'gt_20': C_GREEN,
        'gt_10': C_YELLOW,
        'lt_10': C_RED,
    }

    for ri, (_, row) in enumerate(result.iterrows(), 2):
        avg = row['avg_cattle']
        for ci, key in enumerate(col_keys, 1):
            val = row.get(key, '')
            c = ws.cell(row=ri, column=ci, value=val)

            if key == 'avg_cattle':
                if avg > 50:
                    bg = C_DARK_GREEN; fc = C_WHITE
                elif avg > 20:
                    bg = C_GREEN; fc = C_BLACK
                elif avg > 10:
                    bg = C_YELLOW; fc = C_BLACK
                else:
                    bg = C_RED; fc = C_WHITE
                c.fill = _fill(bg)
                c.font = _font(fc, bold=True)
                c.alignment = _align()
                c.border = BORDER
            elif key in flag_colors:
                if int(val) == 1:
                    c.fill = _fill(flag_colors[key])
                    c.font = _font(C_WHITE if key in ('gt_50', 'lt_10') else C_BLACK, bold=True)
                style_data(c)
            elif ci == 1:
                style_data(c, C_GREY)
            elif ci == 2:
                c.fill = _fill(C_LIGHT_HDR)
                c.font = _font(C_WHITE)
                c.alignment = _align(h='left')
                c.border = BORDER
            else:
                style_data(c)

    # Legend at bottom
    legend_row = len(result) + 4
    ws.cell(row=legend_row, column=1, value="Legend:").font = _font(bold=True)
    for ci, (label, col) in enumerate([
        ('Avg > 50 (Excellent)', C_DARK_GREEN),
        ('Avg > 20 (Good)', C_GREEN),
        ('Avg > 10 (Average)', C_YELLOW),
        ('Avg < 10 (Low)', C_RED),
    ], 1):
        c = ws.cell(row=legend_row + 1, column=ci, value=label)
        c.fill = _fill(col)
        c.font = _font(C_WHITE if col in (C_DARK_GREEN, C_RED) else C_BLACK, bold=True)
        c.alignment = _align()
        c.border = BORDER

    auto_col_width(ws)
    ws.column_dimensions['A'].width = 14
    ws.column_dimensions['B'].width = 22
    ws.column_dimensions['D'].width = 24
    print(f"[INFO] Report 3 done — {len(result):,} rows")


# ============================================================
# MAIN
# ============================================================

def main():
    if len(sys.argv) < 2:
        print("Usage: python report_generator.py <input.csv> [date_for_report3]")
        sys.exit(1)

    input_csv   = sys.argv[1]
    date_filter = sys.argv[2] if len(sys.argv) > 2 else None

    if not os.path.exists(input_csv):
        print(f"[ERROR] File not found: {input_csv}")
        sys.exit(1)

    df = load_csv(input_csv)

    # Discover actual policy statuses in data and warn if unmapped
    actual_statuses = df['policystatus'].value_counts()
    print("\n[INFO] Policy statuses found in data:")
    for s, cnt in actual_statuses.items():
        print(f"  {cnt:>8,}  {s!r}")

    wb = Workbook()
    wb.remove(wb.active)  # remove default sheet

    print("\n[INFO] Building Report 1 …")
    build_report1(wb, df)

    print("[INFO] Building Report 2 …")
    build_report2(wb, df)

    print("[INFO] Building Report 3 …")
    build_report3(wb, df, date_filter)

    # ── Summary sheet ─────────────────────────────────────────
    ws_sum = wb.create_sheet("README", 0)
    info = [
        ("Report Generator", "Cattle Insurance Policy Reports"),
        ("Generated on",     datetime.now().strftime("%Y-%m-%d %H:%M:%S")),
        ("Source file",      os.path.basename(input_csv)),
        ("Total rows",       f"{len(df):,}"),
        ("", ""),
        ("Report 1", "District-wise count of 7 policy statuses + Fit/Total cattle"),
        ("Report 2", "Date + District-wise (same metrics as Report 1)"),
        ("Report 3", "Doctor-level avg cattle/day with >50 / >20 / >10 / <10 flags"),
        ("", ""),
        ("Fit Cattle Filters", "drstatus='My Concern cattle is fit'"),
        ("",                   "agentstatus='Photo Completed'"),
        ("",                   "policyno IS NOT NULL"),
    ]
    for ri, (k, v) in enumerate(info, 1):
        a = ws_sum.cell(row=ri, column=1, value=k)
        b = ws_sum.cell(row=ri, column=2, value=v)
        if k and ri in (1, 6, 7, 8):
            a.font = _font(bold=True)
        a.alignment = _align(h='left', wrap=False)
        b.alignment = _align(h='left', wrap=False)
    ws_sum.column_dimensions['A'].width = 28
    ws_sum.column_dimensions['B'].width = 55

    # ── Save ──────────────────────────────────────────────────
    base = os.path.splitext(os.path.basename(input_csv))[0]
    out_path = os.path.join(os.path.dirname(input_csv) or ".", f"{base}_reports.xlsx")
    wb.save(out_path)
    print(f"\n[SUCCESS] Reports saved to: {out_path}")
    return out_path


if __name__ == "__main__":
    main()