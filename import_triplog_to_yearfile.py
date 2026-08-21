from __future__ import annotations


import tkinter as tk
from tkinter import filedialog as fd


import calendar
import math
import sys
from datetime import date, datetime, timedelta, time
from pathlib import Path
from typing import Dict, Iterable, List, Tuple

import pandas as pd
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.table import Table, TableStyleInfo
from openpyxl.workbook.properties import CalcProperties



YEAR_DEFAULT = 2026
MONTH_NAMES = [
    "Januari", "Februari", "Mars", "April", "Maj", "Juni",
    "Juli", "Augusti", "September", "Oktober", "November", "December"
]

BLUE_FILL = PatternFill("solid", fgColor="DCE6F1")
GREEN_FILL = PatternFill("solid", fgColor="E2F0D9")
GRAY_FILL = PatternFill("solid", fgColor="E7E6E6")
PURPLE_FILL = PatternFill("solid", fgColor="E4DFEC")
TEAL_FILL = PatternFill("solid", fgColor="D9EAF7")
ORANGE_FILL = PatternFill("solid", fgColor="FCE4D6")
HEADER_FILL = PatternFill("solid", fgColor="1F4E78")
HEADER_FONT = Font(color="FFFFFF", bold=True)
BOLD = Font(bold=True)
THIN = Side(style="thin", color="BFBFBF")
BORDER_BOTTOM = Border(bottom=Side(style="medium", color="7F7F7F"))
CENTER = Alignment(horizontal="center", vertical="center")
LEFT = Alignment(horizontal="left", vertical="center")

TRIP_HEADERS = [
    "Kategori", "Startade", "Mätarställning start (km)", "Startposition",
    "Stannade", "Mätarställning slut (km)", "Slutdestination", "Tid",
    "Avstånd (km)", "Bränsleåtgång (liter)", "Titel", "Anteckningar", "Nyckel"
]



def round_up_to_hour(dt: datetime) -> datetime:
    """Rundar upp till nästa hela timme, om inte redan exakt hel timme."""
    if dt.minute == 0 and dt.second == 0 and dt.microsecond == 0:
        return dt.replace(minute=0, second=0, microsecond=0)
    return (dt.replace(minute=0, second=0, microsecond=0) + timedelta(hours=1))


def round_down_to_hour(dt: datetime) -> datetime:
    """Rundar ned till föregående hela timme."""
    return dt.replace(minute=0, second=0, microsecond=0)

def is_koping_location(text: str) -> bool:
    if not text:
        return False
    text = str(text).strip().lower()
    keywords = ["köping", "volvo köping", "kundadress här"]
    return any(k in text for k in keywords)

def iso_week_count(year: int) -> int:
    return date(year, 12, 28).isocalendar().week


def safe_float(v) -> float:
    if v is None or (isinstance(v, float) and math.isnan(v)):
        return 0.0
    try:
        return float(v)
    except Exception:
        return 0.0


def normalize_trip_file(path: Path) -> pd.DataFrame:
    try:
        df = pd.read_excel(path, sheet_name=0)
    except Exception as e:
        raise ValueError(f"Kunde inte läsa Excel-filen: {path}") from e

    required = [
        "Kategori",
        "Startade",
        "Mätarställning start (km)",
        "Startposition",
        "Stannade",
        "Mätarställning slut (km)",
        "Slutdestination",
        "Tid",
        "Avstånd (km)",
        "Bränsleåtgång (liter)",
        "Anteckningar",
    ]

    optional = [
        "Titel",
    ]

    missing_required = [c for c in required if c not in df.columns]
    if missing_required:
        found = list(df.columns)
        raise ValueError(
            "Den valda filen verkar inte vara en giltig körjournal-export.\n"
            f"Fil: {path}\n\n"
            f"Saknade obligatoriska kolumner: {missing_required}\n\n"
            f"Hittade kolumner: {found}"
        )

    for col in optional:
        if col not in df.columns:
            df[col] = ""

    expected_order = [
        "Kategori",
        "Startade",
        "Mätarställning start (km)",
        "Startposition",
        "Stannade",
        "Mätarställning slut (km)",
        "Slutdestination",
        "Tid",
        "Avstånd (km)",
        "Bränsleåtgång (liter)",
        "Titel",
        "Anteckningar",
    ]

    df = df[expected_order].copy()

    df["Startade"] = pd.to_datetime(df["Startade"], errors="coerce")
    df["Stannade"] = pd.to_datetime(df["Stannade"], errors="coerce")
    df = df.dropna(subset=["Startade", "Stannade"]).copy()

    df["Kategori"] = df["Kategori"].fillna("").astype(str).str.strip()

    # Hanterar både 83,5 och 83.5
    df["Avstånd (km)"] = (
        df["Avstånd (km)"]
        .astype(str)
        .str.replace(",", ".", regex=False)
    )
    df["Avstånd (km)"] = pd.to_numeric(df["Avstånd (km)"], errors="coerce").fillna(0)

    df["Nyckel"] = (
        df["Kategori"].astype(str) + "|" +
        df["Startade"].dt.strftime("%Y-%m-%d %H:%M:%S") + "|" +
        df["Stannade"].dt.strftime("%Y-%m-%d %H:%M:%S") + "|" +
        df["Avstånd (km)"].round(3).astype(str)
    )

    return df.sort_values("Startade")

def aggregate_daily(df: pd.DataFrame, year: int) -> Dict[date, Dict[str, object]]:
    """Sammanställ körjournal per dag.

    Viktigt: arbetstid räknas i första hand som tidigare från ankomst till och
    avfärd från Köping. Om bilen/journalen visar "Adress saknas" eller annan
    plats utan ordet Köping på en arbetsresa används arbetsresorna ändå som
    fallback:
      - första arbetsresans ankomsttid blir startkandidat
      - sista arbetsresans starttid blir slutkandidat

    Det gör att arbetsdagar inte försvinner bara för att Volvos/Köpings-adressen
    saknas i körjournalen.
    """
    year_df = df[df["Startade"].dt.year == year].copy()
    out: Dict[date, Dict[str, object]] = {}

    if year_df.empty:
        return out

    year_df = year_df.sort_values("Startade")

    for work_date, grp in year_df.groupby(year_df["Startade"].dt.date):
        work = grp[grp["Kategori"].str.lower().str.contains("arbete", na=False)].copy()
        private = grp[grp["Kategori"].str.lower().str.contains("privat", na=False)].copy()

        row = {
            "kj_start": None,
            "kj_end": None,
            "work_km": round(work["Avstånd (km)"].sum() / 10, 2),
            "private_km": round(private["Avstånd (km)"].sum() / 10, 2),
            "work_trip_count": int(len(work)),
            "private_trip_count": int(len(private)),
            "start_source": "",
            "end_source": "",
        }

        if not work.empty:
            work["Startposition"] = work["Startposition"].fillna("").astype(str)
            work["Slutdestination"] = work["Slutdestination"].fillna("").astype(str)

            arrivals_koping = work[work["Slutdestination"].apply(is_koping_location)].copy()
            departures_koping = work[work["Startposition"].apply(is_koping_location)].copy()

            # START: föredra ankomst till Köping, annars använd första arbetsresans ankomst.
            if not arrivals_koping.empty:
                first_arrival = arrivals_koping["Stannade"].min()
                row["start_source"] = "Köping"
            else:
                first_arrival = work["Stannade"].min()
                row["start_source"] = "Fallback: första Arbete-rad"

            if pd.notna(first_arrival):
                # Fredagsregel: före 14:00 => starttid 13:00
                if work_date.weekday() == 4 and time(6, 0) <= first_arrival.time() < time(14, 0):
                    row["kj_start"] = time(13, 0)
                else:
                    rounded_start = round_up_to_hour(first_arrival)
                    row["kj_start"] = rounded_start.time().replace(second=0, microsecond=0)

            # SLUT: föredra avfärd från Köping, annars använd sista arbetsresans start.
            if not departures_koping.empty:
                last_departure = departures_koping["Startade"].max()
                row["end_source"] = "Köping"
            else:
                last_departure = work["Startade"].max()
                row["end_source"] = "Fallback: sista Arbete-rad"

            if pd.notna(last_departure):
                rounded_end = round_down_to_hour(last_departure)
                row["kj_end"] = rounded_end.time().replace(second=0, microsecond=0)

            # Skydd mot dagar där bara en enkelresa finns. Exempel: morgonresa till jobbet
            # utan hemresa ska inte bli 22 timmar bara för att sluttiden ligger före starttiden.
            # Rimliga nattpass över midnatt tillåts om spannet är högst 18 timmar.
            if row["kj_start"] is not None and row["kj_end"] is not None:
                dt_start = datetime.combine(work_date, row["kj_start"])
                dt_end = datetime.combine(work_date, row["kj_end"])
                if dt_end < dt_start:
                    duration_hours = (dt_end + timedelta(days=1) - dt_start).total_seconds() / 3600
                    if duration_hours <= 0 or duration_hours > 18:
                        row["kj_end"] = None
                        row["end_source"] = "Saknas/osäker"

        out[work_date] = row

    return out


def base_style(ws):
    ws.sheet_view.showGridLines = False


def apply_header(ws, row: int, start_col: int, end_col: int):
    for col in range(start_col, end_col + 1):
        cell = ws.cell(row, col)
        cell.fill = HEADER_FILL
        cell.font = HEADER_FONT
        cell.alignment = CENTER
        cell.border = Border(bottom=THIN)


def format_time_cell(cell):
    cell.number_format = "hh:mm"


def format_hour_cell(cell):
    cell.number_format = '0.00'


def format_mil_cell(cell):
    cell.number_format = '0.0'


def make_table(ws, ref: str, name: str):
    table = Table(displayName=name, ref=ref)
    style = TableStyleInfo(name="TableStyleMedium2", showFirstColumn=False, showLastColumn=False, showRowStripes=True, showColumnStripes=False)
    table.tableStyleInfo = style
    ws.add_table(table)


def create_template(workbook_path: Path, year: int = YEAR_DEFAULT):
    wb = Workbook()
    wb.remove(wb.active)
    wb.calculation = CalcProperties(calcMode="auto", fullCalcOnLoad=True, forceFullCalc=True)

    # Overview
    ws = wb.create_sheet("Översikt")
    base_style(ws)
    ws["A1"] = f"Tidlogg {year}"
    ws["A1"].font = Font(size=16, bold=True)
    ws["A3"] = "Den här filen är gjord för att fungera tillsammans med Python-skriptet import_triplog_to_yearfile.py."
    ws["A4"] = "Flöde: importera ny körjournal -> skriptet fyller på rådata och dagdata -> Excel räknar veckor, månader, OB och övertid."
    ws["A6"] = "År"
    ws["B6"] = year
    ws["A8"] = "Nyckeltal"
    ws["A8"].font = BOLD
    stats = [
        ("A10", "Totala timmar"), ("A11", "Totala OB-timmar"), ("A12", "Total övertid"),
        ("D10", "Arbetsmil"), ("D11", "Privata mil"), ("D12", "Antal arbetsdagar")
    ]
    for cell, label in stats:
        ws[cell] = label
        ws[cell].font = BOLD
        ws[cell].fill = TEAL_FILL
    ws["B10"] = "=SUM(Veckosammanställning!B2:B200)+SUM(Specialfall!D2:D2000)"
    ws["B11"] = "=SUM(Veckosammanställning!C2:C200)+SUM(Specialfall!E2:E2000)"
    ws["B12"] = "=SUM(Veckosammanställning!D2:D200)+SUM(Specialfall!F2:F2000)"
    ws["E10"] = "=SUM(Dagdata!G2:G370)+SUM(Specialfall!G2:G2000)"
    ws["E11"] = "=SUM(Dagdata!H2:H370)+SUM(Specialfall!H2:H2000)"
    ws["E12"] = "=COUNTIF(Dagdata!P2:P370,\">0\")"
    for c in ["B10", "B11", "B12"]:
        format_hour_cell(ws[c])
    for c in ["E10", "E11"]:
        format_mil_cell(ws[c])
    ws.column_dimensions["A"].width = 23
    ws.column_dimensions["B"].width = 14
    ws.column_dimensions["D"].width = 18
    ws.column_dimensions["E"].width = 14

    # Settings
    ws = wb.create_sheet("Inställningar")
    base_style(ws)
    ws["A1"] = "Inställningar"
    ws["A1"].font = Font(size=14, bold=True)
    headers = ["Parameter", "Värde", "Beskrivning"]
    for i, h in enumerate(headers, start=1):
        ws.cell(3, i, h)
    apply_header(ws, 3, 1, 3)
    rows = [
        ("År", year, "Året som dagdata och sammanställningar bygger på"),
        ("OB start kväll", datetime(2000, 1, 1, 20, 0).time(), "OB börjar kvällstid"),
        ("OB slut morgon", datetime(2000, 1, 1, 7, 0).time(), "OB slutar på morgonen"),
        ("Normal arbetstid per dag", 8, "Används bara som referens i filen"),
        ("Övertidströskel per vecka", 40, "All tid över detta i samma ISO-vecka räknas som övertid"),
        ("Standard rast (timmar)", 0, "Kan fyllas per dag i Dagdata i stället"),
    ]
    for r, vals in enumerate(rows, start=4):
        for c, v in enumerate(vals, start=1):
            ws.cell(r, c, v)
    format_time_cell(ws["B5"])
    format_time_cell(ws["B6"])
    ws.column_dimensions["A"].width = 28
    ws.column_dimensions["B"].width = 14
    ws.column_dimensions["C"].width = 52
    for r in range(4, 10):
        ws[f"A{r}"].fill = GRAY_FILL
        ws[f"B{r}"].fill = PURPLE_FILL if r in (5, 6, 8, 9) else GRAY_FILL

    # Raw trip log
    ws = wb.create_sheet("Körjournal")
    base_style(ws)
    for c, h in enumerate(TRIP_HEADERS, start=1):
        ws.cell(1, c, h)
    apply_header(ws, 1, 1, len(TRIP_HEADERS))
    widths = [14, 20, 18, 28, 20, 18, 28, 14, 14, 18, 18, 18, 34]
    for i, w in enumerate(widths, start=1):
        ws.column_dimensions[get_column_letter(i)].width = w
    ws.freeze_panes = "A2"

    # Daily data
    ws = wb.create_sheet("Dagdata")
    base_style(ws)
    daily_headers = [
    "Datum", "Vecka", "Månad", "Dag",
    "Ankomst Köping avr.", "Avfärd Köping avr.",
    "KJ arbetsmil", "KJ privat mil",
    "Start manuell", "Slut manuell", "Rast manuell h",
    "Arbetsmil manuell", "Privat mil manuell",
    "Start aktiv", "Slut aktiv", "Arbetstid h", "OB h", "Arbetsmil", "Privat mil", "Kommentar"
]
    for c, h in enumerate(daily_headers, start=1):
        ws.cell(1, c, h)
    apply_header(ws, 1, 1, len(daily_headers))
    ws.freeze_panes = "A2"
    start_row = 2
    day_count = 366 if calendar.isleap(year) else 365
    for idx in range(day_count):
        row = start_row + idx
        current = date(year, 1, 1) + timedelta(days=idx)
        ws.cell(row, 1, current)
        ws.cell(row, 2, current.isocalendar().week)
        ws.cell(row, 3, f"=TEXT(A{row},\"mmmm\")")
        ws.cell(row, 4, f"=TEXT(A{row},\"dddd\")")
        ws.cell(row, 11, f"")
        ws.cell(row, 14, f'=IF(I{row}<>"",I{row},IF(E{row}="","",E{row}))')
        ws.cell(row, 15, f'=IF(J{row}<>"",J{row},IF(F{row}="","",F{row}))')
        ws.cell(
    row,
    16,
    f'=IF(OR(N{row}="",O{row}=""),"",MAX(0,MOD(O{row}-N{row},1)*24-IF(K{row}="",IF(MOD(O{row}-N{row},1)*24<6,0,Inställningar!$B$9),K{row})))'
)
        ws.cell(row,17,f'=IF(OR(N{row}="",O{row}=""),"",MAX(0,MIN((O{row}*24)+IF(O{row}<N{row},24,0),Inställningar!$B$6*24)-MAX(N{row}*24,0))+MAX(0,MIN((O{row}*24)+IF(O{row}<N{row},24,0),24+Inställningar!$B$6*24)-MAX(N{row}*24,Inställningar!$B$5*24)))'
)
        ws.cell(row, 18, f'=IF(L{row}<>"",L{row},G{row})')
        ws.cell(row, 19, f'=IF(M{row}<>"",M{row},H{row})')
    for row in range(2, start_row + day_count):
        ws[f"A{row}"].number_format = "yyyy-mm-dd"
        for col in [5, 6, 9, 10, 14, 15]:
            format_time_cell(ws.cell(row, col))
        for col in [7, 8, 11, 12, 13, 16, 17, 18, 19]:
            ws.cell(row, col).number_format = '0.00'
        for col in [5, 6, 7, 8]:
            ws.cell(row, col).fill = GREEN_FILL
        for col in [9, 10, 11, 12, 13, 20]:
            ws.cell(row, col).fill = BLUE_FILL
        for col in [14, 15, 16, 17, 18, 19]:
            ws.cell(row, col).fill = TEAL_FILL
    widths = {"A": 12, "B": 8, "C": 12, "D": 11, "E": 10, "F": 10, "G": 12, "H": 12, "I": 11, "J": 11, "K": 9, "L": 14, "M": 14, "N": 11, "O": 11, "P": 11, "Q": 9, "R": 11, "S": 11, "T": 24}
    for col, width in widths.items():
        ws.column_dimensions[col].width = width
    make_table(ws, f"A1:T{day_count+1}", "DagdataTabell")

    # Special cases
    ws = wb.create_sheet("Specialfall")
    base_style(ws)
    special_headers = ["Datum", "Vecka", "Månad", "Extra timmar", "Extra OB", "Extra övertid", "Arbetsmil", "Privat mil", "Kommentar"]
    for c, h in enumerate(special_headers, start=1):
        ws.cell(1, c, h)
    apply_header(ws, 1, 1, len(special_headers))
    for row in range(2, 2001):
        ws.cell(row, 2, f'=IF(A{row}="","",ISOWEEKNUM(A{row}))')
        ws.cell(row, 3, f'=IF(A{row}="","",TEXT(A{row},"mmmm"))')
        ws.cell(row, 1).number_format = "yyyy-mm-dd"
        for col in [4, 5, 6, 7, 8]:
            ws.cell(row, col).number_format = '0.00'
            ws.cell(row, col).fill = BLUE_FILL
        for col in [1, 9]:
            ws.cell(row, col).fill = BLUE_FILL
        ws.cell(row, 2).fill = TEAL_FILL
        ws.cell(row, 3).fill = TEAL_FILL
    for col, width in {"A": 12, "B": 8, "C": 12, "D": 12, "E": 10, "F": 13, "G": 10, "H": 10, "I": 30}.items():
        ws.column_dimensions[col].width = width
    make_table(ws, "A1:I2000", "SpecialTabell")

    # Weekly summary
    ws = wb.create_sheet("Veckosammanställning")
    base_style(ws)
    headers = ["Vecka", "Timmar", "OB", "Övertid", "Arbetsmil", "Privat mil", "Special timmar", "Special OB", "Special OT"]
    for c, h in enumerate(headers, start=1):
        ws.cell(1, c, h)
    apply_header(ws, 1, 1, len(headers))
    weeks = iso_week_count(year)
    for row, week in enumerate(range(1, weeks + 1), start=2):
        ws.cell(row, 1, week)
        ws.cell(row, 2, f'=SUMIF(Dagdata!$B:$B,A{row},Dagdata!$P:$P)+SUMIF(Specialfall!$B:$B,A{row},Specialfall!$D:$D)')
        ws.cell(row, 3, f'=SUMIF(Dagdata!$B:$B,A{row},Dagdata!$Q:$Q)+SUMIF(Specialfall!$B:$B,A{row},Specialfall!$E:$E)')
        ws.cell(row, 7, f'=SUMIF(Specialfall!$B:$B,A{row},Specialfall!$D:$D)')
        ws.cell(row, 8, f'=SUMIF(Specialfall!$B:$B,A{row},Specialfall!$E:$E)')
        ws.cell(row, 9, f'=SUMIF(Specialfall!$B:$B,A{row},Specialfall!$F:$F)')
        ws.cell(row, 4, f'=MAX(0,B{row}-Inställningar!$B$8)+I{row}')
        ws.cell(row, 5, f'=SUMIF(Dagdata!$B:$B,A{row},Dagdata!$R:$R)+SUMIF(Specialfall!$B:$B,A{row},Specialfall!$G:$G)')
        ws.cell(row, 6, f'=SUMIF(Dagdata!$B:$B,A{row},Dagdata!$S:$S)+SUMIF(Specialfall!$B:$B,A{row},Specialfall!$H:$H)')
    for row in range(2, weeks + 2):
        for col in range(2, 10):
            ws.cell(row, col).number_format = '0.00'
    for col, width in {"A": 8, "B": 12, "C": 10, "D": 12, "E": 12, "F": 12, "G": 14, "H": 12, "I": 12}.items():
        ws.column_dimensions[col].width = width
    make_table(ws, f"A1:I{weeks+1}", "VeckoTabell")

    # Monthly summary
    ws = wb.create_sheet("Månadssammanställning")
    base_style(ws)

    headers = [
        "Månad", "Arbetsdagar", "Timmar", "OB", "Övertid",
        "Arbetsmil", "Privat mil", "Special timmar", "Special OB", "Special OT", "Veckor i månaden"
    ]
    for c, h in enumerate(headers, start=1):
        ws.cell(1, c, h)
    apply_header(ws, 1, 1, len(headers))

    for row, month_name in enumerate(MONTH_NAMES, start=2):
        ws.cell(row, 1, month_name)
        month_num = row - 1

        next_year = year + 1 if month_num == 12 else year
        next_month = 1 if month_num == 12 else month_num + 1

        # Antal arbetsdagar: dagar där arbetstid > 0 eller specialtimmar finns
        ws.cell(
            row, 2,
            f'=COUNTIFS(Dagdata!$A:$A,">="&DATE({year},{month_num},1),'
            f'Dagdata!$A:$A,"<"&DATE({next_year},{next_month},1),'
            f'Dagdata!$P:$P,">0")'
            f'+COUNTIFS(Specialfall!$A:$A,">="&DATE({year},{month_num},1),'
            f'Specialfall!$A:$A,"<"&DATE({next_year},{next_month},1),'
            f'Specialfall!$D:$D,">0")'
        )

        # Timmar
        ws.cell(
            row, 3,
            f'=SUMIFS(Dagdata!$P:$P,Dagdata!$A:$A,">="&DATE({year},{month_num},1),Dagdata!$A:$A,"<"&DATE({next_year},{next_month},1))'
            f'+SUMIFS(Specialfall!$D:$D,Specialfall!$A:$A,">="&DATE({year},{month_num},1),Specialfall!$A:$A,"<"&DATE({next_year},{next_month},1))'
        )

        # OB
        ws.cell(
            row, 4,
            f'=SUMIFS(Dagdata!$Q:$Q,Dagdata!$A:$A,">="&DATE({year},{month_num},1),Dagdata!$A:$A,"<"&DATE({next_year},{next_month},1))'
            f'+SUMIFS(Specialfall!$E:$E,Specialfall!$A:$A,">="&DATE({year},{month_num},1),Specialfall!$A:$A,"<"&DATE({next_year},{next_month},1))'
        )

        # Övertid = bara special OT om det är så du vill jobba
        ws.cell(
            row, 5,
            f'=SUMIFS(Specialfall!$F:$F,Specialfall!$A:$A,">="&DATE({year},{month_num},1),Specialfall!$A:$A,"<"&DATE({next_year},{next_month},1))'
        )

        # Arbetsmil
        ws.cell(
            row, 6,
            f'=SUMIFS(Dagdata!$R:$R,Dagdata!$A:$A,">="&DATE({year},{month_num},1),Dagdata!$A:$A,"<"&DATE({next_year},{next_month},1))'
            f'+SUMIFS(Specialfall!$G:$G,Specialfall!$A:$A,">="&DATE({year},{month_num},1),Specialfall!$A:$A,"<"&DATE({next_year},{next_month},1))'
        )

        # Privat mil
        ws.cell(
            row, 7,
            f'=SUMIFS(Dagdata!$S:$S,Dagdata!$A:$A,">="&DATE({year},{month_num},1),Dagdata!$A:$A,"<"&DATE({next_year},{next_month},1))'
            f'+SUMIFS(Specialfall!$H:$H,Specialfall!$A:$A,">="&DATE({year},{month_num},1),Specialfall!$A:$A,"<"&DATE({next_year},{next_month},1))'
        )

        # Special timmar
        ws.cell(
            row, 8,
            f'=SUMIFS(Specialfall!$D:$D,Specialfall!$A:$A,">="&DATE({year},{month_num},1),Specialfall!$A:$A,"<"&DATE({next_year},{next_month},1))'
        )

        # Special OB
        ws.cell(
            row, 9,
            f'=SUMIFS(Specialfall!$E:$E,Specialfall!$A:$A,">="&DATE({year},{month_num},1),Specialfall!$A:$A,"<"&DATE({next_year},{next_month},1))'
        )

        # Special OT
        ws.cell(
            row, 10,
            f'=SUMIFS(Specialfall!$F:$F,Specialfall!$A:$A,">="&DATE({year},{month_num},1),Specialfall!$A:$A,"<"&DATE({next_year},{next_month},1))'
        )

        # Veckor i månaden
        ws.cell(
            row, 11,
            f'=TEXTJOIN(", ",TRUE,UNIQUE(FILTER(Dagdata!$B$2:$B$370,(Dagdata!$A$2:$A$370>=DATE({year},{month_num},1))*(Dagdata!$A$2:$A$370<DATE({next_year},{next_month},1))*(Dagdata!$P$2:$P$370>0),"")))'
        )

    for row in range(2, 14):
        ws.cell(row, 2).number_format = '0'
        for col in range(3, 11):
            ws.cell(row, col).number_format = '0.00'

    for col, width in {
        "A": 14, "B": 12, "C": 12, "D": 10, "E": 12,
        "F": 12, "G": 12, "H": 14, "I": 12, "J": 12, "K": 24
    }.items():
        ws.column_dimensions[col].width = width

    make_table(ws, "A1:K13", "ManadsTabell")
    
    # Month view tabs
    for m_idx, month_name in enumerate(MONTH_NAMES, start=1):
        ws = wb.create_sheet(month_name)
        base_style(ws)

        ws["A1"] = f"{month_name} {year}"
        ws["A1"].font = Font(size=14, bold=True)

        # Daglista
        heads = ["Datum", "Vecka", "Dag", "Start", "Slut", "Arbetsmil", "OB", "Timmar", "Kommentar"]
        for c, h in enumerate(heads, start=1):
            ws.cell(3, c, h)
        apply_header(ws, 3, 1, len(heads))

        month_days = calendar.monthrange(year, m_idx)[1]
        base_row = 2 + sum(calendar.monthrange(year, i)[1] for i in range(1, m_idx))

        for i in range(month_days):
            src = base_row + i
            dst = 4 + i

            ws.cell(dst, 1, f'=Dagdata!A{src}')
            ws.cell(dst, 2, f'=Dagdata!B{src}')
            ws.cell(dst, 3, f'=Dagdata!D{src}')
            ws.cell(dst, 4, f'=Dagdata!N{src}')
            ws.cell(dst, 5, f'=Dagdata!O{src}')
            ws.cell(dst, 6, f'=Dagdata!R{src}')
            ws.cell(dst, 7, f'=Dagdata!Q{src}')
            ws.cell(dst, 8, f'=Dagdata!P{src}')
            ws.cell(dst, 9, f'=Dagdata!T{src}')

            ws.cell(dst, 1).number_format = "yyyy-mm-dd"
            for col in [4, 5]:
                format_time_cell(ws.cell(dst, col))
            for col in [6, 7, 8]:
                ws.cell(dst, col).number_format = '0.00'

        # Färga helger
        for i in range(month_days):
            row = 4 + i
            current_date = date(year, m_idx, i + 1)
            if current_date.weekday() >= 5:
                for col in range(1, 10):
                    ws.cell(row, col).fill = ORANGE_FILL

        for col, width in {
            "A": 12, "B": 8, "C": 12, "D": 10, "E": 10,
            "F": 11, "G": 8, "H": 10, "I": 24
        }.items():
            ws.column_dimensions[col].width = width

        # Veckosummering till höger
        summary_col_start = 12  # L
        summary_headers = ["Vecka", "Timmar", "OB", "Arbetsmil", "Privat mil"]
        for offset, h in enumerate(summary_headers):
            ws.cell(3, summary_col_start + offset, h)
        apply_header(ws, 3, summary_col_start, summary_col_start + len(summary_headers) - 1)

        weeks_in_month = sorted({
            (date(year, m_idx, i + 1)).isocalendar().week
            for i in range(month_days)
        })

        next_year = year + 1 if m_idx == 12 else year
        next_month = 1 if m_idx == 12 else m_idx + 1

        for idx, week_no in enumerate(weeks_in_month, start=4):
            ws.cell(idx, summary_col_start, week_no)

            ws.cell(
                idx,
                summary_col_start + 1,
                f'=SUMIFS(Dagdata!$P:$P,Dagdata!$B:$B,L{idx},Dagdata!$A:$A,">="&DATE({year},{m_idx},1),Dagdata!$A:$A,"<"&DATE({next_year},{next_month},1))'
                f'+SUMIFS(Specialfall!$D:$D,Specialfall!$B:$B,L{idx},Specialfall!$A:$A,">="&DATE({year},{m_idx},1),Specialfall!$A:$A,"<"&DATE({next_year},{next_month},1))'
            )

            ws.cell(
                idx,
                summary_col_start + 2,
                f'=SUMIFS(Dagdata!$Q:$Q,Dagdata!$B:$B,L{idx},Dagdata!$A:$A,">="&DATE({year},{m_idx},1),Dagdata!$A:$A,"<"&DATE({next_year},{next_month},1))'
                f'+SUMIFS(Specialfall!$E:$E,Specialfall!$B:$B,L{idx},Specialfall!$A:$A,">="&DATE({year},{m_idx},1),Specialfall!$A:$A,"<"&DATE({next_year},{next_month},1))'
            )

            ws.cell(
                idx,
                summary_col_start + 3,
                f'=SUMIFS(Dagdata!$R:$R,Dagdata!$B:$B,L{idx},Dagdata!$A:$A,">="&DATE({year},{m_idx},1),Dagdata!$A:$A,"<"&DATE({next_year},{next_month},1))'
                f'+SUMIFS(Specialfall!$G:$G,Specialfall!$B:$B,L{idx},Specialfall!$A:$A,">="&DATE({year},{m_idx},1),Specialfall!$A:$A,"<"&DATE({next_year},{next_month},1))'
            )

            ws.cell(
                idx,
                summary_col_start + 4,
                f'=SUMIFS(Dagdata!$S:$S,Dagdata!$B:$B,L{idx},Dagdata!$A:$A,">="&DATE({year},{m_idx},1),Dagdata!$A:$A,"<"&DATE({next_year},{next_month},1))'
                f'+SUMIFS(Specialfall!$H:$H,Specialfall!$B:$B,L{idx},Specialfall!$A:$A,">="&DATE({year},{m_idx},1),Specialfall!$A:$A,"<"&DATE({next_year},{next_month},1))'
            )

        for row in range(4, 4 + len(weeks_in_month)):
            for col in range(summary_col_start + 1, summary_col_start + 5):
                ws.cell(row, col).number_format = '0.00'

        for col, width in {
            "L": 8, "M": 10, "N": 8, "O": 11, "P": 11
        }.items():
            ws.column_dimensions[col].width = width

    wb.save(workbook_path)
    


def import_into_workbook(workbook_path: Path, triplog_path: Path):
    df = normalize_trip_file(triplog_path)
    wb = load_workbook(workbook_path)
    wb.calculation = CalcProperties(calcMode="auto", fullCalcOnLoad=True, forceFullCalc=True)
    year = int(wb["Inställningar"]["B4"].value)
    ws_raw = wb["Körjournal"]
    existing = set()
    for row in range(2, ws_raw.max_row + 1):
        key = ws_raw.cell(row, 13).value
        if key:
            existing.add(str(key))
    appended = 0
    for rec in df.itertuples(index=False):
        if rec.Nyckel in existing:
            continue
        ws_raw.append(list(rec))
        existing.add(rec.Nyckel)
        appended += 1

    # sort rows by Startade
    rows = list(ws_raw.iter_rows(min_row=2, max_row=ws_raw.max_row, max_col=13, values_only=True))
    rows = [r for r in rows if r[0] is not None]
    rows.sort(key=lambda r: r[1] if r[1] is not None else datetime.max)
    for row_idx, row in enumerate(rows, start=2):
        for col_idx, value in enumerate(row, start=1):
            ws_raw.cell(row_idx, col_idx, value)
    for row_idx in range(len(rows) + 2, ws_raw.max_row + 1):
        for col_idx in range(1, 14):
            ws_raw.cell(row_idx, col_idx, None)

    agg = aggregate_daily(pd.DataFrame(rows, columns=TRIP_HEADERS), year)
    ws_day = wb["Dagdata"]
    day_count = 366 if calendar.isleap(year) else 365
    for idx in range(day_count):
        row = 2 + idx
        d = ws_day.cell(row, 1).value
        if hasattr(d, "date"):
            d = d.date()
        entry = agg.get(d, {})
        ws_day.cell(row, 5, entry.get("kj_start"))
        ws_day.cell(row, 6, entry.get("kj_end"))
        ws_day.cell(row, 7, entry.get("work_km", 0))
        ws_day.cell(row, 8, entry.get("private_km", 0))
    wb.save(workbook_path)
    return appended
def detect_year_from_triplog(triplog_path: Path) -> int:
    df = normalize_trip_file(triplog_path)
    if df.empty:
        return datetime.now().year
    return int(df["Startade"].dt.year.mode()[0])


def main():
    root = tk.Tk()
    root.withdraw()

    trip_file = fd.askopenfilename(
        title="Välj körjournal",
        filetypes=[("Excel-filer", "*.xlsx")]
    )
    if not trip_file:
        raise SystemExit("Ingen körjournal vald.")

    trip_path = Path(trip_file)

    target_year = detect_year_from_triplog(trip_path)
    annual_file = Path.cwd() / f"{target_year}.xlsx"

    if not annual_file.exists():
        print(f"Årsfil saknas. Skapar {annual_file.name} ...")
        create_template(annual_file, target_year)

    count = import_into_workbook(annual_file, trip_path)
    print(f"Importerade nya resor: {count}")
    print(f"Årsfil: {annual_file}")

    return 0


if __name__ == "__main__":
    raise SystemExit(main()) 