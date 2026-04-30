#!/usr/bin/env python3
"""
Turni Ottimizzatore - Generazione automatica turni mensili con ILP (PuLP)
"""
import sys
import calendar
import datetime
from pathlib import Path

from pulp import (
    LpProblem,
    LpVariable,
    LpMinimize,
    lpSum,
    value,
    LpStatus,
    PULP_CBC_CMD,
    LpBinary,
)
import openpyxl
from openpyxl.styles import PatternFill, Font, Alignment, Border, Side
from openpyxl.utils import get_column_letter

# Cartella output: Turni_Generati/MM_YYYY/
OUTPUT_DIR: str = "Turni_Generati"

# ─────────────────────────────────────────────────────────────
# CONFIGURAZIONE
# ─────────────────────────────────────────────────────────────
YEAR: int = 2026
MONTH: int = 5
SOLVER_TIMEOUT: int = 600  # secondi di timeout per il solver

DAYS: int = calendar.monthrange(YEAR, MONTH)[1]

WORKERS = [
    "Silvia",
    "Luca",
    "Monica",
    "Cristina",
    "Daniela",
    "Margherita",
    "Sabrina",
]

M, M1, P, R = "M", "M1", "P", "R"
SHIFTS = [M, M1, P, R]
WORK_SHIFTS = [M, M1, P]
MORNING = [M, M1]

IT_DAYS = {0: "L", 1: "M", 2: "M", 3: "G", 4: "V", 5: "S", 6: "D"}

# Festivi italiani — giorni del mese (es. 1 Maggio = Festa del Lavoro)
HOLIDAYS: set[int] = {1}

# Giorni di riposo scelti volontariamente da ogni dipendente (max 3 a testa).
# Ogni entry: (giorno, turno) dove turno = "R" (riposo totale) o "M"/"M1"/"P" (no quel turno).
# Esempio: Monica: [(12, "P"), (5, "M"), (3, "R")]  → 12 no P, 5 no M, 3 riposo totale
CHOSEN_REST: dict[str, list[tuple]] = {
    "Silvia":     [],
    "Luca":       [],
    "Monica":     [],
    "Cristina":   [(12, "P")],
    "Daniela":    [],
    "Margherita": [],
    "Sabrina":    [],
}

# Ferie richieste da ogni dipendente nel mese.
# I giorni di ferie sono giorni di non lavoro (come il riposo R), ma marcati separatamente.
FERIE: dict[str, list[int]] = {
    "Silvia":     [],
    "Luca":       [],
    "Monica":     [],
    "Cristina":   [],
    "Daniela":    [],
    "Margherita": [],
    "Sabrina":    [],
}


def weekday(d: int) -> int:
    return datetime.date(YEAR, MONTH, d).weekday()


def is_rest_day(d: int) -> bool:
    """Sabato, Domenica o festivo."""
    return weekday(d) >= 5 or d in HOLIDAYS


def week_monday(d: int) -> datetime.date:
    dt = datetime.date(YEAR, MONTH, d)
    return dt - datetime.timedelta(days=dt.weekday())


# Raggruppa giorni per settimana (Lun–Dom)
week_groups: dict[datetime.date, list[int]] = {}
for _d in range(1, DAYS + 1):
    wm = week_monday(_d)
    week_groups.setdefault(wm, []).append(_d)


def _get_prev_month() -> tuple:
    """Return (prev_year, prev_month)."""
    if MONTH == 1:
        return YEAR - 1, 12
    return YEAR, MONTH - 1


def _load_prev_month_schedule():
    """
    Load the last 5 days of the previous month from the Excel file.
    Returns dict[worker][day_in_prev_month] = shift.
    Returns empty dict if no previous month found.
    """
    prev_year, prev_month = _get_prev_month()
    prev_days = calendar.monthrange(prev_year, prev_month)[1]
    folder = Path(OUTPUT_DIR) / f"{prev_month:02d}_{prev_year}"
    xlsx_file = folder / "turni.xlsx"
    if not xlsx_file.exists():
        print(f"ATTENZIONE: Nessun file Excel trovato in {folder}/ — generazione senza continuità inter-mese.")
        return {}
    wb = openpyxl.load_workbook(xlsx_file, read_only=True)
    ws = wb.active
    schedule = {}
    # Row tuple: row[0] = worker name, row[1] = day 1, row[2] = day 2, ...
    for row in ws.iter_rows(min_row=2, values_only=True):
        worker = row[0]
        if worker in WORKERS:
            schedule[worker] = {}
            # Read last 5 days of previous month
            start_day = max(1, prev_days - 4)
            for day in range(start_day, prev_days + 1):
                shift = row[day] if day < len(row) else None
                if shift in (M, M1, P, R):
                    schedule[worker][day] = shift
    wb.close()
    return schedule


# Carica il mese precedente
prev_schedule = _load_prev_month_schedule()
if prev_schedule:
    prev_year, prev_month = _get_prev_month()
    prev_days = calendar.monthrange(prev_year, prev_month)[1]
    print(f"Mese precedente caricato: {prev_month:02d}/{prev_year} ({prev_days} giorni)")
else:
    prev_days = 0
    print("ATTENZIONE: Mese precedente non trovato in Turni_Generati/ — generazione senza continuità inter-mese.")

# ─────────────────────────────────────────────────────────────
# MODELLO ILP
# ─────────────────────────────────────────────────────────────
prob = LpProblem("Turni", LpMinimize)

# x[w][d][s] = 1 se lavoratore w, giorno d, turno s
x = {
    w: {
        d: {
            s: LpVariable(f"x_{w}_{d}_{s}", cat=LpBinary)
            for s in SHIFTS
        }
        for d in range(1, DAYS + 1)
    }
    for w in WORKERS
}

# pen[w][d] = 1 se P il giorno d E mattina il giorno d+1 (stesso lavoratore)
pen = {
    w: {
        d: LpVariable(f"pen_{w}_{d}", cat=LpBinary)
        for d in range(1, DAYS)
    }
    for w in WORKERS
}

# iso[w][d] = 1 se riposo isolato (lavora d-1 E d+1 ma non d)
iso = {
    w: {
        d: LpVariable(f"iso_{w}_{d}", cat=LpBinary)
        for d in range(2, DAYS)
    }
    for w in WORKERS
}

# cross_pm[w] = 1 se P l'ultimo giorno del mese prec. E M/M1 il giorno 1
cross_pm = {
    w: LpVariable(f"cross_pm_{w}", cat=LpBinary)
    for w in WORKERS
}

# ─── OBIETTIVO ───────────────────────────────────────────────
# Minimizza: transizioni P→Mattina (peso 10) + riposi isolati (peso 1)
#            + transizioni cross-mese P→Mattina (peso 10)
prob += (
    10 * lpSum(pen[w][d] for w in WORKERS for d in range(1, DAYS))
    + lpSum(iso[w][d] for w in WORKERS for d in range(2, DAYS))
    + 10 * lpSum(cross_pm[w] for w in WORKERS)
)

# ─── VINCOLI ─────────────────────────────────────────────────
# 1. Un turno per lavoratore per giorno
for w in WORKERS:
    for d in range(1, DAYS + 1):
        prob += lpSum(x[w][d][s] for s in SHIFTS) == 1

# 2. Copertura giornaliera: 2×M, 1×M1, 1×P (Lun–Sab); Dom: 1×M, 1×M1, 1×P
for d in range(1, DAYS + 1):
    if weekday(d) == 6:  # domenica: solo 1 mattina (cuoco o cuoca)
        prob += lpSum(x[w][d][M] for w in WORKERS) == 1
    else:
        prob += lpSum(x[w][d][M] for w in WORKERS) == 2
    prob += lpSum(x[w][d][M1] for w in WORKERS) == 1
    prob += lpSum(x[w][d][P] for w in WORKERS) == 1

# 3. Silvia e Luca: solo M o R (cuochi - no P, no M1)
for w in ["Silvia", "Luca"]:
    for d in range(1, DAYS + 1):
        prob += x[w][d][P] == 0
        prob += x[w][d][M1] == 0

# 4. Daniela: no M (solo M1, P, R)
for d in range(1, DAYS + 1):
    prob += x["Daniela"][d][M] == 0

# 5. Margherita: max 12 giorni lavorativi al mese, max 6 pomeriggi
prob += (
    lpSum(
        x["Margherita"][d][s]
        for d in range(1, DAYS + 1)
        for s in WORK_SHIFTS
    )
    <= 12
)
prob += (
    lpSum(x["Margherita"][d][P] for d in range(1, DAYS + 1)) <= 6
)

# 6. Sabrina: max 3 giorni/settimana, solo M1, no Sab/Dom/Festivi
for _wm, days_in_week in week_groups.items():
    prob += (
        lpSum(
            x["Sabrina"][d][s]
            for d in days_in_week
            for s in WORK_SHIFTS
        )
        <= 3
    )

for d in range(1, DAYS + 1):
    prob += x["Sabrina"][d][M] == 0
    prob += x["Sabrina"][d][P] == 0
    if is_rest_day(d):
        prob += x["Sabrina"][d][R] == 1  # forzato riposo

# 7. Massimo 5 giorni consecutivi per ogni lavoratore
for w in WORKERS:
    for d in range(1, DAYS - 4):
        prob += (
            lpSum(
                x[w][dd][s]
                for dd in range(d, d + 6)
                for s in WORK_SHIFTS
            )
            <= 5
        )

# 8. Penalità P → Mattina
for w in WORKERS:
    for d in range(1, DAYS):
        prob += pen[w][d] >= x[w][d][P] + x[w][d + 1][M] - 1
        prob += pen[w][d] >= x[w][d][P] + x[w][d + 1][M1] - 1
        prob += pen[w][d] <= x[w][d][P]
        prob += pen[w][d] <= x[w][d + 1][M] + x[w][d + 1][M1]

# 9. Riposi isolati
for w in WORKERS:
    for d in range(2, DAYS):
        work_prev = lpSum(x[w][d - 1][s] for s in WORK_SHIFTS)
        work_next = lpSum(x[w][d + 1][s] for s in WORK_SHIFTS)
        prob += iso[w][d] >= x[w][d][R] + work_prev + work_next - 2
        prob += iso[w][d] <= x[w][d][R]
        prob += iso[w][d] <= work_prev
        prob += iso[w][d] <= work_next

# 9c. Domenica mattina: Luca e Monica non possono essere soli
#     → se Luca fa M, Monica NON può fare M1 (e viceversa)
for d in range(1, DAYS + 1):
    if weekday(d) == 6:  # domenica
        prob += x["Luca"][d][M] + x["Monica"][d][M1] <= 1

# 10. Almeno uno tra Silvia e Luca presente alla mattina ogni giorno
for d in range(1, DAYS + 1):
    prob += (
        lpSum(x[w][d][s] for w in ["Silvia", "Luca"] for s in MORNING) >= 1
    )

# 10b. Symmetry breaking: Silvia lavora almeno quanto Luca
# (i due sono quasi identici; rompe soluzioni speculari)
prob += (
    lpSum(x["Silvia"][d][M] for d in range(1, DAYS + 1))
    >= lpSum(x["Luca"][d][M] for d in range(1, DAYS + 1))
)

# 11. Monica: max 3 M1 al mese
prob += (
    lpSum(x["Monica"][d][M1] for d in range(1, DAYS + 1)) >= 2
)
prob += (
    lpSum(x["Monica"][d][M1] for d in range(1, DAYS + 1)) <= 3
)

# 12. Equità: lavoratori full-time con carico simile
for w in ["Monica", "Cristina", "Silvia", "Luca", "Daniela"]:
    work = lpSum(
        x[w][d][s] for d in range(1, DAYS + 1) for s in WORK_SHIFTS
    )
    prob += work >= 17
    prob += work <= 22

# 13. Massimo 9 pomeriggi (P) a testa nel mese
for w in WORKERS:
    prob += (
        lpSum(x[w][d][P] for d in range(1, DAYS + 1)) <= 9
    )

# 14. Massimo 2 pomeriggi (P) consecutivi
for w in WORKERS:
    for d in range(1, DAYS - 1):
        prob += (
            lpSum(x[w][dd][P] for dd in range(d, d + 3)) <= 2
        )

# 14b. Massimo 2 M1 consecutivi
for w in WORKERS:
    for d in range(1, DAYS - 1):
        prob += (
            lpSum(x[w][dd][M1] for dd in range(d, d + 3)) <= 2
        )

# 15. Overflow dal mese precedente: max 5 giorni consecutivi
if prev_schedule:
    for w in WORKERS:
        ps = prev_schedule.get(w, {})
        # Conta giorni consecutivi di lavoro a fine mese precedente
        streak = 0
        for dd in range(prev_days, 0, -1):
            if ps.get(dd) in WORK_SHIFTS:
                streak += 1
            else:
                break
        # Se ha lavorato N giorni consecutivi a fine mese, i primi (5-N) giorni
        # del nuovo mese non possono essere tutti lavoro
        if streak >= 1:
            remaining = 5 - streak
            if remaining > 0:
                # Nei primi `remaining` giorni, almeno uno deve essere riposo
                # → somma lavoro nei primi `remaining` giorni <= remaining - 1
                prob += (
                    lpSum(
                        x[w][d][s]
                        for d in range(1, remaining + 1)
                        for s in WORK_SHIFTS
                    )
                    <= remaining - 1
                )
                print(f"  {w}: {streak} consec. dal mese prec. → max {remaining-1}/{remaining} nei primi {remaining} gg")

# 15b. Overflow P→Mattina: se ultimo giorno mese prec. era P, penalizza M/M1 il giorno 1
if prev_schedule:
    for w in WORKERS:
        ps = prev_schedule.get(w, {})
        if ps.get(prev_days) == P:
            prob += cross_pm[w] >= x[w][1][M] + x[w][1][M1] - 1
            prob += cross_pm[w] <= x[w][1][M] + x[w][1][M1]
        else:
            prob += cross_pm[w] == 0

# 17. Giorni scelti: riposo totale o divieto turno
for w, chosen_list in CHOSEN_REST.items():
    for d, shift in chosen_list:
        if shift == "R":
            prob += x[w][d][R] == 1
        else:
            prob += x[w][d][shift] == 0

# 18. Ferie (giorni di non lavoro marcati come riposo)
for w, ferie_days in FERIE.items():
    for d in ferie_days:
        prob += x[w][d][R] == 1

# 19. Minimo 8 giorni di riposo nel mese (per ogni dipendente)
for w in WORKERS:
    prob += (
        lpSum(x[w][d][R] for d in range(1, DAYS + 1)) >= 8
    )

# ─── RISOLUZIONE ─────────────────────────────────────────────
print(f"Ottimizzazione in corso (timeout {SOLVER_TIMEOUT}s)...")
status = prob.solve(PULP_CBC_CMD(msg=0, timeLimit=SOLVER_TIMEOUT, threads=4))
print(f"Stato: {LpStatus[status]}")

if LpStatus[status] == "Optimal":
    print("Soluzione ottimale trovata.")
elif LpStatus[status] == "Not proven":
    print("ATTENZIONE: soluzione valida trovata ma non provata ottimale (timeout raggiunto).")
else:
    print("Errore: nessuna soluzione trovata.")
    sys.exit(1)

# ─── ESTRAZIONE SOLUZIONE ────────────────────────────────────
schedule: dict[str, dict[int, str]] = {}
for w in WORKERS:
    schedule[w] = {}
    for d in range(1, DAYS + 1):
        for s in SHIFTS:
            if value(x[w][d][s]) is not None and value(x[w][d][s]) > 0.5:
                schedule[w][d] = s
                break
        else:
            schedule[w][d] = R

# ─── STATISTICHE ─────────────────────────────────────────────
month_name = datetime.date(YEAR, MONTH, 1).strftime("%B %Y").title()

print()
print("=" * 55)
print(f"RIEPILOGO TURNI - {month_name}")
print("=" * 55)
print(
    f"{'Dipendente':12} {'Lavoro':>6} {'M':>4} {'M1':>4} {'P':>4} {'R':>4} {'R*':>4} {'F':>4} {'P->M':>5}"
)
print("-" * 56)

total_pen = 0
for w in WORKERS:
    wd = sum(1 for d in range(1, DAYS + 1) if schedule[w][d] in WORK_SHIFTS)
    m = sum(1 for d in range(1, DAYS + 1) if schedule[w][d] == M)
    m1 = sum(1 for d in range(1, DAYS + 1) if schedule[w][d] == M1)
    p = sum(1 for d in range(1, DAYS + 1) if schedule[w][d] == P)
    r = sum(1 for d in range(1, DAYS + 1) if schedule[w][d] == R)
    pm = sum(
        1 for d in range(1, DAYS) if schedule[w][d] == P and schedule[w][d + 1] in MORNING
    )
    total_pen += pm
    chosen = len(CHOSEN_REST.get(w, []))
    ferie = len(FERIE.get(w, []))
    print(f"{w:12} {wd:>6} {m:>4} {m1:>4} {p:>4} {r:>4} {chosen:>4} {ferie:>4} {pm:>5}")

print("-" * 46)
print(f"Transizioni P→Mattina totali: {total_pen}")
print("=" * 55)
print()

# ─── EXCEL OUTPUT ────────────────────────────────────────────
COLORS = {
    M: "FFD966",  # Giallo oro
    M1: "F4B942",  # Arancione
    P: "9DC3E6",  # Azzurro
    R: "FFFFFF",  # Bianco
}
WEEKEND_DIM = "F2F2F2"
HEADER_BG = "1F4E79"
HEADER_WE = "4472C4"
NAME_BG = "DEEAF1"

thin_side = Side(style="thin", color="BFBFBF")
thin = Border(left=thin_side, right=thin_side, top=thin_side, bottom=thin_side)

wb = openpyxl.Workbook()

# ── Foglio Turni ──────────────────────────────────────────────
ws = wb.active
ws.title = f"Turni {month_name}"
ws.freeze_panes = "B2"

# Intestazione colonne (giorni)
header_cell = ws.cell(1, 1, "Dipendente")
header_cell.fill = PatternFill(
    "solid", start_color=HEADER_BG, end_color=HEADER_BG
)
header_cell.font = Font(color="FFFFFF", bold=True, size=9, name="Arial")
header_cell.alignment = Alignment(horizontal="center", vertical="center")
header_cell.border = thin
ws.column_dimensions["A"].width = 13

for d in range(1, DAYS + 1):
    wd = weekday(d)
    col = d + 1
    is_we = wd >= 5
    bg = HEADER_WE if is_we else HEADER_BG
    cell = ws.cell(1, col, f"{d}\n{IT_DAYS[wd]}")
    cell.fill = PatternFill("solid", start_color=bg, end_color=bg)
    cell.font = Font(color="FFFFFF", bold=True, size=8, name="Arial")
    cell.alignment = Alignment(
        horizontal="center", vertical="center", wrap_text=True
    )
    cell.border = thin
    ws.column_dimensions[get_column_letter(col)].width = 3.8

ws.row_dimensions[1].height = 28

# Righe lavoratori
for wi, w in enumerate(WORKERS):
    row = wi + 2
    nc = ws.cell(row, 1, w)
    nc.font = Font(bold=True, size=9, name="Arial")
    nc.alignment = Alignment(
        horizontal="left", vertical="center", indent=1
    )
    nc.fill = PatternFill("solid", start_color=NAME_BG, end_color=NAME_BG)
    nc.border = thin

    for d in range(1, DAYS + 1):
        shift = schedule[w][d]
        col = d + 1
        wd = weekday(d)
        is_we = wd >= 5
        bg = COLORS[shift]
        if is_we and shift == R:
            bg = WEEKEND_DIM

        cell = ws.cell(row, col, shift)
        cell.fill = PatternFill("solid", start_color=bg, end_color=bg)
        cell.alignment = Alignment(horizontal="center", vertical="center")
        cell.border = thin

        # Evidenzia in rosso le transizioni P→Mattina
        is_penalty = d < DAYS and shift == P and schedule[w][d + 1] in MORNING
        cell.font = Font(
            size=8,
            name="Arial",
            bold=is_penalty,
            color="CC0000" if is_penalty else "000000",
        )

    ws.row_dimensions[row].height = 16

# ── Foglio Riepilogo ──────────────────────────────────────────
ws2 = wb.create_sheet("Riepilogo")
ws2.sheet_view.showGridLines = False

headers = ["Dipendente", "Giorni Lavoro", "M", "M1", "P", "Riposi", "R*", "F", "P→Mattina"]
col_widths = [14, 14, 6, 6, 6, 8, 6, 6, 12]

for ci, (h, cw) in enumerate(zip(headers, col_widths), 1):
    c = ws2.cell(1, ci, h)
    c.font = Font(bold=True, color="FFFFFF", size=10, name="Arial")
    c.fill = PatternFill("solid", start_color=HEADER_BG, end_color=HEADER_BG)
    c.alignment = Alignment(horizontal="center", vertical="center")
    c.border = thin
    ws2.column_dimensions[get_column_letter(ci)].width = cw

ws2.row_dimensions[1].height = 22

row_bgs = ["FFFFFF", "EBF3FB"]
for wi, w in enumerate(WORKERS, 2):
    pm = sum(
        1
        for d in range(1, DAYS)
        if schedule[w][d] == P and schedule[w][d + 1] in MORNING
    )
    chosen = len(CHOSEN_REST.get(w, []))
    ferie = len(FERIE.get(w, []))
    data = [
        w,
        sum(1 for d in range(1, DAYS + 1) if schedule[w][d] in WORK_SHIFTS),
        sum(1 for d in range(1, DAYS + 1) if schedule[w][d] == M),
        sum(1 for d in range(1, DAYS + 1) if schedule[w][d] == M1),
        sum(1 for d in range(1, DAYS + 1) if schedule[w][d] == P),
        sum(1 for d in range(1, DAYS + 1) if schedule[w][d] == R),
        chosen,
        ferie,
        pm,
    ]
    bg = row_bgs[wi % 2]
    for ci, val in enumerate(data, 1):
        c = ws2.cell(wi, ci, val)
        c.font = Font(
            size=10,
            name="Arial",
            bold=ci == 1,
            color="CC0000" if ci == 9 and val > 0 else "000000",
        )
        c.alignment = Alignment(
            horizontal="center" if ci > 1 else "left", vertical="center"
        )
        c.fill = PatternFill("solid", start_color=bg, end_color=bg)
        c.border = thin

    ws2.row_dimensions[wi].height = 18

# Totali
tot_row = len(WORKERS) + 2
ws2.cell(tot_row, 1, "TOTALE").font = Font(bold=True, size=10, name="Arial")
ws2.cell(tot_row, 1).fill = PatternFill(
    "solid", start_color="D6E4F0", end_color="D6E4F0"
)
ws2.cell(tot_row, 1).border = thin
for ci in range(2, 10):
    col_letter = get_column_letter(ci)
    start = 2
    end = len(WORKERS) + 1
    c = ws2.cell(
        tot_row, ci, f"=SUM({col_letter}{start}:{col_letter}{end})"
    )
    c.font = Font(bold=True, size=10, name="Arial")
    c.fill = PatternFill("solid", start_color="D6E4F0", end_color="D6E4F0")
    c.alignment = Alignment(horizontal="center", vertical="center")
    c.border = thin

# ── Legenda ───────────────────────────────────────────────────
ws3 = wb.create_sheet("Legenda")
ws3.sheet_view.showGridLines = False

legend = [
    ("M", "Mattina 7:00–14:12", "FFD966"),
    ("M1", "Mattina 7:18–15:30", "F4B942"),
    ("P", "Pomeriggio 14:30–21:42", "9DC3E6"),
    ("R", "Riposo", "FFFFFF"),
]

ws3.cell(1, 1, "LEGENDA TURNI").font = Font(
    bold=True, size=12, name="Arial", color=HEADER_BG
)
ws3.column_dimensions["A"].width = 6
ws3.column_dimensions["B"].width = 25

for i, (code, desc, color) in enumerate(legend, 3):
    c1 = ws3.cell(i, 1, code)
    c1.fill = PatternFill("solid", start_color=color, end_color=color)
    c1.font = Font(bold=True, size=10, name="Arial")
    c1.alignment = Alignment(horizontal="center", vertical="center")
    c1.border = thin

    c2 = ws3.cell(i, 2, desc)
    c2.font = Font(size=10, name="Arial")
    c2.alignment = Alignment(vertical="center")

    ws3.row_dimensions[i].height = 18

ws3.cell(8, 1, "!").font = Font(size=10, color="CC0000")
ws3.cell(8, 2, "Rosso = transizione P→Mattina (da evitare)").font = Font(
    size=9, color="CC0000"
)

# ─── PDF OUTPUT ───────────────────────────────────────────────
from reportlab.lib import colors
from reportlab.lib.pagesizes import A4, landscape
from reportlab.lib.units import mm
from reportlab.pdfgen import canvas

month_name_it = {
    1: "Gennaio",
    2: "Febbraio",
    3: "Marzo",
    4: "Aprile",
    5: "Maggio",
    6: "Giugno",
    7: "Luglio",
    8: "Agosto",
    9: "Settembre",
    10: "Ottobre",
    11: "Novembre",
    12: "Dicembre",
}[MONTH]


def _make_pdf(output_path: str) -> None:
    page_w, page_h = landscape(A4)
    ml, mr, mt, mb = 10 * mm, 10 * mm, 10 * mm, 10 * mm
    usable_w = page_w - ml - mr
    usable_h = page_h - mt - mb

    c = canvas.Canvas(output_path, pagesize=landscape(A4))
    c.setStrokeColorRGB(0.75, 0.75, 0.75)
    c.setLineWidth(0.4)

    # Rows: header(0: title+days) + weekday(1) + workers(2..8) = 9 rows
    num_rows = 2 + len(WORKERS)
    name_col_w = 32 * mm
    day_col_w = (usable_w - name_col_w) / DAYS
    row_h = usable_h / num_rows

    # Column x positions
    col_x = [ml, ml + name_col_w]
    for _ in range(DAYS):
        col_x.append(col_x[-1] + day_col_w)

    # Row y positions (top → bottom)
    row_y = [mt + usable_h - i * row_h for i in range(num_rows + 1)]

    def cy_mid(row): return (row_y[row] + row_y[row + 1]) / 2
    def cx_mid(col): return (col_x[col] + col_x[col + 1]) / 2

    # Row 0: title in col 0 + day numbers in cols 1..DAYS
    c.setFont("Helvetica-Bold", 10)
    c.drawCentredString(cx_mid(0), cy_mid(0), f"Turni {month_name_it} {YEAR}")
    c.setFont("Helvetica-Bold", 8)
    for d in range(1, DAYS + 1):
        c.drawCentredString(cx_mid(d), cy_mid(0), str(d))

    # Row 1: weekday letters
    c.setFont("Helvetica-Bold", 8)
    for d in range(1, DAYS + 1):
        c.drawCentredString(cx_mid(d), cy_mid(1), IT_DAYS[weekday(d)])

    # Rows 2+: worker names and shifts
    for wi, w in enumerate(WORKERS):
        row = wi + 2
        c.setFont("Helvetica-Bold", 7)
        c.drawString(col_x[0] + 2, cy_mid(row), w)
        c.setFont("Helvetica", 7)
        for d in range(1, DAYS + 1):
            c.drawCentredString(cx_mid(d), cy_mid(row), schedule[w][d])

    # Draw grid
    for i in range(num_rows + 1):
        c.line(ml, row_y[i], ml + usable_w, row_y[i])
    for col in range(DAYS + 2):
        c.line(col_x[col], row_y[num_rows], col_x[col], row_y[0])

    c.save()


# ─── SALVATAGGIO ─────────────────────────────────────────────
folder = Path(OUTPUT_DIR) / f"{MONTH:02d}_{YEAR}"
folder.mkdir(parents=True, exist_ok=True)

month_abbr = {
    1: "gennaio",
    2: "febbraio",
    3: "marzo",
    4: "aprile",
    5: "maggio",
    6: "giugno",
    7: "luglio",
    8: "agosto",
    9: "settembre",
    10: "ottobre",
    11: "novembre",
    12: "dicembre",
}[MONTH]

OUTPUT = (folder / "turni.xlsx").resolve()
wb.save(str(OUTPUT))
print(f"File salvato: {OUTPUT}")

pdf_output = (folder / "turni.pdf").resolve()
_make_pdf(str(pdf_output))
print(f"PDF salvato:  {pdf_output}")
