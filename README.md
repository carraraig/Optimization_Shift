# Turni — Ottimizzatore di Turni Mensili

Genera automaticamente i turni mensili per 7 dipendenti usando **programmazione lineare intera (ILP)** tramite la librerà [PuLP](https://github.com/coin-or/pulp). Trova la soluzione ottimale rispettando tutti i vincoli e minimizzando le situazioni scomode.

**Output:** file Excel (3 fogli — turni colorati, riepilogo, legenda) e file PDF del piano turni.

## Requisiti

- Python >= 3.11
- [uv](https://docs.astral.sh/uv/)

## Uso

```bash
# Installa le dipendenze (una volta)
uv sync

# Esegui lo script
uv run python turni.py
```

Il file Excel e PDF vengono salvati nella cartella `Turni_Generati/MM_YYYY/` (es. `Turni_Generati/05_2026/`).

## Configurazione

In cima a `turni.py` i parametri modificabili:

| Parametro | Descrizione | Esempio |
|-----------|-------------|---------|
| `YEAR` | Anno | `2026` |
| `MONTH` | Mese (1–12) | `5` |
| `DAYS` | Giorni del mese (calcolati automaticamente) | `calendar.monthrange(YEAR, MONTH)[1]` |
| `OUTPUT_DIR` | Cartella output | `"Turni_Generati"` |
| `HOLIDAYS` | Set di giorni festivi | `{1}` |
| `WORKERS` | Lista dei dipendenti | `['Silvia', 'Luca', ...]` |
| `CHOSEN_REST` | Riposi scelti da ogni dipendente (0–3 giorni/mese) | `{"Monica": [5, 12], ...}` |
| `FERIE` | Ferie di ogni dipendente nel mese | `{"Monica": [20, 21, 22], ...}` |

### Riposi scelti (`CHOSEN_REST`)

Ogni dipendente può richiedere fino a 3 vincoli nel mese, ciascuno come tupla `(giorno, turno)`:
- `"R"` = riposo totale quel giorno
- `"M"` / `"M1"` / `"P"` = non lavorare quel turno quel giorno

```python
CHOSEN_REST = {
    "Silvia":     [(3, "R"), (17, "P")],  # 3 riposo totale, 17 no pomeriggio
    "Luca":       [(10, "M")],            # 10 no mattina
    "Monica":     [],                     # nessun vincolo
    ...
}
```

### Ferie (`FERIE`)

Per ogni dipendente, lista dei giorni di mese in cui è in ferie. I giorni di ferie sono trattati come riposo (R) nel modello.

```python
FERIE = {
    "Cristina": [20, 21, 22, 23],  # 4 giorni di ferie
    "Monica":   [],
    ...
}
```

## Vincoli

### Copertura giornaliera obbligatoria

- **Lun–Sab:** esattamente **2× M**, **1× M1**, **1× P**.
- **Domenica:** esattamente **1× M** (solo cuoco o cuoca), **1× M1**, **1× P**.

### Vincoli per dipendente

- **Silvia e Luca** — cuochi, solo turno M o riposo. Vietati P e M1. Almeno uno dei due deve essere presente ogni giorno.
- **Daniela** — non può fare M. Solo M1, P o R.
- **Margherita** — massimo 12 giorni lavorativi al mese.
- **Monica** — tra 2 e 3 M1 al mese.
- **Sabrina** — massimo 3 giorni lavorativi a settimana (Lun–Dom). Solo M1. Non lavora sabato, domenica né giorni festivi.
- **Tutti** — massimo 5 giorni consecutivi di lavoro.
- **Tutti** — massimo 9 pomeriggi (P) al mese, massimo 2 P consecutivi.
- **Tutti** — massimo 2 M1 consecutivi.
- **Tutti** — minimo 8 giorni di riposo al mese.
- **Equità** — Monica, Cristina, Silvia, Luca e Daniela lavorano tra 17 e 22 giorni al mese.
- **Domenica mattina** — Luca e Monica non possono essere soli al mattino.
- **Continuità mensile** — il programma legge l'Excel del mese precedente da `Turni_Generati/` e considera i giorni consecutivi di lavoro già svolti, limitando il nuovo mese di conseguenza (max 5 consecutivi totali) e penalizzando le transizioni P→Mattina cross-mese.

### Obiettivo di ottimizzazione

Minimizza:

1. **Transizioni P → Mattina** (pomeriggio seguito da mattina presto il giorno dopo) — peso ×10
2. **Riposi isolati** (riposo singolo tra due giorni lavorativi) — peso ×1
3. **Luca e Monica soli al mattino** la domenica — peso ×5

La penalità sui riposi isolati incentiva naturalmente a raggruppare i riposi in blocchi consecutivi.

Nel file Excel le transizioni P → Mattina sono evidenziate in **rosso**.

## Turni

| Codice | Orario |
|--------|--------|
| M | Mattina 7:00–14:12 |
| M1 | Mattina pulizie 7:18–15:30 |
| P | Pomeriggio 14:30–21:42 |
| R | Riposo |
