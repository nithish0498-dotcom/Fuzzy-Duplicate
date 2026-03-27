"""
================================================================================
  SCRIPT 2  |  Correction Report Generation
================================================================================

  WHAT IT DOES
  ─────────────
  Reads dq_golden_records from PostgreSQL, then compares every duplicate
  cluster against the master table and each transactional table.
  Writes a clear Excel report showing exactly what will change —
  before/after, table by table — without touching any data.

  HOW YOUR FRONTEND CALLS IT
  ────────────────────────────
  python script2_correction_report.py \
      --host     localhost \
      --port     5432 \
      --database sap_staging \
      --user     postgres \
      --password secret \
      --master_table  makt \
      --column        maktx \
      --txn_tables    ekpo,eina,mseg

  OUTPUT
  ───────
  Excel file  →  Correction_Report.xlsx
                 Sheet 1 : Summary
                 Sheet 2 : Master table changes
                 Sheet 3+: One sheet per transactional table

  INSTALL ONCE
  ─────────────
  pip install psycopg2-binary pandas openpyxl
================================================================================
"""

import logging
import argparse
from datetime import datetime

import pandas as pd
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

logging.basicConfig(
    level=logging.INFO,
    format="%(asctime)s  %(message)s",
    datefmt="%H:%M:%S",
)
log = logging.getLogger(__name__)

# Description column per transactional table (add more as needed)
TXN_DESC_COL = {"ekpo": "txz01"}


# ════════════════════════════════════════════════════════════════════════════════
#  POSTGRESQL  HELPERS
# ════════════════════════════════════════════════════════════════════════════════

def pg_connect(params: dict):
    try:
        import psycopg2
        return psycopg2.connect(**params)
    except ImportError:
        raise SystemExit("ERROR: Run:  pip install psycopg2-binary")


def pg_read(conn, table: str) -> pd.DataFrame:
    df = pd.read_sql(f'SELECT * FROM "{table}"', conn).fillna("").astype(str)
    log.info(f"  {table}: {len(df)} rows loaded")
    return df


def load_golden(conn, master_table: str, column: str) -> pd.DataFrame:
    sql = """
        SELECT * FROM dq_golden_records
        WHERE  master_table = %s
          AND  column_name  = %s
          AND  cluster_size > 1
        ORDER  BY confidence DESC, cluster_id
    """
    df = pd.read_sql(sql, conn, params=(master_table, column)).fillna("").astype(str)
    log.info(f"  dq_golden_records: {len(df)} duplicate clusters loaded")
    return df


# ════════════════════════════════════════════════════════════════════════════════
#  BUILD CHANGE TABLES
# ════════════════════════════════════════════════════════════════════════════════

def parse_corrections(golden_df: pd.DataFrame) -> list:
    """Turn golden records into a flat list of correction dicts."""
    out = []
    for _, gr in golden_df.iterrows():
        all_pks = [p.strip() for p in str(gr["source_pks"]).split("|") if p.strip()]
        dup_pks = [p for p in all_pks if p != gr["golden_pk"]]
        out.append({
            "golden_id":    gr["golden_id"],
            "cluster_id":   gr["cluster_id"],
            "golden_pk":    gr["golden_pk"],
            "golden_value": gr["golden_value"],
            "all_pks":      all_pks,
            "dup_pks":      dup_pks,
            "confidence":   gr["confidence"],
        })
    return out


def master_change_table(master_df, pk_col, column, corrections) -> pd.DataFrame:
    """
    Build a before/after table for the master table.
    Every record in every cluster appears (golden + duplicates).
    """
    rows = []
    for c in corrections:
        for pk in c["all_pks"]:
            mask = master_df[pk_col] == pk
            if not mask.any():
                continue
            row     = master_df[mask].iloc[0]
            old_val = str(row.get(column, ""))
            new_val = c["golden_value"]
            is_gold = pk == c["golden_pk"]
            rows.append({
                "Confidence":         c["confidence"],
                "Group #":            c["cluster_id"],
                "Material No.":       pk,
                "Role":               "GOLDEN — keep" if is_gold else "Duplicate — update",
                f"{column} BEFORE":   old_val,
                f"{column} AFTER":    new_val,
                "Will Change?":       "No" if old_val == new_val else "YES",
                "Golden ID":          c["golden_id"],
            })
    return pd.DataFrame(rows) if rows else pd.DataFrame()


def txn_change_table(txn_df, txn_table, corrections) -> pd.DataFrame:
    """
    Build a before/after table for one transactional table.
    Only duplicate MATNR values get remapped — golden rows stay.
    """
    if "matnr" not in txn_df.columns:
        log.warning(f"  {txn_table}: no 'matnr' column — skipped")
        return pd.DataFrame()

    desc_col = TXN_DESC_COL.get(txn_table.lower())
    rows = []

    for c in corrections:
        for dup_pk in c["dup_pks"]:
            mask = txn_df["matnr"] == dup_pk
            if not mask.any():
                continue
            for _, row in txn_df[mask].iterrows():
                r = {
                    "Confidence":    c["confidence"],
                    "Group #":       c["cluster_id"],
                    "matnr BEFORE":  dup_pk,
                    "matnr AFTER":   c["golden_pk"],
                    "Action":        f"Remap {dup_pk} → {c['golden_pk']}",
                    "Golden ID":     c["golden_id"],
                }
                if desc_col and desc_col in txn_df.columns:
                    r[f"{desc_col} BEFORE"] = str(row.get(desc_col, ""))
                    r[f"{desc_col} AFTER"]  = c["golden_value"]
                # Add useful context columns
                for ctx in ["ebeln", "ebelp", "infnr", "mblnr", "mjahr", "zeile", "werks"]:
                    if ctx in row:
                        r[ctx] = str(row[ctx])
                rows.append(r)

    return pd.DataFrame(rows) if rows else pd.DataFrame()


# ════════════════════════════════════════════════════════════════════════════════
#  EXCEL  HELPERS
# ════════════════════════════════════════════════════════════════════════════════

def _border():
    s = Side(style="thin", color="FFD0D0D0")
    return Border(left=s, right=s, top=s, bottom=s)


def xl_hdr(ws, row, col, text, bg="FF1F3864", fg="FFFFFFFF", size=10):
    c = ws.cell(row=row, column=col, value=text)
    c.font      = Font(bold=True, color=fg, name="Calibri", size=size)
    c.fill      = PatternFill("solid", fgColor=bg)
    c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    c.border    = _border()
    return c


def xl_dat(ws, row, col, value, bg="FFFFFFFF", fg="FF1A1A1A",
           bold=False, size=10, align="left", wrap=False):
    c = ws.cell(row=row, column=col, value=value)
    c.font      = Font(bold=bold, color=fg, name="Calibri", size=size)
    c.fill      = PatternFill("solid", fgColor=bg)
    c.alignment = Alignment(horizontal=align, vertical="center", wrap_text=wrap)
    c.border    = _border()
    return c


def xl_title(ws, row, text, ncols, size=13, height=28, fg="FF1F3864"):
    ws.merge_cells(f"A{row}:{get_column_letter(ncols)}{row}")
    c = ws[f"A{row}"]
    c.value     = text
    c.font      = Font(bold=True, size=size, name="Calibri", color=fg)
    c.fill      = PatternFill("solid", fgColor="FFF0F4FF")
    c.alignment = Alignment(horizontal="center", vertical="center")
    ws.row_dimensions[row].height = height


def xl_sub(ws, row, text, ncols):
    ws.merge_cells(f"A{row}:{get_column_letter(ncols)}{row}")
    c = ws[f"A{row}"]
    c.value     = text
    c.font      = Font(italic=True, size=9, name="Calibri", color="FF555555")
    c.alignment = Alignment(horizontal="center")
    ws.row_dimensions[row].height = 15


# ════════════════════════════════════════════════════════════════════════════════
#  WRITE  SUMMARY  SHEET
# ════════════════════════════════════════════════════════════════════════════════

def write_summary(wb, summaries, master_table, column, run_id, ts):
    ws = wb.create_sheet("Summary", 0)
    ws.sheet_view.showGridLines = False
    N = 5

    xl_title(ws, 1,
             f"Correction Report  |  Table: {master_table.upper()}"
             f"  |  Column: {column.upper()}",
             N, size=14, height=32)
    xl_sub(ws, 2,
           f"Run ID: {run_id}   |   Generated: {ts}"
           f"   |   NO data has been changed yet — this is a preview report.",
           N)

    # What this report shows
    ws.merge_cells("A4:E4")
    ws["A4"].value = "What is this report?"
    ws["A4"].font  = Font(bold=True, size=11, name="Calibri", color="FF1F3864")
    ws.row_dimensions[4].height = 20

    ws.merge_cells("A5:E7")
    e = ws["A5"]
    e.value = (
        "This report shows exactly what will change in each SAP table when the "
        "duplicate corrections are applied.\n\n"
        "Each sheet below covers one table.\n"
        "RED cells = current value in SAP (will be replaced).\n"
        "GREEN cells = new golden value that replaces it.\n\n"
        "No data has been changed yet. Review this report, then run Script 3 to apply."
    )
    e.font      = Font(size=10, name="Calibri", color="FF1A1A1A")
    e.fill      = PatternFill("solid", fgColor="FFFFF8E8")
    e.alignment = Alignment(wrap_text=True, vertical="top")
    ws.row_dimensions[5].height = 80

    # Impact table
    r = 9
    ws["A9"].value = "Impact per Table"
    ws["A9"].font  = Font(bold=True, size=11, name="Calibri", color="FF1F3864")
    ws.row_dimensions[9].height = 20
    r += 1

    for ci, (label, bg) in enumerate(zip(
        ["Table", "Type", "Rows That Will Change", "What Changes"],
        ["FF1F3864", "FF1B6CA8", "FF7B4400", "FF1E6B3A"]
    ), 1):
        xl_hdr(ws, r, ci, label, bg=bg)
    ws.row_dimensions[r].height = 22
    r += 1

    for i, (tbl, ttype, n_rows, what) in enumerate(summaries):
        bg = "FFF8F9FA" if i % 2 == 0 else "FFFFFFFF"
        xl_dat(ws, r, 1, tbl.upper(),  bg=bg, bold=True)
        xl_dat(ws, r, 2, ttype,        bg=bg)
        xl_dat(ws, r, 3, n_rows,
               bg=("FFFFF9E6" if n_rows > 0 else bg),
               align="center", bold=(n_rows > 0))
        xl_dat(ws, r, 4, what,         bg=bg, wrap=True)
        ws.row_dimensions[r].height = 20
        r += 1

    # Legend
    r += 1
    ws.merge_cells(f"A{r}:E{r}")
    lc = ws[f"A{r}"]
    lc.value = (
        "COLOUR LEGEND:   "
        "RED cell = current value (will be replaced)   |   "
        "GREEN cell = new golden value   |   "
        "GREEN row = HIGH confidence   |   "
        "AMBER row = REVIEW confidence (please verify first)"
    )
    lc.font      = Font(italic=True, size=9, name="Calibri", color="FF555555")
    lc.fill      = PatternFill("solid", fgColor="FFF8F8F8")
    lc.alignment = Alignment(wrap_text=True)
    ws.row_dimensions[r].height = 22

    for col, w in zip(["A", "B", "C", "D", "E"], [22, 16, 22, 55, 15]):
        ws.column_dimensions[col].width = w


# ════════════════════════════════════════════════════════════════════════════════
#  WRITE  DATA  SHEET  (one per table)
# ════════════════════════════════════════════════════════════════════════════════

def write_data_sheet(wb, sheet_name, df, sheet_title_text, sub_text, is_master):
    ws = wb.create_sheet(sheet_name)
    ws.sheet_view.showGridLines = False
    ws.freeze_panes = "A4"

    N = max(len(df.columns) if df is not None and len(df) > 0 else 1, 5)
    hdr_fg = "FF1F3864" if is_master else "FF1B6CA8"

    xl_title(ws, 1, sheet_title_text, N, size=12, height=26, fg=hdr_fg)
    xl_sub(ws, 2, sub_text, N)

    if df is None or len(df) == 0:
        ws.cell(row=4, column=1, value="No corrections required for this table.").font = \
            Font(italic=True, size=10, name="Calibri", color="FF555555")
        return

    # ── Header background colour logic ────────────────────────────────
    def hbg(col_name):
        n = col_name.lower()
        if " before" in n:  return "FF7B1C1C"
        if " after"  in n:  return "FF1E6B3A"
        if n in ("confidence", "group #", "golden id"): return "FF7B4400"
        if n in ("will change?", "role", "action"):     return "FF1B6CA8"
        return "FF1F3864" if is_master else "FF1B6CA8"

    # ── Column widths ─────────────────────────────────────────────────
    def col_width(col_name):
        n = col_name.lower()
        if " before" in n or " after" in n: return 50
        w = {"confidence":14,"group #":10,"material no.":18,"role":20,
             "will change?":13,"golden id":18,"action":44,
             "matnr before":18,"matnr after":18}
        return w.get(n, 16)

    for ci, col in enumerate(df.columns, 1):
        xl_hdr(ws, 3, ci, col, bg=hbg(col))
        ws.column_dimensions[get_column_letter(ci)].width = col_width(col)
    ws.row_dimensions[3].height = 26

    # ── Data rows ─────────────────────────────────────────────────────
    BG_HIGH   = "FFECFFF3"
    BG_REVIEW = "FFFFF9E6"

    for ri, (_, row) in enumerate(df.iterrows(), 4):
        conf    = str(row.get("Confidence", ""))
        base_bg = (BG_HIGH   if conf == "HIGH"
                   else BG_REVIEW if conf == "REVIEW"
                   else ("FFFFFFFF" if ri % 2 == 0 else "FFF8F9FA"))

        for ci, col in enumerate(df.columns, 1):
            val  = row[col]
            coln = col.lower()

            if " before" in coln:
                bg, fg, bold = "FFFFF0F0", "FF7B1C1C", False
            elif " after" in coln:
                bg, fg, bold = "FFF0FAF4", "FF1E6B3A", True
            elif coln == "will change?":
                is_yes = str(val).upper() == "YES"
                bg  = "FFF0FAF4" if is_yes else base_bg
                fg  = "FF1E6B3A" if is_yes else "FF555555"
                bold = is_yes
            elif coln == "role":
                is_gold = "golden" in str(val).lower()
                bg, fg, bold = base_bg, ("FF1E6B3A" if is_gold else "FF7B1C1C"), True
            elif coln == "confidence":
                fg   = ("FF1E6B3A" if conf == "HIGH"
                        else "FF7B4400" if conf == "REVIEW" else "FF555555")
                bg, bold = base_bg, True
            else:
                bg, fg, bold = base_bg, "FF1A1A1A", False

            centre_cols = {"confidence", "group #", "material no.", "will change?",
                           "matnr before", "matnr after", "role"}
            xl_dat(ws, ri, ci, val, bg=bg, fg=fg, bold=bold,
                   align="center" if coln in centre_cols else "left",
                   wrap=(" before" in coln or " after" in coln or coln == "action"))

        ws.row_dimensions[ri].height = 22

    # ── Footer ────────────────────────────────────────────────────────
    foot = len(df) + 5
    ws.merge_cells(f"A{foot}:{get_column_letter(N)}{foot}")
    fc = ws[f"A{foot}"]
    fc.value = f"Total rows impacted in this table: {len(df)}"
    fc.font  = Font(bold=True, size=9, name="Calibri", color="FF1F3864")
    fc.fill  = PatternFill("solid", fgColor="FFF0F4FF")
    fc.alignment = Alignment(horizontal="center")
    ws.row_dimensions[foot].height = 18


# ════════════════════════════════════════════════════════════════════════════════
#  MAIN
# ════════════════════════════════════════════════════════════════════════════════

def run(db_params, master_table, column, txn_tables):
    run_id = datetime.now().strftime("%Y%m%d_%H%M%S")
    ts     = datetime.now().strftime("%d %b %Y %H:%M")

    log.info("=" * 60)
    log.info(f"  SCRIPT 2  |  run_id = {run_id}")
    log.info(f"  master_table  :  {master_table}")
    log.info(f"  column        :  {column}")
    log.info(f"  txn_tables    :  {txn_tables}")
    log.info("=" * 60)

    conn = pg_connect(db_params)

    # ── Load golden records ───────────────────────────────────────────
    golden_df = load_golden(conn, master_table, column)
    if len(golden_df) == 0:
        log.warning("  No golden records found. Run Script 1 first.")
        conn.close()
        return

    corrections = parse_corrections(golden_df)

    # ── Load master table ─────────────────────────────────────────────
    master_df = pg_read(conn, master_table)
    pk_col    = "matnr" if "matnr" in master_df.columns else master_df.columns[0]
    m_changes = master_change_table(master_df, pk_col, column, corrections)
    log.info(f"  {master_table}: {len(m_changes)} rows impacted")

    # ── Load transactional tables ─────────────────────────────────────
    txn_changes: dict = {}
    for txn in txn_tables:
        try:
            txn_df = pg_read(conn, txn)
            tc = txn_change_table(txn_df, txn, corrections)
            txn_changes[txn] = tc
            log.info(f"  {txn}: {len(tc)} rows impacted")
        except Exception as e:
            log.error(f"  {txn}: failed to load — {e}")
            txn_changes[txn] = pd.DataFrame()

    conn.close()

    # ── Build workbook ────────────────────────────────────────────────
    wb  = Workbook()
    wb.remove(wb.active)

    sub = (f"Run: {run_id}   |   {ts}   |   "
           f"Master: {master_table.upper()}   |   Column: {column.upper()}")

    # Summaries for the first sheet
    summaries = [
        (master_table, "Master table",  len(m_changes),
         f"Update {column.upper()} to golden value"),
    ]
    for txn, tc in txn_changes.items():
        dc  = TXN_DESC_COL.get(txn.lower(), "")
        what = f"Remap MATNR{' + update '+dc.upper() if dc else ''}"
        summaries.append((txn, "Transactional", len(tc), what))

    write_summary(wb, summaries, master_table, column, run_id, ts)

    write_data_sheet(
        wb, f"Master — {master_table.upper()}", m_changes,
        f"Master Table: {master_table.upper()}  |  Column: {column.upper()}  |  Proposed changes",
        sub, is_master=True,
    )

    for txn, tc in txn_changes.items():
        write_data_sheet(
            wb, f"Txn — {txn.upper()}", tc,
            f"Transactional Table: {txn.upper()}  |  MATNR Remapping",
            sub, is_master=False,
        )

    # Tab colours
    COLORS = ["1F3864", "1F3864", "1B6CA8", "7B4400", "1E6B3A", "4A235A", "7B1C1C"]
    for i, ws in enumerate(wb.worksheets):
        ws.sheet_properties.tabColor = COLORS[i % len(COLORS)]

    out_path = "Correction_Report.xlsx"
    wb.save(out_path)

    log.info("=" * 60)
    log.info("  SCRIPT 2 COMPLETE  —  no data changed")
    log.info(f"  Excel report  →  {out_path}")
    log.info("=" * 60)


# ════════════════════════════════════════════════════════════════════════════════
#  CLI ENTRY POINT
# ════════════════════════════════════════════════════════════════════════════════

if __name__ == "__main__":
    parser = argparse.ArgumentParser(
        description="Script 2 — Correction Report"
    )
    parser.add_argument("--host",         required=True)
    parser.add_argument("--port",         type=int, default=5432)
    parser.add_argument("--database",     required=True)
    parser.add_argument("--user",         required=True)
    parser.add_argument("--password",     required=True)
    parser.add_argument("--master_table", required=True)
    parser.add_argument("--column",       required=True)
    parser.add_argument("--txn_tables",   required=True)
    args = parser.parse_args()

    db  = {"host":args.host,"port":args.port,"database":args.database,
           "user":args.user,"password":args.password}
    txn = [t.strip() for t in args.txn_tables.split(",") if t.strip()]
    run(db, args.master_table, args.column, txn)
