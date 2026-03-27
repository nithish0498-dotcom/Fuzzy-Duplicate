"""
================================================================================
  SCRIPT 1  |  Standardization & Golden Record Generation
================================================================================

  WHAT IT DOES
  ─────────────
  1. Reads one column from your SAP master table in PostgreSQL
  2. Cleans every value  (trim → uppercase → expand abbreviations → sort tokens)
  3. Finds fuzzy duplicate pairs using similarity scoring
  4. Groups duplicates into clusters
  5. Picks the best value per cluster as the "golden record"
  6. Saves results to  dq_golden_records  table in PostgreSQL
  7. Writes  Golden_Records_Report.xlsx

  HOW YOUR FRONTEND CALLS IT
  ────────────────────────────
  python script1_standardize_golden.py \
      --host     localhost \
      --port     5432 \
      --database sap_staging \
      --user     postgres \
      --password secret \
      --master_table  makt \
      --column        maktx \
      --txn_tables    ekpo,eina,mseg

  OUTPUTS
  ────────
  PostgreSQL table  →  dq_golden_records
  Excel file        →  Golden_Records_Report.xlsx

  INSTALL ONCE
  ─────────────
  pip install psycopg2-binary pandas openpyxl
  pip install rapidfuzz   ← optional, makes fuzzy matching ~8× faster
================================================================================
"""

import re
import json
import hashlib
import logging
import argparse
from datetime import datetime
from difflib import SequenceMatcher

import pandas as pd
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

# ── Fuzzy engine (rapidfuzz if available, difflib otherwise) ──────────────────
try:
    from rapidfuzz import fuzz as _rf
    def _similarity(a, b):
        return _rf.token_sort_ratio(str(a), str(b)) / 100.0
    _FUZZY_ENGINE = "rapidfuzz"
except ImportError:
    def _similarity(a, b):
        return SequenceMatcher(None, str(a), str(b)).ratio()
    _FUZZY_ENGINE = "difflib"

logging.basicConfig(
    level=logging.INFO,
    format="%(asctime)s  %(message)s",
    datefmt="%H:%M:%S",
)
log = logging.getLogger(__name__)


# ════════════════════════════════════════════════════════════════════════════════
#  CONFIGURATION  — edit these two sections to extend the cleaning rules
# ════════════════════════════════════════════════════════════════════════════════

# Common abbreviations found in SAP material descriptions
ABBR = {
    "SS":"STAINLESS STEEL",  "MS":"MILD STEEL",      "GI":"GALVANIZED IRON",
    "CI":"CAST IRON",        "CS":"CARBON STEEL",     "AL":"ALUMINIUM",
    "CU":"COPPER",           "BR":"BRASS",
    "PVC":"POLYVINYL CHLORIDE",
    "HDPE":"HIGH DENSITY POLYETHYLENE",
    "PP":"POLYPROPYLENE",    "FRP":"FIBRE REINFORCED PLASTIC",
    "BV":"BALL VALVE",       "GV":"GATE VALVE",       "CV":"CHECK VALVE",
    "NRV":"NON RETURN VALVE","PRV":"PRESSURE RELIEF VALVE",
    "RF":"RAISED FACE",      "FF":"FLAT FACE",
    "SW":"SOCKET WELD",      "BW":"BUTT WELD",
    "HEX":"HEXAGONAL",       "FLGD":"FLANGED",
    "SCR":"SCREWED",         "THD":"THREADED",
    "IS":"INDIAN STANDARD",  "BS":"BRITISH STANDARD",
    "DIN":"DEUTSCHES INSTITUT FUR NORMUNG",
    "ANSI":"AMERICAN NATIONAL STANDARD",
}

# Words that carry no matching value — removed before comparison
STOP_WORDS = {
    "A","AN","THE","FOR","OF","IN","WITH","TO","AT","BY","AND","OR",
    "USE","USED","TYPE","GRADE","QUALITY","STANDARD","STD",
    "AS","PER","NO","NOT","NEW","OLD","ITEM","MAKE","BRAND",
}

# Fuzzy score thresholds
HIGH_THRESHOLD   = 0.92    # ≥ this → HIGH confidence duplicate
REVIEW_THRESHOLD = 0.75    # ≥ this → REVIEW (needs human check)
# < REVIEW_THRESHOLD → treated as UNIQUE (no duplicate)


# ════════════════════════════════════════════════════════════════════════════════
#  STEP 1  STANDARDIZE
# ════════════════════════════════════════════════════════════════════════════════

def standardize(raw: str):
    """
    Clean one raw material description through 7 sequential steps.

    Returns
    -------
    (cleaned_value : str,  steps_applied : list[str])

    Steps
    -----
    1. Trim whitespace
    2. Uppercase
    3. Remove special characters (keep letters, digits, spaces, dots)
    4. Expand abbreviations           SS  →  STAINLESS STEEL
    5. Remove stop words              THE, FOR, OF …
    6. Normalise dimensions           M10 X 30  →  M10X30
    7. Token sort                     BOLT STEEL  =  STEEL BOLT
    """
    steps = []
    s     = str(raw)

    # 1 — trim
    c = re.sub(r"\s+", " ", s).strip()
    if c != s: steps.append("trim")
    s = c

    # 2 — uppercase
    u = s.upper()
    if u != s: steps.append("uppercase")
    s = u

    # 3 — special characters
    n = re.sub(r"[^\w\s.]", " ", s)
    n = re.sub(r"\s+", " ", n).strip()
    if n != s: steps.append("special_chars")
    s = n

    # 4 — abbreviation expansion
    tokens, expanded = s.split(), []
    for tok in tokens:
        key = tok.rstrip(".")          # "S.S" → try "SS"
        if key in ABBR:
            expanded.append(ABBR[key])
            steps.append(f"abbr:{key}")
        else:
            expanded.append(tok)
    s = " ".join(expanded)

    # 5 — stop words
    before = s.split()
    after  = [t for t in before if t not in STOP_WORDS]
    if len(after) < len(before):
        steps.append("stop_words")
    s = " ".join(after)

    # 6 — dimension normalisation
    s = re.sub(r"(M\d+X\d+)MM\b",              r"\1",     s)   # M10X30MM → M10X30
    s = re.sub(r"([A-Z]?\d+)\s*[X*×x]\s*(\d+)", r"\1X\2",  s)  # M10 X 30 → M10X30
    s = re.sub(r"\bX\b",                         " ",       s)  # orphan X
    s = re.sub(r"(\d+)\s*(INCH|IN\b)",           r"\1INCH", s)  # 2 IN → 2INCH
    s = re.sub(r"(\d+)\s*MM\b",                  r"\1MM",   s)  # 50 MM → 50MM
    s = re.sub(r"\bDIA\w*\b",                    " ",       s)  # DIA / DIAMETER
    s = re.sub(r"\s+",                            " ",       s).strip()

    # 7 — token sort  (BOLT STEEL → BOLT STEEL after sort, regardless of input order)
    sv = " ".join(sorted(s.split()))
    if sv != s:
        steps.append("token_sort")
    s = sv

    return s, steps


# ════════════════════════════════════════════════════════════════════════════════
#  STEP 2  FUZZY CLUSTERING
# ════════════════════════════════════════════════════════════════════════════════

def fuzzy_cluster(series: pd.Series):
    """
    Group similar values into clusters using blocking + Union-Find.

    How it works
    ─────────────
    1. Blocking   — only compare values that share the same 3-char prefix key.
                    This avoids comparing "BOLT" with "PUMP" (obviously different).
    2. Pairwise   — compare every pair within each block with fuzzy scoring.
    3. Union-Find — merge matched records into a single cluster efficiently.

    Returns
    -------
    cluster_ids : pd.Series   — integer cluster ID per row
    match_pairs : list[dict]  — every pair scored ≥ REVIEW_THRESHOLD
    """
    vals = series.tolist()
    idxs = list(series.index)

    def blocking_key(v):
        t = str(v).split()
        return f"{t[0][:3]}_{t[-1][:3]}" if t else "__empty__"

    blocks: dict = {}
    for idx, val in zip(idxs, vals):
        blocks.setdefault(blocking_key(str(val)), []).append(idx)

    # Union-Find with path compression
    parent = {i: i for i in idxs}

    def find(x):
        while parent[x] != x:
            parent[x] = parent[parent[x]]
            x = parent[x]
        return x

    def union(a, b):
        parent[find(a)] = find(b)

    match_pairs = []
    for blk in blocks.values():
        for i in range(len(blk)):
            for j in range(i + 1, len(blk)):
                ia, ib = blk[i], blk[j]
                score  = _similarity(str(series[ia]), str(series[ib]))
                if score >= REVIEW_THRESHOLD:
                    union(ia, ib)
                    match_pairs.append({
                        "val_a": str(series[ia]),
                        "val_b": str(series[ib]),
                        "score": round(score, 4),
                        "band" : "HIGH" if score >= HIGH_THRESHOLD else "REVIEW",
                    })

    # Assign sequential cluster IDs
    root_map: dict = {}
    next_id = [0]
    cluster_ids = []
    for idx in idxs:
        root = find(idx)
        if root not in root_map:
            root_map[root] = next_id[0]
            next_id[0] += 1
        cluster_ids.append(root_map[root])

    return pd.Series(cluster_ids, index=idxs), match_pairs


# ════════════════════════════════════════════════════════════════════════════════
#  STEP 3  ELECT GOLDEN RECORD
# ════════════════════════════════════════════════════════════════════════════════

def elect_golden(group: pd.DataFrame, std_col: str) -> int:
    """
    Score every record in a cluster and return the index of the winner.

    Scoring
    ────────
    +3.0   non-empty value
    +0.3   per word in standardized value  (longer = more complete)
    +3.0   most frequent value in the cluster  (majority vote)
    +0.1×  years since 2000 from last-change date  (more recent preferred)
    -0.15  per cleaning step applied  (fewer = cleaner original)
    """
    freq     = group[std_col].value_counts()
    date_col = next(
        (c for c in ["laeda", "aedat", "erdat", "updated_at"] if c in group.columns),
        None,
    )
    best = (-999.0, group.index[0])

    for idx, row in group.iterrows():
        sv = str(row[std_col])
        if sv.upper() in ("", "NAN", "NONE"):
            continue
        score  = 3.0 + len(sv.split()) * 0.3
        if freq.get(sv, 0) > 1:
            score += 3.0
        if date_col:
            try:
                yr = pd.to_datetime(row[date_col], errors="coerce").year
                if yr and yr > 2000:
                    score += (yr - 2000) * 0.1
            except Exception:
                pass
        try:
            score -= len(json.loads(row.get("_tr", "[]"))) * 0.15
        except Exception:
            pass
        if score > best[0]:
            best = (score, idx)

    return best[1]


# ════════════════════════════════════════════════════════════════════════════════
#  POSTGRESQL  HELPERS
# ════════════════════════════════════════════════════════════════════════════════

def pg_connect(params: dict):
    try:
        import psycopg2
        return psycopg2.connect(**params)
    except ImportError:
        raise SystemExit("ERROR: psycopg2 not installed.\nRun: pip install psycopg2-binary")


def pg_read(conn, table: str) -> pd.DataFrame:
    df = pd.read_sql(f'SELECT * FROM "{table}"', conn).fillna("").astype(str)
    log.info(f"  {table}: {len(df)} rows loaded")
    return df


def pg_save_golden(conn, golden_df: pd.DataFrame):
    try:
        import psycopg2.extras as pgx
    except ImportError:
        raise SystemExit("ERROR: psycopg2 not installed.\nRun: pip install psycopg2-binary")

    cur = conn.cursor()

    cur.execute("""
        CREATE TABLE IF NOT EXISTS dq_golden_records (
            id             SERIAL  PRIMARY KEY,
            run_id         TEXT,
            golden_id      TEXT,
            cluster_id     INTEGER,
            cluster_size   INTEGER,
            master_table   TEXT,
            column_name    TEXT,
            golden_pk      TEXT,
            golden_value   TEXT,
            original_value TEXT,
            source_pks     TEXT,
            confidence     TEXT,
            created_at     TIMESTAMPTZ
        )
    """)

    # Remove previous run for this master_table + column
    mt = golden_df["master_table"].iloc[0]
    cn = golden_df["column_name"].iloc[0]
    cur.execute(
        "DELETE FROM dq_golden_records WHERE master_table = %s AND column_name = %s",
        (mt, cn),
    )

    rows = [
        (
            r["run_id"], r["golden_id"],  r["cluster_id"], r["cluster_size"],
            r["master_table"], r["column_name"],
            r["golden_pk"],    r["golden_value"],
            r["original_value"], r["source_pks"],
            r["confidence"],   r["created_at"],
        )
        for _, r in golden_df.iterrows()
    ]
    pgx.execute_values(
        cur,
        """
        INSERT INTO dq_golden_records
          (run_id, golden_id, cluster_id, cluster_size, master_table, column_name,
           golden_pk, golden_value, original_value, source_pks, confidence, created_at)
        VALUES %s
        """,
        rows,
    )
    conn.commit()
    cur.close()
    log.info(f"  Saved {len(rows)} records → dq_golden_records")


# ════════════════════════════════════════════════════════════════════════════════
#  EXCEL  HELPERS
# ════════════════════════════════════════════════════════════════════════════════

def _border():
    s = Side(style="thin", color="FFD0D0D0")
    return Border(left=s, right=s, top=s, bottom=s)


def xl_header(ws, row, col, text, bg="FF1F3864", fg="FFFFFFFF", size=10):
    c = ws.cell(row=row, column=col, value=text)
    c.font      = Font(bold=True, color=fg, name="Calibri", size=size)
    c.fill      = PatternFill("solid", fgColor=bg)
    c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    c.border    = _border()
    return c


def xl_data(ws, row, col, value, bg="FFFFFFFF", fg="FF1A1A1A",
            bold=False, size=10, align="left", wrap=False):
    c = ws.cell(row=row, column=col, value=value)
    c.font      = Font(bold=bold, color=fg, name="Calibri", size=size)
    c.fill      = PatternFill("solid", fgColor=bg)
    c.alignment = Alignment(horizontal=align, vertical="center", wrap_text=wrap)
    c.border    = _border()
    return c


def xl_title(ws, row, text, ncols, size=14, height=32):
    ws.merge_cells(f"A{row}:{get_column_letter(ncols)}{row}")
    c = ws[f"A{row}"]
    c.value     = text
    c.font      = Font(bold=True, size=size, name="Calibri", color="FF1F3864")
    c.fill      = PatternFill("solid", fgColor="FFF0F4FF")
    c.alignment = Alignment(horizontal="center", vertical="center")
    ws.row_dimensions[row].height = height


def xl_subtitle(ws, row, text, ncols):
    ws.merge_cells(f"A{row}:{get_column_letter(ncols)}{row}")
    c = ws[f"A{row}"]
    c.value     = text
    c.font      = Font(italic=True, size=9, name="Calibri", color="FF555555")
    c.alignment = Alignment(horizontal="center")
    ws.row_dimensions[row].height = 15


# ════════════════════════════════════════════════════════════════════════════════
#  WRITE  GOLDEN RECORDS REPORT
# ════════════════════════════════════════════════════════════════════════════════

def write_golden_report(golden_df, master_df, pk_col, column,
                        master_table, run_id, ts, path):
    wb = Workbook()
    ws = wb.active
    ws.title = "Golden Records"
    ws.sheet_view.showGridLines = False
    ws.freeze_panes = "A5"

    NCOLS = 8

    # ── Title & subtitle ──────────────────────────────────────────────
    xl_title(ws, 1,
             f"Golden Records Report  |  Table: {master_table.upper()}"
             f"  |  Column: {column.upper()}",
             NCOLS)
    xl_subtitle(ws, 2,
                f"Run ID: {run_id}   |   Generated: {ts[:19].replace('T', ' ')}"
                f"   |   Engine: {_FUZZY_ENGINE}"
                f"   |   HIGH ≥ {HIGH_THRESHOLD}   REVIEW ≥ {REVIEW_THRESHOLD}",
                NCOLS)

    # ── KPI strip: row 3 = labels, row 4 = values ─────────────────────
    dup_groups = golden_df[golden_df["cluster_size"] > 1]
    kpis = [
        ("Total Records",          len(master_df),                              "FF1F3864"),
        ("In Duplicate Groups",    int((master_df["_csize"] > 1).sum()),        "FF7B1C1C"),
        ("Duplicate Groups Found", len(dup_groups),                             "FF7B4400"),
        ("HIGH Confidence",        int((golden_df["confidence"]=="HIGH").sum()), "FF1E6B3A"),
        ("REVIEW Confidence",      int((golden_df["confidence"]=="REVIEW").sum()),"FF1B6CA8"),
    ]
    ws.row_dimensions[3].height = 13
    ws.row_dimensions[4].height = 42
    for ki, (label, value, colour) in enumerate(kpis):
        c1, c2 = ki * 2 + 1, ki * 2 + 2
        ws.merge_cells(start_row=3, start_column=c1, end_row=3, end_column=c2)
        lc = ws.cell(row=3, column=c1, value=label)
        lc.font      = Font(bold=True, size=8, name="Calibri", color=colour)
        lc.alignment = Alignment(horizontal="center")
        ws.merge_cells(start_row=4, start_column=c1, end_row=4, end_column=c2)
        vc = ws.cell(row=4, column=c1, value=value)
        vc.font      = Font(bold=True, size=22, name="Calibri", color=colour)
        vc.fill      = PatternFill("solid", fgColor="FFF8F8F8")
        vc.alignment = Alignment(horizontal="center", vertical="center")

    # ── Column headers ────────────────────────────────────────────────
    COL_DEFS = [
        # label                                                 width  bg_colour
        ("Group #",                                              8,   "FF1F3864"),
        ("Confidence",                                          13,   "FF7B4400"),
        ("Count",                                               10,   "FF7B4400"),
        ("All Material Numbers",                                36,   "FF1F3864"),
        (f"All Original Values — {column.upper()} (raw from SAP)", 58, "FF7B1C1C"),
        ("Golden Material No.\n(keep this record)",             22,   "FF1E6B3A"),
        (f"Golden Value — {column.upper()}\n(replaces all originals above)", 56, "FF1E6B3A"),
        ("Cleaning Steps Applied",                              30,   "FF3D3D3D"),
    ]
    for ci, (label, width, bg) in enumerate(COL_DEFS, 1):
        xl_header(ws, 5, ci, label, bg=bg)
        ws.column_dimensions[get_column_letter(ci)].width = width
    ws.row_dimensions[5].height = 30

    # ── Build per-cluster member list ─────────────────────────────────
    members: dict = {}
    for _, row in master_df.iterrows():
        cid = int(row["_cid"])
        members.setdefault(cid, []).append({
            "pk":   str(row[pk_col]),
            "orig": str(row[column]),
        })

    # Duplicate groups first, then unique records
    ordered = pd.concat([
        golden_df[golden_df["cluster_size"] > 1],
        golden_df[golden_df["cluster_size"] == 1],
    ], ignore_index=True)

    BG_HIGH   = "FFECFFF3"
    BG_REVIEW = "FFFFF9E6"

    for ri, (_, gr) in enumerate(ordered.iterrows(), 6):
        conf = str(gr["confidence"])
        cid  = int(gr["cluster_id"])
        sz   = int(gr["cluster_size"])

        row_bg = (BG_HIGH   if conf == "HIGH"
                  else BG_REVIEW if conf == "REVIEW"
                  else ("FFFFFFFF" if ri % 2 == 0 else "FFF8F9FA"))

        mems     = members.get(cid, [])
        all_pks  = " | ".join(m["pk"]   for m in mems)
        all_orig = "\n".join(f"• {m['pk']}: {m['orig']}" for m in mems)

        try:
            steps = json.loads(gr.get("transforms", "[]"))
            steps_text = ", ".join(steps) if steps else "—"
        except Exception:
            steps_text = "—"

        conf_fg = ("FF1E6B3A" if conf == "HIGH"
                   else "FF7B4400" if conf == "REVIEW"
                   else "FF555555")

        xl_data(ws, ri, 1, cid,                  bg=row_bg, align="center", bold=True)
        xl_data(ws, ri, 2, conf,                  bg=row_bg, fg=conf_fg,  bold=True, align="center")
        xl_data(ws, ri, 3, sz,                    bg=row_bg, align="center")
        xl_data(ws, ri, 4, all_pks,               bg=row_bg, wrap=True)
        xl_data(ws, ri, 5, all_orig,              bg="FFFFF0F0", fg="FF7B1C1C", wrap=True)
        xl_data(ws, ri, 6, gr["golden_pk"],       bg="FFF0FAF4", fg="FF1E6B3A", bold=True, align="center")
        xl_data(ws, ri, 7, gr["golden_value"],    bg="FFF0FAF4", fg="FF1E6B3A", bold=True, wrap=True)
        xl_data(ws, ri, 8, steps_text,            bg=row_bg,  fg="FF888888", wrap=True)

        ws.row_dimensions[ri].height = max(18 * max(sz, 1), 22)

    # ── Legend ────────────────────────────────────────────────────────
    foot = len(ordered) + 8
    ws.merge_cells(f"A{foot}:{get_column_letter(NCOLS)}{foot}")
    lc = ws[f"A{foot}"]
    lc.value = (
        "LEGEND:   "
        "GREEN background = HIGH confidence (3+ very similar records)   |   "
        "AMBER background = REVIEW (2 similar records — verify before applying)   |   "
        "WHITE = UNIQUE (no duplicate found)"
    )
    lc.font      = Font(italic=True, size=9, name="Calibri", color="FF555555")
    lc.alignment = Alignment(wrap_text=True)
    ws.row_dimensions[foot].height = 18

    ws.sheet_properties.tabColor = "1F3864"
    wb.save(path)
    log.info(f"  ✓  Golden Records Report  →  {path}")


# ════════════════════════════════════════════════════════════════════════════════
#  MAIN
# ════════════════════════════════════════════════════════════════════════════════

def run(db_params, master_table, column, txn_tables):
    run_id = datetime.now().strftime("%Y%m%d_%H%M%S")
    ts     = datetime.now().isoformat()

    log.info("=" * 60)
    log.info(f"  SCRIPT 1  |  run_id = {run_id}")
    log.info(f"  master_table  :  {master_table}")
    log.info(f"  column        :  {column}")
    log.info(f"  txn_tables    :  {txn_tables}")
    log.info(f"  fuzzy_engine  :  {_FUZZY_ENGINE}")
    log.info("=" * 60)

    conn = pg_connect(db_params)
    log.info("  Connected to PostgreSQL")

    # ── Load master table ─────────────────────────────────────────────
    master_df = pg_read(conn, master_table)

    if column not in master_df.columns:
        conn.close()
        raise SystemExit(
            f"ERROR: Column '{column}' not found in table '{master_table}'.\n"
            f"Available columns: {list(master_df.columns)}"
        )

    # Detect primary key  (SAP master tables always use matnr)
    pk_col = "matnr" if "matnr" in master_df.columns else master_df.columns[0]
    log.info(f"  Primary key : {pk_col}   |   Total rows : {len(master_df)}")

    # ── Standardize ───────────────────────────────────────────────────
    log.info(f"  Standardizing column '{column}' ...")
    std_values, transform_lists = [], []
    for raw in master_df[column]:
        sv, steps = standardize(raw)
        std_values.append(sv)
        transform_lists.append(json.dumps(steps))

    master_df["_std"]   = std_values
    master_df["_tr"]    = transform_lists
    n_changed = (
        master_df[column].str.strip().str.upper() != master_df["_std"].str.strip()
    ).sum()
    log.info(f"  {n_changed} / {len(master_df)} values changed by standardization")

    # ── Cluster ───────────────────────────────────────────────────────
    log.info("  Running fuzzy clustering ...")
    cids, pairs = fuzzy_cluster(master_df["_std"])
    master_df["_cid"]   = cids
    master_df["_csize"] = master_df["_cid"].map(cids.value_counts().to_dict())

    in_clusters = int((master_df["_csize"] > 1).sum())
    log.info(f"  {len(pairs)} match pairs found")
    log.info(f"  {in_clusters} records are in duplicate clusters")

    # ── Elect golden records ──────────────────────────────────────────
    log.info("  Electing golden records ...")
    golden_rows = []

    for cid, grp in master_df.groupby("_cid"):
        g_idx  = elect_golden(grp, "_std")
        gpk    = str(grp.loc[g_idx, pk_col])
        gval   = str(grp.loc[g_idx, "_std"])
        orig   = str(grp.loc[g_idx, column])
        sz     = len(grp)
        src    = " | ".join(grp[pk_col].tolist())
        tr_str = grp.loc[g_idx, "_tr"]

        gid  = "GR-" + hashlib.md5(
            "|".join(sorted(grp[pk_col].tolist())).encode()
        ).hexdigest()[:8].upper()

        conf = "HIGH" if sz >= 3 else ("REVIEW" if sz == 2 else "UNIQUE")

        if sz > 1:
            log.info(f"    Cluster {cid:3d}  |  sz={sz}  |  {conf}"
                     f"  |  golden={gpk!r}  |  value={gval!r}")

        golden_rows.append({
            "run_id":         run_id,
            "golden_id":      gid,
            "cluster_id":     int(cid),
            "cluster_size":   sz,
            "master_table":   master_table,
            "column_name":    column,
            "golden_pk":      gpk,
            "golden_value":   gval,
            "original_value": orig,
            "source_pks":     src,
            "confidence":     conf,
            "transforms":     tr_str,
            "created_at":     ts,
        })

    golden_df  = pd.DataFrame(golden_rows)
    dup_count  = int((golden_df["cluster_size"] > 1).sum())

    # ── Save to PostgreSQL ────────────────────────────────────────────
    pg_save_golden(conn, golden_df)
    conn.close()

    # ── Write Excel report ────────────────────────────────────────────
    out_path = f"Golden_Records_Report.xlsx"
    write_golden_report(
        golden_df, master_df, pk_col, column,
        master_table, run_id, ts, out_path,
    )

    log.info("=" * 60)
    log.info("  SCRIPT 1 COMPLETE")
    log.info(f"  Total records    :  {len(master_df)}")
    log.info(f"  Duplicate groups :  {dup_count}")
    log.info(f"  DB table         :  dq_golden_records")
    log.info(f"  Excel report     :  {out_path}")
    log.info("=" * 60)


# ════════════════════════════════════════════════════════════════════════════════
#  CLI ENTRY POINT
# ════════════════════════════════════════════════════════════════════════════════

if __name__ == "__main__":
    parser = argparse.ArgumentParser(
        description="Script 1 — Standardize & Generate Golden Records"
    )
    parser.add_argument("--host",         required=True,              help="PostgreSQL host")
    parser.add_argument("--port",         type=int, default=5432,     help="PostgreSQL port")
    parser.add_argument("--database",     required=True,              help="Database name")
    parser.add_argument("--user",         required=True,              help="Username")
    parser.add_argument("--password",     required=True,              help="Password")
    parser.add_argument("--master_table", required=True,              help="e.g. makt")
    parser.add_argument("--column",       required=True,              help="e.g. maktx")
    parser.add_argument("--txn_tables",   required=True,
                        help="Comma-separated transactional tables  e.g. ekpo,eina,mseg")
    args = parser.parse_args()

    db = {
        "host":     args.host,
        "port":     args.port,
        "database": args.database,
        "user":     args.user,
        "password": args.password,
    }
    txn = [t.strip() for t in args.txn_tables.split(",") if t.strip()]
    run(db, args.master_table, args.column, txn)
