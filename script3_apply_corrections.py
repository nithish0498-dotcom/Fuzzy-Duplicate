"""
================================================================================
  SCRIPT 3  |  Apply Corrections
================================================================================

  WHAT IT DOES
  ─────────────
  Reads the golden records table you pass, then applies every correction
  to the master table and all transactional tables:

  Master table
    → Updates column value to golden_value for ALL records in each cluster
    → Flags duplicate records  (bismt = 'DUP_OF_<golden>')  if bismt exists

  Transactional tables
    → Remaps matnr from duplicate → golden for every matching row
    → Also updates the description column (e.g. txz01 in ekpo) if present

  Writes every change to  dq_audit_log  in PostgreSQL.

  HOW YOUR FRONTEND CALLS IT
  ────────────────────────────
  python script3_apply_corrections.py \
      --host     localhost \
      --port     5432 \
      --database sap_staging \
      --user     postgres \
      --password secret \
      --master_table   makt \
      --column         maktx \
      --txn_tables     ekpo,eina,mseg \
      --golden_table   dq_golden_records

  NOTE
  ─────
  ALL rows in dq_golden_records for this master_table + column are applied.
  Your tool's approval node decides which rows to keep in that table before
  calling this script.

  OUTPUT
  ───────
  PostgreSQL table  →  dq_audit_log  (complete change history)

  INSTALL ONCE
  ─────────────
  pip install psycopg2-binary pandas
================================================================================
"""

import logging
import argparse
from datetime import datetime

import pandas as pd

logging.basicConfig(
    level=logging.INFO,
    format="%(asctime)s  %(message)s",
    datefmt="%H:%M:%S",
)
log = logging.getLogger(__name__)

# Description column to update per transactional table (add more as needed)
TXN_DESC_COL = {"ekpo": "txz01"}

# Primary key columns per SAP table
TABLE_PK = {
    "makt": ["matnr"],
    "mara": ["matnr"],
    "marc": ["matnr", "werks"],
    "mard": ["matnr", "werks", "lgort"],
    "mbew": ["matnr", "bwkey"],
    "ekpo": ["ebeln", "ebelp"],
    "eina": ["infnr"],
    "mseg": ["mblnr", "mjahr", "zeile"],
    "resb": ["rsnum", "rspos"],
}


# ════════════════════════════════════════════════════════════════════════════════
#  POSTGRESQL  HELPERS
# ════════════════════════════════════════════════════════════════════════════════

def pg_connect(params: dict):
    try:
        import psycopg2
        return psycopg2.connect(**params)
    except ImportError:
        raise SystemExit("ERROR: Run:  pip install psycopg2-binary")


def ensure_audit_table(conn):
    cur = conn.cursor()
    cur.execute("""
        CREATE TABLE IF NOT EXISTS dq_audit_log (
            id             SERIAL  PRIMARY KEY,
            run_id         TEXT,
            table_name     TEXT,
            record_key     TEXT,
            column_changed TEXT,
            value_before   TEXT,
            value_after    TEXT,
            golden_id      TEXT,
            cluster_id     TEXT,
            applied_at     TIMESTAMPTZ,
            note           TEXT
        )
    """)
    conn.commit()
    cur.close()


def flush_audit(conn, audit_rows: list):
    if not audit_rows:
        return
    try:
        import psycopg2.extras as pgx
    except ImportError:
        raise SystemExit("ERROR: Run:  pip install psycopg2-binary")
    cur = conn.cursor()
    pgx.execute_values(cur, """
        INSERT INTO dq_audit_log
          (run_id, table_name, record_key, column_changed,
           value_before, value_after, golden_id, cluster_id,
           applied_at, note)
        VALUES %s
    """, audit_rows)
    conn.commit()
    cur.close()
    log.info(f"  dq_audit_log: {len(audit_rows)} entries written")


def fetch_one_value(conn, table, pk_cols, pk_vals, target_col):
    """Fetch the current value of one column for one row."""
    where = " AND ".join(f'"{c}" = %s' for c in pk_cols)
    cur   = conn.cursor()
    cur.execute(f'SELECT "{target_col}" FROM "{table}" WHERE {where}', list(pk_vals))
    row = cur.fetchone()
    cur.close()
    return str(row[0]) if row and row[0] is not None else None


def update_one(conn, table, set_col, new_val, pk_cols, pk_vals):
    """UPDATE one row in one table."""
    where = " AND ".join(f'"{c}" = %s' for c in pk_cols)
    cur   = conn.cursor()
    cur.execute(
        f'UPDATE "{table}" SET "{set_col}" = %s WHERE {where}',
        [new_val] + list(pk_vals),
    )
    conn.commit()
    cur.close()


def fetch_rows_by_matnr(conn, table, matnr_val, pk_cols, extra_cols):
    """Fetch all rows in a transactional table where matnr = matnr_val."""
    all_cols = pk_cols + [c for c in extra_cols if c]
    col_str  = ", ".join(f'"{c}"' for c in all_cols)
    cur      = conn.cursor()
    cur.execute(
        f'SELECT {col_str} FROM "{table}" WHERE "matnr" = %s',
        (matnr_val,),
    )
    rows = cur.fetchall()
    cur.close()
    return rows, all_cols


def column_exists(conn, table, column):
    cur = conn.cursor()
    cur.execute(
        """SELECT 1 FROM information_schema.columns
           WHERE table_name = %s AND column_name = %s""",
        (table, column),
    )
    found = cur.fetchone() is not None
    cur.close()
    return found


# ════════════════════════════════════════════════════════════════════════════════
#  LOAD  GOLDEN  RECORDS
# ════════════════════════════════════════════════════════════════════════════════

def load_golden(conn, golden_table, master_table, column) -> list:
    """
    Load every row from the golden records table for this master_table + column.
    ALL rows are treated as approved — your tool controls what's in this table.
    """
    sql = f"""
        SELECT * FROM "{golden_table}"
        WHERE  master_table = %s
          AND  column_name  = %s
          AND  cluster_size > 1
        ORDER  BY cluster_id
    """
    df = pd.read_sql(sql, conn, params=(master_table, column)).fillna("").astype(str)
    log.info(f"  {golden_table}: {len(df)} golden records to apply")

    corrections = []
    for _, gr in df.iterrows():
        all_pks = [p.strip() for p in str(gr["source_pks"]).split("|") if p.strip()]
        dup_pks = [p for p in all_pks if p != gr["golden_pk"]]
        corrections.append({
            "golden_id":    gr["golden_id"],
            "cluster_id":   str(gr["cluster_id"]),
            "golden_pk":    gr["golden_pk"],
            "golden_value": gr["golden_value"],
            "all_pks":      all_pks,
            "dup_pks":      dup_pks,
        })
    return corrections


# ════════════════════════════════════════════════════════════════════════════════
#  APPLY  MASTER  TABLE
# ════════════════════════════════════════════════════════════════════════════════

def apply_master(conn, master_table, column, corrections, run_id, ts) -> list:
    """
    Update column = golden_value for EVERY record in each cluster
    (both the golden record and all duplicates get the standardized value).
    """
    pk_cols = TABLE_PK.get(master_table.lower(), ["matnr"])
    pk_col  = pk_cols[0]
    audit   = []

    for c in corrections:
        for pk_val in c["all_pks"]:
            old_val = fetch_one_value(conn, master_table, [pk_col], [pk_val], column)
            if old_val is None:
                log.warning(f"  {master_table}: pk={pk_val!r} not found — skipped")
                continue
            new_val = c["golden_value"]
            if old_val == new_val:
                continue    # already correct, skip

            update_one(conn, master_table, column, new_val, [pk_col], [pk_val])
            log.info(f"  {master_table}  {pk_col}={pk_val}"
                     f"  {column}: {old_val!r} → {new_val!r}")
            audit.append((
                run_id, master_table, str(pk_val), column,
                old_val, new_val,
                c["golden_id"], c["cluster_id"],
                ts, f"Standardized — cluster {c['cluster_id']}",
            ))

    return audit


def flag_duplicates(conn, master_table, corrections, run_id, ts) -> list:
    """
    Set bismt = 'DUP_OF_<golden_pk>' on each duplicate record so they
    can be identified and archived in SAP.
    Skipped if the table has no bismt column.
    """
    if not column_exists(conn, master_table, "bismt"):
        log.info(f"  {master_table}: no bismt column — skipping duplicate flag")
        return []

    pk_cols = TABLE_PK.get(master_table.lower(), ["matnr"])
    pk_col  = pk_cols[0]
    audit   = []

    for c in corrections:
        for dup_pk in c["dup_pks"]:
            current = fetch_one_value(conn, master_table, [pk_col], [dup_pk], "bismt")
            if current is None or str(current).strip():
                continue    # not found, or already has a value

            flag = f"DUP_OF_{c['golden_pk']}"
            update_one(conn, master_table, "bismt", flag, [pk_col], [dup_pk])
            log.info(f"  {master_table}  {pk_col}={dup_pk}  bismt → {flag!r}")
            audit.append((
                run_id, master_table, str(dup_pk), "bismt",
                "", flag,
                c["golden_id"], c["cluster_id"],
                ts, "Flagged as duplicate — safe to archive in SAP",
            ))

    return audit


# ════════════════════════════════════════════════════════════════════════════════
#  APPLY  TRANSACTIONAL  TABLE
# ════════════════════════════════════════════════════════════════════════════════

def apply_txn(conn, txn_table, corrections, run_id, ts) -> list:
    """
    For each duplicate MATNR in a transactional table:
      1. Remap matnr → golden_pk
      2. Update description column (e.g. txz01) if the table has one
    """
    pk_cols  = TABLE_PK.get(txn_table.lower(), ["ebeln", "ebelp"])
    desc_col = TXN_DESC_COL.get(txn_table.lower())
    extra    = [desc_col] if desc_col else []
    audit    = []

    for c in corrections:
        for dup_pk in c["dup_pks"]:
            rows, all_cols = fetch_rows_by_matnr(
                conn, txn_table, dup_pk, pk_cols, extra
            )
            for row_data in rows:
                n_pk    = len(pk_cols)
                pk_vals = row_data[:n_pk]
                pk_str  = "|".join(str(v) for v in pk_vals)

                # Remap MATNR
                update_one(conn, txn_table, "matnr", c["golden_pk"], pk_cols, pk_vals)
                log.info(f"  {txn_table}  pk={pk_str}"
                         f"  matnr: {dup_pk!r} → {c['golden_pk']!r}")
                audit.append((
                    run_id, txn_table, pk_str, "matnr",
                    dup_pk, c["golden_pk"],
                    c["golden_id"], c["cluster_id"],
                    ts, f"MATNR remapped — cluster {c['cluster_id']}",
                ))

                # Update description column if applicable
                if desc_col and len(row_data) > n_pk:
                    old_desc = str(row_data[n_pk] or "")
                    new_desc = c["golden_value"]
                    if old_desc != new_desc:
                        update_one(conn, txn_table, desc_col, new_desc, pk_cols, pk_vals)
                        log.info(f"  {txn_table}  pk={pk_str}"
                                 f"  {desc_col}: {old_desc!r} → {new_desc!r}")
                        audit.append((
                            run_id, txn_table, pk_str, desc_col,
                            old_desc, new_desc,
                            c["golden_id"], c["cluster_id"],
                            ts, f"Description updated — cluster {c['cluster_id']}",
                        ))

    return audit


# ════════════════════════════════════════════════════════════════════════════════
#  MAIN
# ════════════════════════════════════════════════════════════════════════════════

def run(db_params, master_table, column, txn_tables, golden_table):
    run_id = datetime.now().strftime("%Y%m%d_%H%M%S")
    ts     = datetime.now().isoformat()

    log.info("=" * 60)
    log.info(f"  SCRIPT 3  |  run_id = {run_id}")
    log.info(f"  master_table  :  {master_table}")
    log.info(f"  column        :  {column}")
    log.info(f"  txn_tables    :  {txn_tables}")
    log.info(f"  golden_table  :  {golden_table}")
    log.info("=" * 60)

    conn = pg_connect(db_params)
    log.info("  Connected to PostgreSQL")
    ensure_audit_table(conn)

    # ── Load golden records ───────────────────────────────────────────
    corrections = load_golden(conn, golden_table, master_table, column)
    if not corrections:
        log.warning(
            f"  No records found in '{golden_table}' for "
            f"{master_table}.{column}.\n"
            "  Run Script 1 first."
        )
        conn.close()
        return

    log.info(f"  {len(corrections)} clusters to apply")
    all_audit = []

    # ── Master table ──────────────────────────────────────────────────
    log.info(f"  Applying corrections → {master_table}")
    all_audit += apply_master(conn, master_table, column, corrections, run_id, ts)
    all_audit += flag_duplicates(conn, master_table, corrections, run_id, ts)

    # ── Transactional tables ──────────────────────────────────────────
    for txn in txn_tables:
        log.info(f"  Applying corrections → {txn}")
        try:
            all_audit += apply_txn(conn, txn, corrections, run_id, ts)
        except Exception as e:
            log.error(f"  {txn}: ERROR — {e}")

    # ── Write audit log ───────────────────────────────────────────────
    flush_audit(conn, all_audit)
    conn.close()

    log.info("=" * 60)
    log.info("  SCRIPT 3 COMPLETE")
    log.info(f"  Clusters applied :  {len(corrections)}")
    log.info(f"  Total changes    :  {len(all_audit)}")
    log.info(f"  Audit table      :  dq_audit_log")
    log.info("=" * 60)


# ════════════════════════════════════════════════════════════════════════════════
#  CLI ENTRY POINT
# ════════════════════════════════════════════════════════════════════════════════

if __name__ == "__main__":
    parser = argparse.ArgumentParser(
        description="Script 3 — Apply Corrections"
    )
    parser.add_argument("--host",         required=True)
    parser.add_argument("--port",         type=int, default=5432)
    parser.add_argument("--database",     required=True)
    parser.add_argument("--user",         required=True)
    parser.add_argument("--password",     required=True)
    parser.add_argument("--master_table", required=True,
                        help="SAP master table  e.g. makt")
    parser.add_argument("--column",       required=True,
                        help="Column that was standardized  e.g. maktx")
    parser.add_argument("--txn_tables",   required=True,
                        help="Comma-separated transactional tables  e.g. ekpo,eina,mseg")
    parser.add_argument("--golden_table", default="dq_golden_records",
                        help="Golden records table name  (default: dq_golden_records)")
    args = parser.parse_args()

    db  = {"host":args.host,"port":args.port,"database":args.database,
           "user":args.user,"password":args.password}
    txn = [t.strip() for t in args.txn_tables.split(",") if t.strip()]
    run(db, args.master_table, args.column, txn, args.golden_table)
