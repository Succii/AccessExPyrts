import os
import re
import shutil
import threading
import queue
import tkinter as tk
from tkinter import ttk, filedialog, messagebox
from typing import Dict

import pandas as pd
import pyodbc


# =============================
# Backend: Excel -> Access (pyodbc)
# =============================

ACCESS_DRIVER = r"{Microsoft Access Driver (*.mdb, *.accdb)}"


def sanitize_identifier(name: str) -> str:
    s = str(name).strip()
    s = re.sub(r"\s+", "_", s)
    s = re.sub(r"[^A-Za-z0-9_]", "", s)
    if not s:
        s = "Column"
    if s[0].isdigit():
        s = "C_" + s
    return s


def access_sql_type_for_series(series: pd.Series) -> str:
    # datetime
    if pd.api.types.is_datetime64_any_dtype(series):
        return "DATETIME"
    # bool
    if pd.api.types.is_bool_dtype(series):
        return "YESNO"
    # int
    if pd.api.types.is_integer_dtype(series):
        return "LONG"
    # float
    if pd.api.types.is_float_dtype(series):
        return "DOUBLE"

    # text / memo
    non_null = series.dropna().astype(str)
    if len(non_null) == 0:
        return "TEXT(255)"
    max_len = int(non_null.map(len).max())
    if max_len <= 255:
        return f"TEXT({max(10, min(255, max_len))})"
    return "LONGTEXT"  # memo


def connect_access(acc_path: str) -> pyodbc.Connection:
    conn_str = f"DRIVER={ACCESS_DRIVER};DBQ={acc_path};"
    return pyodbc.connect(conn_str, autocommit=False)


def table_exists(conn: pyodbc.Connection, table_name: str) -> bool:
    cur = conn.cursor()
    rows = cur.tables(table=table_name).fetchall()
    return len(rows) > 0


def drop_table(conn: pyodbc.Connection, table_name: str) -> None:
    cur = conn.cursor()
    cur.execute(f"DROP TABLE [{table_name}]")
    conn.commit()


def create_table_from_df(conn: pyodbc.Connection, table_name: str, df: pd.DataFrame) -> Dict[str, str]:
    """
    Creates table from df. Returns a mapping original_col -> safe_col.
    """
    cur = conn.cursor()

    # Make unique sanitized column names
    used = set()
    col_map: Dict[str, str] = {}
    for col in df.columns:
        base = sanitize_identifier(col)
        name = base
        k = 1
        while name.lower() in used:
            k += 1
            name = f"{base}_{k}"
        used.add(name.lower())
        col_map[str(col)] = name

    col_defs = []
    for original, safe in col_map.items():
        sql_type = access_sql_type_for_series(df[original])
        col_defs.append(f"[{safe}] {sql_type}")

    ddl = f"CREATE TABLE [{table_name}] ({', '.join(col_defs)})"
    cur.execute(ddl)
    conn.commit()
    return col_map


def insert_df(conn: pyodbc.Connection, table_name: str, df: pd.DataFrame, col_map: Dict[str, str], log, batch_size: int = 500):
    original_cols = list(col_map.keys())
    safe_cols = [col_map[c] for c in original_cols]

    # NaN -> None
    data = df[original_cols].where(pd.notnull(df[original_cols]), None)

    placeholders = ", ".join(["?"] * len(safe_cols))
    cols_sql = ", ".join([f"[{c}]" for c in safe_cols])
    sql = f"INSERT INTO [{table_name}] ({cols_sql}) VALUES ({placeholders})"

    rows = [tuple(r) for r in data.itertuples(index=False, name=None)]
    if not rows:
        log("No rows to insert.")
        return

    cur = conn.cursor()
    cur.fast_executemany = True

    total = len(rows)
    inserted = 0

    for i in range(0, total, batch_size):
        batch = rows[i:i + batch_size]
        cur.executemany(sql, batch)
        inserted += len(batch)
        log(f"Inserted {inserted}/{total} rows...")

    conn.commit()


def ensure_access_db(acc_path: str, mode: str, template_path: str, log):
    """
    mode:
      - "use_existing_or_create": if missing, create from template; if exists, keep it
      - "replace": delete if exists, then create from template
    """
    if mode not in ("use_existing_or_create", "replace"):
        raise ValueError("Invalid DB mode. Use 'use_existing_or_create' or 'replace'.")

    if not os.path.exists(template_path):
        raise FileNotFoundError(f"Template DB not found: {template_path}")

    if os.path.exists(acc_path):
        if mode == "replace":
            log("Replacing existing database...")
            os.remove(acc_path)
            shutil.copy2(template_path, acc_path)
            log("Database replaced from template.")
        else:
            log("Using existing database (no replace).")
    else:
        log("Database does not exist; creating from template...")
        os.makedirs(os.path.dirname(acc_path) or ".", exist_ok=True)
        shutil.copy2(template_path, acc_path)
        log("Database created from template.")


def run_import(
    excel_path: str,
    sheet_name: str,
    access_path: str,
    table_name: str,
    log,
    *,
    db_mode: str = "use_existing_or_create",
    template_db_path: str = "blank_template.accdb",
    replace_table: bool = True,
    batch_size: int = 500,
):
    """
    Excel -> Access import.
    - db_mode: 'use_existing_or_create' OR 'replace'
    - template_db_path: path to a blank .accdb to copy when creating/replacing
    - replace_table: if True, drops table if it exists before creating
    """
    log("Starting import...")
    log(f"Excel: {excel_path}")
    log(f"Sheet: {sheet_name}")
    log(f"Access DB: {access_path}")
    log(f"Table: {table_name}")
    log(f"DB mode: {db_mode}")
    log(f"Template: {template_db_path}")

    ensure_access_db(access_path, db_mode, template_db_path, log)

    df = pd.read_excel(excel_path, sheet_name=sheet_name)
    log(f"Loaded {len(df)} rows, {len(df.columns)} columns from Excel.")

    with connect_access(access_path) as conn:
        if table_exists(conn, table_name):
            if replace_table:
                log(f"Table [{table_name}] exists; dropping it...")
                drop_table(conn, table_name)
                log("Table dropped.")
            else:
                log(f"Table [{table_name}] exists; will append (mapping assumes same column names).")

        if not table_exists(conn, table_name):
            log(f"Creating table [{table_name}] from Excel columns...")
            col_map = create_table_from_df(conn, table_name, df)
            log(f"Created table with {len(col_map)} columns.")
        else:
            col_map = {str(c): sanitize_identifier(c) for c in df.columns}

        log("Inserting rows...")
        insert_df(conn, table_name, df, col_map, log, batch_size=batch_size)

    log("✅ Import completed.")


# =============================
# GUI
# =============================

class ExcelToAccessGUI(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title("Excel → Access Importer")
        self.geometry("980x680")

        self.excel_path = tk.StringVar()
        self.access_path = tk.StringVar()
        self.table_name = tk.StringVar(value="ImportedData")
        self.sheet_name = tk.StringVar()

        # NEW: DB mode + template path + table behavior
        self.db_mode = tk.StringVar(value="use_existing_or_create")  # or "replace"
        self.template_db_path = tk.StringVar(value="blank_template.accdb")
        self.replace_table = tk.BooleanVar(value=True)
        self.batch_size = tk.IntVar(value=500)

        self.df_preview = None
        self.log_queue = queue.Queue()

        self._build_ui()
        self._poll_log_queue()

    def _build_ui(self):
        # Top frame (file selection)
        top = ttk.LabelFrame(self, text="Files")
        top.pack(fill="x", padx=10, pady=8)

        ttk.Label(top, text="Excel (.xlsx):").grid(row=0, column=0, sticky="w", padx=6, pady=6)
        ttk.Entry(top, textvariable=self.excel_path, width=80).grid(row=0, column=1, sticky="we", padx=6, pady=6)
        ttk.Button(top, text="Browse...", command=self.pick_excel).grid(row=0, column=2, padx=6, pady=6)

        ttk.Label(top, text="Access (.accdb):").grid(row=1, column=0, sticky="w", padx=6, pady=6)
        ttk.Entry(top, textvariable=self.access_path, width=80).grid(row=1, column=1, sticky="we", padx=6, pady=6)
        ttk.Button(top, text="Browse...", command=self.pick_access).grid(row=1, column=2, padx=6, pady=6)

        ttk.Label(top, text="Template (.accdb):").grid(row=2, column=0, sticky="w", padx=6, pady=6)
        ttk.Entry(top, textvariable=self.template_db_path, width=80).grid(row=2, column=1, sticky="we", padx=6, pady=6)
        ttk.Button(top, text="Browse...", command=self.pick_template).grid(row=2, column=2, padx=6, pady=6)

        top.columnconfigure(1, weight=1)

        # Options frame
        opts = ttk.LabelFrame(self, text="Options")
        opts.pack(fill="x", padx=10, pady=8)

        ttk.Label(opts, text="Sheet:").grid(row=0, column=0, sticky="w", padx=6, pady=6)
        self.sheet_combo = ttk.Combobox(opts, textvariable=self.sheet_name, state="readonly", width=40)
        self.sheet_combo.grid(row=0, column=1, sticky="w", padx=6, pady=6)

        ttk.Label(opts, text="Table name:").grid(row=0, column=2, sticky="w", padx=6, pady=6)
        ttk.Entry(opts, textvariable=self.table_name, width=30).grid(row=0, column=3, sticky="w", padx=6, pady=6)

        ttk.Button(opts, text="Load Sheets", command=self.load_sheets).grid(row=0, column=4, padx=6, pady=6)
        ttk.Button(opts, text="Preview", command=self.preview_data).grid(row=0, column=5, padx=6, pady=6)

        ttk.Label(opts, text="DB mode:").grid(row=1, column=0, sticky="w", padx=6, pady=6)
        ttk.Combobox(
            opts,
            textvariable=self.db_mode,
            state="readonly",
            values=["use_existing_or_create", "replace"],
            width=40
        ).grid(row=1, column=1, sticky="w", padx=6, pady=6)

# Press Shift+F10 to execute it or replace it with your code.
# Press Double Shift to search everywhere for classes, files, tool windows, actions, and settings.


def print_hi(name):
    # Use a breakpoint in the code line below to debug your script.
    print(f'Hi, {name}')  # Press Ctrl+F8 to toggle the breakpoint.


# Press the green button in the gutter to run the script.
if __name__ == '__main__':
    print_hi('PyCharm')

# See PyCharm help at https://www.jetbrains.com/help/pycharm/
