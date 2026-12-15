"""Развернуть схему и загрузить модель заказчика в демо-базу.

    MSSQL_PASSWORD=... python demo/seed.py
"""

import json
import os
import sys
from pathlib import Path

import openpyxl
import pymssql

ROOT = Path(__file__).resolve().parent.parent
XLSX = ROOT.parent.parent / "Модель Проекта-1.xlsx"

SQL = dict(
    server=os.getenv("MSSQL_HOST", "127.0.0.1"),
    port=int(os.getenv("MSSQL_PORT", "1433")),
    user=os.getenv("MSSQL_USER", "sa"),
    password=os.getenv("MSSQL_PASSWORD", ""),
    autocommit=True,
)


def deploy():
    conn = pymssql.connect(database="master", **SQL)
    cur = conn.cursor()
    for name in ("01_schema.sql", "02_procedures.sql"):
        script = (ROOT / "sql" / name).read_text(encoding="utf-8")
        for batch in [b for b in script.split("\nGO\n") if b.strip()]:
            cur.execute(batch)
        print(f"выполнен {name}")
    conn.close()


def load():
    ws = openpyxl.load_workbook(XLSX, data_only=True)["БД"]
    rows = [{"p": r[0], "d": r[1].strftime("%Y-%m-%d"), "t": r[2], "l1": r[3], "l2": r[4],
             "l3": r[5], "pt": r[6], "s": r[7], "a": r[8], "sa": r[9], "c": r[10],
             "m": r[11].strftime("%Y-%m-%d"), "v": r[12]}
            for r in ws.iter_rows(min_row=2, values_only=True) if r[0] is not None]
    project = str(rows[0]["p"])
    payload = json.dumps(rows, ensure_ascii=False, separators=(",", ":"))

    conn = pymssql.connect(database="ProjectData", **SQL)
    cur = conn.cursor()
    cur.execute("EXEC dbo.usp_SyncProject %s, %s, %s", (project, project, payload))
    print(f"загружено {len(rows)} строк проекта «{project}»")
    conn.close()


if __name__ == "__main__":
    if not XLSX.exists():
        sys.exit(f"нет файла модели: {XLSX}")
    deploy()
    load()
