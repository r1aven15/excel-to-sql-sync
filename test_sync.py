"""Проверка прототипа синхронизации Excel -> MS SQL на реальном файле заказчика.

Запуск: python proposals/excel-sql-sync/test_sync.py
Требует контейнер mssql:
  docker run -d --name mssql -e ACCEPT_EULA=Y -e MSSQL_SA_PASSWORD=... \
    -p 1433:1433 mcr.microsoft.com/mssql/server:2022-latest
"""

import json
import time

import openpyxl
import pymssql

SERVER, PORT, USER, PASSWORD, DB = "127.0.0.1", 1433, "sa", "Str0ng!Passw0rd", "ProjectData"
XLSX = "Модель Проекта-1.xlsx"
PROJECT = "Проект-1"


def connect(autocommit=True):
    return pymssql.connect(server=SERVER, port=PORT, user=USER, password=PASSWORD,
                           database=DB, autocommit=autocommit)


def q(cur, sql, params=None):
    """Выполнить запрос и вернуть последний набор результатов."""
    cur.execute(sql, params)
    rows = []
    while True:
        try:
            rows = cur.fetchall()
        except pymssql.Error:
            rows = []
        if not cur.nextset():
            return rows


def load_rows(path):
    ws = openpyxl.load_workbook(path, data_only=True)["БД"]
    rows = []
    for r in ws.iter_rows(min_row=2, values_only=True):
        if r[0] is None:
            continue
        rows.append({
            "p": r[0], "d": r[1].strftime("%Y-%m-%d"), "t": r[2],
            "l1": r[3], "l2": r[4], "l3": r[5], "pt": r[6],
            "s": r[7], "a": r[8], "sa": r[9], "c": r[10],
            "m": r[11].strftime("%Y-%m-%d"), "v": r[12],
        })
    return rows


def sync(cur, rows, project=PROJECT, confirm=None):
    payload = json.dumps(rows, ensure_ascii=False, separators=(",", ":"))
    started = time.perf_counter()
    result = q(cur, "EXEC dbo.usp_SyncProject %s, %s, %s", (project, confirm or project, payload))
    return result[0], time.perf_counter() - started, len(payload.encode("utf-8"))


def main():
    rows = load_rows(XLSX)
    print(f"строк на листе «БД»: {len(rows)}")
    conn = connect()
    cur = conn.cursor()

    q(cur, "DELETE FROM dbo.FactData WHERE Project IN (%s, %s)", (PROJECT, "Проект-2"))
    q(cur, "DELETE FROM dbo.FactDataBackup")

    (loaded, replaced, batch), elapsed, size = sync(cur, rows)
    print(f"1) первая заливка: {loaded} строк, заменено {replaced}, "
          f"payload {size / 1024 / 1024:.2f} МБ, {elapsed:.2f} с")

    (loaded, replaced, batch), elapsed, _ = sync(cur, rows)
    print(f"2) повторная заливка: {loaded} строк, заменено {replaced}, {elapsed:.2f} с")

    print(f"   строк в ВБД: {q(cur, 'SELECT COUNT(*) FROM dbo.FactData WHERE Project=%s', (PROJECT,))[0][0]}"
          f" (ожидаем {len(rows)})")
    print(f"   бэкап: {q(cur, 'SELECT COUNT(*), COUNT(DISTINCT BatchId) FROM dbo.FactDataBackup')[0]}"
          f" (строк, версий)")

    broken = rows[:5] + [rows[0]]
    try:
        sync(cur, broken)
        print("3) ОШИБКА: дубли не пойманы")
    except pymssql.Error as e:
        print(f"3) дубли: отказ, код {e.args[0]}")

    try:
        sync(cur, rows, confirm="Проект-2")
        print("4) ОШИБКА: неверное подтверждение прошло")
    except pymssql.Error as e:
        print(f"4) неверное имя: отказ, код {e.args[0]}")

    holder = connect(autocommit=False)
    hcur = holder.cursor()
    hcur.execute("DECLARE @rc int; EXEC @rc = sp_getapplock @Resource=N'Проект-1', "
                 "@LockMode='Exclusive', @LockOwner='Transaction', @LockTimeout=0; SELECT @rc")
    hcur.fetchall()
    try:
        sync(cur, rows)
        print("5) ОШИБКА: параллельная заливка не заблокирована")
    except pymssql.Error as e:
        print(f"5) параллельная заливка: отказ, код {e.args[0]}")
    holder.rollback()
    holder.close()

    other = [dict(r, p="Проект-2") for r in rows[:5000]]
    (loaded, replaced, _), elapsed, _ = sync(cur, other, project="Проект-2")
    print(f"6) другой проект: {loaded} строк, {elapsed:.2f} с")

    db_count, db_sum = q(cur, "SELECT COUNT(*), SUM(Amount) FROM dbo.FactData WHERE Project=%s", (PROJECT,))[0]
    file_sum = sum(r["v"] for r in rows if r["v"] is not None)
    print(f"7) сверка: строк {db_count}, сумма {float(db_sum):.2f} против {file_sum:.2f}")
    print(f"   проектов в ВБД: {q(cur, 'SELECT COUNT(DISTINCT Project) FROM dbo.FactData')[0][0]}")

    conn.close()


if __name__ == "__main__":
    main()
