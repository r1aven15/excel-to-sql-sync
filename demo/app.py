"""Демо-стенд: кнопка «Синхронизировать с SQL» и живая ВБД.

Показывает сценарий, который будет в Excel: подтверждение названия, передача
листа «БД», результат и состояние базы.

    export MSSQL_PASSWORD=...        # пароль SA из docker-compose
    python proposals/excel-sql-sync/demo/app.py
"""

import json
import os
import time
from datetime import datetime

import openpyxl
import pymssql
from flask import Flask, jsonify, render_template_string

HERE = os.path.dirname(os.path.abspath(__file__))
XLSX = os.path.join(HERE, "..", "..", "..", "Модель Проекта-1.xlsx")

SQL = dict(
    server=os.getenv("MSSQL_HOST", "127.0.0.1"),
    port=int(os.getenv("MSSQL_PORT", "1433")),
    user=os.getenv("MSSQL_USER", "sa"),
    password=os.getenv("MSSQL_PASSWORD", ""),
    database=os.getenv("MSSQL_DB", "ProjectData"),
)

app = Flask(__name__)
_cache = {}


def synthetic_rows():
    """Демо-данные без модели заказчика: тот же объём и структура."""
    import random
    from datetime import date

    rnd = random.Random(42)
    kinds = ["макро", "производственные", "финансовые"]
    rows = []
    for i in range(16200):
        month = date(2025 + i // 180, i % 12 + 1, 28)
        rows.append(["Проект-Демо", datetime(2026, 11, 27), rnd.choice(kinds),
                     f"Показатель-{i // 180 + 1}", None, None, "прогнозные",
                     "Доходы", f"Статья-{i % 9 + 1}", None, None, month,
                     round(rnd.uniform(0, 1_100_000), 2)])
    return rows


def rows_from_xlsx():
    if os.getenv("DEMO_SYNTHETIC") == "1":
        if "rows" not in _cache:
            _cache["rows"] = synthetic_rows()
        return _cache["rows"]
    if "rows" not in _cache:
        ws = openpyxl.load_workbook(XLSX, data_only=True)["БД"]
        rows = [[r[i] for i in range(13)]
                for r in ws.iter_rows(min_row=2, values_only=True) if r[0] is not None]
        _cache["rows"] = rows
    return _cache["rows"]


def db():
    return pymssql.connect(autocommit=True, **SQL)


def state():
    with db() as conn:
        cur = conn.cursor()
        cur.execute("SELECT Project, COUNT(*), MAX(SyncedAt) FROM dbo.FactData "
                    "GROUP BY Project ORDER BY COUNT(*) DESC")
        projects = [{"project": r[0], "rows": r[1], "last": r[2].strftime("%d.%m.%Y %H:%M")}
                    for r in cur.fetchall()]
        cur.execute("SELECT COUNT(*), COUNT(DISTINCT BatchId) FROM dbo.FactDataBackup")
        backups, versions = cur.fetchone()
    return {"projects": projects, "backups": backups, "versions": versions}


PAGE = """<!doctype html><html lang="ru"><meta charset="utf-8">
<title>Модель {{ file }} — синхронизация с SQL</title>
<style>
:root{--ink:#1c2430;--muted:#6b7787;--line:#dfe3e8;--accent:#1a7f4b;--accent2:#e8f5ee}
*{box-sizing:border-box}body{margin:0;font:14px/1.45 -apple-system,Segoe UI,Roboto,Arial,sans-serif;
color:var(--ink);background:#f4f6f8}
header{background:#fff;border-bottom:1px solid var(--line);padding:10px 22px;display:flex;gap:14px;align-items:center}
.badge{background:#217346;color:#fff;font-size:11px;font-weight:700;padding:4px 7px;border-radius:4px;letter-spacing:.5px}
.title{font-weight:600}.tabs{display:flex;gap:2px;margin-left:auto}
.tab{padding:6px 14px;border-radius:6px 6px 0 0;color:var(--muted);font-size:13px}
.tab.on{background:var(--accent2);color:#14603a;font-weight:600}
main{padding:18px 22px 40px}
.bar{display:flex;align-items:center;gap:12px;margin-bottom:14px}
button{font:inherit;border:0;border-radius:8px;padding:11px 18px;cursor:pointer}
.primary{background:var(--accent);color:#fff;font-weight:600}
.primary:hover{background:#15663d}
.ghost{background:#fff;border:1px solid var(--line);color:var(--ink)}
.meta{color:var(--muted);font-size:13px}
.grid{background:#fff;border:1px solid var(--line);border-radius:10px;overflow:auto;max-height:420px}
table{border-collapse:collapse;width:100%;font-size:11.5px;white-space:nowrap}
th{position:sticky;top:0;background:#f7f9fa;text-align:left;padding:7px 10px;border-bottom:1px solid var(--line);font-weight:600;color:#4a5666}
td{padding:6px 9px;border-bottom:1px solid #f0f2f4;color:#2b3442}
tr:nth-child(even) td{background:#fcfdfd}
.card{background:#fff;border:1px solid var(--line);border-radius:12px;padding:18px 20px;margin-top:18px}
.card h2{margin:0 0 12px;font-size:15px}
.nums{display:flex;gap:34px;flex-wrap:wrap}
.num b{display:block;font-size:26px;line-height:1.1}
.num span{color:var(--muted);font-size:12px}
.ok{color:var(--accent)}
pre{margin:12px 0 0;background:#0f1720;color:#c8d6e5;padding:12px 14px;border-radius:8px;font-size:12px;overflow:auto}
.overlay{position:fixed;inset:0;background:rgba(16,24,32,.45);display:none;align-items:center;justify-content:center}
.overlay.on{display:flex}
.modal{background:#fff;border-radius:14px;padding:24px;width:430px;box-shadow:0 18px 50px rgba(0,0,0,.25)}
.modal h3{margin:0 0 6px;font-size:17px}.modal p{margin:0 0 14px;color:var(--muted)}
.modal input{width:100%;padding:11px 12px;border:1px solid #cfd6de;border-radius:8px;font:inherit}
.modal .acts{display:flex;justify-content:flex-end;gap:10px;margin-top:18px}
.hint{font-size:12px;color:var(--muted);margin-top:8px}
.progress{height:4px;background:#e9edf1;border-radius:4px;overflow:hidden;margin-top:14px;display:none}
.progress.on{display:block}
.progress i{display:block;height:100%;width:0;background:var(--accent);transition:width .4s}
</style>
<header>
  <span class="badge">XLSM</span>
  <span class="title">Модель {{ file }}</span>
  <div class="tabs"><span class="tab">Изначальные данные</span><span class="tab on">БД</span></div>
</header>
<main>
  <div class="bar">
    <button class="primary" id="sync">Синхронизировать с SQL</button>
    <span class="meta">лист «БД» · {{ rows }} строк · 13 столбцов (A–M) · проект «{{ project }}»</span>
  </div>
  <div class="progress" id="prog"><i></i></div>

  <div class="grid">
    <table>
      <tr>{% for h in headers %}<th>{{ h }}</th>{% endfor %}</tr>
      {% for r in preview %}<tr>{% for c in r %}<td>{{ c }}</td>{% endfor %}</tr>{% endfor %}
    </table>
  </div>

  <div class="card" id="result" style="display:none">
    <h2>Синхронизация завершена</h2>
    <div class="nums">
      <div class="num"><b class="ok" id="n-loaded">—</b><span>строк загружено</span></div>
      <div class="num"><b id="n-replaced">—</b><span>строк заменено</span></div>
      <div class="num"><b id="n-time">—</b><span>секунд</span></div>
      <div class="num"><b id="n-backup">—</b><span>строк в резервной копии</span></div>
    </div>
    <pre id="sql"></pre>
  </div>

  <div class="card">
    <h2>Состояние ВБД</h2>
    <div class="grid" style="max-height:none">
      <table id="db"><tr><th>Проект</th><th>Строк</th><th>Последняя синхронизация</th></tr></table>
    </div>
    <div class="hint" id="backup-note"></div>
  </div>
</main>

<div class="overlay" id="overlay">
  <div class="modal">
    <h3>Замена данных проекта</h3>
    <p>Будет заменено <b>{{ rows }}</b> строк проекта «{{ project }}».<br>
       Введите название проекта, чтобы подтвердить:</p>
    <input id="confirm" placeholder="Название проекта" autocomplete="off">
    <div class="hint" id="err"></div>
    <div class="acts">
      <button class="ghost" id="cancel">Отмена</button>
      <button class="primary" id="ok">Подтвердить</button>
    </div>
  </div>
</div>

<script>
const PROJECT = {{ project|tojson }};
const overlay = document.getElementById('overlay');
const prog = document.getElementById('prog');

document.getElementById('sync').onclick = () => {
  document.getElementById('err').textContent = '';
  document.getElementById('confirm').value = '';
  overlay.classList.add('on');
  setTimeout(() => document.getElementById('confirm').focus(), 80);
};
document.getElementById('cancel').onclick = () => overlay.classList.remove('on');

document.getElementById('ok').onclick = async () => {
  const typed = document.getElementById('confirm').value.trim();
  if (typed !== PROJECT) {
    document.getElementById('err').textContent = 'Название не совпадает со значением в столбце A.';
    return;
  }
  overlay.classList.remove('on');
  prog.classList.add('on');
  prog.firstElementChild.style.width = '35%';

  const res = await fetch('/api/sync', {method: 'POST'}).then(r => r.json());
  prog.firstElementChild.style.width = '100%';

  document.getElementById('n-loaded').textContent = res.loaded.toLocaleString('ru-RU');
  document.getElementById('n-replaced').textContent = res.replaced.toLocaleString('ru-RU');
  document.getElementById('n-time').textContent = res.seconds.toFixed(2).replace('.', ',');
  document.getElementById('n-backup').textContent = res.backup.toLocaleString('ru-RU');
  document.getElementById('sql').textContent =
    'EXEC dbo.usp_SyncProject\\n  @Project = N\\'' + PROJECT + '\\',\\n  @ConfirmName = N\\'' + PROJECT + '\\',\\n  @Rows = <' + res.payload_mb.toFixed(1).replace('.', ',') + ' МБ JSON>';
  document.getElementById('result').style.display = 'block';
  document.getElementById('result').scrollIntoView({behavior: 'smooth', block: 'nearest'});
  setTimeout(() => prog.classList.remove('on'), 900);
  loadState();
};

async function loadState() {
  const s = await fetch('/api/state').then(r => r.json());
  const t = document.getElementById('db');
  t.innerHTML = '<tr><th>Проект</th><th>Строк</th><th>Последняя синхронизация</th></tr>' +
    s.projects.map(p => `<tr><td>${p.project}</td><td>${p.rows.toLocaleString('ru-RU')}</td><td>${p.last}</td></tr>`).join('');
  document.getElementById('backup-note').textContent =
    `Резервные копии: ${s.backups.toLocaleString('ru-RU')} строк, версий — ${s.versions}.`;
}
loadState();
</script></html>"""

HEADERS = ["Проект", "Дата", "Тип данных", "Показатель 1", "Показатель 2",
           "Показатель 3", "Цены", "Раздел", "Статья", "Подстатья", "Комментарий",
           "Месяц", "Значение"]


def cell(value):
    if value is None:
        return ""
    if isinstance(value, datetime):
        return value.strftime("%d.%m.%Y")
    if isinstance(value, float):
        return f"{value:,.2f}".replace(",", " ").replace(".", ",")
    return str(value)[:16]


@app.route("/")
def index():
    rows = rows_from_xlsx()
    preview = [[cell(c) for c in r] for r in rows[:40]]
    project = rows[0][0]
    return render_template_string(PAGE, rows=f"{len(rows):,}".replace(",", " "),
                                  project=project, file=f"{project}.xlsm",
                                  headers=HEADERS, preview=preview)


@app.route("/api/sync", methods=["POST"])
def sync():
    rows = rows_from_xlsx()
    project = str(rows[0][0])
    payload = json.dumps(
        [{"p": r[0], "d": r[1].strftime("%Y-%m-%d"), "t": r[2], "l1": r[3], "l2": r[4],
          "l3": r[5], "pt": r[6], "s": r[7], "a": r[8], "sa": r[9], "c": r[10],
          "m": r[11].strftime("%Y-%m-%d"), "v": r[12]} for r in rows],
        ensure_ascii=False, separators=(",", ":"))

    started = time.perf_counter()
    with db() as conn:
        cur = conn.cursor()
        cur.execute("EXEC dbo.usp_SyncProject %s, %s, %s", (project, project, payload))
        while True:
            try:
                result = cur.fetchall()
            except pymssql.Error:
                result = []
            if not cur.nextset():
                break
        cur.execute("SELECT COUNT(*) FROM dbo.FactDataBackup WHERE Project = %s", (project,))
        backup = cur.fetchone()[0]
    elapsed = time.perf_counter() - started

    loaded, replaced, _batch = result[0]
    return jsonify(loaded=int(loaded), replaced=int(replaced), seconds=elapsed,
                   backup=int(backup), payload_mb=len(payload.encode()) / 1024 / 1024)


@app.route("/api/state")
def api_state():
    return jsonify(state())


if __name__ == "__main__":
    app.run(host="0.0.0.0", port=int(os.getenv("PORT", "5055")))
