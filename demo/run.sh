#!/usr/bin/env bash
# Поднять БД, развернуть схему и загрузить модель, запустить панель.
set -eu
cd "$(dirname "$0")/.."

: "${MSSQL_PASSWORD:?задайте MSSQL_PASSWORD (пароль SA)}"
export MSSQL_PASSWORD

docker compose up -d mssql
echo "ждём SQL Server..."
until docker exec "$(docker compose ps -q mssql)" \
      /opt/mssql-tools18/bin/sqlcmd -C -S localhost -U sa -P "$MSSQL_PASSWORD" -Q "SELECT 1" >/dev/null 2>&1; do
  sleep 3
done

python demo/seed.py
echo "панель: http://127.0.0.1:5055"
exec python demo/app.py
