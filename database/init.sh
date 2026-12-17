#!/bin/bash
# Crea la base de datos solo si la tabla todavía no existe, para no duplicar datos.
set -euo pipefail

run_sql() {
  /opt/mssql-tools18/bin/sqlcmd -C -b -S db -U sa -P "$MSSQL_SA_PASSWORD" "$@"
}

exists=$(run_sql -h -1 -W -Q "SET NOCOUNT ON; SELECT CASE WHEN OBJECT_ID('BDD_PoliMusic_Song.dbo.TBL_SONG') IS NULL THEN 0 ELSE 1 END")

if [ "$exists" = "1" ]; then
  echo "La base de datos ya está inicializada."
else
  run_sql -i /database/BDD_PoliMusic_Song.sql
  echo "Base de datos inicializada."
fi
