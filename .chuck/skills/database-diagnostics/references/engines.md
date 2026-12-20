# Diagnóstico por motor

- MySQL/MariaDB: `EXPLAIN SELECT ...`; `SHOW INDEX FROM ...`; consultar `information_schema` e `performance_schema` com permissões mínimas. `EXPLAIN ANALYZE` executa a consulta: apenas fixture ou consulta autorizada e limitada. Distinguir estimativas de linhas reais.
- SQL Server: plano estimado via SSMS / SHOWPLAN, `sys.indexes`, DMVs autorizadas de requests/locks/waits. Evitar executar consultas dispendiosas para obter plano real. `sql-server-production-safety` define os controlos de produção.
- SQLite: abrir URI `file:...?...mode=ro` com o driver; `PRAGMA query_only=ON`; `EXPLAIN QUERY PLAN SELECT ...`, `PRAGMA index_list(...)`, `PRAGMA foreign_key_check`. Usar snapshot consistente, incluindo WAL quando necessário.
- PostgreSQL: transação `READ ONLY`, `SET LOCAL statement_timeout`, `EXPLAIN (FORMAT JSON) SELECT ...` e vistas `pg_stat_activity`, `pg_locks`. `ANALYZE` em EXPLAIN executa a consulta.

Não confundir parâmetros de valores com identificadores SQL; escolher identificadores de allowlist específica do esquema. Fixtures locais usam chaves, órfãos, duplicações, transações e rollback controlados. Uma amostra limitada não comprova integridade de toda a tabela.
