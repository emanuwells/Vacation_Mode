---
name: database-diagnostics
description: Diagnostica SQL e bases MySQL/MariaDB, SQL Server, SQLite e PostgreSQL, planos, integridade, índices, locks e recuperação com leitura proporcional.
---
# Diagnóstico de bases de dados

1. Confirma motor, versão, ambiente, schema de autoridade, granularidade e permissões. Usa conta de leitura e valores parametrizados; limita tempo, número de linhas e colunas.
2. Valida chaves, cardinalidade, nulos, duplicações e relações com contagens agregadas e amostras mínimas. Compara fontes e reconcilia por chave e janela.
3. Inspeciona plano estimado, índices, seletividade e estatísticas; verifica scans, sorts, joins, estimativas e filtros. Consulta `references/engines.md` para comandos específicos.
4. Inspeciona waits/locks e transações abertas com catálogos de leitura disponíveis. Não interrompe sessões nem muda isolamento, índices, parâmetros ou serviço sem autorização.
5. Valida triggers, views, procedures, idempotência, séries temporais e contratos de API. Para alterações, seleciona `database-migration-safety`; para SQL Server produtivo, `sql-server-production-safety`.
6. Regista consulta, parâmetros anonimizados, motor, duração, plano, contagens e hipótese. Para backups e recuperação, confirma retenção, integridade e ensaio restauro isolado.
