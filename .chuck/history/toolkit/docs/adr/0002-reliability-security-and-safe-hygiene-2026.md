# ADR 0002 — Reliability, security gate e safe output hygiene

- Estado: aceite
- Data: 2026-08-16

## Contexto

O runtime 1.1.0 já cobre desenvolvimento, frontend, knowledge graph, model routing e browser verification. As lacunas restantes são transversais: documentação externa atual, pipelines de dados, diagnóstico de produção e validação determinística de segurança. A evolução não pode aumentar materialmente o bootstrap nem transformar ferramentas externas em dependências obrigatórias.

## Decisão

1. Adicionar quatro skills ON-DEMAND: `context7-current-docs`, `data-pipeline-reliability`, `production-incident-diagnostics` e `security-quality-gate`.
2. Preferir Context7 CLI + skill a MCP por defeito; MCP fica opcional.
3. Implementar `security-gate.mjs` sem auto-instalação: Gitleaks/Trivy em quick gate e Semgrep apenas em deep gate.
4. Tornar higiene textual safe always-on através de `wells-finalize.mjs`; no Claude, executar automaticamente após operações de escrita/Bash (`PostToolUse`) e novamente no `Stop` como rede final idempotente.
5. Limitar o automatic hygiene a caracteres invisíveis conservadores. C2PA, content credentials, metadata de autoria/proveniência e marcas visuais ficam explicitamente fora do modo automático.
6. Registar GitHub MCP, Docker MCP Toolkit/Gateway e Sentry MCP apenas como recipes on-demand, com read-only/least privilege por defeito.

## Consequências

- o bootstrap continua abaixo de 650 palavras;
- zero chamadas LLM adicionais no always-on hygiene;
- modelos free/cheap ganham documentação atual e verificações determinísticas sem receber mais contexto por defeito;
- ausência de scanner é reportada como cobertura incompleta, não como sucesso;
- o prompt universal e `/wells` permanecem inalterados.

## Não decidido / fora de scope

- instalar scanners ou Context7 automaticamente;
- adicionar Sentry a projetos que não o usam;
- ativar MCPs globalmente;
- remover proveniência/autenticidade de conteúdos automaticamente;
- adicionar novos mega-packs de skills sem lacuna demonstrável.
