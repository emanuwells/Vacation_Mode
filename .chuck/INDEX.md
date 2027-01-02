# Chuck — routing seletivo

> Ficheiro canónico gerido pelo Chuck. Em projetos consumidores, não editar; personalizações pertencem a `PROJECT_CONTEXT.md`, `COMMANDS.md`, estado ou extensões.

Consulta apenas a linha aplicável. Por defeito: um workflow e até duas skills por fase.

| Situação | Workflow | Skills principais |
|---|---|---|
| Pedido ambíguo | `.chuck/workflows/00-intake.md` | `repo-onboarding` |
| Feature | `.chuck/workflows/10-feature-delivery.md` | `feature-delivery` + domínio |
| Bug | `.chuck/workflows/30-bugfix.md` | `bugfix-diagnostics` |
| Simplificação/código morto | workflow da tarefa | `code-simplification` + domínio |
| Refactor/migração | `.chuck/workflows/20-safe-refactor.md` | `safe-refactor` + domínio |
| Revisão | `.chuck/workflows/40-quality-review.md` | `code-review`; Codex CLI externo (opt-in) por `review` |
| Colaboração entre agentes (Codex e Claude Code) | `.chuck/policies/COLLABORATION_PROFILES.md` | `collab`; perfil automático segundo complexidade e risco |
| Release/handoff | `.chuck/workflows/50-release-handoff.md` | `docs-maintainer`, `quality-gate-runner` |
| Conhecimento durável | `.chuck/workflows/05-knowledge-ingest.md` | `knowledge-graph-maintainer` |
| Lint do conhecimento | `.chuck/workflows/45-knowledge-lint.md` | `knowledge-graph-maintainer` |
| Frontend React/Vite | `.chuck/workflows/35-frontend-design.md` ou workflow da tarefa | `frontend-skill-orchestrator` + domínio |
| Dashboard/aplicação | `.chuck/workflows/35-frontend-design.md` | `frontend-design-direction`, `impeccable-ui` |
| Landing/portfolio | `.chuck/workflows/35-frontend-design.md` | `taste-frontend`, `frontend-design-direction` |
| Screenshot/mockup → código | `.chuck/workflows/35-frontend-design.md` | `image-to-code` + direção adequada |
| Recriar comportamento de app/site existente | workflow da tarefa + `.chuck/integrations/recipes/rea-reverse-engineer-anything.md` se necessário | `external-integrations` → REA opcional; `rea route` para triagem; imagem apenas → `image-to-code` |
| Referência de design/brand | `.chuck/workflows/35-frontend-design.md` | `awesome-design-md`, `frontend-design-direction` |
| React performance/padrões | workflow da tarefa | `react-vite-typescript`, `vercel-react-best-practices` |
| Motion UI | `.chuck/workflows/35-frontend-design.md` | `emil-design-engineering` + stack |
| Browser/smoke/visual | `.chuck/workflows/35-frontend-design.md` ou revisão | `playwright-cli` + domínio |
| Auditoria UI | `.chuck/workflows/40-quality-review.md` | `web-design-guidelines`, `frontend-accessibility-wcag` |
| Backend/API PHP | workflow da tarefa | `backend-architecture`, `php-rest-api` |
| SQL/dados | workflow da tarefa | `database-diagnostics` + `database-migration-safety` quando há alterações |
| ETL/ELT/dataset derivado | workflow da tarefa | `data-pipeline-reliability` + domínio |
| PHC/Visual FoxPro | workflow da tarefa | `visual-foxpro-phc` |
| Docker/servidor/CI | workflow da tarefa | `docker-deploy`, `ssh-server-ops` ou `cicd-pipeline-guardian` |
| GitHub Actions/Dependabot/rulesets | `.chuck/workflows/60-github-automation.md` | `GITHUB_AUTOMATION_POLICY.md` + comandos reais da stack |
| Incidente/degradação produção | `.chuck/workflows/30-bugfix.md` | `production-incident-diagnostics` + domínio |
| Power BI/Power Query | workflow da tarefa | `powerquery-powerbi` |
| API/dados públicos | workflow da tarefa | `api-contract-guardian`, `public-data-metadata` |
| Documentação/prosa | workflow da tarefa | `code-simplification` (referência de escrita) |
| Higiene invisível de ficheiros alterados | fecho universal | `.chuck/policies/OUTPUT_HYGIENE_POLICY.md` + `chuck-finalize.mjs` automaticamente |
| Limpeza adicional de AI marks autorizada | workflow da tarefa | `remove-ai-marks` explicitamente |
| Pesquisa estrutural ampla | workflow da tarefa | `graphify`, se instalado |
| Obsidian | workflow da tarefa | `obsidian-knowledge` |
| Quota/fallback/modelo | `.chuck/workflows/55-agent-fallback.md` | `agent-fallback-router` + `MODEL_ROUTING.md` |
| Memória Claude | workflow da tarefa | `claude-memory-strategy` |
| Obrigações de estado por tipo de trabalho | `.chuck/ops/CONTINUITY_MATRIX.md` | TODO, HANDOFF, EVIDENCE, LESSONS e DECISIONS |
| Eficiência/benchmarks de tokens | `.chuck/ops/EFFICIENCY_PROTOCOL.md` | `efficiency record|benchmark`, `context read` (opt-in); `codeburn-observability` se necessário |
| Documentação atual de biblioteca/API | workflow da tarefa | `context7-current-docs` |
| Gate de segurança | revisão/release | `security-quality-gate` |
| Skill, plugin ou MCP de terceiros antes de instalar | `.chuck/workflows/00-intake.md` | `skill-inspector` |
| Integrações externas | `.chuck/workflows/00-intake.md` | `external-integrations` |
| Pesquisa online em canais extra | workflow da tarefa | `external-integrations` → Agent Reach opcional (`.chuck/integrations/recipes/agent-reach.md`), só se as fontes atuais não bastarem |
| Diagnóstico de automações Claude | `.chuck/workflows/00-intake.md` | `external-integrations` → Claude Code Setup (`.chuck/integrations/recipes/claude-code-setup.md`), só em configuração/auditoria |

Lê `.chuck/core/ORCHESTRATOR.md` apenas para tarefas multiárea, risco médio/alto,
produção, segurança, migrações de dados ou decisões arquiteturais.
