# Changelog

Todas as alterações relevantes são registadas neste ficheiro. As entradas são append-only e as mais recentes ficam no topo.

## [2.2.0] — consolidação de engenharia

- Distribuição gerada e verificada a partir do módulo Chuck, com `generate`, `pack`, sync e compatibilidade de layouts.
- Colaboração explícita, implementação sequencial, isolamento de ferramentas e contabilização de tentativas; perfil crítico local por defeito.
- Skills de simplificação e diagnóstico SQL, procedimentos de BI, frontend e operações, análise compacta e catálogo de ferramentas com estados de deteção.

## [2.1.0] — módulo do Chuck e perfis de colaboração (2026-12-17)
- O Toolkit passa a viver em `toolkit/` no repositório Chuck, a partir do `main` do repositório `WELLS_AI_Toolkit` (a157caf). Requisitos: Node.js 18 e Git; não depende de servidores, do painel nem de bases de dados. O repositório anterior mantém-se até haver equivalência provada nos consumidores.
- Novo `collab` (`doctor`, `profile`, `start`, `next`, `record`, `run`, `status`) e perfis `direct` (defeito), `collaborative` e `critical`, definidos em `.agents/core/collaboration.json` e explicados em `.agents/policies/COLLABORATION_PROFILES.md`. Pacote único por pedido, resultados de testes reutilizados por digest da árvore, limite de rondas e de chamadas externas, e corte quando um finding bloqueante se repete.
- O campo dos papéis chama-se `roles` (e não `agents`): o gerador do layout `.wells` troca `.agents` em todo o texto e estragava `packet.agents`. Há teste na cópia gerada.
- `tools/wells-layout.mjs check <projeto>` compara `.wells` com o que o módulo geraria e falha com a deriva. Sem GitHub Actions no módulo.

## [2.0.0] — matriz de continuidade (REL-09) (2026-12-11)
- Nova `.agents/ops/CONTINUITY_MATRIX.md`: as obrigações de TODO, HANDOFF, EVIDENCE, LESSONS e DECISIONS por tipo de trabalho (consulta, alteração trivial, não trivial, e release, segurança e produção) passam a ter uma fonte única.
- `AGENT_COMPLIANCE.md`, `DEFINITION_OF_DONE.md`, `HANDOFF_POLICY.md` e `workflows/GOAL_SEEKING_LOOP.md` remetem para ela. EVIDENCE passa a ser obrigatório em release, segurança e produção, e HANDOFF quando há continuidade, bloqueio ou trabalho inacabado. Antes, as quatro regras divergiam.
- Sem mudança de versão nem de código: só políticas em `.agents/`. Os consumidores recebem a matriz por `sync`, que a regista no `toolkit-lock.json`.

## [2.0.0] — revisão Codex explícita no `/wells` (2026-10-19)
- `/wells <tarefa> e usa Codex` passa a exigir code review real após implementação e testes (ou imediatamente em pedidos apenas de revisão), sem invocação manual nem simulação.
- Resultados Codex com findings bloqueantes exigem correção/validação e, no máximo, mais uma ronda; erro de CLI bloqueia aprovação.
- `review run --model <id>` e `WELLS_CODEX_MODEL` permitem sobrepor o modelo sem tocar na configuração global; mensagens de erro de modelo passam a ser distinguíveis sem expor logs sensíveis.
- Preflight de privacidade, sandbox só leitura, execução opt-in, ausência de MCP adicional e versão `2.0.0` preservados.
- Testes acrescentados para a skill, propagação do modelo, rejeição de valores inválidos e modelo indisponível.

## [2.0.0] — REA sob pedido de semelhança funcional (2026-10-14)
- Integração declarativa opcional **REA (Reverse Engineer Anything)** com recipe, perfil `reverse-engineering` e seleção conservadora `rea route|doctor`.
- O router só sugere REA para comportamento de aplicação/site existente e identificável; visual isolado segue `image-to-code`, criação de raiz permanece sem REA.
- Sem MCP/skill duplicada, downloads, instalação automática, hooks extra ou mudança de versão; execução externa condicionada a configuração, autorização e evidência.
- Testes novos para falsos positivos, routing visual, referência funcional, ausência de execução remota e auditoria/sincronização.

## [2.0.0] — eficiência verificável (2026-10-13)
- Adicionados `efficiency doctor|record|report|benchmark` com registo explícito de tokens, cache, tool tokens/calls, duração, sucesso e qualidade declarada; JSONL local, sem prompts ou segredos, `source=provider|manual` e proteção Git local.
- Benchmark A/B por tarefas emparelhadas, com mediana e gate de amostra, sucesso, qualidade e proveniência. Não confunde qualidade autodeclarada com resultado auditado nem afirma ganhos sem medições reais.
- Adicionados `context doctor|read` com leitura por intervalos, orçamento aproximado, continuação explícita e cache opcional SHA-256/TTL. Cache hit não reinjeta texto por defeito (`--replay` recupera-o).
- `review plan` passa a comunicar `adaptiveDecision` e razões sem invocar modelos; consentimento e gate fail-closed inalterados.
- Criado `.agents/ops/EFFICIENCY_PROTOCOL.md`; routing e documentação atualizados; sem dependências nem hooks permanentes; `VERSION` e manifestos mantidos em 2.0.0.
- Suite expandida de 66 para 79 testes; integração live Codex/Claude e benchmarks de tokens ainda dependem do ambiente autorizado.

## [2.0.0] — atualização compatível de integrações (2026-10-13)

- Registados **Agent Reach** e **Claude Code Setup** como integrações opt-in com receitas e perfis `research`/`setup`.
- Seleção progressiva no router WELLS sem novas skills/roles/hooks automáticos; mantém `VERSION`, manifestos, pacote e plugin em **2.0.0**.
- Doctor de integrações fornece deteção local conservadora; desconhecido não significa instalado ou testado.
- Instalação externa exclusivamente manual e autorizada; permissões/cookies/duplicações explicitados.
- Testes adicionados para registry, seleção e ausência de execução implícita.

## [2.0.0] - 2026-10-12

### Estabilização do núcleo WELLS 2.0
- Corrigida a falha que permitia `review run --required` terminar sem revisão externa e ainda devolver sucesso.
- Estado explícito do gate (`not-reviewed`, `blocked`, `findings-blocking`, `reviewed`) com exit 3 para findings graves mesmo sem `--required`, classificação proporcional e bloqueio de falhas de schema/CLI.
- Suporte a alterações commitadas com `--base`, staged, unstaged e untracked; preflight que bloqueia nomes e padrões de credenciais no estado atual e nos diffs.
- Revisor sempre com sandbox Codex `read-only`, sem shell, sem transmissão implícita; verificação posterior do Git e hash dos ficheiros alterados.
- Ambiente do processo Codex restringido a variáveis de execução e autenticação do próprio fornecedor; suporte a shim npm no Windows sem `shell:true`.
- Preservação de `SOURCES.yml`, `GRAPH.json`, `INDEX.md` e `LOG.md` da memória do projeto ao sincronizar/atualizar o Template.
- Hook de perfil textual removido de `PreToolUse` (antes invocado repetidamente); permanece em `UserPromptSubmit`. PostToolUse reduzido a ferramentas potencialmente modificadoras.
- Testes offline expandidos de 49 para 64, incluindo falha fechada, credenciais, revisão simulada, committed diff, imutabilidade, Windows shim e persistência.
- Documentação e manifestos atualizados; API do `review` preservada (adicionado `--base`).

### Critérios e limitações
- Runtime local testado com Node.js 22 em Linux; Claude Code e Codex CLI reais não disponíveis no ambiente de testes.
- Integração remota Codex, matriz Windows real, avaliação de modelos, integrações externas e métricas de tokens ainda por validar na máquina de destino.
- O nome estável refere-se ao núcleo local; revisão remota é opcional e deve permanecer marcada como não certificada até E2E real.

---

## [2.0.0-beta.1] - 2026-10-12

### Adicionado
- Protocolo explícito de revisão independente Claude/Codex com guardas e saída JSON estruturada.
- Comandos `review doctor|plan|run` (execução externa opt-in) e `knowledge recall` (leitura curta, ordenada, sem modelo).
- Critérios de compliance e qualidade para distinguir revisão real de simulação.

### Alterado
- Routing do `/wells`, do workflow de feature/review e do contrato universal para avaliar risco e recuperar memória seletivamente.
- Manifesto, plugin e pacote alinhados com 2.0.0-beta.1.

### Limitações
- Codex CLI não está presente no ambiente de construção; validação de integração externa não realizada.
- Métricas de tokens e benchmarks entre versões por executar.

## [1.3.0] - 2026-08-24T14:49:00+01:00
### GitHub automation stack-aware, supply-chain hardening e identidade consolidada
**Motivo:** fechar a camada de engenharia de repositório sem alterar o workflow WELLS já estável: CI, Dependabot e auditoria GitHub devem ser reproduzíveis, seguros e proporcionais à stack real.
**Impacto:** o prompt universal, routing CORE/ON-DEMAND, plugin Claude e limites de contexto mantêm-se. GitHub automation entra on-demand; CI base pode ser gerada em dry-run e nunca substitui workflows externos sem revisão.
**Alterações:**
- `.agents/tools/lib/github.mjs` + comando `github`: deteção Node/Python/PHP/.NET/Docker, geração de `wells-runtime.yml`, CI e Dependabot, com candidatos em conflitos;
- `.agents/policies/GITHUB_AUTOMATION_POLICY.md` e `.agents/workflows/60-github-automation.md`: menor privilégio, SHA pins, timeouts, concurrency, preservação e routing dedicado;
- templates opt-in para Dependency Review e release gate; mirror automatizado removido em favor de fork nativo + `Sync fork` manual;
- auditor determinístico sinaliza `pull_request_target`, `write-all`, credenciais persistentes, `secrets: inherit` e Actions sem SHA completo;
- `.github/workflows/`: CI e validação do próprio Toolkit; `.github/dependabot.yml`: updates semanais com minor/patch agrupados e majors isolados;
- owner consolidado para **Emanuel Ferreira (`@emanuwells`)** em licença, manifestos, package metadata, marketplace Claude, documentação e `.github/CODEOWNERS`;
- hardening final 1.3.0: mirror/PAT removidos; forks de Organization passam a ser manuais; Node baseline passa para LTS 24 quando o projeto não declara versão; uv usa `setup-uv` SHA-pinned e checks Python correm dentro do ambiente correto;
- hardening de sync: `AGENTS.md`, `INDEX.md` e `manifest.json` são runtime-owned em projetos consumidores; sync repõe-os com backup, audit deteta drift e Claude bloqueia edição direta;
- preflight Git de `sync --apply`: recusa working tree sujo e upstream conhecido em atraso, prevenindo auto-stash/reapply conflicts; fluxo recomendado passa a Pull → sync → audit → commit;
- runtime passa a 12 workflows e 21 policies; versão WELLS 1.3.0.
**Validação:** suite runtime; audit self; validate-project; plugin Claude; knowledge lint; smoke do gerador GitHub em fixtures multi-stack; auditoria de workflows; sync e auditoria do Project Template; validação pós-ZIP.
**Refs:** GitHub Docs — secure use of Actions, reusable workflows, Dependabot, Dependency Review, rulesets; actions/checkout 7.0.1, setup-node 7.0.0, setup-python 7.0.0, setup-dotnet 6.0.0, setup-php 2.37.2, setup-uv 9.0.0 e dependency-review-action 5.0.0 revistos em 2026-08-25.
**Diff:** release compatível 1.2.0 → 1.3.0; sem mudança do comando habitual `Lê .agents/AGENTS.md e <tarefa>.`.
---

## [1.2.0] - 2026-08-16T12:18:00+01:00
### Reliability, segurança determinística e higiene universal
**Motivo:** fechar as últimas lacunas do workflow WELLS sem aumentar o bootstrap nem criar dependências obrigatórias: documentação externa atual, data pipelines, incidentes de produção, security scanning e higiene safe always-on.
**Impacto:** o prompt universal e os workflows existentes mantêm-se; o runtime passa a 59 skills/20 policies, mas as novas capacidades continuam ON-DEMAND. A única automação nova always-on é local, determinística, sem LLM e limitada a caracteres invisíveis conservadores.
**Alterações:**
- `context7-current-docs`: consulta seletiva de documentação atual/version-specific; Context7 CLI 0.5.7 registado e opcional, com doctor local;
- `data-pipeline-reliability`: idempotência, incrementalidade, checkpoints, late data, backfills, retries, lineage, reconciliation, observabilidade e sincronização de metadados;
- `production-incident-diagnostics`: diagnóstico por camadas/evidência, mitigação/rollback e pós-incidente sem experimentação insegura em produção;
- `security-quality-gate` + `security-gate.mjs`: Gitleaks/Trivy quick gate e Semgrep deep gate, sem auto-instalação e com cobertura incompleta explícita;
- `OUTPUT_HYGIENE_POLICY.md`, `watermark-hygiene.mjs` e `wells-finalize.mjs`: higiene textual safe em ficheiros alterados, sem chamadas a modelos e sem remover C2PA/metadata/proveniência/marcas visuais;
- hook built-in `safe-output-hygiene` ativo no `PostToolUse` de escrita/Bash e no `Stop` do Claude; restantes agentes recebem o mesmo finalizer pelo contrato canónico `AGENTS.md`;
- integrações/recipes on-demand para GitHub MCP read-only, Docker MCP Toolkit/Gateway e Sentry MCP, mantendo o projeto independente de MCP;
- INDEX, Orchestrator, quality/release/bugfix workflows, policies, docs, THIRD_PARTY_NOTICES e integração Claude atualizados sem remover capacidades anteriores.
**Testes:** suite runtime; auditoria self; validação do plugin Claude; testes de higiene direta e via PostToolUse/Stop hooks; doctors Context7/security; integração registry; sync/auditoria do Project Template; comparação de preservação e validação pós-ZIP.
**Refs:** Upstash Context7; Aqua Security Trivy; Gitleaks; Semgrep CE; GitHub MCP Server; Docker MCP Toolkit/Gateway; Sentry MCP; fontes oficiais revistas em 2026-08-16.
**Diff:** release compatível 1.1.0 → 1.2.0; sem alteração do prompt `Lê .agents/AGENTS.md e <tarefa>.` nem instalação automática de serviços externos.
---

## [1.1.0] - 2026-08-16T11:52:00+01:00
### Routing económico universal, frontend visual e browser verification
**Motivo:** preservar a base estável da 1.0.0 enquanto permite trabalhar bem com modelos free/cheap, acrescenta referências visuais e fecha o ciclo de validação frontend.
**Impacto:** nenhum workflow existente é removido; o carregamento continua limitado a duas skills por fase e todas as novas capacidades são on-demand ou explícitas.
**Alterações:**
- contexto em duas camadas `CORE`/`ON-DEMAND` reforçado em AGENTS, Orchestrator e policy de contexto; evals ficam sempre fora do contexto normal;
- `.agents/core/MODEL_ROUTING.md`: perfis provider-agnostic `free`, `economical`, `premium` e escalada sem loops de retries;
- `.agents/evals/`: 10 cenários e scoring ponderado para comparar agentes/modelos por qualidade, testes, retries e custo;
- frontend: wrappers `image-to-code`, `awesome-design-md`, `vercel-react-best-practices` e `playwright-cli`; Taste e Vercel Web Guidelines atualizados;
- `remove-ai-marks`: integração explícita para conteúdo próprio/autorizado, com guardas de proveniência/disclosure;
- Playwright CLI 0.1.18 registado como integração externa opcional e pinada, com doctor local; outputs browser adicionados ao gitignore;
- routing frontend passa por direção → implementação → browser verification → auditoria, mantendo máximo de duas skills por fase;
- integrações, THIRD_PARTY_NOTICES, adapters e documentação atualizados sem duplicar packs upstream.
**Testes planeados:** `npm test`; `npm run audit:self`; validação do plugin; auditoria do Template; smoke do Playwright doctor; validação pós-ZIP.
**Refs:** Vercel Agent Skills/Web Interface Guidelines; Microsoft Playwright CLI; Leonxlnx Taste Skill; VoltAgent Awesome DESIGN.md; guillaumemeyer watermarks-remover.
**Diff:** extensão compatível do runtime 1.0.0, sem alterar o prompt universal nem instalar integrações externas automaticamente.
---

## [1.0.0] - 2026-07-27T23:11:27+01:00
### Release de produção multi-agent, context/graph engineering e frontend
**Motivo:** consolidar o Toolkit como runtime autónomo, seguro, extensível e token-friendly para projetos atuais e futuros, corrigindo todos os bloqueios identificados na auditoria da 0.8.0.
**Impacto:** Toolkit e Template passam a poder ser usados isoladamente; Claude Code recebe um plugin instalado pela marketplace oficial; o grafo é idempotente e auditável; hooks, segurança, fallback e frontend ficam prontos para rollout controlado.
**Alterações:**
- `.agents/tools/wells-toolkit.mjs`: configuração Claude por marketplace local, auditoria baseada no manifest e preservação das configurações externas.
- `.agents/tools/validate-claude-plugin.mjs`: validação local de manifest, hooks, scripts, agentes e skills.
- `.agents/adapters/claude/plugin/`: hooks composáveis, escrita automática por ficheiro, guards Windows/Git/SQL/infra e versão 1.0.0.
- `.agents/tools/lib/knowledge.mjs`: build idempotente, hashes de fontes, staleness, cobertura, proveniência e validação de decisões.
- `.agents/tools/lib/integrations.mjs` e `.agents/integrations/registry.json`: pins, referências testadas, lock, doctor, perfis e política de atualização.
- `.agents/skills/`: 50 skills, incluindo direção frontend, Impeccable, Emil Kowalski, Taste, Vercel guidelines, shadcn, memória Claude, CodeBurn e fallback entre agentes.
- `.agents/workflows/35-frontend-design.md` e `55-agent-fallback.md`: execução por fases e continuidade entre agentes.
- `.agents/policies/FRONTEND_DESIGN_POLICY.md`: routing visual com máximo de duas skills por fase.
- `.agents/templates/knowledge/frontend-design-system.template.md`: contrato persistente do design por projeto.
- `.agents/tools/agent-handoff.mjs`: handoff compacto e explícito para outro agente/CLI.
- `tests/runtime.test.mjs`: 21 testes autónomos cobrindo plugin, migração, hooks, segurança, grafo, integrações, frontend e output.
- `README.md`, `PROJECT_CONTEXT.md`, `COMMANDS.md`, `SECURITY.md` e avisos de terceiros: documentação integralmente revista.
**Testes:** `npm test`; `npm run audit:self`; `node .agents/tools/validate-claude-plugin.mjs`; `knowledge build` repetido com hashes estáveis; `knowledge lint`; validação JSON/JavaScript; auditorias Toolkit/Template; testes pós-extração dos ZIPs.
**Refs:** documentação oficial Claude Code; Anthropic Skills; Impeccable 4.0.2; Emil Kowalski Skills; Taste v2 experimental; Vercel Agent Skills; shadcn/ui; Graphify 0.9.26; demais referências em `.agents/THIRD_PARTY_NOTICES.md`.
**Diff:** primeira release estável; mantém a raiz limpa e o prompt universal, com breaking changes apenas na integração pessoal Claude e no schema das integrações/grafo.
---

## [0.8.0] - 2026-07-27T22:30:00+01:00
### Contexto, grafo e integrações extensíveis
**Motivo:** aplicar context e graph engineering cumulativos e integrar capacidades de escrita, compressão, observabilidade, memória, routing e conhecimento sem poluir os projetos nem carregar contexto desnecessário.
**Impacto:** o runtime passa a acumular conhecimento durável e consultável; output profiles são automáticos; integrações externas ficam catalogadas por risco e ativadas apenas de forma controlada.
**Alterações:**
- `.agents/knowledge/`: schema, fontes, páginas, índice, log e grafo JSON gerado.
- `.agents/tools/lib/knowledge.mjs`: build, lint e criação de páginas com proveniência.
- `.agents/integrations/`: catálogo e planos para Graphify, CodeBurn, OmniRoute, claude-mem, Obsidian Skills e packs Anthropic.
- `.agents/skills/`: Headroom, Humanizer, Ponytail, Graphify, code review, Obsidian e manutenção do grafo; Stop-the-Slop revisto.
- `.agents/policies/`: eficiência de output, qualidade de escrita, grafo e integrações.
- `.agents/adapters/claude/plugin/`: output profile automático e novos comandos de review/conhecimento.
- `.agents/workflows/`: ingestão e lint do conhecimento; intake tornado estritamente condicional.
- `.agents/tools/headroom.mjs`: compressão local de outputs extensos com cache recuperável.
- `README.md`, `COMMANDS.md`, `PROJECT_CONTEXT.md`, testes e auditoria: atualizados para a arquitetura 0.8.0.
**Testes:** `npm test`; `npm run audit:self`; `knowledge build`; `knowledge lint`; auditoria do template; validação pós-ZIP.
**Refs:** Karpathy LLM Wiki; projetos upstream identificados em `.agents/THIRD_PARTY_NOTICES.md`; documentação oficial de cada integração.
**Diff:** extensão compatível da arquitetura `.agents/`, mantendo o prompt universal e a raiz limpa.
---

## [0.7.0] - 2026-07-27T20:28:31+01:00
### Runtime limpo e integração nativa Claude Code
**Motivo:** manter apenas `.agents/` nos projetos, preservar o prompt universal e disponibilizar skills, subagentes e hooks nativos no Claude Code sem `CLAUDE.md`, `.claude/` ou ficheiros específicos na raiz.
**Impacto:** todos os agentes continuam a usar `.agents/AGENTS.md`; Claude Code recebe uma integração pessoal instalável, token-friendly e compatível com CLI e VS Code.
**Alterações:**
- `.agents/AGENTS.md`: mantém routing progressivo, fonte única e prompt universal explícito.
- `.agents/adapters/claude/plugin/`: novo bundle Claude Code com plugin de hooks/subagentes e skills pessoais `/wells`, `/wells-review`, `/wells-verify` e `/wells-release`.
- `.agents/adapters/claude/plugin/scripts/session-start.mjs`: injeta apenas um ponteiro curto para o router em projetos WELLS.
- `.agents/adapters/claude/plugin/scripts/safety-guard.mjs`: bloqueia segredos e comandos destrutivos sem chamadas ao modelo.
- `.agents/adapters/claude/plugin/scripts/project-hooks.mjs`: executa hooks de projeto explicitamente ativados, sem shell nem LLM.
- `.agents/tools/wells-toolkit.mjs`: regenera o inventário ao criar skills e permite `enable`/`disable` de extensões.
- `.agents/hooks/` e `.agents/extensions/`: estrutura para hooks e plugins universais, desativados por defeito quando executáveis.
- `.agents/tools/wells-toolkit.mjs`: configuração pessoal por agente, criação de extensões, migração preservadora, auditoria reforçada e limpeza de bridges antigos.
- `.agents/tools/windows/`: configurador opcional e assistentes corrigidos.
- `README.md`, `COMMANDS.md`, `PROJECT_CONTEXT.md` e documentação interna: atualizados para a arquitetura sem entrypoints na raiz.
- `WELLS_Project_Template`: sincronizado com a mesma estrutura e sem `AGENTS.md`, `CLAUDE.md` ou `GEMINI.md` na raiz.
**Testes:** `npm test` (15 testes); `npm run audit:self`; auditoria do template; instalação do plugin em perfil temporário; migração com preservação de `.claude/` e configuração externa; criação de skill; validação dos ZIPs.
**Refs:** documentação oficial Claude Code sobre plugins, skills e hooks; requisitos WELLS desta sessão.
**Diff:** alteração compatível do prompt universal e mudança deliberada da integração Claude para plugin pessoal, removendo bridges específicos do projeto.
---

## [0.5.0] - 2026-07-25T23:21:08+01:00
### Routing universal e otimização integral
**Motivo:** tornar suficiente o pedido “Lê `.agents/AGENTS.md` e faz X”, com o mínimo de contexto e sem perder capacidades do template original.
**Impacto:** routing, caminhos, adapters, migrador, sync, auditoria, continuidade e documentação passam a funcionar de forma coerente em qualquer IDE ou agente.
**Alterações:**
- `.agents/AGENTS.md`: reescrito como router universal com caminhos canónicos e orçamento máximo.
- `.agents/INDEX.md` e `.agents/core/ORCHESTRATOR.md`: routing seletivo e orquestração proporcional ao risco.
- `.agents/skills/`, `.agents/workflows/`, `.agents/roles/`, `.agents/policies/`, `.agents/ops/` e `.agents/mcp/`: preservadas capacidades do primeiro template, sem duplicações por IDE.
- `.agents/state/`: TODO, HANDOFF, LESSONS, DECISIONS e EVIDENCE simplificados para continuidade eficiente.
- `.agents/adapters/`: adaptadores mínimos e prompt universal.
- `.agents/tools/wells-toolkit.mjs`: simulação por defeito, `--apply`, backups, candidatos, sync e auditoria de referências/contexto.
- `.agents/tools/windows/`: assistentes corrigidos para configuração, migração, atualização e auditoria.
- `README.md`, `PROJECT_CONTEXT.md` e `COMMANDS.md`: documentação profissional atualizada.
**Testes:** `npm test` (15 testes); auditoria dos dois repositórios; validação de caminhos; contagem de capacidades; migração em projeto temporário; deteção de duplicados.
**Refs:** primeiro `Repo template.zip` e requisitos WELLS desta sessão.
**Diff:** melhoria compatível da arquitetura `.agents/`, com mudança do CLI para simulação por defeito e aplicação explícita por `--apply`.
---

## [0.4.0] - 2026-07-25T20:54:45+00:00
### Arquitetura WELLS consolidada
**Motivo:** preservar todas as capacidades do primeiro template sem duplicações e com menor consumo de contexto.
**Impacto:** todo o conteúdo específico de IA passa a viver em `.agents/`; os documentos profissionais mantêm-se na raiz.
**Alterações:**
- `.agents/skills/`: preservadas todas as skills originais.
- `.agents/core/ORCHESTRATOR.md`: preservada a orquestração multiagente.
- `.agents/state/`: adicionados TODO, HANDOFF, LESSONS, DECISIONS e EVIDENCE.
- `.agents/workflows/`, `.agents/policies/`, `.agents/roles/`, `.agents/mcp/` e `.agents/ops/`: preservados sem cópias por IDE.
- `.agents/adapters/`: adaptadores curtos e neutros.
- `README.md`, `PROJECT_CONTEXT.md`, `COMMANDS.md`, `CONTRIBUTING.md` e `SECURITY.md`: raiz profissional.
**Testes:** auditoria estrutural, contagem de capacidades, deteção de duplicados e validação dos ZIPs.
**Refs:** primeiro `Repo template.zip` fornecido pelo utilizador.
**Diff:** reorganização estrutural sem remoção funcional.
---
