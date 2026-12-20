# WELLS AI Toolkit

![Status](https://img.shields.io/badge/status-stable_core-2ecc71)
![Version](https://img.shields.io/badge/version-2.2.0-3498db)
![Node.js](https://img.shields.io/badge/Node.js-18%2B-339933?logo=node.js&logoColor=white)
![License](https://img.shields.io/badge/license-see%20LICENSE-lightgrey)

## Revisão Codex automática quando solicitada

No Claude Code, após atualizar o adaptador pessoal, basta escrever
`/wells <tarefa> e usa Codex para code review`. O Claude faz a tarefa e os
testes e depois invoca a revisão independente uma vez; confirma os findings,
corrige os problemas demonstrados e pode repetir até duas rondas. O pedido
explícito de Codex autoriza a análise externa desse projeto, mas não contorna
o bloqueio de ficheiros sensíveis. A revisão falha de forma fechada quando
o Codex está indisponível. O servidor MCP nativo antigo do Codex foi removido;
este fluxo usa a CLI autenticada. Consulta `COMMANDS.md` e
`.agents/ops/REVIEW_PROTOCOL.md` para diagnóstico e `--model` opcional.

> **Módulo do Chuck.** Esta árvore vive em `toolkit/` no repositório Chuck e é a fonte do runtime `.wells/` do Chuck e dos projetos consumidores. Funciona sozinha (Node.js 18 e Git): copia a pasta para qualquer lado e corre `node --test tests/*.test.mjs`. Perfis de colaboração entre agentes: `.agents/policies/COLLABORATION_PROFILES.md`.

## Descrição

Runtime universal e token-friendly para agentes de programação. Toda a configuração
versionada vive em `.agents/`; a raiz não recebe ficheiros específicos de Claude,
Cursor, Codex ou Gemini.

Prompt universal:

```text
Lê .agents/AGENTS.md e <tarefa>.
```

## Estado desta versão

**2.2.0 — núcleo local consolidado**: execução e validação determinísticas,
memória persistente protegida, sincronização do template e revisão independente
com falha fechada. As integrações autenticadas requerem verificação no ambiente de execução. Isto não é certificação de resultados 10/10, de atualização
automática de todos os MCPs ou de poupanças quantitativas de tokens.

## Funcionalidades

- Revisão Claude → Codex CLI em modo read-only, simulada por defeito, com JSON e decisão adaptativa de risco.
- Métricas opt-in por tarefa, benchmark A/B emparelhado, leitura segmentada e cache seletiva de documentação (sem hooks adicionais nem transmissão de dados).
- `knowledge recall` determinístico, limitado e seletivo, sobre páginas com proveniência.
- 61 skills, 12 workflows, 11 papéis e 21 políticas com carregamento progressivo e contexto CORE/ON-DEMAND.
- Context engineering: CORE mínimo, ON-DEMAND seletivo, um workflow e até duas skills por fase.
- Model routing provider-agnostic: perfis `free`, `economical` e `premium` com escalada baseada em evidência.
- Evals WELLS: 10 cenários para comparar agentes/modelos por correção, testes, retries e custo.
- Knowledge graph persistente: fontes, hashes, proveniência, staleness, cobertura,
  relações, decisões substituídas, índice, log e grafo JSON determinístico.
- Output automático: Headroom-lite e Ponytail em tarefas WELLS; Humanizer e
  Stop-the-Slop numa passagem única em documentação e prosa.
- Plugin pessoal Claude Code instalado por marketplace local oficial, sem `.claude/`
  no projeto.
- Hooks de projeto composáveis e agregados por prioridade; hooks personalizados começam desativados e o único built-in always-on é a higiene textual segura, determinística e sem LLM.
- Guards determinísticos para segredos, Git, Windows, SQL e infraestrutura; security gate opcional com Gitleaks/Trivy/Semgrep e cobertura explícita.
- GitHub automation determinística: deteção de stack, CI mínima, Dependabot, auditoria de Actions e gates opt-in para Dependency Review e release.
- Routing frontend por fase: Anthropic Frontend Design, Impeccable, Emil, Taste, Image-to-Code,
  Awesome DESIGN.md, Vercel Web/React Guidelines, Playwright CLI e shadcn através de wrappers curtas.
- REA (Reverse Engineer Anything) opt-in para investigar comportamento de app/site de referência: triagem local `rea route`, sem downloads, MCPs ou skills ativados automaticamente.
- Catálogo fixado de integrações: Graphify, CodeBurn, Context7, Playwright, toolchain de segurança, GitHub/Sentry/Docker MCP opcionais, packs Anthropic, Obsidian, OmniRoute e claude-mem.
- Migração e sync com simulação, backups, preservação de estado e candidatos de conflito.
- Ownership do runtime: `AGENTS.md`, `INDEX.md` e `manifest.json` são canónicos/read-only nos projetos consumidores; `sync` repõe-os com backup e `audit` deteta drift.
- Fallback entre agentes por HANDOFF explícito; OmniRoute cobre providers/modelos,
  não substitui continuidade de estado entre CLIs.

## Tecnologias

- Node.js e módulos ES.
- Markdown, JSON e YAML restrito sem dependências runtime.
- Git recomendado.
- Integrações externas opcionais com requisitos próprios.

## Requisitos

- Node.js 18 ou superior.
- Git para branches, diff e backups no próprio repositório.
- Claude Code atualizado apenas para o plugin pessoal opcional.
- Python 3.10+ e `uv` apenas se Graphify for utilizado.
- Node.js 22.13+ para a versão verificada do CodeBurn.
- Playwright CLI 0.1.18 é uma integração externa opcional e pinada; instala-se apenas quando é necessária validação browser.

## Instalação

Clona ou extrai o Toolkit. O runtime funciona imediatamente com o prompt universal.

### Claude Code

Instala uma vez no perfil pessoal:

```bash
node .agents/tools/wells-toolkit.mjs configure --agent claude --apply
```

O comando:

1. cria uma marketplace local em `~/.wells-ai/claude-marketplace`;
2. valida-a com `claude plugin validate` quando o CLI está disponível;
3. adiciona a marketplace em scope `user`;
4. instala `wells-runtime@wells-ai`;
5. instala os atalhos `/wells*` em `~/.claude/skills`.

Sem o executável `claude`, a marketplace fica preparada e são apresentados os três
comandos manuais necessários.

## Configuração

### Projetos atuais

Trabalha sempre numa branch:

```bash
git switch -c chore/wells-toolkit-2.2.0
node CAMINHO_TOOLKIT/.agents/tools/wells-toolkit.mjs migrate --project "CAMINHO_PROJETO"
node CAMINHO_TOOLKIT/.agents/tools/wells-toolkit.mjs migrate --project "CAMINHO_PROJETO" --apply
node CAMINHO_TOOLKIT/.agents/tools/wells-toolkit.mjs audit --project "CAMINHO_PROJETO"
```

Revê o diff e só depois faz merge para `main`. Atualizações seguintes usam `sync`. Antes de `sync --apply`, faz Fetch/Pull e garante working tree limpo; depois do sync, valida e faz commit antes de novo Pull/checkout/stash.
Em projetos consumidores, não personalizes `.agents/AGENTS.md`, `.agents/INDEX.md` ou `.agents/manifest.json`; usa `PROJECT_CONTEXT.md`, `COMMANDS.md`, estado ou `.agents/extensions/`.

### Projetos novos

Usa o `WELLS_Project_Template` e substitui os documentos de exemplo. A versão da
aplicação é independente da versão do runtime `.agents/`.

### Integrações

```bash
node .agents/tools/wells-toolkit.mjs integrations list --project .
node .agents/tools/wells-toolkit.mjs integrations doctor --project .
node .agents/tools/wells-toolkit.mjs integrations plan --project . --profile frontend
node .agents/tools/wells-toolkit.mjs integrations lock --project . --apply
```

Nenhuma integração externa é instalada automaticamente. Perfis adicionais `docs`, `security`, `security-deep` e `mcp-optional` são on-demand. O perfil `experimental`
requer `--accept-risk`.

## Utilização

### Revisão cruzada (Codex opcional)

```bash
node .agents/tools/wells-toolkit.mjs review doctor --project .
node .agents/tools/wells-toolkit.mjs review plan --project .
# Para incluir alterações commitadas: acrescenta --base <branch-ou-commit>
# Só após autorização explícita para processar código no serviço externo:
node .agents/tools/wells-toolkit.mjs review run --project . --execute --required
```

A revisão Codex não substitui testes; um subagente Claude não conta como
revisão entre fornecedores. Em `review run --required`, uma simulação,
indisponibilidade, erro de JSON ou estado alterado origina **exit 2**; findings
`critical/high` originam **exit 3**. Num risco alto, a revisão é obrigatória
para declarar o gate completo, mas **nunca cria autorização** para transmitir código.
A CLI pode ler o projeto: não utilizes com repositórios sujeitos a restrições de
confidencialidade. Consulta `.agents/ops/REVIEW_PROTOCOL.md`.

O `codex` é opcional; `review doctor` deteta a CLI mas não verifica login nem efetua
ligações. No Windows, são suportados shims npm `codex.cmd` resolvidos sem `shell:true`.

### Knowledge graph

```bash
node .agents/tools/wells-toolkit.mjs knowledge source add --project . --id auth-code --path src/auth --source-type code --apply
node .agents/tools/wells-toolkit.mjs knowledge add --project . --type decision --id auth-jwt --title "Autenticação JWT" --apply
node .agents/tools/wells-toolkit.mjs knowledge source verify --project . --apply
node .agents/tools/wells-toolkit.mjs knowledge build --project . --apply
node .agents/tools/wells-toolkit.mjs knowledge lint --project .
node .agents/tools/wells-toolkit.mjs knowledge coverage --project .
node .agents/tools/wells-toolkit.mjs knowledge stale --project .
```

Promove apenas conhecimento durável: decisões, regras de negócio, integrações,
incidentes, componentes, operações e lições reutilizáveis.

Recuperação de memória partilhada sem carregar todo o grafo:

```bash
node .agents/tools/wells-toolkit.mjs knowledge recall --project . --query "contrato API" --limit 3
```

### Skills próprias

```bash
node .agents/tools/wells-toolkit.mjs add --project . --type skill --name minha-skill --description "Finalidade concreta" --apply
```

O inventário é regenerado automaticamente.

### Hooks próprios

```bash
node .agents/tools/wells-toolkit.mjs add --project . --type hook --name meu-hook --description "Finalidade" --event PostToolUse --apply
node .agents/tools/wells-toolkit.mjs enable --project . --type hook --name meu-hook --apply
```

Hooks começam desativados. O dispatcher executa todos por prioridade, agrega contexto
e aplica precedência `deny > ask > allow`.

### Fecho determinístico always-on

Depois de qualquer tarefa que altere ficheiros, o contrato universal manda executar:

```bash
node .agents/tools/wells-finalize.mjs --project . --changed --apply
```

O comando não chama modelos e limita-se a remover um conjunto conservador de caracteres invisíveis não semânticos dos ficheiros alterados. No Claude Code é executado automaticamente após operações de escrita/Bash e novamente no `Stop` como rede idempotente. Não remove C2PA, metadata de autoria/proveniência nem marcas visuais.

### Documentação atual com Context7

Context7 é on-demand e não é requisito do runtime. A versão revista é `ctx7@0.5.7`:

```bash
node .agents/tools/context7-doctor.mjs
npx ctx7@0.5.7 library react "hooks API"
```

Usar apenas para documentação pública de libraries/APIs quando a versão instalada e o código local não bastam.

### Security gate determinístico

```bash
node .agents/tools/security-gate.mjs --project . --mode quick
node .agents/tools/security-gate.mjs --project . --mode deep
```

O `quick` usa Gitleaks/Trivy quando instalados; `deep` acrescenta Semgrep. Ferramentas ausentes são reportadas como cobertura incompleta e nunca como scan limpo.

### GitHub Actions e Dependabot

O Toolkit deteta a stack e gera apenas checks que consegue justificar a partir do repositório. A simulação é o default:

```bash
node .agents/tools/wells-toolkit.mjs github --project .
node .agents/tools/wells-toolkit.mjs github --project . --apply
```

O baseline inclui validação do runtime WELLS, CI por stack quando aplicável e Dependabot para GitHub Actions/ecossistemas presentes. Workflows existentes que não foram gerados pelo WELLS são preservados e a proposta fica em `.agents/migration/candidates/`. Actions geradas são fixadas a SHA completo e correm com `permissions` mínimas. O baseline atual usa `actions/checkout` 7.0.1, `setup-node` 7.0.0, `setup-python` 7.0.0 e `setup-dotnet` 6.0.0; projetos `uv` usam `astral-sh/setup-uv` 9.0.0. Quando o projeto não declara Node, o CI usa Node.js 24 LTS.

Capacidades que dependem do plano/configuração GitHub são explícitas:

```bash
node .agents/tools/wells-toolkit.mjs github --project . --dependency-review --apply
node .agents/tools/wells-toolkit.mjs github --project . --release --apply
```

Para manter uma cópia numa Organization, o WELLS recomenda o fork nativo do GitHub e sincronização manual por `Sync fork`. Não é criado qualquer workflow de mirror e não é necessário PAT/secret para este fluxo.

CodeQL Default setup, secret scanning/push protection e rulesets continuam a ser configurados no GitHub quando aplicável; não são simulados por workflows artificiais.

### Browser validation com Playwright CLI

Instala explicitamente a versão verificada e o browser apenas no ambiente que precisa desta capacidade:

```bash
npm install -g @playwright/cli@0.1.18
playwright-cli install-browser
npm run browser:doctor
```

O CLI é on-demand; snapshots e screenshots temporários ficam em `.playwright-cli/`.

### Fallback para outro agente

```bash
node .agents/tools/agent-handoff.mjs --project . --target codex --reason quota --task "Continuar correção" --apply
```

O agente seguinte lê `.agents/AGENTS.md` e `.agents/state/NEXT_AGENT.md`.

## Estrutura do projeto

```text
.agents/
├── AGENTS.md
├── INDEX.md
├── core/
├── workflows/
├── skills/
├── policies/
├── roles/
├── state/
├── knowledge/
├── integrations/
├── extensions/
├── adapters/claude/
├── templates/
├── evals/
└── tools/
```

## Arquitetura técnica

O router começa pelos caminhos indicados e expande apenas um nível de dependências de
cada vez. INDEX, workflows e skills só entram quando a tarefa o exige. Design frontend
é separado em direção, implementação, browser verification e auditoria. O grafo curado WELLS guarda
conhecimento semântico; Graphify, quando usado, fornece um índice estrutural descartável
do código. O plugin Claude injeta apenas regras compactas e usa hooks sem LLM para segurança, automação e higiene safe. Pipelines de dados, incidentes de produção, docs atuais e security scanning entram apenas por routing on-demand.

## Testes

```bash
npm test
npm run audit:self
node .agents/tools/validate-claude-plugin.mjs
node .agents/tools/wells-toolkit.mjs knowledge lint --project .
node .agents/tools/wells-finalize.mjs --project . --changed --apply
```

A suite é autónoma: não depende de um Template numa pasta irmã.

## Troubleshooting

- **Claude não mostra o plugin:** executa novamente `configure`, confirma
  `claude plugin marketplace list` e reinicia/recarrega plugins.
- **CLI Claude ausente:** usa os comandos manuais apresentados pelo configurador.
- **Sync cria candidatos:** revê `.agents/migration/candidates/`; não são aplicados
  sobre ficheiros personalizados.
- **Grafo indica stale:** verifica a fonte e executa `knowledge source verify` apenas
  depois de atualizar as páginas derivadas.
- **shadcn em monorepo:** seleciona explicitamente o workspace; não executes
  `shadcn@latest` automaticamente.
- **OmniRoute/claude-mem:** utiliza apenas em projeto piloto, com backup e plano
  experimental revisto.

## Segurança

Consulta `SECURITY.md`, `.agents/policies/SECRETS_POLICY.md` e
`.agents/policies/INTEGRATIONS_POLICY.md`. O runtime não deve ler credenciais nem
executar operações destrutivas sem bloqueio ou confirmação. Integrações externas são
fixadas por versão/referência e atualizadas apenas após revisão.

## Autor

**Emanuel Ferreira** — GitHub: [`@emanuwells`](https://github.com/emanuwells)

## Licença

Consulta `LICENSE` e `.agents/THIRD_PARTY_NOTICES.md`. Wrappers WELLS não redistribuem
os grandes packs externos; preservam metadados, routing e receitas controladas.

## Referência ao changelog

Todas as alterações estão em `CHANGELOG.md`.

### Agent Reach e Claude Code Setup (opcionais)

O catálogo inclui entradas para estas ferramentas em
`.agents/integrations/registry.json`, sem as instalar automaticamente.
O primeiro apoia pesquisa externa; o segundo propõe automações para o
Claude Code na configuração ou auditoria. Para instruções e riscos, consultar
`.agents/integrations/recipes/agent-reach.md` e
`.agents/integrations/recipes/claude-code-setup.md`.

```bash
node .agents/tools/wells-toolkit.mjs integrations plan --project . --profile research
node .agents/tools/wells-toolkit.mjs integrations plan --project . --profile setup
```

## Medir eficiência sem acrescentar carga permanente

Os comandos `efficiency doctor|record|report|benchmark` e `context read` são **opt-in**: não há monitorização oculta nem consumo de tokens pelo WELLS enquanto não forem usados. A comparação cruza tarefas equivalentes com variantes `wells` e `direct`, usando contadores do fornecedor (quando disponíveis), sucesso e qualidade declarada. A cache local só guarda documentação autorizada com `--cache`.

Exemplos completos em [COMMANDS.md](COMMANDS.md) e em `.agents/ops/EFFICIENCY_PROTOCOL.md`. **Não existem ainda benchmarks reais que provem uma poupança**: os testes verificam os comandos, não a faturação de fornecedores.

### REA — recriar comportamento de aplicações/sites existentes (opcional)

O pedido normal `/wells <tarefa>` ou `Lê .agents/AGENTS.md e <tarefa>` mantém-se. Quando
a tarefa identifica uma app/site de referência e pretende reproduzir **comportamento**, o
router sugere a recipe REA; só para screenshots usa `image-to-code`/Playwright.

```bash
node .agents/tools/wells-toolkit.mjs rea route --project . --request "Faz algo semelhante ao Notion com os mesmos filtros"
node .agents/tools/wells-toolkit.mjs rea doctor --project .
node .agents/tools/wells-toolkit.mjs integrations plan --project . --name rea-reverse-engineer-anything
```

Para instalar e configurar o REA no Claude Code/Codex, rever primeiro os riscos e a
documentação em `.agents/integrations/recipes/rea-reverse-engineer-anything.md`. O setup
upstream (`npx rea-agents setup`) é manual e sujeito a autorização; sem instalação, o
WELLS usa as ferramentas de inspeção e browser já disponíveis. A análise funcional real
do REA não foi validada neste ambiente.

## Engenharia e distribuição

No Chuck, `node toolkit/tools/wells-layout.mjs generate . --apply` regenera `.wells/`; `check .` confirma hashes. `pack PASTA_NOVA --apply` prepara uma distribuição completa offline. Nos consumidores, usa `sync` a partir do módulo do Chuck para o layout correspondente. O Project Template externo é opcional e só é selecionado explicitamente (`--template`). Para a colaboração, consulta `.agents/policies/COLLABORATION_PROFILES.md`. Para a análise local, `simplify scan --project . --tool ruff|vulture|knip` e `integrations status --project .`.
