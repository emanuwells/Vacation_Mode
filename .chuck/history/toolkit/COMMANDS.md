# Comandos

## Eficiência e contexto (opt-in)

```bash
node .agents/tools/wells-toolkit.mjs efficiency doctor --project .
node .agents/tools/wells-toolkit.mjs efficiency record --project . --task tarefa-1 --variant wells --source provider --usage-file usage.json --duration-ms 25000 --success true --quality 90
node .agents/tools/wells-toolkit.mjs efficiency report --project .
node .agents/tools/wells-toolkit.mjs efficiency benchmark --project . --min-pairs 3 --quality-floor 80
node .agents/tools/wells-toolkit.mjs context read --project . --file docs/API.md --start-line 1 --end-line 90 --max-tokens 800 --cache
node .agents/tools/wells-toolkit.mjs review plan --project .
node .agents/tools/wells-toolkit.mjs collab doctor --project .
node .agents/tools/wells-toolkit.mjs collab start --project . --id PEDIDO --objective "..." --profile collaborative
node .agents/tools/wells-toolkit.mjs collab next --project . --id PEDIDO
```

Colaboração entre agentes (`direct`, `collaborative`, `critical`): `.agents/policies/COLLABORATION_PROFILES.md`. O perfil `direct` é o predefinido e não cria pacote.

Recolha voluntária, local e sem prompts. Para comparar, registar o mesmo `--task` também com `--variant direct`. Os dados de `--usage-file` devem vir de um export válido do fornecedor; em alternativa usar contadores manuais com `--source manual`. O cache é opt-in e `--replay` permite reler um excerto. Detalhes e limites: `.agents/ops/EFFICIENCY_PROTOCOL.md`.

## Code review Codex automático no Claude

Com o adaptador pessoal atualizado (`configure --agent claude --apply`), escreve:

```text
/wells Corrige a autenticação e usa Codex para code review no final.
/wells Faz code review com Codex às alterações deste projeto.
```

A skill `/wells` executa `review plan` e, após implementar e testar,
`review run --project . --execute --required` sem outro comando manual. A revisão
é opt-in: o pedido explícito de usar Codex autoriza a revisão externa do projeto.
O preflight continua a bloquear ficheiros sensíveis; sem acesso ao Codex não
existe aprovação simulada. Se o modelo configurado falhar, seleciona um modelo
suportado na tua instalação e indica-o explicitamente:

```bash
node .agents/tools/wells-toolkit.mjs review doctor --project .
node .agents/tools/wells-toolkit.mjs review run --project . --execute --required --model MODELO_VALIDO
```

A autenticação `codex login status` confirma o login, não a disponibilidade dos
modelos. Não uses o antigo `codex mcp-server` (removido em 2026). O WELLS
continua a usar a CLI existente em modo só leitura, sem instalar MCPs adicionais.

## Validação

```bash
npm test
npm run audit:self
node .agents/tools/validate-claude-plugin.mjs
node .agents/tools/wells-toolkit.mjs knowledge lint --project .
```

## Claude Code

```bash
node .agents/tools/wells-toolkit.mjs configure --agent claude
node .agents/tools/wells-toolkit.mjs configure --agent claude --apply
```

## Aplicar a projeto

```bash
node .agents/tools/wells-toolkit.mjs migrate --project "CAMINHO" --template "CAMINHO_TEMPLATE"
node .agents/tools/wells-toolkit.mjs migrate --project "CAMINHO" --template "CAMINHO_TEMPLATE" --apply
node .agents/tools/wells-toolkit.mjs sync --project "CAMINHO"
node .agents/tools/wells-toolkit.mjs sync --project "CAMINHO" --apply
node .agents/tools/wells-toolkit.mjs audit --project "CAMINHO"
```

`sync --apply` repõe com backup os ficheiros canónicos `.agents/AGENTS.md`, `.agents/INDEX.md` e `.agents/manifest.json`. Personalizações do projeto devem ficar fora destes ficheiros.
Antes de `sync --apply`: Fetch/Pull e working tree limpo. Depois: `audit`, revisão e commit antes de outro Pull/checkout/stash.

## Knowledge graph

```bash
node .agents/tools/wells-toolkit.mjs knowledge source add --project . --id ID --path CAMINHO --source-type code --apply
node .agents/tools/wells-toolkit.mjs knowledge source verify --project . --apply
node .agents/tools/wells-toolkit.mjs knowledge add --project . --type decision --id ID --title "Título" --apply
node .agents/tools/wells-toolkit.mjs knowledge build --project . --apply
node .agents/tools/wells-toolkit.mjs knowledge lint --project .
node .agents/tools/wells-toolkit.mjs knowledge coverage --project .
node .agents/tools/wells-toolkit.mjs knowledge stale --project .
```

## Integrações

```bash
node .agents/tools/wells-toolkit.mjs integrations list --project .
node .agents/tools/wells-toolkit.mjs integrations doctor --project .
node .agents/tools/wells-toolkit.mjs integrations plan --project . --profile recommended
node .agents/tools/wells-toolkit.mjs integrations plan --project . --profile frontend
node .agents/tools/wells-toolkit.mjs integrations plan --project . --profile experimental --accept-risk
node .agents/tools/wells-toolkit.mjs integrations lock --project . --apply
```

## GitHub / CI

```bash
node .agents/tools/wells-toolkit.mjs github --project .
node .agents/tools/wells-toolkit.mjs github --project . --apply
node .agents/tools/wells-toolkit.mjs github --project . --dependency-review --apply
node .agents/tools/wells-toolkit.mjs github --project . --release --apply
node .agents/tools/wells-toolkit.mjs github --project . --strict --json
```

## Extensões

```bash
node .agents/tools/wells-toolkit.mjs add --project . --type skill --name NOME --description "Finalidade" --apply
node .agents/tools/wells-toolkit.mjs add --project . --type hook --name NOME --description "Finalidade" --event PostToolUse --apply
node .agents/tools/wells-toolkit.mjs enable --project . --type hook --name NOME --apply
node .agents/tools/wells-toolkit.mjs disable --project . --type hook --name NOME --apply
```

## Fecho / higiene segura

```bash
node .agents/tools/wells-finalize.mjs --project . --changed --apply
node .agents/tools/watermark-hygiene.mjs --project . --changed --json
```

## Context7

```bash
node .agents/tools/context7-doctor.mjs
npx ctx7@0.5.7 library NOME "consulta"
npx ctx7@0.5.7 docs LIBRARY_ID "consulta"
```

## Segurança determinística

```bash
node .agents/tools/security-gate.mjs --project . --mode quick
node .agents/tools/security-gate.mjs --project . --mode deep
node .agents/tools/security-gate.mjs --project . --mode deep --strict
```

## Browser / Playwright CLI

```bash
npm install -g @playwright/cli@0.1.18
playwright-cli install-browser
npm run browser:doctor
```

## Evals de modelos/agentes

Usa `.agents/evals/README.md`, seleciona tarefas em `.agents/evals/tasks/` e pontua por `.agents/evals/SCORING.md`.

## Handoff

```bash
node .agents/tools/agent-handoff.mjs --project . --target codex --reason quota --task "Tarefa" --apply
```
