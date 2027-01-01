# Política de raiz limpa

A raiz contém apenas documentação profissional, configuração real e pastas do
produto. A fonte Chuck versionada vive integralmente em `.chuck/`.

## Permitido

- `README.md`, `PROJECT_CONTEXT.md`, `COMMANDS.md`, `CHANGELOG.md`
- `CONTRIBUTING.md`, `SECURITY.md`, `VERSION`, `LICENSE`
- `.gitignore`, `.gitattributes`, `.github/`, `docs/`
- pastas reais como `src/`, `api/`, `frontend/`, `backend/`, `tests/`, `scripts/`
- `.chuck/` como única pasta obrigatória do sistema Chuck

## Não criado pelo Toolkit

- `CLAUDE.md` ou `GEMINI.md` na raiz
- `.codex/`, `.cursor/` ou `.gemini/` no projeto

O ponteiro `AGENTS.md` e a pasta `.claude/` são gerados pelo Chuck para o arranque direto, a partir do contrato e adaptador canónicos: o Codex e o Claude Code só os procuram nesses caminhos. A ativação Cloud grava as instruções em `.claude/CLAUDE.md`; só acrescenta o bloco a um `CLAUDE.md` da raiz que já tenha texto do projeto. Preserva as personalizações e mantém configurações privadas fora da distribuição.

Configurações nativas preexistentes de uma ferramenta não são apagadas
automaticamente: são preservadas e comunicadas durante a migração.

## Evitar

- `.ai/`, `docs/ai/` e adapters duplicados fora de `.chuck/`
- caches, dumps, logs e pastas preventivas sem utilização
- documentação repetida entre raiz, `docs/` e `.chuck/`
