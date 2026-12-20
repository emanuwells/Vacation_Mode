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

- `AGENTS.md`, `CLAUDE.md` ou `GEMINI.md` na raiz
- `.claude/`, `.codex/`, `.cursor/` ou `.gemini/` no projeto

Configurações nativas preexistentes de uma ferramenta não são apagadas
automaticamente: são preservadas e comunicadas durante a migração.

## Evitar

- `.ai/`, `docs/ai/` e adapters duplicados fora de `.chuck/`
- caches, dumps, logs e pastas preventivas sem utilização
- documentação repetida entre raiz, `docs/` e `.chuck/`
