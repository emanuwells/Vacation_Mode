# WELLS AI Toolkit 2.0.0-beta.1 — Notas de versão

Data: 2026-10-12. Estado: **beta**, não classificação validada 10/10.

## Implementação realizada

- Revisão independente real *possível*, opcional e consentida: `review plan|doctor|run` com backend Codex CLI.
- `codex exec --sandbox read-only --output-schema` e JSON de findings (critical/high/medium/low).
- Gate conservador: `--required` falha com exit 2 em indisponibilidade e exit 3 com findings critical/high.
- Bloqueio prévio de alguns ficheiros sensíveis por nome (não substitui secret scanning).
- Recuperação seletiva da memória partilhada com `knowledge recall`, top 3 e proveniência `registered/unverified/stale`.
- Roteamento em `.agents/AGENTS.md`, `/wells`, `/wells-review`, workflow de review/feature e qualidade.
- Integração Codex adicionada a perfil `review` no registry, opcional, versão `unverified`.
- `refresh-template` preserva ficheiros de estado existentes (TODO/HANDOFF/LESSONS/DECISIONS/EVIDENCE).

## Comandos

```bash
npm test
npm run audit:self
node .agents/tools/wells-toolkit.mjs audit --project ../WELLS_Project_Template
node .agents/tools/wells-toolkit.mjs review doctor --project .
node .agents/tools/wells-toolkit.mjs review plan --project .
# AUTORIZAÇÃO EXPLÍCITA necessária antes de transmitir código:
node .agents/tools/wells-toolkit.mjs review run --project . --execute --required
node .agents/tools/wells-toolkit.mjs knowledge recall --project . --query "contrato API"
```

## Testes e cobertura

49/49 testes Node aprovados em ambiente Node.js 22.16.0. Auditorias Toolkit e Template sem warnings. Teste de execução do revisor Codex com executável simulado: validou flags read-only, schema, parser e exit code. **Não houve chamada à API real do Codex**, nem benchmarks de tokens, comparação de qualidade ou implementação automática de todas as MCPs.

## Limitações conhecidas

- `codex` e `claude` não estavam instalados no ambiente de construção; E2E entre fornecedores por validar em Windows/local.
- O agente continua a interpretar instruções; regras em Markdown não garantem obediência total.
- Sem mecanismo de consentimento nativo; `--execute` é opt-in manual, sujeito a autorização fora do runtime.
- O detetor de risco é heurístico e a deteção de segredos não é exaustiva.
- Memória é persistente no projeto, mas `knowledge recall` devolve apenas registos promovidos para `active` ou `resolved`.
- Catálogo restante de integrações conserva referências de validação prévias; não foram atualizadas nem testadas todas as versões externas.

## Próxima etapa

Testar comando com Codex CLI real e Claude Code em projeto descartável sem segredos; confirmar comportamento de `--output-schema`, consentimento e quality gate. Depois, benchmark 1.3.0 vs beta 2.0, otimização de hooks, consolidação controlada de skills e release estável.

Docs Codex: https://learn.chatgpt.com/docs/cli/reference
