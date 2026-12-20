# Workflow 40 — Revisão de Qualidade

## Objetivo

Rever código ou diff como equipa sénior antes de aceitar alterações.

## Checklist

- comportamento preservado;
- nomes claros;
- dependências justificadas;
- erros tratados;
- testes úteis;
- docs atualizadas;
- segredos protegidos;
- comandos validados;
- ficheiros inúteis removidos;
- changelog atualizado.

## Segurança proporcional

Para auth, dependências, infra, secrets ou release, executar `security-quality-gate` numa fase separada; não declarar scan limpo se a toolchain estiver ausente.

## Segundo revisor (quando aplicável)

1. Executar `node .chuck/tools/chuck-toolkit.mjs review plan --project .` para avaliar risco e alterações.
2. Em revisão autorizada, `review run --project . --execute --required`; sem consentimento, Codex ou ficheiros seguros, sinalizar revisão externa **não realizada**.
3. Codex é um fornecedor independente, não o subagente Claude `chuck-reviewer`. O resultado JSON deve conter ficheiro, linha, gravidade, evidência e recomendação.
4. Confirmar cada finding contra o código e os testes; corrigir problemas válidos e repetir a validação. No máximo duas rondas automáticas; não criar loops entre modelos.
5. `critical/high` bloqueiam quando `--required` (exit 3). Falha de execução/ausência de Codex bloqueia (exit 2); nunca reportar sucesso implícito.

Consultar `.chuck/ops/REVIEW_PROTOCOL.md` para o contrato de segurança e limites.

## Saída

Classificar problemas por severidade: crítico, alto, médio, baixo.
