# ADR 0001 — Frontend skills, model routing e browser validation

- Estado: aceite
- Data: 2026-08-16

## Decisão

Preservar o stack frontend 1.0.0 e adicionar apenas capacidades com lacunas claras:
`image-to-code`, `awesome-design-md`, `vercel-react-best-practices` e `playwright-cli`.
Taste e Vercel Web Guidelines permanecem wrappers WELLS e são atualizados, não duplicados.

`UI/UX Pro Max` e packs agregadores semelhantes não entram no runtime: sobrepõem
Impeccable, Taste, Anthropic Frontend Design, Emil, WCAG e shadcn, aumentando colisões,
manutenção e contexto sem benefício proporcional para os projetos WELLS atuais.

Awesome DESIGN.md é tratado como biblioteca externa on-demand. O catálogo completo não é
vendorizado; uma referência escolhida pode originar um `DESIGN.md` persistente do projeto.

Playwright CLI é preferido ao MCP para validação normal por coding agents porque o fluxo CLI +
skill tem menor custo de contexto. MCP continua possível para automação exploratória especializada.

## Routing

1. direção: no máximo duas skills;
2. implementação: no máximo duas skills;
3. browser verification: Playwright quando aplicável;
4. auditoria: Vercel Web Guidelines/WCAG separadamente.

## Compatibilidade

O runtime continua provider/IDE-agnostic. Evals e model routing não exigem nenhuma plataforma
específica e não alteram automaticamente providers, endpoints ou credenciais.
