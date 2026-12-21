---
name: code-simplification
description: Simplifica código, testes, documentação, interfaces, dados, infraestrutura e trabalho dos agentes com evidência e preservação de contratos.
---
# Simplificação

Usar em refactors, reviews e alterações com redundância. Escolhe a menor solução correta, reutiliza primeiro e valida a necessidade de cada alteração. Carrega a referência de domínio apenas quando relevante.

1. Identifica entrypoints, contratos públicos, testes e consumidores antes da análise.
2. Escolhe uma ferramenta por problema e linguagem (referências em `references/tools.md`). Usa `simplify scan` para Knip, Ruff e Vulture; lê apenas findings relevantes.
3. Confirma cada candidato com Git, rg, imports dinâmicos, plugins, decorators, rotas, jobs, serviços, migrations, configurações e consumidores externos. Ausência de referências estáticas é indício.
4. Remove duplicações no ponto comum ou simplifica o fluxo existente; mantém compatibilidade necessária, comportamento, segurança e recuperação. Preserva alterações locais.
5. Executa testes afetados e compara comportamento; regista evidência, falsos positivos e riscos restantes. A métrica de linhas é informativa.

## Referências progressivas

- Código e scanners: `references/tools.md`.
- Testes, documentação, frontend, dados, infraestrutura e agentes: `references/domains.md`, apenas a secção do domínio em causa.
- Proveniência e comparação externa: `references/unslop-review.md` apenas para auditoria ou atualização da skill.

Preserva identidade visual e contratos. Em alterações estruturais, aplica o workflow Safe Refactor; para limpeza de repositório, confirma consumidores e recuperabilidade. Não há um gate Unslop.
