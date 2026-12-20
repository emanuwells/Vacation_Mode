---
name: code-simplification
description: Deteta código morto, dependências, duplicações e complexidade; simplifica com prova de utilização e preservação dos contratos.
---
# Simplificação de código

Usar em refactors, reviews e alterações com redundância. Aplica Ponytail e Safe Refactor; consulta Dependency Manager para dependências.

1. Identifica entrypoints, contratos públicos, testes e consumidores antes da análise.
2. Escolhe uma ferramenta por problema e linguagem (referências em `references/tools.md`). Usa `simplify scan` para Knip, Ruff e Vulture; lê apenas findings relevantes.
3. Confirma cada candidato com Git, rg, imports dinâmicos, plugins, decorators, rotas, jobs, serviços, migrations, configurações e consumidores externos. Ausência de referências estáticas é indício.
4. Remove duplicações no ponto comum ou simplifica o fluxo existente; mantém compatibilidade necessária, comportamento, segurança e recuperação. Preserva alterações locais.
5. Executa testes afetados e compara comportamento; regista evidência, falsos positivos e riscos restantes. A métrica de linhas é informativa.
