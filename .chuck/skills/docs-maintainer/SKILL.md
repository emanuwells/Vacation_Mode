---
name: docs-maintainer
description: Atualiza documentação técnica e de utilização após mudanças reais. Usar quando comandos, comportamento, configuração, arquitetura ou API mudam; não alterar docs por rotina.
---

# Manutenção de documentação

1. Confirmar a alteração no código e nos comandos reais.
2. Atualizar apenas as secções afetadas.
3. Preservar terminologia, exemplos executáveis e caminhos corretos.
4. Separar documentação pública de contexto interno.
5. Atualizar changelog apenas para alterações versionáveis.
6. Remover afirmações desatualizadas sem inventar substitutos.
7. Atualizar no mesmo conjunto de alterações o que mudou de sentido: README (entrada para quem chega), `PROJECT_CONTEXT.md` ou equivalente (contexto estável), HANDOFF (estado e retoma, ver `ops/CONTINUITY_MATRIX.md`) e CHANGELOG. Num documento não afetado, basta N/A com a razão.
8. Manter os nomes e as fontes que o projeto já usa: ligar em vez de copiar, sem criar um segundo documento para o mesmo assunto.
9. Verificar os links, comandos e diagramas alterados.

Documentação deve ser verificável, não promocional nem genérica.
