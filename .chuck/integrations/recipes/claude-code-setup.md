# Claude Code Setup — diagnóstico opcional do Claude Code

**Fonte oficial:** https://github.com/anthropics/claude-plugins-official/tree/main/plugins/claude-code-setup
**Estado:** registado e documentado; instalação real no Claude não testada.

## Quando usar

Em onboarding, revisão manual de configuração, migração de versão ou quando
se quer avaliar MCPs/skills/hooks/subagentes. Não invocar em cada tarefa,
não incluir recomendações no contexto normal do agente.

## Instalação manual

No Claude Code, depois de verificar o marketplace e aprovar a instalação:

```text
/plugin install claude-code-setup@claude-plugins-official
/plugin list
```

Pedir «recommend automations for this project». O plugin é de **recomendação**
e não altera os ficheiros. Instalar através do marketplace oficial, não
copiar a skill para `.chuck/skills/`.

## Aplicação das recomendações

1. Comparar sugestões com `.chuck/integrations/registry.json`,
   `.chuck/INDEX.md` e hooks já existentes.
2. Identificar explicitamente duplicações, custos de contexto, permissões,
   dependências e dados enviados a servidores externos.
3. Não criar automaticamente skills, hooks ou MCPs, nem alterar o contrato
   canónico gerido pelo Toolkit. Aprovar mudanças caso a caso.
4. Registar apenas decisões duráveis e validadas em projeto.

Para remoção, usar a gestão de plugins do Claude Code; a instalação não faz
parte do código Chuck distribuído.
