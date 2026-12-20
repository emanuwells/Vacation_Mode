# Plugin pessoal Claude Code

Fornece hooks, output profiles e subagente nativos sem `CLAUDE.md` nem `.claude/`
nos projetos.

## Instalação

```bash
node .chuck/tools/chuck-toolkit.mjs configure --agent claude --apply
```

O configurador prepara `~/.chuck-ai/claude-marketplace`, valida-a com o CLI Claude
quando disponível, regista-a em scope `user` e instala `chuck-runtime@chuck-ai`.
Os atalhos `/chuck*` são copiados para `~/.claude/skills/`.

## Comportamento

- `SessionStart`: deteta `.chuck/AGENTS.md` e injeta só um ponteiro curto.
- `UserPromptSubmit`: aplica eficiência e escrita contextual.
- `PreToolUse`: protege operações sensíveis e invoca os hooks ativados; o perfil textual não é repetido em cada chamada de ferramenta.
- `project-hooks.mjs`: executa e agrega hooks explicitamente ativados.

As skills de domínio e o knowledge graph permanecem no projeto e só entram no
contexto quando o router os seleciona.
