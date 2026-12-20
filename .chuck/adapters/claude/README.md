# Claude Code

`settings.json` tem as permissões e os hooks deste repositório. Só é carregado por `./bin/chuck claude`, `./bin/chuck plan`, pelo lançador do VS Code (`vscode-launcher.cs`, preparado com `python scripts/setup_agents.py --vscode`) ou com `claude --settings .chuck/adapters/claude/settings.json`. Um `claude` arrancado diretamente não o lê.

`collab run --execute` carrega o `settings.json` em cada chamada ao Claude.

Há ainda dois componentes pessoais, instalados uma vez:

1. `plugin/`: hooks e subagentes nativos;
2. `user-skills/`: comandos curtos e manuais, como `/chuck`.

```bash
node .chuck/tools/chuck-toolkit.mjs configure --agent claude --apply
```

O projeto não necessita de `CLAUDE.md` nem `.claude/`. O plugin deteta
`.chuck/AGENTS.md`, os comandos carregam o router sob pedido e os guards funcionam
sem chamadas adicionais ao modelo.

Modelo/provider: seguir `.chuck/core/MODEL_ROUTING.md`; o adapter não fixa modelos concretos.
