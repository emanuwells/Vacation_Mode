# Claude Code

O adaptador canónico reúne permissões e hooks. `./bin/chuck claude`, `./bin/chuck plan`, o lançador VS Code e o coordenador carregam-no diretamente. Para arrancar com `claude` no checkout, o sync materializa a configuração local; para ativar um checkout existente, usa uma vez:

```bash
node .chuck/tools/chuck-toolkit.mjs collab activate --project .
```

A configuração local conserva as regras e hooks existentes, acrescenta os controlos canónicos e faz backup antes de editar. O hook SessionStart aponta para o contrato Chuck sem carregar todas as skills. As configurações locais do operador não fazem parte da distribuição.

O executor sem Git do servidor utiliza o adaptador restritivo próprio, com sandbox obrigatória e código protegido contra escrita. Em Windows nativo, a sandbox de Bash do Claude não está disponível. O coordenador mantém as ferramentas de edição limitadas e os testes exigem a sandbox da sessão atual ou isolamento compatível. Os lançadores e o arranque direto pressupõem as permissões e políticas da instalação.

Na Claude Code Cloud, `cloud enable` publica estes hooks condicionados a `CLAUDE_CODE_REMOTE=true` (ver `docs/CLOUD.md` no repositório Chuck). Um `.claude/settings.json` versionado não é reescrito pela ativação local, que passa a usar `settings.local.json`.

`collab run --execute` carrega o adaptador de desenvolvimento em cada chamada ao Claude. O plugin e os comandos pessoais continuam opcionais.
