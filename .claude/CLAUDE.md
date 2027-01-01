<!-- chuck:cloud -->
# Chuck

Antes de desenvolver, lê `.chuck/AGENTS.md`, o contrato canónico, e segue o routing progressivo.

Só numa sessão Cloud (`CLAUDE_CODE_REMOTE=true`); fora dela ignora estes pontos:

- Antes de escrever, corre `node .chuck/tools/chuck-toolkit.mjs cloud canary --project .`: o guard tem de o recusar. Se o comando correr, os hooks não estão ativos: não escrevas e diz porquê.
- O trabalho é desenvolvimento isolado: não contactes produção. Sem o revisor independente que o perfil exige, o pedido fica pendente.
- Antes de terminar, grava `node .chuck/tools/chuck-toolkit.mjs collab checkpoint export --project . --id <id> --next "..."`, faz commit e pede a aprovação de `git push -u origin claude/<nome>`.

@../AGENTS.md
<!-- /chuck:cloud -->
