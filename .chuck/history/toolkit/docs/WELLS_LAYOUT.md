# Layout .wells nos projetos

Usa `node tools/wells-layout.mjs <projeto>` para simular a migração de um projeto com .agents e um lock válido. Acrescenta `--apply` depois de rever o plano. O comando recusa um destino existente e alterações locais que conflituem com ficheiros geridos. O conteúdo de estado e as extensões locais são preservados. O runtime anterior fica em workspaces para reversão.

Usa `node tools/wells-layout.mjs sync <projeto>` para simular uma atualização a partir do Toolkit oficial. Acrescenta `--apply` para aplicar. Para auditar um projeto migrado, corre `node .wells/tools/wells-toolkit.mjs audit --project .` no projeto.

Os projetos que usam .agents continuam a usar os comandos existentes.
