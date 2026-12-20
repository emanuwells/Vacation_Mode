# Perfis de colaboração

A configuração canónica dos papéis e limites vive em `../core/collaboration.json`.

- `direct`: agente único, testes locais, sem chamadas externas.
- `collaborative`: Codex planeia, Claude implementa, Codex verifica; corrigir findings bloqueantes, com até duas correções automáticas (três verificações).
- `critical`: controlos críticos existentes no agente único; só cria pacote e chama dois agentes com `--collaborate` explícito, contrato e risco. Aprovação e produção continuam no terminal privado do operador.

`collab doctor` confirma executáveis e opções, sem chamar modelos. `start`, `next`, `record`, `run` e `status` preservam um pacote por pedido. `run` é simulação por defeito; `--execute` autoriza o próximo passo. Pode passar o pacote manualmente entre as sessões. Para testes, regista a suite, resultado e ambiente. Os testes pertencem ao digest atual; em caso de falha/timeout o estado permanece no passo pendente e a tentativa conta no limite. Em interrupção abrupta, verifica o processo antes de remover o lock local de execução. Não transmite segredos nem executa produção.

```bash
node .chuck/tools/chuck-toolkit.mjs collab doctor --project .
node .chuck/tools/chuck-toolkit.mjs collab start --project . --id ID --objective "..." --profile collaborative
node .chuck/tools/chuck-toolkit.mjs collab next --project . --id ID
node .chuck/tools/chuck-toolkit.mjs collab run --project . --id ID --execute
node .chuck/tools/chuck-toolkit.mjs collab record --project . --id ID --step test --suite unit --result pass
node .chuck/tools/chuck-toolkit.mjs collab status --project . --id ID
```

## Numa só invocação

```bash
node .chuck/tools/chuck-toolkit.mjs collab start --project . --id ID --objective "..." --profile collaborative --test unit="COMANDO"
node .chuck/tools/chuck-toolkit.mjs collab run --project . --id ID --execute --all
```

`--all` encadeia plano, implementação, testes, verificação e correções até `done` ou `escalated` (saída 3). Os testes são os declarados em `--test nome=comando` (repetível) no `start`: corre-os o coordenador, com ambiente reduzido, e o modelo não os escolhe nem ganha `Bash`. Correm no sistema, sem sandbox, sobre código escrito pelo modelo. Um teste falhado volta ao implementador sem gastar uma verificação e conta nas duas correções. Falhas de autenticação, quota, rede ou de arranque de um teste param a execução; repetir o comando retoma no passo pendente.
