# Chuck — Eficiência verificável (opt-in)

Este módulo **não** adiciona hooks permanentes, chamadas de LLM nem telemetria oculta.
São mecanismos locais com saída JSON e zero dependências externas. Ativam-se apenas
quando se quer medir ou reduzir contexto.

## 1. Métricas por tarefa, sem prompts nem código

```bash
node .chuck/tools/chuck-toolkit.mjs efficiency doctor --project .
node .chuck/tools/chuck-toolkit.mjs efficiency record --project . --task auth-jwt --run auth-jwt-wells-1 --variant wells --source provider --usage-file usage-wells.json --duration-ms 120000 --success true --quality 90
node .chuck/tools/chuck-toolkit.mjs efficiency report --project .
```

A origem `provider` exige JSON local fornecido pelo fornecedor, com `usage.input_tokens`
/ `usage.output_tokens` (ou campos equivalentes reconhecidos). Também são lidos
`cache_read_input_tokens`, `cache_creation_input_tokens` e `tool_tokens` **se
existirem**. A origem `manual` aceita `--input-tokens`, `--output-tokens`,
`--cached-tokens`, `--cache-write-tokens`, `--tool-tokens`, `--tool-calls` e os outros parâmetros;
os valores serão identificados como **autodeclarados**, não medidos pelo fornecedor.

A API do Claude Code pode não fornecer contadores por tarefa nos hooks normais.
O Chuck não inventa medições nem lê silenciosamente ficheiros privados do provider.
Tokens de ferramentas só são registados quando existe contador real. Para o benchmark
escolher tarefas equivalentes, guarda o mesmo `--task` com `--variant direct` e `wells`.
O ledger local `.chuck/state/efficiency/metrics.jsonl` contém apenas nomes de tarefa
restritos e métricas numéricas. O comando cria `.gitignore` local para o proteger também em projetos antigos. Não é sincronizado.
O JSON de usage é lido, mas nunca copiado para o ledger; **não submetas logs de
conversas ou prompts como usage**.

## 2. Benchmark A/B emparelhado, qualidade antes do custo

```bash
node .chuck/tools/chuck-toolkit.mjs efficiency benchmark --project . --min-pairs 3 --quality-floor 80
```

Cada tarefa deve ter a mesma especificação, ambiente, modelo ou configuração
comparável, testes e rubrica de qualidade nas duas variantes. Idealmente faz
múltiplas amostras aleatorizadas e avalia resultados por revisor cego. O comando
compara a última execução de cada variante por ID de tarefa e calcula a mediana
da diferença de tokens de input+output; informa amostra, sucesso e qualidade.
Não declara ganhos comprovados se faltarem pares suficientes, valores de qualidade
ou contadores fornecidos pelos providers. Mesmo quando `measurementCriteriaMet=true`, isso apenas indica requisitos mínimos de dados. `efficiencyProven` mantém-se false sem uma auditoria independente da qualidade e do desenho experimental.
`cached` e `tool` são reportados à parte para não confundir faturas de fornecedores.

## 3. Contexto e cache seletivos

```bash
node .chuck/tools/chuck-toolkit.mjs context read --project . --file docs/API.md --start-line 50 --end-line 110 --max-tokens 800
node .chuck/tools/chuck-toolkit.mjs context read --project . --file docs/API.md --max-tokens 800 --cache
```

O orçamento usa uma aproximação conservadora por caracteres (`~3 caracteres/token`)
**e não é um tokenizer**; `nextLine` indica a continuação sem perda silenciosa.
Ficheiros ausentes, fora da raiz, binários, demasiado grandes, com nome/assinatura
sensível ou symlinks para fora são recusados. Cache só para documentação permitida,
ativada com `--cache`, `.gitignore` local, hit sem reinjetar o excerto por defeito (usa `--replay` para o recuperar), no máximo 250 entradas locais, TTL 24 horas (opcional `--ttl-hours 1..168`) e chave SHA-256
do conteúdo + seleção + orçamento. Cache fica em `.chuck/cache/context/`, ignorada
pelo Git, sem consultas externas. Nunca ativa cache para conteúdo sensível.

## 4. Revisão independente proporcional ao risco

```bash
node .chuck/tools/chuck-toolkit.mjs review plan --project .
```

Devolve `adaptiveDecision`: `local-only`, `conditional`, `recommended` ou
`required`. Deteta alteração de código e quantidade de ficheiros sem invocar modelo.
`review run --execute` continua a exigir autorização explícita para enviar código,
mesmo quando o gate é obrigatório. Falta de revisão obrigatória = bloqueio. Não
existe orçamento rígido de tokens no Codex CLI garantido por este módulo.

## 5. Limitações e privacidade

- Sem hooks de medição invisíveis: medições exigem dados fornecidos de forma explícita.
- Não comparar tempos/custos sem uniformizar hardware, cache, modelos e configuração.
- Um valor de `quality=90` é declaração do executor, não prova de qualidade.
- Cache local opt-in pode conter excertos de documentação: usar apenas em projetos permitidos.
- `metrics.jsonl` e cache não devem ser colocados no repositório ou enviados a terceiros.
