# Política de orçamento de contexto

## Princípio

A disponibilidade de muitos ficheiros não autoriza o seu carregamento. O agente
deve obter informação suficiente com o menor contexto que permita decidir com
segurança.

## Camadas de contexto

**CORE bootstrap:** apenas `.chuck/AGENTS.md` e ficheiros diretamente envolvidos.

**ON-DEMAND:** INDEX, workflow, skills, roles, policies, estado, evals e integrações entram apenas depois de existir uma razão concreta. Evals nunca entram em tarefas normais.

Apenas `.chuck/AGENTS.md` é o ponto de entrada universal.

| Necessidade | Leitura mínima |
|---|---|
| Alteração localizada | ficheiros afetados, dependências diretas e teste relacionado |
| Contexto de produto/arquitetura | secção relevante de `PROJECT_CONTEXT.md` |
| Executar ou validar | secção relevante de `COMMANDS.md` |
| Continuar trabalho | `.chuck/state/TODO.md` e `.chuck/state/HANDOFF.md` |
| Evitar erro recorrente | secção relevante de `.chuck/state/LESSONS.md` |
| Escolher workflow/skill | `.chuck/INDEX.md` |
| Coordenar risco/multiárea | `.chuck/core/ORCHESTRATOR.md` |
| API/library variável | `context7-current-docs` + query mínima |
| Segurança determinística | `security-quality-gate` sem carregar outputs completos no contexto |

## Limites operacionais

- Um workflow primário por tarefa.
- Até duas skills por defeito.
- Um nível de dependências de cada vez.
- Papéis e políticas apenas quando alteram a decisão ou a validação.
- Não ler histórico, documentação, comandos ou estado sem relação com o pedido.
- Resumir contexto útil antes de abrir uma nova área extensa.

## Sinais de desperdício

Parar e reduzir escopo quando o agente:

- abre ficheiros sem hipótese ou objetivo;
- lê todas as skills/policies para uma alteração local;
- repete contexto já confirmado;
- mistura tarefas não pedidas;
- mantém ficheiros grandes no contexto depois de extrair a informação necessária.
