---
name: chuck
description: Executa uma tarefa através do runtime Chuck do projeto.
disable-model-invocation: true
argument-hint: "<tarefa>"
---

Na raiz do projeto, lê `.chuck/AGENTS.md` como contrato canónico e executa a tarefa abaixo. Se não existir, indica que é necessário migrar o projeto.
Segue o routing progressivo definido nesse ficheiro: não carregues antecipadamente
`INDEX.md`, todas as skills, workflows, políticas ou o repositório inteiro.

**Quando `$ARGUMENTS` pedir explicitamente uma revisão Codex e o implementador não for Codex, a revisão é uma etapa obrigatória.**
- Se a tarefa for apenas revisão, executa-a logo. Caso contrário, implementa, executa os testes relevantes e faz a revisão antes da resposta final.
- Lê `<runtime>/ops/REVIEW_PROTOCOL.md` nesta situação. Na raiz Git do projeto, verifica `review plan --project .`, depois chama `review run --project . --execute --required` (acrescenta `--base <ref>` se o pedido incluir commits já feitos).
- O pedido explícito de usar Codex é a autorização para esta revisão externa neste projeto. Nunca o uses em ficheiros sensíveis bloqueados pelo preflight; não peças novamente consentimento para a mesma operação já autorizada.
- Lê o JSON devolvido: gravidade `critical` ou `high` bloqueia a conclusão; valida findings no código, corrige os verdadeiros problemas e repete os testes e a revisão, no máximo duas rondas.
- Se não houver alterações para rever, usa uma referência Git explicitamente conhecida; não inventes um `--base`. Se Codex falhar, comunica o erro/limitação e não substituas por revisão Claude rotulada como Codex.
- Não executes revisão em cada edição; apenas no final ou depois de correções significativas. Não chames simultaneamente CLI e MCP para rever o mesmo diff.

Sem pedido explícito de Codex, segue o routing automático e o orçamento de colaboração pré-autorizado do operador. Reutiliza o coordenador e o trabalho válido do agente atual. Não carregues o protocolo em tarefas triviais.

Tarefa: $ARGUMENTS
