# Matriz de continuidade

Fonte única das obrigações de estado por tipo de trabalho. `AGENT_COMPLIANCE.md`, `DEFINITION_OF_DONE.md`,
`HANDOFF_POLICY.md` e `workflows/GOAL_SEEKING_LOOP.md` remetem para esta tabela. Se divergirem, vale esta.

| Tipo de trabalho | `TODO.md` | `HANDOFF.md` | `EVIDENCE.md` | `LESSONS.md` e `DECISIONS.md` |
| --- | --- | --- | --- | --- |
| Consulta | Não | Não | Não. A resposta indica a fonte, a hora da observação e as lacunas. | Só com aprendizagem reutilizável ou decisão permanente. |
| Alteração trivial | Não | Só se ficar inacabada. | Não. A resposta indica o diff revisto, o impacto documental e o teste proporcional. | Idem. |
| Alteração não trivial | Sim | Quando houver continuidade, bloqueio ou trabalho inacabado. | Sim: resultados por critério e validações reais. | Idem. |
| Release, segurança e produção | Sim | Sim, com o estado da revisão independente. | Sim: validação obrigatória, revisão independente, autorização, proveniência e estado da intervenção. | Idem. |

Uma tarefa inacabada ou bloqueada atualiza sempre `HANDOFF.md`, seja qual for o tipo. Em caso de dúvida entre dois
tipos, aplicar o mais exigente.
