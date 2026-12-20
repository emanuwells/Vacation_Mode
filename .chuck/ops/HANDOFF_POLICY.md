# Política de handoff

O estado operacional atual vive em `.chuck/state/HANDOFF.md`.

Quando atualizar o handoff está na [matriz de continuidade](CONTINUITY_MATRIX.md). Em resumo, atualizar quando:

- a tarefa fica incompleta;
- outro agente ou sessão deverá continuar;
- existem decisões, riscos, comandos ou validações que não podem ser perdidos;
- o trabalho é suficientemente complexo para exigir continuidade explícita;
- o trabalho é de release, segurança ou produção.

O handoff deve declarar explicitamente o estado da revisão independente (executada, não executada e motivo), quando aplicável.

O handoff deve ser curto e factual: objetivo, estado, ficheiros relevantes,
validações reais, bloqueios e próximo passo exato. Não copiar histórico extenso,
documentação ou todo o diff.
