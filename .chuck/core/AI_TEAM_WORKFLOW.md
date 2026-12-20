# Workflow da equipa IA sénior

Este sistema permite que qualquer agente trabalhe como uma equipa sénior sem
depender de uma ferramenta específica.

## Fluxo

1. Ler `.chuck/AGENTS.md`.
2. Localizar os ficheiros diretamente relacionados com o pedido.
3. Consultar `.chuck/INDEX.md` apenas se a tarefa exigir workflow ou skill.
4. Usar `.chuck/core/ORCHESTRATOR.md` apenas em trabalho multiárea ou de risco.
5. Escolher perfil de modelo por `.chuck/core/MODEL_ROUTING.md` apenas se a plataforma expuser essa escolha.
6. Executar em passos pequenos, validar e rever o diff.
7. Atualizar estado e documentação proporcionalmente à alteração.

## Prompt universal

```text
Lê .chuck/AGENTS.md e segue o carregamento seletivo. Tarefa: <pedido>.
```

## Continuação

```text
Lê .chuck/AGENTS.md e continua a tarefa registada em
.chuck/state/TODO.md e .chuck/state/HANDOFF.md.
```
