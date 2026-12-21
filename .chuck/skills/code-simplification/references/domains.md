# Critérios por domínio

## Código e testes

- Reutiliza a implementação existente e resolve redundância no ponto comum. Remove abstrações especulativas, wrappers sem benefício e dependências dispensáveis com prova de uso.
- Confirma entrypoints, chamadas dinâmicas, builds, scripts, serviços e contratos antes de remover código. Candidatos de scanners exigem confirmação.
- Preserva regressões e comportamento observável. Elimina testes duplicados apenas quando a cobertura efetiva subsiste. Testes que apenas confirmam mocks ou detalhes incidentais devem validar o resultado relevante.

## Documentação e escrita

- Aplica WRITING_QUALITY.md. Corta repetição, cerimónia, rótulos vagos e texto genérico. Preserva factos, instruções, termos e comandos.
- Uma fonte canónica para cada regra; documentos derivados apontam para ela. Evita repetir a mesma regra em skills e workflows.

## Frontend, UX e acessibilidade

- Começa pelo DESIGN.md e pela tarefa real do utilizador. Preserva a identidade visual; reduz elementos decorativos e copy redundante quando o pedido permitir.
- Confirma navegação por teclado, foco visível, zoom, contraste, estados de erro/carregamento e semântica. Verifica ecrãs reais quando possível; um scanner estático identifica candidatos, não prova UX nem desempenho.
- Usa Impeccable UI e as competências de frontend aplicáveis para um passe focado; compara comportamento e apresentação em desktop e mobile.

## Dados e infraestrutura

- Diagnostica queries e índices com planos e métricas reais. Verifica consumidores, constraints, retenção e recuperação antes de remover tabelas ou índices. Alterações persistentes obedecem ao runbook.
- Inventaria serviços, dependências e configurações efetivamente utilizados. Mede recursos e confirma referências antes de propor limpeza; mantém rollback e autorizações de produção.

## Agentes

- Consulta primeiro conhecimento atual relevante. Seleciona skills e ferramentas por fase. Reutiliza resultados válidos no mesmo digest e ambiente.
- Resume evidências e logs, seleciona um agente quando suficiente, e usa colaboração dentro do orçamento pré-autorizado quando a complexidade o justificar. Não inventes números de poupança.
