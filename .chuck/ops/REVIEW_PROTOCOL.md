# Chuck — Protocolo de revisão independente

## Objetivo e consentimento

Distinguir claramente uma revisão interna Claude de uma revisão **real** por Codex.
`review plan` é gratuito, local e não envia dados. `review run` sem `--execute`
continua a ser simulação. `--execute` autoriza explicitamente o envio de código
local ao fornecedor externo Codex; obter essa autorização do utilizador antes de
invocar. A expressão explícita do utilizador «usa Codex», «revê com Codex» ou equivalente, no pedido atual, constitui autorização para a revisão pretendida; não pedir uma segunda confirmação. Sem esse pedido/consentimento, não invocar. Nunca ultrapassar bloqueios de ficheiros sensíveis ou regras organizacionais.

## Contrato técnico

```bash
node .chuck/tools/chuck-toolkit.mjs review doctor --project .
node .chuck/tools/chuck-toolkit.mjs review plan --project .
node .chuck/tools/chuck-toolkit.mjs review run --project . --execute --required
# opcional, apenas se o modelo predefinido falhar ou houver preferência explícita:
node .chuck/tools/chuck-toolkit.mjs review run --project . --execute --required --model <modelo-suportado>
```

O processo usa `codex exec --sandbox read-only --output-schema ... --output-last-message ...`
com input por stdin, schema JSON temporário e sem `--full-auto`/bypass. Não cria
MCP persistente nem modifica o working tree. Requer Codex CLI instalado,
autenticado e acesso à rede. Não exige configuração de token no Chuck.

Codex recebe instruções para rever o estado **não commitado** (staged,
unstaged e untracked). `--base <ref>` inclui também commits da branch desde
`<ref>...HEAD`. É uma segunda opinião, não uma prova matemática
nem substituição de testes, lint, análise estática ou aprovação humana.
O CLI pode ler mais contexto do repositório do que os nomes de ficheiros apresentados:
usa apenas projetos aprovados para processamento num serviço externo.

## Classificação e critérios

- Trivial/documentação: testes locais e diff; revisor opcional.
- Médio: revisão externa recomendada, mediante autorização.
- Alto (auth, migração, segurança, infraestrutura): revisão externa exigida pelo
  gate de tarefa quando autorizada; se indisponível, bloquear **declaração de revisão completa**.
- Crítico/produção: revisão externa + análise de segurança + confirmação humana.

Os critérios não criam consentimento automático. O avaliador é heurístico e pode
classificar mal. O autor humano pode elevar o risco.

O resultado usa `summary`, `findings` (severity, file, line, message,
recommendation), `limitations`. Confirma cada finding por evidência; corrige e
executa testes. Máximo duas rondas automáticas. A saída comunica o veredito
diretamente ao agente por stdout (sem ficheiros permanentes com código sensível).

Códigos de saída: `0` sem findings bloqueantes numa revisão efetivamente executada
(ou simulação não obrigatória), `2` gate obrigatório não executado, bloqueio
de privacidade ou erro, `3` findings críticos/altos numa revisão efetivamente executada, mesmo sem `--required`. O modo sem `--required` continua a
reportar findings graves em JSON e **não significa aprovação**.

## Privacidade e proteção

O preflight recusa nomes sensíveis (.env, chaves, credentials, secrets), assinaturas
comuns de segredos em ficheiros alterados e diffs (incluindo linhas removidas).
As verificações são heurísticas, **não** demonstram ausência de segredos. Não
lê todos os ficheiros ignorados por Git e o Codex pode consultar outros ficheiros
do projeto. O subprocesso não recebe variáveis de outros fornecedores, e o
Chuck confirma que os ficheiros alterados não mudaram durante a revisão; a
sandbox real depende também da CLI e do SO. Confirma a classificação de dados,
confidencialidade e acesso do fornecedor antes de `--execute`.

O estado é `not-reviewed`, `blocked`, `reviewed` ou `findings-blocking`. Revisão
sem problemas encontrados **não** substitui os testes, as análises locais nem a
aprovação humana. Sem Codex autenticado, o `doctor` não prova E2E; esta
integração é opcional e não certificada no ambiente de construção.

Para revisão offline, usa análise estática e revisor humano autorizado; não
rotules esses processos como `Codex`. Não usas dependência de `codex mcp-server`.

## Execução automática do `/chuck`

Quando a tarefa mencionar Codex: implementar → testar → `review plan` → `review run --execute --required` → verificar findings → corrigir se sustentados → repetir testes e, no máximo, mais uma revisão. O `--execute` **não** corre em modo de simulação. O pedido de Codex autoriza o envio dos ficheiros desse projeto para a revisão pretendida, mas não permite contornar restrições de confidencialidade.

O mecanismo atual usa **Codex CLI**, autenticado pelo próprio `codex login`; um servidor MCP não é necessário para automatizar a execução a partir da skill Claude. A integração `codex mcp-server` foi removida da CLI recente (setembro de 2026); se o comando `codex exec` falhar, mudar para esse MCP não corrige o problema. `--model` permite escolher um modelo suportado sem modificar o `config.toml`; nunca tentar uma lista de modelos às cegas. Não declarar êxito sem revisão executada.
