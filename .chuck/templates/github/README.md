# Templates GitHub Chuck

Estes templates são usados pelo comando `node .chuck/tools/chuck-toolkit.mjs github` e não devem ser copiados cegamente.

- `dependency-review.yml`: opt-in; disponível em repos públicos e em privados com GitHub Code Security/Advanced Security aplicável.
- `release-check.yml`: opt-in; valida a tag contra `VERSION`, mas não publica artefactos.

O `dependabot.yml` é gerado dinamicamente porque depende do conteúdo real do projeto. O baseline `chuck-runtime.yml` e o CI da stack só se geram com `--actions`.

O gerador devolve também `recommendedRulesetChecks` para facilitar a configuração de rulesets sem assumir que a API/organização está disponível no ambiente local.

Para cópia numa Organization: usar fork nativo + `Sync fork` manual. O Toolkit não cria mirror nem requer tokens para sincronização entre repositórios.
