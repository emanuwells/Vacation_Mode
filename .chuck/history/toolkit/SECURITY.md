# Segurança

## Reporte

Não publiques segredos ou vulnerabilidades exploráveis em issues públicas. Regista o mínimo necessário e usa um canal privado do owner Emanuel Ferreira (`@emanuwells`).

## Modelo de confiança

- `.agents/` é código e instrução versionada; alterações devem ser revistas.
- Skills e plugins externos não são instalados automaticamente; Context7 e scanners de segurança são sempre opcionais.
- Integrações de risco elevado exigem `--accept-risk` e teste isolado.
- Claude Code recebe hooks através de marketplace pessoal, não por ficheiros escondidos no projeto.

## Proteções

O guard Claude bloqueia ou pede confirmação para:

- `.env`, chaves, certificados, credenciais, SSH e ficheiros equivalentes;
- `git reset --hard`, `git clean`, force push e descarte amplo do working tree;
- remoção recursiva/forçada em Windows e Unix;
- formatação de discos e comandos de shutdown;
- `DROP DATABASE`, `DROP SCHEMA ... CASCADE`, `DROP TABLE`, `TRUNCATE`, `DELETE`, `UPDATE` sem `WHERE`, `MERGE` e `DROP COLUMN`;
- Terraform, kubectl, Docker prune, publicação npm e criação de releases.

Estas proteções reduzem risco, mas não substituem permissões do sistema operativo, backups, revisão humana e princípio de menor privilégio. O `security-gate.mjs` pode usar Gitleaks, Trivy e Semgrep quando instalados; ausência de scanner significa cobertura incompleta.

## GitHub Actions

- Workflows WELLS usam `permissions` mínimas, checkout sem credenciais persistentes e timeout finito.
- Actions externas geradas pelo Toolkit são fixadas a commit SHA completo; Dependabot acompanha atualizações.
- `pull_request_target`, `permissions: write-all`, force push e herança indiscriminada de segredos são sinalizados ou evitados.
- Dependency Review é opt-in porque a disponibilidade depende da visibilidade/plano do repositório.
- CodeQL Default setup, secret scanning/push protection e rulesets devem ser ativados nas definições GitHub quando aplicáveis.
- Sincronização com Organizations não usa credenciais nem workflows WELLS: quando necessária, usar fork nativo do GitHub e `Sync fork` manual.

## Hooks

- hooks personalizados começam desativados; `safe-output-hygiene` é built-in ativo e limitado a transformação textual conservadora sem LLM;
- handlers têm de ficar dentro da própria pasta;
- não usam shell pelo dispatcher;
- têm timeout máximo;
- todos são agregados por prioridade;
- `deny` prevalece sobre `ask` e `allow`;
- `failureMode: block` deve ser reservado a garantias críticas e testadas.

## Integrações externas

O registo fixa versão/referência, data de verificação, licença e política de atualização. `@latest` não deve ser executado automaticamente em skills, hooks ou probes de carregamento.

OmniRoute, Headroom proxy e claude-mem são experimentais. Faz backup do perfil, revê processos locais, dados capturados, endpoints, autenticação e rollback antes da ativação.

## Higiene de outputs

O modo automático não remove C2PA, content credentials, metadata de autoria/proveniência ou marcas visuais. A transformação automática limita-se ao conjunto de caracteres invisíveis definido em `.agents/policies/OUTPUT_HYGIENE_POLICY.md`; qualquer operação adicional exige contexto explícito e conteúdo próprio/autorizado.
