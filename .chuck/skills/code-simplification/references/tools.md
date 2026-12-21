# Ferramentas de simplificação

Usa a versão definida pelo projeto ou uma versão fixa registada no catálogo. Instala apenas num ambiente isolado quando necessário; nenhuma ferramenta é requisito do runtime.

| Ferramenta | Aplicação | Comando de leitura / evidência |
|---|---|---|
| UI local | Candidatos de zoom e foco | `simplify scan --tool ui --project . --path frontend` |
| Knip | JS/TS: dependências, exports e ficheiros | `knip --reporter json`; configurar entrypoints/workspaces/plugins antes de avaliar |
| Ruff | Python: imports/variáveis | `python -m ruff check --select F401,F841 --output-format json --no-cache .` |
| Vulture | Python: candidatos mortos | `python -m vulture . --min-confidence 80`; distinguir callbacks e uso dinâmico |
| Radon | Complexidade Python | `radon cc -j .`; analisar caminhos úteis, não apenas score |
| jscpd | Duplicação | `jscpd --reporters json` em fontes selecionadas; excluir gerados e fixtures |
| PHPStan | PHP: tipos e erros estáticos | `vendor/bin/phpstan analyse --error-format=json` |
| Clippy | Rust | `cargo clippy --message-format=json` com toolchain do projeto |
| ShellCheck | Shell | `shellcheck --format=json1 ficheiro.sh` |
| PSScriptAnalyzer | PowerShell | `Invoke-ScriptAnalyzer -Path ficheiro.ps1`; selecionar RuleName, ScriptPath e Line |

Use ficheiro, linha (quando disponível), categoria, evidência e recomendação. Não imprime conteúdo completo de ficheiros nem aplica correções automáticas. Valida fixtures positivas e referências dinâmicas antes de confiar em remoções.

Referências oficiais: https://knip.dev/ • https://docs.astral.sh/ruff/ • https://github.com/jendrikseipp/vulture • https://radon.readthedocs.io/ • https://github.com/kucherenko/jscpd • https://phpstan.org/ • https://doc.rust-lang.org/clippy/ • https://www.shellcheck.net/ • https://learn.microsoft.com/powershell/utility-modules/psscriptanalyzer/overview
