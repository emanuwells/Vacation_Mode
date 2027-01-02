# SkillSpector (NVIDIA)

Scanner estático de skills, plugins e servidores MCP. Apache-2.0. Versão revista: 2.14.0 (commit `507556b`).
Não é instalado pelo Chuck: pede autorização antes.

## Instalação num ambiente próprio

```text
python -m venv <pasta>
<pasta>/Scripts/python -m pip install skillspector==2.14.0    # Linux: <pasta>/bin/python
```

Requer Python 3.12 ou 3.13. O executável fica em `<pasta>/Scripts/skillspector` (Linux: `bin/`).

## Utilização

Ver a skill `skill-inspector`. Sempre `--no-llm`.

## Rede e dados

- Com modelo (sem `--no-llm`), o conteúdo dos ficheiros segue para o fornecedor configurado: não usar.
- Os nomes e versões das dependências vão ao OSV.dev, mesmo sem modelo. `SKILLSPECTOR_OSV_DB_PATH` usa uma cópia local.
- `--inspect-dependencies` descarrega pacotes: não usar.

## Remover

Apaga a pasta do ambiente.
