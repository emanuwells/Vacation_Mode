# MCP

Documentação e exemplos seguros para Model Context Protocol. O projeto continua
independente de MCP, IDE e fornecedor.

```text
.chuck/mcp/
├── README.md
├── MCP_POLICY.md
├── mcp.example.json
├── servers/
│   ├── core.md
│   ├── development.md
│   ├── databases.md
│   └── browser-automation.md
└── templates/
    ├── stdio-server.template.json
    └── env.template.json
```

## Utilização

1. Ler `.chuck/AGENTS.md`.
2. Consultar `.chuck/mcp/MCP_POLICY.md` apenas quando um MCP trouxer valor real.
3. Confirmar na própria ferramenta se existe configuração disponível.
4. Usar permissões e escopo mínimos.
5. Não copiar configurações privadas para o repositório.

O exemplo não ativa servidores. O catálogo canónico está em `.chuck/integrations/registry.json`; usa `integrations status --project .` para distinguir deteção, teste e operação. Usa `templates/stdio-server.template.json` apenas como forma de configuração, com executável local verificado, escopo mínimo e versão fixa. Prefere Git, rg, ferramentas nativas e CLI. Os exemplos são neutros e devem ser adaptados fora do Git. Segredos reais nunca
podem ser colocados em `.chuck/mcp/`.

## Integrações on-demand

As receitas atuais estão em `.chuck/integrations/recipes/`: Context7, GitHub MCP read-only, Docker MCP Toolkit e Sentry MCP. Nenhuma é ativada automaticamente pelo projeto.
