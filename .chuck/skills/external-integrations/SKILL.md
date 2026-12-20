---
name: external-integrations
description: Planeia, instala e audita integrações externas Chuck de forma proporcional ao risco, sem ativar automaticamente routing, memória ou serviços persistentes.
---

# External Integrations

1. Ler `.chuck/integrations/registry.json` e selecionar apenas a integração pedida.
2. Executar `integrations plan` antes de instalar.
3. Exigir confirmação adicional para `experimental`.
4. Verificar binários, versões, ficheiros modificados e possibilidade de rollback.
5. Não ativar simultaneamente routers ou memórias automáticas sobrepostos.
6. Registar decisão durável no grafo apenas quando a integração passar a fazer parte da arquitetura.

7. Agent Reach: apenas pesquisa externa não coberta pelas fontes atuais; consultar recipe sob pedido.
8. Claude Code Setup: apenas recomendar automações na configuração/auditoria; não instalar sugestões sem avaliação e autorização.
9. REA: apenas para analisar comportamento de app/site de referência; usar `rea route` se houver dúvida e consultar recipe. Para visual simples, preferir `image-to-code`.
