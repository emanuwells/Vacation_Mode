---
name: powerquery-powerbi
description: Trabalha com Power Query M, DAX, modelação Power BI e qualidade de dados. Usar em queries, medidas, relações ou preparação de dados para BI.
---

# Power Query e Power BI

## Power Query

- Preservar query folding quando a fonte o suporta.
- Tipar colunas explicitamente após estabilizar nomes.
- Evitar expansão prematura e passos repetidos sobre a mesma fonte.
- Separar staging, dimensões, factos e parâmetros reutilizáveis.
- Tratar nulls, chaves, duplicados e erros de conversão de forma explícita.

## Modelo/DAX

- Preferir star schema, relações 1:* e direção simples.
- Usar medidas para cálculos dependentes do contexto de filtro.
- Distinguir row context, filter context e transição de contexto.
- Evitar relações many-to-many e colunas calculadas sem necessidade.

Validar totais, granularidade, cardinalidade e casos sem correspondência antes de concluir.

## Projetos e serviço

- PBIP: verificar referências relativas, separação relatório/modelo, PBIR e TMDL; excluir caches, credenciais e dados reais da distribuição genérica.
- TMDL: validar tipos, relacionamentos ativos, cardinalidade, medidas, filtros, nomes e referências; comparar totais e contexto de filtro com fixture conhecida.
- Incremental refresh: parâmetros RangeStart/RangeEnd do mesmo tipo, intervalos sem sobreposição, folding, partições e política de refresh.
- REST: confirmar API, workspace, identidade e escopo; paginar e limitar. Apenas leitura sem autorização para publicar ou alterar refresh.
- Desktop/mobile: preservar identidade visual, validar cortes, contraste, navegação, drillthrough, tooltips, estados sem dados e filtros sincronizados.
- Testar no motor/Power BI Desktop e Service quando autorizado e disponível. Uma inspeção textual PBIP/PBIR/TMDL não prova cálculo nem publicação; registar lacunas.
