# Contexto do projeto

## Identidade

- Produto: WELLS AI Toolkit.
- Versão do runtime: 1.3.0.
- Responsável: Emanuel Ferreira (@emanuwells).
- Objetivo: fornecer um runtime universal, seguro, extensível e token-friendly para agentes de programação.

## Requisitos invariantes

- Toda a configuração versionada de IA vive em `.agents/`.
- Não criar `AGENTS.md`, `CLAUDE.md`, `GEMINI.md`, `.claude/`, `.cursor/`, `.codex/` ou `.gemini/` na raiz.
- Prompt universal: `Lê .agents/AGENTS.md e <tarefa>.`.
- Por defeito: um workflow e até duas skills por fase.
- Skills, plugins e integrações externas não são carregados/instalados em massa; o hook built-in `safe-output-hygiene` é a única exceção executável, porque é local, determinístico e sem LLM; corre após alterações e no Stop.
- Segurança e evidência prevalecem sobre economia de tokens.
- Migrações preservam configurações externas e estado local.

## Arquitetura

- `.agents/AGENTS.md`: contrato e routing inicial.
- `.agents/INDEX.md`: seleção rápida de workflow/skills.
- `.agents/skills/`: capacidades modulares.
- `.agents/workflows/`: processos por tipo de tarefa.
- `.agents/knowledge/`: conhecimento durável com fontes, hashes e grafo.
- `.agents/integrations/`: catálogo fixado e planos opcionais.
- `.agents/adapters/claude/`: plugin pessoal e atalhos Claude Code.
- `.agents/extensions/`: hooks/plugins locais; personalizados desativados por defeito e higiene safe built-in ativa.
- `.agents/evals/`: benchmark opcional de agentes/modelos, nunca carregado em trabalho normal.
- `.agents/tools/`: CLI, validadores, Headroom, finalizer/higiene, security gate, Context7 doctor, Playwright doctor e handoff.

## Estado da release

- 59 skills, 12 workflows, 11 papéis e 21 políticas.
- Suite autónoma com testes de runtime, higiene, hooks, integrações, grafo e segurança.
- Plugin Claude preparado como marketplace local de utilizador.
- Grafo idempotente, com staleness e cobertura.
- Stack frontend roteada por direção → implementação → browser verification → auditoria.
- Contexto CORE/ON-DEMAND e model routing `free/economical/premium` são universais.
- 10 evals provider-agnostic permitem comparar modelos sem alterar o runtime.
- Novas capacidades on-demand: Context7 docs, reliability de data pipelines, security gate determinístico e incident diagnostics.
- Higiene safe de outputs é always-on sem chamadas a LLM; operações de proveniência/metadata continuam explícitas.
- GitHub automation stack-aware gera CI/Dependabot em dry-run por defeito, audita supply-chain e preserva workflows externos como candidatos.
