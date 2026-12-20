# Ferramentas Windows

- `CHUCK_Configurar_Agentes.cmd`: instala opcionalmente o plugin pessoal Claude Code e regras globais adicionais.
- `CHUCK_Adotar_Projeto.cmd`: seleciona e migra um projeto existente.
- `CHUCK_Aplicar_A_Projeto.cmd`: migração segura através de caminho colado.
- `CHUCK_Atualizar_Projeto.cmd`: sincroniza a biblioteca sem substituir estado local.
- `CHUCK_Auditar_Projeto.cmd`: valida estrutura, versões, skills e orçamento de contexto.

Os assistentes mostram primeiro uma simulação e pedem confirmação antes de escrever.
Nenhum deles é obrigatório: todos chamam o mesmo CLI Node.js documentado em `COMMANDS.md`.

## CHUCK_Configurar_Integracoes.cmd

Gera planos de instalação por perfil sem executar instaladores externos.

## CHUCK_Conhecimento.cmd

Regenera e valida o knowledge graph do projeto.
