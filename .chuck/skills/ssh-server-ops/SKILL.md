---
name: ssh-server-ops
description: Executa operações SSH, Git e administração remota com segurança, confirmação e rollback. Usar em servidores reais; não ativar para desenvolvimento local.
---

# Operações SSH e servidor

1. Confirmar host, ambiente e objetivo antes de executar.
2. Recolher estado read-only primeiro: serviços, disco, memória, logs e Git.
3. Criar backup ou ponto de rollback antes de alterações.
4. Executar um comando por vez e validar resultado.
5. Evitar alterações manuais não documentadas em produção.
6. Registar comandos relevantes sem segredos.

Reboots, deletes, firewall, permissões, deploy e base de dados exigem confirmação explícita.

## Diagnóstico portátil

- Linux: `systemctl --failed`, `systemctl status <unit> --no-pager`, `systemctl list-timers`, `journalctl -u <unit> --since ... -n 100 --no-pager`; Windows: `Get-Service`, `Get-ScheduledTask`, `Get-WinEvent -FilterHashtable ... -MaxEvents 100`.
- CPU/memória/processos: `uptime`, `free`, `ps` limitado; PowerShell `Get-Process` e `Get-CimInstance Win32_OperatingSystem`.
- Disco/retenção: `df -h` e `du` dirigido; Windows `Get-Volume` e tamanhos de diretórios específicos. Distinguir capacidade, crescimento, inodes, ficheiros abertos e backups protegidos.
- Rede/DNS/TLS: `ss`, `getent hosts`, `openssl s_client` com timeout e SNI; Windows `Get-NetTCPConnection`, `Resolve-DnsName`, `Test-NetConnection`. Verificar Nginx/Docker apenas se usados; comparar configuração efetiva, unit/drop-in e origem sem expor segredos.
- Relatório compacto: máquina e hora, sintomas, erros relevantes, recursos, hipótese, verificações realizadas, ação proposta e reversão. Executar alterações apenas segundo autorização do operador.
