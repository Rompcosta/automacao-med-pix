# Changelog

## v1.0.0 — 30/11/2026
Primeira versão publicada, depois de várias versões internas em produção.

- **Recusa automática:**
  - regras por status, limite geral e por cliente, e filtros de clientes;
  - recusa em lote e conferência no Backoffice depois de recusar;
  - controle de E2E que falham várias vezes.
- **Alertas:** casos de valor alto, por cliente, no WhatsApp e no Teams, sem repetição.
- **Relatórios:** D-1, parcial, consolidado por cliente, resumo geral e dash de 30 dias em Excel.
- **Coleta de detalhes** de cada MED para os relatórios.
- **Exportação:**
  - validação da base exportada (nunca usa base filtrada ou incompleta);
  - CSV com fallback para Excel;
  - contingência por status quando o export completo falha.
- **Monitor a cada 5 min:**
  - aviso de parada (de hora em hora) e de retorno;
  - tentativa de reinício;
  - status "tudo OK" a cada 4h.
- **Verificação de saúde** 3x ao dia, com os problemas agrupados por causa.
- **Cadastro de clientes:** destinos e limites por cliente; inclusão automática de clientes novos com aprovação restrita.
- **Segurança:**
  - credenciais no Cofre do Windows;
  - trava de integridade com assinatura HMAC e licença da máquina;
  - proteção contra bloqueio de conta;
  - suporte a conta de serviço;
  - opção para deslogar as ferramentas Microsoft.
- **Operação:**
  - travas entre tarefas;
  - execução escondida;
  - limpeza automática;
  - testes com navegador visível (`testar.bat`).
