# Automação de MED (Pix): recusa, alertas e relatórios

Automação em Python que opera o **MED – Mecanismo Especial de Devolução do Pix** do ponto de vista de uma instituição de pagamento (PSP recebedor).

Ela trata sozinha o volume diário de notificações de infração e manda alertas, relatórios e indicadores para a equipe de Compliance. Roda 24 horas por dia em uma máquina Windows, sem intervenção, e avisa quando precisa de ajuda.

> Projeto desenvolvido por **Rodolfo Costa** (GRC / Compliance, PLD/FT e prevenção à fraude).
> Nomes de empresa, sistemas internos, clientes e pessoas foram substituídos por nomes genéricos.

---

## O problema

O PSP recebedor precisa analisar cada notificação de MED dentro do prazo regulatório. Com centenas a milhares de notificações por dia, a triagem manual:
- consome a equipe;
- atrasa os casos que realmente precisam de análise;
- deixa a operação sem visibilidade em tempo real (quantos casos chegaram, de quais clientes, com quais valores).

## A solução

Um conjunto de tarefas agendadas que usam o próprio Backoffice da instituição pelo navegador (Playwright), como um analista faria. Todas registram o que fizeram.

| Tarefa | O que faz | Frequência |
|---|---|---|
| **Recusa** | Exporta a fila, aplica as regras (status, limite de valor geral e por cliente, filtros), recusa os casos elegíveis com a justificativa padrão e **confere no Backoffice** se cada recusa foi efetivada | de hora em hora |
| **Alerta** | Avisa no WhatsApp/Teams os casos de valor alto, por cliente, sem repetir o que já foi avisado | de hora em hora |
| **Coleta** | Busca o detalhe de cada MED (pagador, recebedor, transação) para os relatórios | a cada 30 min |
| **Relatórios D-1 e parcial** | Excel com os MEDs do dia anterior / do dia, por cliente, com planilha dos casos acima de um valor de corte | diário / 3x ao dia |
| **Consolidado e resumo** | Visão por cliente e geral (recebidos, tratados, em aberto, valores) enviada aos grupos de cada cliente | várias vezes ao dia |
| **Dash** | Painel em Excel dos últimos 30 dias (KPIs, evolução, ranking de clientes) | diário |
| **Verificação** | Relatório de saúde: execuções, erros, fila, espaço em disco, segurança | 3x ao dia |
| **Monitor** | Detecta quando a automação para, tenta reiniciar a cada 5 min, avisa no WhatsApp de hora em hora e avisa quando volta; manda "tudo OK" a cada 4h | a cada 5 min |

```mermaid
flowchart LR
    A[Agendador do Windows] --> B[main.py<br/>tarefas]
    B -->|Playwright| C[Backoffice<br/>fila de MED]
    B -->|lê o código 2FA| D[Outlook Web]
    B --> E[(Bases e estado<br/>CSV / JSON)]
    E --> F[Relatórios e dash<br/>Excel]
    B -->|alertas e relatórios| G[WhatsApp Web]
    B -->|relatórios| H[Teams Web]
    I[Monitor 5 min] -->|parou / voltou / OK| G
    I -->|reinicia| B
```

## Destaques técnicos

- **Confiabilidade antes de velocidade:**
  - Toda base exportada é validada (colunas, tamanho comparado com a referência, período, clientes e status) antes de ser usada.
  - Uma base filtrada ou incompleta nunca gera relatório nem recusa.
- **Conferência pós-recusa:** depois de recusar, exporta de novo e confirma no Backoffice cada E2E tratado. Casos com falha repetida vão para tratamento manual.
- **Contingência:** se o export completo do Backoffice falhar (CSV e Excel), a automação:
  - filtra status por status, conferindo na tela e no arquivo que o filtro foi aplicado;
  - monta de novo a base completa;
  - mantém recusa, alertas e relatórios funcionando.
- **Envio sem repetição:** controle por tarefa, cliente e grupo do que já foi enviado. Um envio que falhou é refeito na rodada seguinte.
- **Cadastro de clientes:**
  - cada cliente tem destinos (grupos/contatos), limites e permissões próprios;
  - cliente novo entra sozinho com destinos padrão;
  - a inclusão automática só acrescenta linhas e é aprovada de forma restrita pela trava de segurança.
- **Operação desassistida:**
  - travas entre tarefas, para nunca haver dois robôs no mesmo navegador;
  - execução escondida;
  - limpeza automática de arquivos antigos;
  - prints de erro, mantendo só os mais recentes.

## Segurança

- **Credenciais:** ficam só no **Cofre de Credenciais do Windows** (keyring/DPAPI), nunca em arquivo, código ou log.
- **Trava de integridade:**
  - código, configuração e cadastro são assinados (HMAC) com uma chave presa à máquina e ao usuário;
  - qualquer alteração não aprovada bloqueia a automação;
  - a aprovação exige senha;
  - a automação só roda na máquina autorizada.
- **Proteção contra bloqueio de conta:** depois de falhas de login seguidas, o login automático é suspenso e o responsável é avisado, em vez de insistir e travar o usuário.
- **Dados pessoais:** CPF é mascarado nos logs e nunca vai para o WhatsApp.
- **Contas:** suporte a conta de serviço; uma opção desloga só as ferramentas Microsoft para trocar de conta sem mexer no resto.

## Tecnologias

Python 3 · Playwright (Edge/Chromium) · pandas · openpyxl · keyring / Windows DPAPI · Agendador de Tarefas do Windows · WhatsApp Web · Microsoft Teams / Outlook Web

## Estrutura

```
main.py                 tarefas, regras, exports, relatórios, envios, monitor
seguranca.py            trava de integridade (assinatura HMAC, licença da máquina, aprovação)
dash_meds.py            painel de indicadores em Excel
med_recusa.js           rotina executada na página para recusar em lote
med_detalhes.js         coleta de detalhes de cada MED
configurar.bat          menu de configuração, testes e manutenção
testar.bat              testes com o navegador visível
agendar.bat             cria as tarefas no Agendador do Windows
executar_*.bat          uma entrada por tarefa agendada
config.exemplo.ini      modelo de configuração (copiado para config.ini na instalação)
docs/MANUAL.md          manual de operação completo
```

## Como usar (resumo)

1. `instalar.bat`: cria o ambiente Python e instala as dependências.
2. `configurar.bat`:
   - **30** autoriza a máquina;
   - **1** salva as credenciais;
   - **2/6/7** faz o login no Outlook, WhatsApp e Teams;
   - **31** aprova a configuração.
3. `agendar.bat`: cria as tarefas agendadas.
4. `testar.bat`: confere tudo com o navegador na tela.

Os detalhes estão em [docs/MANUAL.md](docs/MANUAL.md).

## Versão

**v1.0.0**: primeira versão publicada. Veja o [CHANGELOG](CHANGELOG.md).

---

© Rodolfo Costa. Código publicado para fins de portfólio. Todos os direitos reservados.
