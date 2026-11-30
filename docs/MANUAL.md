# Automação de recusa de MED – Backoffice Empresa

Faz sozinha, a cada 30 min: login (e-mail + senha + código 2FA do Outlook) → MED > PSP Recebedor →
Exportar como CSV → filtra Estado **Recebida / Em Análise** → roda o script de recusa com esses End-to-end IDs.

## Instalação (uma vez)
1. Python 3.11+ instalado (marcar "Add to PATH").
2. Descompacte a pasta em um lugar fixo, ex.: `C:\Automacoes\med_auto`.
3. `instalar.bat`
4. `configurar.bat`:
   - **1** salva e-mail/senha no Gerenciador de Credenciais do Windows (nada fica no código);
   - **2** abre o Outlook Web no navegador do robô → faça login e marque "Manter conectado";
   - **3** testa a leitura do código na pasta *autent*;
   - **4** testa o login completo no Backoffice;
   - **5** roda uma vez em SIMULAÇÃO.
5. Conferiu a simulação (`auditoria\` e `logs\`)? Mude `dry_run = false` no `config.ini`.
6. `agendar.bat` → cria a tarefa **Empresa_MED_Recusa** a cada 30 min.

## Onde ficam as coisas
| Pasta | Conteúdo |
|---|---|
| `config.ini` | limite (R$ 10.000), status, dry_run, justificativa, trava por execução |
| `downloads\` | CSV exportado + planilha tratada (`med_tratado_*.xlsx`) |
| `auditoria\` | `auditoria_AAAAMM.csv` – cada E2E e o resultado (RECUSADO, PULADO_VALOR…) |
| `scripts_gerados\` | o script pronto para colar no console (F12), se precisar rodar à mão |
| `logs\` | log do dia |
| `screenshots\` | print da tela quando dá erro |
| `estado\` | histórico de recusados (não tenta de novo) e trava de execução simultânea |

## Parar
- Na hora: crie um arquivo **PARAR.txt** na pasta (o robô para no próximo MED e não roda mais até você apagar).
- Pausar o agendamento: `schtasks /Change /TN "Empresa_MED_Recusa" /DISABLE`

## Requisitos para rodar sozinho
- PC ligado e você logado no Windows (tela bloqueada não tem problema).
- A sessão do Outlook Web no perfil do robô precisa continuar válida; se expirar, o log avisa → `configurar.bat` opção 2.

## Itens para validar na homologação (seletores que não vi no HTML real)
- Pasta *autent* no menu do Outlook Web e leitura do corpo do e-mail (opção 3).
- Caixas do código 2FA e botão "Verificar Código" (opção 4).
- Botão Exportar / "Exportar como CSV".

## Formato do CSV (confirmado em 18/11/2026)
Separador vírgula, UTF-8, valores entre aspas ("R$ 3.231,00"). Colunas: Identificador, End-to-end ID, Cliente, Tipo,
**Status**, Prazo/SLA, Requerido, Bloqueado, Abertura. O export traz o histórico inteiro (todas as páginas).
Status vistos: Recebida, Fechada/Rejeitada, CLOSED_CANCELLED. Se aparecer um status desconhecido, o log avisa.

## Rotinas extras (19/11/2026)
Rodam dentro da mesma execução de 30 em 30 minutos, usando o mesmo CSV exportado:

| Rotina | Quando | O que faz |
|---|---|---|
| Alerta WhatsApp | a cada `intervalo_min` (60) | manda no grupo os MEDs **novos** com Requerido >= `valor_alerta`, nos status configurados. Não repete caso já enviado (`estado\whatsapp_enviados.csv`). |
| Dash | 1x por dia, primeira extração a partir das 06:00 | copia o CSV para `MED\Bases`, roda o `dash_meds.py` (período do config, guia "Acima de R$ ...") e salva em `MED\Dash_MEDs`. |
| Teams | logo depois do dash | manda o Excel para a gestora com a mensagem do dia (ontem x anteontem e total da base). Se falhar, tenta de novo nas próximas rodadas até `hora_limite`. |

Configuração: seções `[alertas]`, `[whatsapp]`, `[dash]` e `[teams]` do `config.ini`.

Primeira vez:
1. `atualizar_bibliotecas.bat` (o dash precisa de numpy e pillow).
2. `configurar.bat` → **6** (QR Code do WhatsApp) e **7** (login no Teams).
3. Preencha `grupo` em `[whatsapp]` e `destinatario_email` em `[teams]`.
4. `configurar.bat` → **8** (teste WhatsApp) e **9** (teste Teams, vai para você).
5. Deu certo? `ativo = true` em `[whatsapp]` e `[teams]`.
6. Opção **10** gera o dash e manda para a gestora na hora; opção **11** manda o alerta na hora.

O `dash_meds.py` desta pasta é o seu script com a guia nova (`--valor-alerta`). Continua rodando à mão como antes.

## Relatório D-1 e parciais (detalhes de cada MED)
- A cada rodada o robô abre no Backoffice até `max_meds_por_rodada` MEDs de ontem e de hoje que ainda não foram lidos e guarda em `estado\detalhes_med.jsonl` (data/hora do MED Analyzer, requerido, bloqueado, origem: nome/CPF/instituição, destino: nome/CPF/instituição).
- **08:00**: relatório de D-1 fechado. **13:00 e 18:00**: parcial de hoje até a hora do envio (horários em `[relatorio_d1] horarios`).
- Planilha (vai no Teams): Resumo (com MEDs por período), Por quantidade (CPF de origem), Por valor, Por hora, Detalhe.
- WhatsApp (grupo em `grupo_whatsapp`): totais, MEDs por período e quem mais abriu MED com cada transação (data/hora, valor, destino) — **sem CPF**.
- Períodos: Madrugada 00h-05h59, Manhã 06h-11h59, Tarde 12h-17h59, Noite 18h-23h59, pelo horário do MED Analyzer.
- Data/hora da transação: tirada do End-to-end ID (UTC convertido para Brasília).

Primeira vez: `configurar.bat` → **12** (abre 5 MEDs de ontem e mostra o que leu; o texto completo fica em `logs\teste_detalhes_*.json`). Se os campos vierem certos, `ativo = true` em `[relatorio_d1]`. Opções **13** e **14** geram e enviam na hora.

## Alerta por cliente (grupos_whatsapp.csv)
- Cada cliente (coluna Cliente do CSV) vai para o seu grupo. A lista fica em `grupos_whatsapp.csv`, colunas **Cliente;Grupo;Ativo**.
- `configurar.bat` → **15** cria/atualiza a lista com todos os clientes do último export (Grupo em branco). Rode de novo quando entrar cliente novo: só acrescenta os que faltam.
- O nome do cliente não precisa ser idêntico: "Alfa Pagamentos" encontra "ALFA PAGAMENTOS SEGUROS LTDA". O nome do **grupo** tem que ser exato.
- Vários clientes podem apontar para o mesmo grupo. Ativo = Não desliga o envio daquele cliente.
- Só vão casos das últimas `janela_horas` (24) e que ainda não foram enviados (`estado\whatsapp_enviados.csv`).
- Cliente sem grupo: os casos vão para o `grupo` padrão do `[whatsapp]`; se ele estiver vazio, ficam pendentes e aparecem em `estado\clientes_sem_grupo.csv`. Assim que você cadastrar o grupo, saem na próxima rodada (se ainda estiverem dentro das 24h).
- Pode abrir e editar no Excel; salve como CSV (separado por ponto e vírgula).

## Resumo do relatório D-1 / parcial
Total de MEDs x dia anterior e x média dos 7 dias anteriores, valores requerido/bloqueado, em aberto, MEDs por período, top 5 clientes com comparação ao dia anterior, clientes fora do normal (2x ou mais a média diária com pelo menos 10 MEDs, ou cliente novo), tipos mais comuns e maior MED. Vai no grupo do relatório e no Teams.

## Tarefas separadas (19/11/2026)
Cada rotina é um executável e uma tarefa própria no Agendador (nomes começando com **Empresa_MED**, direto na Biblioteca). `agendar.bat` cria todas e apaga a tarefa antiga que fazia tudo junto.

| Executável | Tarefa no Agendador | Horário sugerido | Usa |
|---|---|---|---|
| executar_recusa.bat | Recusa | a cada 30 min (:00 e :30) | Backoffice |
| executar_coleta.bat | Coleta detalhes | a cada 30 min (:15 e :45) | Backoffice |
| executar_alerta.bat | Alerta WhatsApp | de hora em hora (:05) | mensagens |
| executar_dash.bat | Dash 06h | 06:05 | mensagens (exporta se precisar) |
| executar_relatorio_d1.bat | Relatorio D-1 08h | 08:00 | Backoffice + mensagens |
| executar_relatorio_parcial.bat | Parcial 13h / 18h | 13:00 e 18:00 | Backoffice + mensagens |

Pode mudar qualquer horário direto no Agendador. Como uma não atrapalha a outra:
- **Dois navegadores**: `perfil_navegador` (Backoffice + Outlook) e `perfil_mensagens` (WhatsApp + Teams). O de mensagens é criado sozinho na primeira vez, copiando o atual (WhatsApp e Teams continuam logados; se não, opções 6 e 7 do configurar).
- **Fila**: se duas tarefas precisarem do mesmo navegador, a segunda **espera** (até 25-30 min) em vez de dar erro. Travas ficam em `estado\trava_*.lock` e se soltam sozinhas se uma tarefa cair.
- **Mesma tarefa não roda duas vezes ao mesmo tempo**: se a anterior ainda estiver rodando, a nova sai.
- **Export compartilhado**: alerta, dash e relatórios usam o CSV mais recente da pasta `downloads`; só exportam de novo se ele estiver velho.
- **Log por tarefa**: `logs\recusa_AAAAMMDD.log`, `logs\alerta_...`, `logs\dash_...` etc.
- Com tarefas separadas, os campos `ativo`, `intervalo_min`, `hora_limite` e `horarios` do config deixam de valer: quem manda é o Agendador.

## Destinos de cada relatório e planilha acima do valor (19/11/2026)
Em `[relatorio_d1]`: `grupos_whatsapp_d1`, `grupos_whatsapp_parcial`, `teams_d1`, `teams_parcial` (vários separados por `;`; no Teams pode ser e-mail ou nome). Vazio = usa `grupo_whatsapp` / destinatário do `[teams]`.
A cada D-1 e parcial também vai no Teams (para `planilha_acima_teams`, padrão: gestora) a planilha `MEDs_acima_1000_...xlsx` com a frase "Segue levantamento de todas as transações acima de 1k". Abas: **Do dia** (dia do relatório) e **Base completa**. Desligar: `planilha_acima_ativo = false`.

## Agenda atual (agendar.bat) e resumo geral
| Tarefa | Horário |
|---|---|
| 01 Recusa | de hora em hora (:00) |
| 02 Coleta detalhes | a cada 30 min (:15 e :45) |
| 03 Alerta WhatsApp | de hora em hora (:05) |
| 04 Parcial | 08:00, 12:00, 19:00 |
| 05 Dash | 08:05 |
| 06 Resumo geral | 08:10, 12:10, 16:10, 20:10 |
| 07 Relatório D-1 | 08:30 |

Resumo geral (`executar_resumo.bat`, seção `[resumo_geral]`): só texto, no WhatsApp e no Teams. Hoje até agora: recebidos, tratados (recusados/cancelados/aceitos), em aberto, abaixo e a partir do `valor_alerta`, fila em aberto de todas as datas, e a mesma conta por recebedor.

Obs.: as tarefas ficam direto na Biblioteca do Agendador com nomes "Empresa_MED 01 ...", "Empresa_MED 02 ..." (sem pasta, porque computador corporativo pode bloquear criação de pasta). O resultado do agendar.bat fica em `logs\agendar.txt`.

## MED consolidado (`executar_med_consolidado.bat`)
Roda 6 vezes por dia: 08:03, 12:07, 16:31, 18:07, 20:03 e 22:32. Mostra o **histórico completo** de cada cliente (toda a base exportada) e destaca os MEDs **novos desde o envio anterior**.
- **WhatsApp**: uma mensagem por grupo do `grupos_whatsapp.csv` (o mesmo mapa do alerta). Para cada cliente com caso novo: novos no período, histórico total (quantidade, valor solicitado e bloqueado), quantidade por tipo e quem abriu (nome, quantidade, valor e tipos, sem CPF; marca quem abriu caso novo). O detalhe de quem abriu dos MEDs antigos é coletado aos poucos, dos mais recentes para os mais antigos. Cliente sem caso novo: "Sem novos casos no período". Cliente com caso e sem grupo vai para o `grupo` do `[whatsapp]`.
- **Teams**: planilha `MED_consolidado_<data_hora>.xlsx` com o histórico completo e a coluna "Novos no período" (Resumo, Por cliente, Por tipo, Cliente x Tipo, Quem abriu por cliente, Ranking quem abriu, Quem abriu x Tipo, Base) + resumo. Sem caso novo: só a mensagem "Sem novos casos no período".
- Usa a mesma configuração da automação (logins, `[teams]`, `grupos_whatsapp.csv`). A seção `[med_consolidado]` é opcional.
- Escolher cliente: `clientes = SAFE` na seção `[med_consolidado]` vale para os envios agendados (vazio = todos). Na hora: `configurar.bat` opção 20 (pergunta o nome) ou `executar_med_consolidado.bat --cliente "ALFA"`. Parte do nome basta; vários separados por `;`. Os casos novos dos clientes não escolhidos continuam guardados para quando rodar com todos.
- Na mão: `configurar.bat` opção 18 (casos novos) ou 19 (planilha do mês atual). Outros períodos: `executar_med_consolidado.bat --periodo mes_anterior` (também `d1`, `semana`, `dias:15`, `tudo`).

## Regra "sem caso novo, não envia"
Alerta de valor alto, relatório parcial, relatório D-1 e resumo geral só enviam quando existe MED novo desde o último envio daquela rotina. Sem caso novo, nada vai para o WhatsApp nem para o Teams (fica só o registro no log). O dash diário continua sendo enviado todo dia.

## Segundo plano e controle
- **Sem janela preta**: rode o `agendar.bat` de novo e responda **S**. As tarefas passam a abrir pelo `oculto.vbs`, sem janela.
- **Navegador fora da tela**: em `[navegador]`, `modo_janela = escondida` abre o Edge da automação fora da área visível (funciona igual ao normal, inclusive WhatsApp e Teams). `oculta` usa o modo headless, que pode falhar no WhatsApp Web. Logins manuais (opções 2, 6 e 7) sempre abrem visíveis.
- **`controle.bat`** (ou opção 21 do `configurar.bat`): 1 ver o que está rodando, 2 encerrar tudo agora, 3 pausar os agendamentos, 4 retomar, 5 reiniciar (encerra, limpa as travas e retoma). Só encerra processos da pasta da automação; o seu Edge pessoal não é afetado.

## Escolher clientes e grupo do Teams
- **Recusa por cliente** (`[geral]`): `clientes_excluir = SAFE` recusa todos os clientes menos a SAFE. `clientes_incluir = X; Y` recusa só esses. Parte do nome basta. Os MEDs de clientes fora do filtro ficam para tratamento manual e aparecem no log como "cliente fora do filtro".
- **Consolidado**: `clientes` (só estes) e `clientes_excluir` (nunca estes) na seção `[med_consolidado]`.
- **Teams em grupo/reunião/canal** (`[teams]`): `grupo_teams = Equipe` + `copiar_tudo_para_grupo = true` manda uma cópia de toda mensagem do Teams para essa conversa. Também dá para colocar `Equipe` direto em qualquer campo de destinatário do Teams (sem @). Canal de equipe: `Nome da equipe > Nome do canal`.
- **Dash**: vai só para quem estiver em `[dash] teams` (vazio = destinatário do `[teams]`). Nunca é copiado para o `grupo_teams`.

# Versão 2 (24/11/2026) — o que mudou

## Recusa
- **Ordem:** os MEDs mais urgentes primeiro, pelo Prazo/SLA ("Vencido há 140d" antes de "7 dias restantes"). E2E que já falhou 3 vezes ou mais vai para o fim da fila, para não travar a execução.
- **Lote maior:** `max_por_execucao = 400` e `tempo_maximo_min = 50` (antes 150 e 25).
- **Busca lenta:** espera até `espera_busca_seg` (25 s) e repete a pesquisa no caminho.
- **Confirmação lenta:** espera mais 20 s antes de considerar erro e não para a execução no primeiro erro.
- **Duplicados:** depois de recusar uma notificação de um E2E com várias, espera a tabela recarregar e procura de novo.
- **Passadas:** se a tela travar ou sobrar E2E, recarrega e tenta de novo (até `passadas = 3` por execução).
- **Conferência:** no fim, exporta de novo e confere se os recusados saíram da fila. O resultado fica no log ("Conferência: X de Y confirmados") e em `conferencia\recusa_AAAAMMDD.csv`, uma linha por notificação, com cliente, resultado e conferência. Abra no Excel para conferir o dia.

## Cadastro de clientes: `clientes.csv` (opção 15 do configurar)
Cria o arquivo a partir do antigo `grupos_whatsapp.csv` e inclui os clientes novos do último export. Abra no Excel. Colunas:

| Coluna | Para que serve | Vazio = |
| --- | --- | --- |
| Cliente | nome (parte do nome basta) | — |
| Grupo_WhatsApp | grupos do cliente, vários separados por `\|` | sem WhatsApp |
| Teams | e-mails, conversas ou canais do cliente, separados por `\|` | sem Teams |
| Envios_ativos | Não = nada é enviado para esse cliente | Sim |
| Recusa_automatica | Não = a recusa nunca trata esse cliente | Sim |
| Limite_recusa | limite próprio, ex.: 500,00 | limite do config |
| Valor_alerta | corte próprio do alerta de valor alto | valor do config |
| Recebe_alerta / Recebe_consolidado / Recebe_resumo | liga ou desliga cada envio para o cliente | Sim / Sim / Não |

O filtro rápido do `config.ini` (`clientes_excluir = SAFE`) continua valendo e vem antes do cadastro.

## Mapa de envios (opção 22)
Gera `MAPA_DE_ENVIOS.txt`: cada relatório com quando roda, para quais grupos de WhatsApp e quais destinos do Teams vai e se tem cópia em Equipe; a tabela de clientes; avisos (cliente sem cadastro, cliente sem canal, destino vazio); e as tarefas do Agendador com a próxima execução. Use sempre que mudar o config ou o clientes.csv.

## Verificação (05h50, 12h00 e 18h50; opção 23 mostra na tela sem enviar)
Manda no Teams (seção `[verificacao]`; vazio = seu `email_teste`) "TUDO CERTO" ou a lista de pontos de atenção:
- tarefa que não rodou no tempo esperado ou terminou com erro;
- recusados que continuam pendentes no Backoffice;
- quantos MEDs pendentes a recusa deveria tratar e o mais antigo;
- quantos ficam para análise manual;
- E2E que falharam 3 vezes ou mais (para tratar na mão);
- cliente com MED sem cadastro;
- espaço usado.

Cada execução de tarefa fica registrada em `estado\execucoes.jsonl`. Nos primeiros dias depois de instalar, a verificação avisa "não rodou nas últimas 48h" até cada tarefa rodar uma vez.

## Limpeza automática (1x por dia; opção 25 roda na hora)
Apaga só arquivos que a automação cria e que têm mais de 30 dias: exports, logs, prints, scripts, verificações e relatórios gerados (Relatorio_MEDs_*, MEDs_acima_*, MED_consolidado_*, Dash_MEDs_*), além das cópias de base que a própria automação colocou na pasta de bases (as bases que você baixar nunca são apagadas). **Auditoria e conferência nunca são apagadas.** Também apara os arquivos de controle que só crescem. Se o total passar de `limite_mb`, reduz até 7 dias. Nunca apaga config, clientes.csv, perfis do navegador, histórico de recusas nem o cache de detalhes. A planilha `med_tratado` agora é uma só, sobrescrita a cada execução.

## Agendador (`agendar.bat`)
Agora pergunta se a recusa roda o dia todo ou numa janela (padrão 00:00 a 05:30) e cria a verificação 3x por dia.

## Regras de segurança do cadastro (clientes.csv)
- O arquivo pode ser salvo pelo Excel em UTF-8 ou ANSI, separado por `;` ou `,`.
- **Sim/Não:** só Sim ou Não. Um texto diferente em `Recusa_automatica` ou `Envios_ativos` vale como **Não**, por segurança, e aparece como aviso no log e no mapa.
- **Limite ilegível:** se o `Limite_recusa` não for um número, a recusa daquele cliente fica DESLIGADA até corrigir. Aceita 500 / 500,00 / 1.000 / 1.000,00 / R$ 5.000.
- **Nomes:** a comparação é por palavra inteira. "ALFA" vale para "ALFA PAGAMENTOS SEGUROS LTDA", mas "PAG" não vale para "ALFA PAGAMENTOS", e "BET" não vale para "BETAX".
- **Opção 15:** antes de regravar o arquivo, a opção 15 salva uma cópia `clientes_backup_<data>.csv`.

## Proteções da recusa
- **Página cai ou sessão expira no meio:** o que já foi feito é gravado na auditoria e na conferência.
- **Interrupção depois do clique em Confirmar:** a automação não interrompe nesse momento. Se a tela não confirmar, a conferência descobre se a recusa foi feita ("recusado apesar do erro de tela").
- **E2E com várias notificações:** se a linha não mostrar o ID da notificação (NI-...), nada é recusado (DUPLICADO_SEM_ID, para tratar na mão).
- **Valor não lido:** se o valor do painel não carregar, o resultado é VALOR_NAO_LIDO e o E2E é tentado de novo.
- **Travas:** a trava de uma tarefa nunca é tirada de um processo que ainda está rodando.

## Erros de inicialização
Se uma tarefa agendada (escondida) não deixar log, veja `logs\bat_erros_<tarefa>.txt` (um arquivo por tarefa: um único arquivo compartilhado fazia o Windows cancelar em silêncio a tarefa que começava enquanto outra rodava).

# Segurança (versão 2.1)

## Como funciona
1. **Licença da máquina:** a automação só roda no computador e no usuário do Windows que foram autorizados. A licença (`licenca_maquina.dat`) é protegida pela criptografia do Windows: copiada para outro computador ou outro usuário, ela não abre, e nada roda.
2. **Assinatura dos arquivos:** a impressão digital de cada arquivo de código (`.py`, `.js`, `.bat`, `.vbs`) e de configuração (`config.ini`, `clientes.csv`) fica numa lista assinada (`assinatura_seguranca.json`). Se algum arquivo for alterado, incluído ou apagado sem aprovação, **todas as tarefas param** e aparece uma janela de aviso, no máximo uma por hora.
3. **Senha de aprovação:** autorizar a máquina e aprovar alterações exigem a senha que você cria na primeira autorização. Ao aprovar, a tela mostra exatamente o que mudou no config.ini e no clientes.csv, para você conferir destinos de WhatsApp e Teams e limites antes de aceitar.
4. **Pasta protegida** (opção 33): só o seu usuário, o sistema e os administradores da máquina acessam a pasta, incluindo as sessões salvas do navegador.
5. **Logs:** os CPFs aparecem mascarados (***.***.789-**).

Tudo fica registrado em `estado\seguranca_eventos.log`: autorizações, aprovações, bloqueios e tentativas com senha errada.

## Primeira vez (depois de copiar esta versão)
1. `configurar.bat`, opção **30**: autorizar esta máquina e criar a senha de aprovação (mínimo de 8 caracteres). Guarde a senha. Sem ela, só criando uma nova autorização.
2. Opção **33**: proteger a pasta.
3. Opção **32**: ver o status. Deve aparecer "TUDO CERTO".

## No dia a dia
- **Mudou o config.ini ou o clientes.csv, ou instalou uma versão nova:** use a opção **31** (aprovar alterações), confira o que mudou, digite SIM e a senha.
- **Apareceu "Automação BLOQUEADA" e você não mexeu em nada:** NÃO aprove. Avise a TI e o gestor. O log de eventos mostra o que mudou.
- **Trocar de máquina:** use a opção 34 na máquina antiga e a opção 30 na nova.

## Limite
Um programa malicioso rodando no seu próprio usuário do Windows tem os mesmos poderes que você. A trava protege contra cópia da automação para outra máquina, contra alteração silenciosa dos arquivos e contra desvio de dados por mudança de configuração. Para proteção completa, junto com a TI: conta de serviço, máquina dedicada com BitLocker e antivírus corporativo, e um certificado da empresa para assinar a automação.

## Proteção contra base filtrada (25/11/2026)
- Todo export do Backoffice é conferido antes de ser usado. O campo de busca é limpo e o export é comparado com a última base completa aceita (`estado\base_referencia.json`).
- O export é recusado quando: tem menos de 90% das linhas da referência; a data mais antiga pula mais de 7 dias sem a base crescer (filtro de período); cai para 1 cliente ou 1 status (filtro); faltam colunas; está vazio.
- Se vier filtrado, a tela é recarregada e o export é feito de novo. Se vier filtrado duas vezes, a tarefa para com erro e **nada é gerado nem enviado**.
- Dash, alerta, D-1/parcial, resumo e consolidado têm uma trava final: não geram nem enviam nada com base recusada.
- Envio que falhou não marca os casos como "já enviados": eles voltam na próxima execução. É melhor repetir uma mensagem do que perder um caso.
- Se o Backoffice passar a entregar uma base menor de propósito (por exemplo, guardando só os últimos meses), use `configurar.bat` → **26** para aceitar o novo export como referência.

## config.ini organizado (25/11/2026)
- O config.ini agora tem seções por assunto: [tela], [acesso], [limites], [recusa], [clientes], [horarios], [whatsapp], [teams], [alerta], [dash], [relatorios], [consolidado], [limpeza] e [verificacao].
- Os destinos de cada relatório ficam juntos em [whatsapp] e em [teams]: d1, parcial, resumo, consolidado, dash e verificação.
- Um config.ini no formato antigo continua funcionando. Se a mesma chave aparecer nos dois formatos, vale a do formato novo.
- [tela] modo_janela = escondida faz a automação rodar sem aparecer na tela. A janela do prompt (cmd) também some se o agendamento foi feito no modo escondido do agendar.bat.

## Conta de serviço e proteção contra bloqueio de conta (25/11/2026)
- **Uma única tentativa de login por execução.** Se o Backoffice recusar a senha (incorreta, expirada, "alterar senha", conta bloqueada, muitas tentativas) ou recusar o código de verificação, o login automático é **suspenso na hora**. Nenhuma tarefa tenta de novo, para não bloquear a conta.
- **Outras falhas** (o código não chegou, ou a tela não avançou) suspendem o login a partir da **2ª seguida**.
- **Enquanto o login estiver suspenso:** recusa e exports param, e a verificação (05h50/12h/18h50) avisa no topo.
- **Para liberar:** `configurar.bat` → **1** se a senha mudou (salvar a nova já libera), ou → **27** se a senha não mudou. Para ver a conta configurada e a situação, use a **28**.
- **Conferência do e-mail antes da senha.** O Outlook é verificado antes de a senha ser digitada no Backoffice. Se a sessão do e-mail tiver caído (2FA da Microsoft vencido), a tarefa para sem tentar a senha.
- **Troca de senha:** troque primeiro no Backoffice e logo em seguida rode a opção 1. Se a automação tentar entrar nesse intervalo, ela suspende o login em vez de insistir.

### Trocar para a conta de serviço
1. **Pasta do código.** Na conta de serviço, pelo Outlook Web, crie a pasta `autent` e uma regra que mova os e-mails do Backoffice para ela. Alternativa: deixar os e-mails na caixa de entrada; nesse caso, use `[acesso] pasta_codigo = Caixa de Entrada` e desligue a "Caixa de Entrada Prioritária".
2. **Opção 1:** e-mail e senha do Backoffice da conta de serviço. A senha da conta anterior é apagada do Gerenciador de Credenciais, e a próxima execução encerra a sessão da conta antiga no Backoffice antes de entrar com a nova.
3. **Opção 2:** Outlook. Se abrir com a conta antiga: foto > Sair. Entre com a conta de serviço, marque "Manter conectado" e conclua o 2FA.
4. **Opção 7:** Teams, mesmo procedimento. O WhatsApp não é afetado. A conta de serviço precisa estar no chat/canal EQUIPE e nos chats que recebem relatórios.
5. **Opção 31:** aprovar (o config.ini mudou).
6. **Testes:** **3** (leitura do código na pasta), **4** (login completo no Backoffice com a conta de serviço), **9** (Teams) e **28** (conta e situação do login). Por último, a **21** (reiniciar).

## Navegador Chromium (25/11/2026)
- O Edge da empresa é "conta gerenciada" e entra sozinho com a conta pessoal em Outlook e Teams. Por isso o padrão passou a ser `[tela] navegador = chromium`.
- O Chromium usa perfis próprios (`perfil_navegador_chromium` e `perfil_mensagens_chromium`), sem ligação com a conta do Windows. Os perfis antigos do Edge ficam intactos: para voltar, basta usar `navegador = msedge`.
- Na primeira execução, o Chromium é baixado automaticamente.
- Os logins precisam ser feitos uma vez no Chromium: opção 2 (Outlook), opção 6 (WhatsApp, QR Code) e opção 7 (Teams). Depois, a opção 4 testa o login no Backoffice.
- Se a empresa não mostrar "Manter conectado", o login da Microsoft fica em cookies de sessão. A automação guarda esses cookies ao fechar o navegador, em `sessao_guardada.dat` dentro do perfil, criptografado com a proteção do Windows: só este usuário, nesta máquina, consegue abrir. Na abertura seguinte, a sessão é devolvida. Mesmo assim, a política de "frequência de login" da empresa pode pedir login de novo de tempos em tempos. Nesse caso, refaça a opção 2 ou a 7.

## Teams: abrir conversa pelo nome (25/11/2026)
- A conversa é encontrada pelo **título exato**, como EQUIPE. O Teams coloca prefixos no nome da conversa ("Chat em grupo", "Reunião") e a prévia da última mensagem, e isso fazia a versão anterior não achar o grupo.
- Se a **cópia** para o grupo falhar, o relatório não é reenviado, porque o envio principal já foi feito. A falha aparece na verificação, com print em `screenshots\teams_nao_achou_*`.
- Antes de enviar para uma conversa pelo nome, a automação confere se o título da conversa aberta é esse nome. Se não for, não envia nada.

## Trocar a conta Microsoft (opção 29)
`configurar.bat > 29` sai do **Outlook e do Teams** nos navegadores do robô, para entrar com outra conta (ex.: a conta de serviço).
- Apaga só os cookies e dados guardados dos sites da Microsoft. **WhatsApp, Backoffice, senha salva, config e clientes não mudam.**
- Espera terminar o que estiver rodando antes de limpar.
- A automação fica **PAUSADA** (as tarefas registram "pausado") até o novo login: opção **2** (Outlook) e **7** (Teams). Ao final de cada uma, responda **S** em "Entrou com a conta certa?".
- A própria 29 oferece abrir os dois logins na sequência.
- Para trocar também a conta do Backoffice: opção **1** com o e-mail e a senha novos.
- A opção 28 mostra se ainda falta algum login.

## Teams sem mensagem repetida (v28)
Se o Teams de um cliente no clientes.csv for o mesmo destino que já recebe o consolidado/resumo geral (ex.: EQUIPE), o bloco individual do cliente não é mandado de novo para lá.

## Cliente novo entra sozinho (v30)
A cada export completo da base, cliente que ainda não está no clientes.csv é **acrescentado no fim do arquivo**:
- entra com grupo e Teams padrão de `[clientes]`, recusa e alertas ligados e limites do config.ini;
- a Observação fica como "incluído automaticamente em dd/mm hh:mm".

Assim, um cliente que aparece de noite ou no fim de semana já entra na recusa, nos alertas e nos relatórios.

Regras de segurança:
- **Só acrescenta linhas, nunca altera as que existem.** Só esse acréscimo é aprovado sozinho. A trava confere que o resto do arquivo ficou byte a byte igual.
- **Se houver qualquer alteração ainda não aprovada** (config, clientes, código), não inclui nada e espera a opção 31.
- **Nome parecido com um cliente já cadastrado** (ex.: "ALFA" x "ALFA PAGAMENTOS") não entra sozinho; fica para a opção 15.
- **clientes.csv aberto no Excel:** tenta de novo na próxima rodada.
- **Registro:** cada inclusão fica em `estado/seguranca_eventos.log` e aparece na verificação das 24h seguintes, para você conferir o destino.
- **Para desligar:** `[clientes] incluir_novos_automatico = false`.

## Backups em pasta própria
Os `clientes_backup_*.csv` agora ficam na pasta **backups**, e os que estavam na pasta principal são movidos sozinhos. A limpeza apaga os backups com mais de 30 dias.

## testar.bat — testes com o navegador na tela
Abre o navegador **visível** e, no fim de cada teste, espera ENTER para você conferir a tela. Os testes:
1. em qual conta o robô está (Outlook, Teams e Backoffice);
2. leitura do código no Outlook;
3. login no Backoffice;
4. recusa em **simulação** (não recusa nada);
5. leitura de detalhes;
6. WhatsApp de teste;
7. Teams de teste;
8. dash só para o "teste" do config;
- **T** roda todos em sequência.

Enquanto um teste espera o ENTER, as tarefas agendadas ficam na fila: não deixe parado.

## Export: CSV, e Excel se o CSV falhar (v31)
O export tenta **Exportar como CSV**. Se o Backoffice mostrar erro (ex.: "erro interno do servidor") ou o arquivo não vier, usa **Exportar como Excel** e converte para o mesmo formato do CSV: mesmas colunas, valores "R$ 1.234,56" e datas dd/mm/aaaa. Recusa, relatórios, dash e as validações de base completa funcionam igual.
- Quando o CSV falha, nas 2 horas seguintes começa direto pelo Excel, para não perder tempo. Depois volta a testar o CSV sozinho.
- O log mostra "CSV exportado (via Excel)" quando a base veio pelo Excel.

## Export por status: plano C, só para recusa e alerta (v32)
Ordem do export:
1. Base completa em **CSV**.
2. Se der erro, base completa em **Excel**.
3. Se o export completo falhar nos dois formatos, **export por status**:
   - Filtros > Status da Solicitação = **Recebida** > Aplicar Filtro > exporta (CSV; se der erro, Excel);
   - depois **Em análise**, do mesmo jeito.

Como cada status é conferido:
- **Antes de baixar:** a automação lê a coluna Estado da tabela e só segue quando **todas** as linhas estão no status filtrado. Se aparecer outro status, para com erro "o filtro não ficou aplicado".
- **Depois de baixar:** o arquivo também é conferido. Se tiver qualquer linha com outro status, é descartado.

As duas partes são juntas em `downloads\med_pendentes_*.csv`. No fim, o filtro é limpo na tela.

Onde essa base de pendentes vale:
- Só na **recusa** (inclusive na conferência pós-recusa) e no **alerta** de hora em hora.
- **Consolidado, relatórios D-1/parcial, resumo e dash nunca usam** essa base: a trava final barra com erro e nada é enviado.
- Enquanto o export completo estiver falhando (até 2h depois da última falha), a recusa tenta a base completa uma vez só antes de ir para o plano C, para não perder tempo.

## v34 — contingência completa, monitor no WhatsApp, Teams por link
### Contingência quando o export completo do Backoffice falha
- **Recusa e alerta:** filtram Recebida e Em análise, como na v33. Agora, quando um status não tem nenhum caso (a tela troca a tabela por um aviso de vazio), ele vale como 0 e a automação segue para o próximo.
- **Relatórios, dash, consolidado, resumo e coleta:** filtram **cada um dos 6 status** (Recebida, Em análise, Em Processamento, Aceite, Recusada, Cancelada pelo Bacen), exportam cada um (CSV; se der erro, Excel) e juntam numa base completa.
  - **Na tela:** todas as linhas têm de estar num status só.
  - **No arquivo:** um status só, compatível com o filtro (ex.: "Recusada" pode vir como "Fechada/Rejeitada") e diferente dos outros filtros.
  - **Base montada:** passa pela mesma checagem da base completa normal. Se algum status falhar, os relatórios não saem com base incompleta.
  - **Reaproveitamento:** a base montada vale por 25 min para as outras tarefas.
- **Alerta:** nunca usa a base da conferência (pós-recusa), para não perder casos de R$ 5 mil a R$ 10 mil.
- **Cliente sem grupo no clientes.csv:** o alerta vai para o grupo padrão em vez de ficar preso.

### Monitor (opção 35 do configurar, ou agendar.bat)
Roda a cada 5 min e manda no WhatsApp `[monitor] whatsapp` (padrão: **Meu Contato**).

**Quando ele considera que parou:**
- 2 falhas seguidas de uma tarefa;
- recusa sem sucesso há mais de 2h15;
- login suspenso;
- trava de segurança;
- PARAR.txt na pasta;
- aguardando o novo login Microsoft.

**Mensagens:**
- **PAROU:** na hora, repetido a cada 60 min enquanto continuar.
- **VOLTOU:** assim que tudo voltar a funcionar.
- **OK:** a cada 4h, com a última recusa, as recusas das últimas 24h e o modo do export.

**Reinício a cada 5 min:**
- Fecha navegadores do robô presos (só os que usam as pastas de perfil da automação).
- Roda de novo **recusa, alerta e coleta**, se forem elas que estão falhando.
- Relatórios não rodam fora de hora.
- Não reinicia com login suspenso, trava de segurança, PARAR.txt ou login Microsoft pendente: só avisa.

**Para ajustar,** use o bloco opcional `[monitor]` no config.ini (sem ele, valem os padrões):
```
[monitor]
ligado = true
whatsapp = Meu Contato
avisar_parada_a_cada_min = 60
reiniciar_a_cada_min = 5
tudo_ok_a_cada_horas = 4
recusa_sem_sucesso_max_horas = 2.25
```

### Teams pelo link da conversa (opcional)
```
[teams_links]
EQUIPE = https://teams.microsoft.com/l/chat/19:...
```
- Primeiro o robô abre pelo link e confere o título. Se não der, procura pelo nome, como antes.
- **Como pegar o link:** no Teams, botão direito na conversa > Copiar link.

### Outros
- **Prints de erro:** ficam só os 30 mais recentes.
- **Erros conhecidos:** viram uma linha no log, sem traceback.
- **Verificação:**
  - mostra o modo do export (normal ou contingência);
  - junta as falhas de export num item só;
  - não repete "não roda há Xh" quando já mostra o erro;
  - lê a fila também do export por status;
  - ignora E2E que já saíram da fila.
