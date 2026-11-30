# -*- coding: utf-8 -*-
"""
Dash de MEDs - Notificações de Infração (PSP Recebedor)

O que faz:
  1. Procura a base mais recente na pasta BASES (pela data e hora no nome do CSV;
     se o nome não tiver data, usa a data de modificação do arquivo).
  2. Pergunta o período da análise (7, 30, 60, 90 dias ou base completa), contando a partir
     da data da base.
  3. Monta o Excel com painel (com filtros), últimos dias, consolidados, fila em aberto e
     pontos de atenção. O período escolhido vira o filtro inicial de datas do painel.
  4. Salva em DASH com o dia atual e o período no nome: Dash_MEDs_AAAA-MM-DD_30d.xlsx

Como rodar:
  pip install pandas openpyxl pillow
  (o logo da Empresa é lido da pasta MED\\Utilidade)
  python dash_meds.py
  (o script pergunta o período: 7, 30, 60, 90 dias ou base completa)

Para rodar direto, sem a pergunta:
  python dash_meds.py --periodo 30

Guia separada com os MEDs a partir de um valor (padrão R$ 1.000):
  python dash_meds.py --periodo 30 --valor-alerta 1500

Para testar com outro arquivo ou outra pasta de saída:
  python dash_meds.py --arquivo "C:\\caminho\\base.csv" --saida "C:\\outra\\pasta"

Autor: Rodolfo Costa - GRC / Compliance
"""

import argparse
import csv
import re
import sys
from datetime import datetime
from pathlib import Path

import numpy as np
import pandas as pd
from openpyxl import Workbook
from openpyxl.chart import BarChart, Reference
from openpyxl.chart.label import DataLabelList
from openpyxl.chart.text import RichText, Text
from openpyxl.chart.title import Title
from openpyxl.drawing.text import CharacterProperties, Paragraph, ParagraphProperties, RegularTextRun
from openpyxl.workbook.defined_name import DefinedName
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.formatting.rule import CellIsRule, DataBarRule, FormulaRule
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter as L
from openpyxl.worksheet.table import Table, TableStyleInfo

# --------------------------------------------------------------------------------------
# Pastas
# --------------------------------------------------------------------------------------
PASTA_MED = Path(r"C:\Users\SeuUsuario\OneDrive - Empresa\MED")
BASES = PASTA_MED / "Bases"
DASH = PASTA_MED / "Dash_MEDs"
UTILIDADE = PASTA_MED / "Utilidade"   # pasta onde fica o logo da Empresa
PADRAO_NOME_BASE = "notificacoes-infracao-*.csv"   # se não achar nenhum, usa qualquer .csv

# --------------------------------------------------------------------------------------
# Período
# --------------------------------------------------------------------------------------
PERIODOS = {                # opções do menu: tecla -> (dias, descrição). None = base completa
    "1": (7, "Últimos 7 dias"),
    "2": (30, "Últimos 30 dias"),
    "3": (60, "Últimos 60 dias"),
    "4": (90, "Últimos 90 dias"),
    "5": (None, "Base completa"),
}
ATALHOS = {"7": "1", "30": "2", "60": "3", "90": "4", "completa": "5", "c": "5"}
PERIODO_PADRAO = "4"        # usado ao apertar Enter ou quando não dá para perguntar
DIAS_ULTIMOS_MAX = 14       # máximo de dias na aba "Últimos dias"

# definidos em main() conforme o período escolhido
JANELA_DIAS = 90
DIAS_ULTIMOS = 14
PERIODO_TXT = "Últimos 90 dias"
HOJE = pd.Timestamp.today().normalize()
INICIO = HOJE

# --------------------------------------------------------------------------------------
# Cortes dos pontos de atenção (ajustar aqui)
# --------------------------------------------------------------------------------------
PICO_MULTIPLICADOR = 4      # dia do cliente com 4x ou mais a média diária dele
PICO_MINIMO = 10            # ...e pelo menos 10 MEDs no dia
PICO_VALOR_MINIMO = 5000    # na visão por valor: dia com pelo menos R$ 5 mil requeridos
HISTORICO_MINIMO = 14       # cliente com menos dias de histórico é tratado como "cliente novo"
LOTE_PSP_MINIMO = 10        # mesmo PSP de origem + mesmo cliente + mesmo dia...
LOTE_PSP_MULTIPLICADOR = 4  # ...e 4x ou mais o normal desse PSP com esse cliente
VALOR_REPETIDO_MINIMO = 10  # mesmo valor + mesmo cliente + mesmo dia
BLOQUEIO_RESIDUAL = 0.10    # bloqueou menos de 10% do requerido
VALOR_SEM_BLOQUEIO = 1000   # sem valor bloqueado com requerido a partir disso
VALOR_ALTO = 5000           # requerido a partir disso
VALOR_ALERTA = 1000         # guia separada com MEDs a partir deste valor (pode mudar com --valor-alerta)
PRAZO_MED_DIAS = 80         # prazo para notificar, contado da transação (Guia MED do BCB)
VENCENDO_DIAS = 2           # em aberto com até 2 dias para vencer (inclui vencidos)
MADRUGADA = (0, 5)          # transação entre 0h e 5h59 (horário de Brasília)

# ISPB -> nome. O código vem dentro do End-to-end ID (posições 2 a 9).
# Os que não estiverem aqui aparecem como "ISPB xxxxxxxx". Pode ir completando.
ISPB_NOMES = {
    "00000000": "Banco do Brasil",
    "00360305": "Caixa Econômica Federal",
    "60746948": "Bradesco",
    "60701190": "Itaú Unibanco",
    "90400888": "Santander",
    "18236120": "Nu Pagamentos (Nubank)",
    "22896431": "PicPay",
    "10573521": "Mercado Pago",
    "00416968": "Banco Inter",
    "08561701": "PagSeguro / PagBank",
    "31872495": "C6 Bank",
    "20855875": "Neon",
    "16501555": "Stone",
    "30306294": "BTG Pactual",
    "59285411": "Banco Pan",
    "61186680": "Banco BMG",
    "01181521": "Sicredi",
    "02038232": "Sicoob",
    "09089356": "Efí (Gerencianet)",
    "27098060": "Digio",
    "33264668": "Banco XP",
    "92894922": "Banco Original",
    "24313102": "99Pay",
    "18189547": "CloudWalk (InfinitePay)",
    "10664513": "Agibank",
    "27084098": "Transfeera",
    "51342763": "Revolut",
    "13370835": "Dock",
    "01858774": "Banco BV",
    "26264220": "Zero IP",
    "13884775": "MagaluPay",
    "33630661": "Gowd",
}

# status da base -> situação. Status que não estiver aqui vira "Outro status" e gera aviso.
STATUS_SITUACAO = {
    "Recebida": "Em aberto", "Em Análise": "Em aberto", "Em Analise": "Em aberto",
    "Fechada/Rejeitada": "Encerrada", "Fechada": "Encerrada", "Rejeitada": "Encerrada",
    "Aceita": "Encerrada", "CLOSED": "Encerrada",
    "CLOSED_CANCELLED": "Cancelada", "CANCELLED": "Cancelada", "Cancelada": "Cancelada",
}
STATUS_NOMES = {"CLOSED_CANCELLED": "Cancelada", "CANCELLED": "Cancelada", "CLOSED": "Fechada"}
SEM_CLIENTE = "(sem cliente)"

# --------------------------------------------------------------------------------------
# Visual
# --------------------------------------------------------------------------------------
FONTE = "Arial"
AZUL = "1F3A5F"
CINZA = "666666"
F = lambda **k: Font(name=FONTE, **k)
CAB = PatternFill("solid", fgColor=AZUL)
CLARO = PatternFill("solid", fgColor="EEF3F8")
ALERTA = PatternFill("solid", fgColor="FDECEA")
fino = Side(style="thin", color="D0D7E2")
BORDA = Border(top=fino, bottom=fino, left=fino, right=fino)
BRL = '"R$" #,##0.00;-"R$" #,##0.00;-'
BRL0 = '"R$" #,##0;-"R$" #,##0;-'
INT = "#,##0;-#,##0;-"
PCT = "0.0%;-0.0%;-"
DATA = "dd/mm/yyyy"
DATAHORA = "dd/mm/yyyy hh:mm"


def br(n, casas=0):
    """Número no formato brasileiro para textos."""
    s = f"{n:,.{casas}f}"
    return s.replace(",", "X").replace(".", ",").replace("X", ".")


# ======================================================================================
# 1. Leitura da base
# ======================================================================================
def data_no_nome(caminho: Path):
    """Pega data/hora do nome. Ex.: notificacoes-infracao-20261116-085005.csv"""
    m = re.search(r"(20\d{6})[-_ ]?(\d{6})?", caminho.stem)
    if not m:
        return None
    try:
        return datetime.strptime(m.group(1) + (m.group(2) or "000000"), "%Y%m%d%H%M%S")
    except ValueError:
        return None


def base_mais_recente(pasta: Path) -> Path:
    if not pasta.is_dir():
        sys.exit(f"Pasta de bases não encontrada: {pasta}")
    arquivos = list(pasta.glob(PADRAO_NOME_BASE)) or list(pasta.glob("*.csv"))
    if not arquivos:
        sys.exit(f"Nenhum CSV encontrado em {pasta}")
    agora = datetime.now()
    candidatos = []
    for p in arquivos:
        dt = data_no_nome(p)
        if dt and dt > agora:
            print(f"Aviso: ignorando {p.name} (data no nome está no futuro).")
            continue
        candidatos.append((dt or datetime.fromtimestamp(p.stat().st_mtime), p.stat().st_mtime, p))
    if not candidatos:
        sys.exit(f"Nenhum CSV válido em {pasta}")
    candidatos.sort(key=lambda x: (x[0], x[1]))
    return candidatos[-1][2]


def para_valor(s: pd.Series, nome: str) -> pd.Series:
    t = s.fillna("").astype(str).str.replace("R$", "", regex=False).str.replace("\xa0", "").str.strip()
    vazio = t.isin(["", "—", "-", "–"])
    t = t.where(~vazio, "0")
    milhar = t.str.match(r"^\d{1,3}(\.\d{3})+$")          # "1.500" sem centavos
    virgula = t.str.contains(",")
    t = t.where(~(virgula | milhar), t.str.replace(".", "", regex=False).str.replace(",", ".", regex=False))
    v = pd.to_numeric(t, errors="coerce")
    ruins = v.isna()
    if ruins.any():
        print(f"Aviso: {ruins.sum()} valor(es) de {nome} não reconhecidos, considerados zero: "
              f"{s[ruins].head(3).tolist()}")
    return v.fillna(0.0).round(2)


def prazo_em_dias(txt: str):
    """'7 dias restantes' -> 7 | 'Vence hoje' -> 0 | 'Vencido há 3d' -> -3"""
    t = str(txt).lower()
    n = re.search(r"(\d+)", t)
    if "hoje" in t:
        return 0
    if "vencid" in t and n:
        return -int(n.group(1))
    if n:
        return int(n.group(1))
    return np.nan


def ler_base(caminho: Path) -> pd.DataFrame:
    if not caminho.is_file():
        sys.exit(f"Arquivo não encontrado: {caminho.name}")
    df = None
    for enc in ("utf-8-sig", "cp1252"):
        try:
            df = pd.read_csv(caminho, dtype=str, sep=None, engine="python", encoding=enc)
            break
        except UnicodeDecodeError:
            continue
        except (pd.errors.ParserError, pd.errors.EmptyDataError, csv.Error) as e:
            sys.exit(f"Não consegui ler {caminho.name}: arquivo vazio ou fora do formato ({type(e).__name__}).")
    if df is None:
        sys.exit(f"Não consegui ler {caminho.name}: codificação desconhecida.")
    df.columns = [c.strip() for c in df.columns]
    obrig = ["Identificador", "End-to-end ID", "Cliente", "Tipo", "Status",
             "Prazo/SLA", "Requerido", "Bloqueado", "Abertura"]
    falta = [c for c in obrig if c not in df.columns]
    if falta:
        sys.exit(f"A base não tem as colunas: {', '.join(falta)}")
    return df


# ======================================================================================
# 2. Tratamento
# ======================================================================================
def faixa_valor(v):
    if v <= 100: return "1. Até R$ 100"
    if v <= 500: return "2. R$ 100 a 500"
    if v <= 1000: return "3. R$ 500 a 1 mil"
    if v <= 5000: return "4. R$ 1 mil a 5 mil"
    if v <= 10000: return "5. R$ 5 mil a 10 mil"
    return "6. Acima de R$ 10 mil"


def faixa_tempo(d):
    if pd.isna(d): return "Sem data"
    if d <= 0: return "1. Mesmo dia"
    if d <= 1: return "2. 1 dia"
    if d <= 7: return "3. 2 a 7 dias"
    if d <= 30: return "4. 8 a 30 dias"
    if d <= PRAZO_MED_DIAS: return "5. 31 a 80 dias"
    return "6. Acima de 80 dias"


def tratar(df: pd.DataFrame) -> pd.DataFrame:
    """Trata a base inteira. O filtro de período é feito depois, em filtrar()."""
    b = pd.DataFrame()
    b["Identificador"] = df["Identificador"].fillna("").str.strip()
    b["End-to-end ID"] = df["End-to-end ID"].fillna("").str.strip()
    cli = df["Cliente"].fillna("").str.strip()
    b["Cliente"] = np.where(cli.isin(["", "-", "—", "'-", "'"]), SEM_CLIENTE, cli)
    b["Tipo"] = df["Tipo"].fillna("").str.strip().replace("", "Não informado")

    st = df["Status"].fillna("").str.strip()
    b["Status"] = st.map(lambda x: STATUS_NOMES.get(x, x))
    b["Situação"] = st.map(STATUS_SITUACAO).fillna("Outro status")
    novos = sorted(set(st[~st.isin(STATUS_SITUACAO.keys())]))
    if novos:
        print(f"Aviso: status não mapeados (entram como 'Outro status'): {novos}. "
              f"Inclua em STATUS_SITUACAO.")

    b["Abertura"] = pd.to_datetime(df["Abertura"].fillna("").str.strip(), format="%d/%m/%Y", errors="coerce")
    inval = b["Abertura"].isna()
    if inval.any():
        print(f"Aviso: {inval.sum()} linha(s) com data de abertura inválida foram ignoradas: "
              f"{df.loc[inval, 'Abertura'].head(5).tolist()}")
    b["Semana"] = b["Abertura"] - pd.to_timedelta(b["Abertura"].dt.weekday, unit="D")
    b["Mês"] = b["Abertura"].dt.strftime("%Y-%m")

    b["Requerido"] = para_valor(df["Requerido"], "Requerido")
    b["Bloqueado na base"] = para_valor(df["Bloqueado"], "Bloqueado")
    # o bloqueado nunca passa do requerido nas contas; o valor original fica na coluna acima
    b["Bloqueado"] = np.minimum(b["Bloqueado na base"], b["Requerido"])
    b["% bloqueado"] = np.where(b["Requerido"] > 0, b["Bloqueado"] / b["Requerido"], 0)
    b["Bloqueio"] = np.select(
        [b["Bloqueado"] <= 0, b["Bloqueado"] + 0.005 >= b["Requerido"], b["% bloqueado"] < BLOQUEIO_RESIDUAL],
        ["Sem valor bloqueado", "Integral", "Residual"], "Parcial")
    b["Sem saldo"] = np.where(b["Bloqueio"].isin(["Sem valor bloqueado", "Residual"])
                              & b["Situação"].ne("Cancelada"), "Sim", "Não")
    b["Faixa de valor"] = b["Requerido"].map(faixa_valor)

    # End-to-end: E + ISPB(8) + AAAAMMDDHHMM (UTC) + sequencial
    e2e = b["End-to-end ID"]
    ok = e2e.str.match(r"^[ED]\d{8}\d{12}[A-Za-z0-9]{11}$")
    if (~ok).any():
        print(f"Aviso: {(~ok).sum()} End-to-end ID fora do padrão; ficam sem PSP e sem data da transação.")
    b["ISPB de origem"] = np.where(ok, e2e.str[1:9], "")
    b["PSP de origem"] = [ISPB_NOMES.get(x, f"ISPB {x}") if x else "Não identificado"
                          for x in b["ISPB de origem"]]
    dt_utc = pd.to_datetime(e2e.str[9:21].where(ok), format="%Y%m%d%H%M", errors="coerce")
    b["Transação (Brasília)"] = dt_utc - pd.Timedelta(hours=3)
    b["Hora da transação"] = b["Transação (Brasília)"].dt.hour
    b["Dias até o MED"] = (b["Abertura"] - b["Transação (Brasília)"].dt.normalize()).dt.days
    b["Tempo até o MED"] = b["Dias até o MED"].map(faixa_tempo)

    aberto = b["Situação"].eq("Em aberto")
    sla = df["Prazo/SLA"].fillna("").str.strip()
    b["Prazo/SLA"] = np.where(aberto, sla, "")                   # nos fechados o texto não diz nada
    b["Dias para vencer"] = np.where(aberto, sla.map(prazo_em_dias), np.nan)

    b = b[~inval].copy()
    # repetição do E2E olhando a base inteira (não só o período)
    b["Notificações no E2E"] = b.groupby("End-to-end ID")["Identificador"].transform("count")
    b["Ativas no E2E"] = (b["Situação"].ne("Cancelada")).groupby(b["End-to-end ID"]).transform("sum")
    return b


def filtrar(b_total: pd.DataFrame, dias) -> pd.DataFrame:
    b = b_total if dias is None else b_total[b_total["Abertura"] >= HOJE - pd.Timedelta(days=dias - 1)]
    b = b[b["Abertura"] <= HOJE]
    return b.sort_values(["Abertura", "Cliente"], ascending=[False, True]).reset_index(drop=True).copy()


def historico_clientes(b_total: pd.DataFrame) -> pd.DataFrame:
    """Dias de histórico de cada cliente na base inteira (usados na média diária dele)."""
    prim = b_total.groupby("Cliente")["Abertura"].min()
    h = pd.DataFrame({"primeiro": prim})
    h["historico"] = (HOJE - h["primeiro"]).dt.days + 1
    h["dias_media"] = h["historico"].clip(lower=1)
    h["novo"] = h["historico"] < HISTORICO_MINIMO
    return h


# ======================================================================================
# 3. Pontos de atenção
# ======================================================================================
def regras():
    return [
        ("Pico do cliente", f"Dia em que o cliente recebeu {PICO_MULTIPLICADOR}x ou mais a média diária dele, "
                            f"com pelo menos {PICO_MINIMO} MEDs. A média considera só os dias desde o primeiro "
                            f"MED do cliente na base."),
        ("Cliente novo", f"Cliente com menos de {HISTORICO_MINIMO} dias de histórico na base e pelo menos "
                         f"{PICO_MINIMO} MEDs num mesmo dia. Sem histórico não dá para falar em média."),
        ("Lote do mesmo PSP", f"Mesmo PSP de origem com {LOTE_PSP_MINIMO} ou mais MEDs contra o mesmo cliente no "
                              f"mesmo dia, {LOTE_PSP_MULTIPLICADOR}x ou mais o normal desse PSP com esse cliente."),
        ("Valor repetido", f"Mesmo valor requerido {VALOR_REPETIDO_MINIMO} ou mais vezes no mesmo cliente e no "
                           f"mesmo dia."),
        ("E2E repetido", "A mesma transação (End-to-end ID) com mais de uma notificação não cancelada na base "
                         "inteira. Cancelada e reaberta não conta."),
        ("Sem valor bloqueado", f"Requerido a partir de R$ {br(VALOR_SEM_BLOQUEIO)} sem valor bloqueado registrado "
                                f"(ou menos de {BLOQUEIO_RESIDUAL:.0%} do requerido) na data da base. "
                                f"Canceladas ficam de fora."),
        ("Bloqueado maior que requerido", "O bloqueado na base é maior que o requerido. Costuma acontecer quando "
                                          "o mesmo E2E tem outra notificação. Conferir no Backoffice."),
        ("Valor alto", f"Requerido a partir de R$ {br(VALOR_ALTO)}."),
        ("Fora do prazo de 80 dias", f"MED aberto mais de {PRAZO_MED_DIAS} dias depois da transação notificada. "
                                     f"No MED 2.0 a notificação pode ser de uma transação seguinte, e o prazo conta "
                                     f"da transação original."),
        ("Mesmo dia da transação", "MED aberto no mesmo dia da transação, com valor acima de R$ 1.000."),
        ("Madrugada", f"Transação entre {MADRUGADA[0]}h e {MADRUGADA[1]}h59 (Brasília) em casos de Golpe, Coação "
                      f"ou Conta Invadida, acima de R$ 500."),
        ("Coação / Violência em aberto", "Caso de coação ou violência ainda sem resposta. Priorizar."),
        ("Vencido ou vencendo", f"Em aberto, vencido ou com {VENCENDO_DIAS} dias ou menos para vencer."),
        ("Sem cliente", "Notificação sem nome de cliente na base."),
    ]


SINAIS_DE_GRUPO = ["Pico do cliente", "Cliente novo", "Lote do mesmo PSP", "Valor repetido"]


def marcar_alertas(b: pd.DataFrame, hist: pd.DataFrame):
    flags = {r[0]: pd.Series(False, index=b.index) for r in regras()}
    chave = pd.MultiIndex.from_frame(b[["Cliente", "Abertura"]])

    # pico do cliente / cliente novo
    dia_cli = b.groupby(["Cliente", "Abertura"]).size().rename("qtd").reset_index()
    tot = b.groupby("Cliente").size()
    dia_cli["media"] = dia_cli["Cliente"].map(tot / hist["dias_media"])
    dia_cli["novo"] = dia_cli["Cliente"].map(hist["novo"]).fillna(False)
    dia_cli["mult"] = dia_cli["qtd"] / dia_cli["media"]
    grandes = dia_cli["qtd"] >= PICO_MINIMO
    picos = dia_cli[grandes & ~dia_cli["novo"] & (dia_cli["mult"] >= PICO_MULTIPLICADOR)]
    novos = dia_cli[grandes & dia_cli["novo"]]
    flags["Pico do cliente"] = pd.Series(chave.isin(pd.MultiIndex.from_frame(picos[["Cliente", "Abertura"]])),
                                         index=b.index)
    flags["Cliente novo"] = pd.Series(chave.isin(pd.MultiIndex.from_frame(novos[["Cliente", "Abertura"]])),
                                      index=b.index)

    # lote do mesmo PSP
    lote = b.groupby(["Cliente", "Abertura", "PSP de origem"])["Identificador"].transform("count")
    normal = b.groupby(["Cliente", "PSP de origem"])["Identificador"].transform("count") / \
        b["Cliente"].map(hist["dias_media"])
    flags["Lote do mesmo PSP"] = (lote >= LOTE_PSP_MINIMO) & (lote >= LOTE_PSP_MULTIPLICADOR * normal)
    lotes = (b[flags["Lote do mesmo PSP"]].groupby(["Abertura", "Cliente", "PSP de origem"])
             .agg(qtd=("Identificador", "count"), valor=("Requerido", "sum")).reset_index())

    # valor repetido
    rep = b.groupby(["Cliente", "Abertura", "Requerido"])["Identificador"].transform("count")
    flags["Valor repetido"] = rep >= VALOR_REPETIDO_MINIMO
    repetidos = (b[flags["Valor repetido"]].groupby(["Abertura", "Cliente", "Requerido"])
                 .agg(qtd=("Identificador", "count")).reset_index())

    aberto = b["Situação"].eq("Em aberto")
    flags["E2E repetido"] = (b["Ativas no E2E"] > 1) & b["Situação"].ne("Cancelada")
    flags["Sem valor bloqueado"] = b["Sem saldo"].eq("Sim") & (b["Requerido"] >= VALOR_SEM_BLOQUEIO)
    flags["Bloqueado maior que requerido"] = b["Bloqueado na base"] > b["Requerido"] + 0.005
    flags["Valor alto"] = b["Requerido"] >= VALOR_ALTO
    flags["Fora do prazo de 80 dias"] = b["Dias até o MED"] > PRAZO_MED_DIAS
    flags["Mesmo dia da transação"] = (b["Dias até o MED"] <= 0) & (b["Requerido"] > 1000)
    tipos_mad = b["Tipo"].str.contains("Golpe|Coação|Coacao|Invadida", case=False, regex=True)
    flags["Madrugada"] = b["Hora da transação"].between(*MADRUGADA) & tipos_mad & (b["Requerido"] > 500)
    flags["Coação / Violência em aberto"] = b["Tipo"].str.contains("Coação|Coacao", case=False) & aberto
    flags["Vencido ou vencendo"] = aberto & (b["Dias para vencer"] <= VENCENDO_DIAS)
    flags["Sem cliente"] = b["Cliente"].eq(SEM_CLIENTE)

    nomes = pd.DataFrame(flags)
    b["Pontos de atenção"] = nomes.apply(lambda r: "; ".join(k for k, v in r.items() if v), axis=1)
    b["Qtd pontos"] = nomes.sum(axis=1)
    b["Olhar um a um"] = np.where(nomes.drop(columns=SINAIS_DE_GRUPO).any(axis=1), "Sim", "Não")
    ordem = dict(ascending=[False, False])
    return (b, picos.sort_values(["Abertura", "qtd"], **ordem), novos.sort_values(["Abertura", "qtd"], **ordem),
            lotes.sort_values(["Abertura", "qtd"], **ordem), repetidos.sort_values(["Abertura", "qtd"], **ordem))


# ======================================================================================
# 4. Excel - apoio
# ======================================================================================
COLUNAS_BASE = ["Identificador", "End-to-end ID", "Cliente", "Tipo", "Status", "Situação", "Abertura",
                "Semana", "Mês", "Requerido", "Bloqueado", "Bloqueado na base", "% bloqueado", "Bloqueio",
                "Sem saldo", "Faixa de valor", "ISPB de origem", "PSP de origem", "Transação (Brasília)",
                "Hora da transação", "Dias até o MED", "Tempo até o MED", "Prazo/SLA", "Dias para vencer",
                "Notificações no E2E", "Ativas no E2E", "Pontos de atenção", "Qtd pontos", "Olhar um a um"]
COLUNAS_FILTRO = ["Filtro sem data", "Filtro"]

# células dos filtros no Painel (nome -> célula)
FILTROS = {
    "fCliente": "B7", "fDe": "D7", "fAte": "F7", "fMes": "H7", "fAno": "J7", "fTipo": "L7",
    "fSituacao": "B10", "fPSP": "D10", "fFaixa": "F10", "fAtencao": "H10",
}
COR_BARRA = "2E5C8A"
AMARELO = PatternFill("solid", fgColor="FFF4CE")


class Livro:
    def __init__(self, b_total: pd.DataFrame, b_periodo: pd.DataFrame, hist: pd.DataFrame):
        self.wb = Workbook()
        self.b = b_total[COLUNAS_BASE].sort_values(["Abertura", "Cliente"], ascending=[False, True]) \
            .reset_index(drop=True)
        self.p = b_periodo            # só o período escolhido (listas fixas)
        self.hist = hist
        self.n = len(self.b) + 1
        self.col = {c: L(i + 1) for i, c in enumerate(COLUNAS_BASE + COLUNAS_FILTRO)}
        self.min_data = self.b["Abertura"].min()

    def R(self, c):
        return f"Base!${self.col[c]}$2:${self.col[c]}${self.n}"

    def cnt(self, *crit, sem_data=False):
        """COUNTIFS que sempre respeita os filtros do Painel."""
        f = self.R("Filtro sem data" if sem_data else "Filtro")
        return f"COUNTIFS({','.join([f, '1', *crit])})"

    def soma(self, col, *crit, sem_data=False):
        f = self.R("Filtro sem data" if sem_data else "Filtro")
        return f"SUMIFS({','.join([self.R(col), f, '1', *crit])})"


def EQ(ref):
    """Critério de igualdade exata para COUNTIFS/SUMIFS: textos com * ? ~ < > = não viram curinga."""
    return f'"="&SUBSTITUTE(SUBSTITUTE(SUBSTITUTE({ref},"~","~~"),"*","~*"),"?","~?")'


def DT(d):
    return f"DATE({d.year},{d.month},{d.day})"


def valor_celula(v):
    if v is None or v is pd.NaT:
        return None
    if isinstance(v, pd.Timestamp):
        return v.to_pydatetime()
    if isinstance(v, (float, np.floating)) and np.isnan(v):
        return None
    if isinstance(v, np.integer):
        return int(v)
    if isinstance(v, np.floating):
        return float(v)
    return v


def neutralizar_textos(wb, textos: set):
    """Texto vindo da base que começa com '=' é gravado como texto, nunca como fórmula."""
    perigosos = {t for t in textos if isinstance(t, str) and t.startswith("=")}
    if not perigosos:
        return
    for ws in wb.worksheets:
        for row in ws.iter_rows():
            for cell in row:
                if isinstance(cell.value, str) and cell.value in perigosos:
                    cell.data_type = "s"


def achar_logo(pasta: Path = UTILIDADE):
    """Logo na pasta Utilidade: primeiro um arquivo com 'empresa' no nome, depois 'logo', depois qualquer imagem."""
    if not pasta.is_dir():
        return None
    imagens = sorted(p for p in pasta.iterdir() if p.suffix.lower() in (".jpg", ".jpeg", ".png"))
    for chave in ("empresa", "logo"):
        for p in imagens:
            if chave in p.stem.lower():
                return p
    return imagens[0] if imagens else None


def por_logo(ws, logo, ancora, altura=34):
    if logo is None:
        return
    try:
        from openpyxl.drawing.image import Image as XLImage
        img = XLImage(str(logo))
    except Exception:            # Pillow não instalado ou imagem ilegível
        return
    prop = altura / img.height
    img.height, img.width = altura, int(img.width * prop)
    ws.add_image(img, ancora)


def titulo(ws, t, sub, logo=None):
    ws["A1"] = t
    ws["A1"].font = F(bold=True, size=14, color=AZUL)
    ws["A2"] = sub
    ws["A2"].font = F(size=9, italic=True, color=CINZA)
    ws.row_dimensions[1].height = 28
    ws.sheet_view.showGridLines = False
    por_logo(ws, logo, "F1", altura=30)


def cabecalho(ws, linha, nomes, larguras=None, col0=1, fixos=()):
    for i, n in enumerate(nomes):
        c = ws.cell(linha, col0 + i, n)
        c.font = F(bold=True, color="FFFFFF", size=10, italic=n in fixos)
        c.fill = PatternFill("solid", fgColor="5F6B7A") if n in fixos else CAB
        c.border = BORDA
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    ws.row_dimensions[linha].height = 30
    if larguras:
        for i, w in enumerate(larguras):
            ws.column_dimensions[L(col0 + i)].width = w


def linhas(ws, r0, r1, ncol, formatos, col0=1, zebra=True):
    for r in range(r0, r1 + 1):
        for j in range(ncol):
            c = ws.cell(r, col0 + j)
            c.font = F(size=10)
            c.border = BORDA
            if zebra and (r - r0) % 2 == 1:
                c.fill = CLARO
            fmt = formatos.get(j + 1)
            if fmt:
                c.number_format = fmt


def nota(ws, cel, txt):
    ws[cel] = txt
    ws[cel].font = F(size=9, italic=True, color=CINZA)


# --------------------------------------------------------------------------------------
# Gráficos: sem linhas de grade, título sem sobreposição, rótulos de dados, cor única
# --------------------------------------------------------------------------------------
def _texto(sz, negrito=False, cor="404040"):
    cp = CharacterProperties(sz=sz, b=negrito, solidFill=cor)
    return RichText(p=[Paragraph(pPr=ParagraphProperties(defRPr=cp), endParaRPr=cp)])


def _titulo(txt):
    cp = CharacterProperties(sz=1100, b=True, solidFill=AZUL)
    para = Paragraph(pPr=ParagraphProperties(defRPr=cp), r=[RegularTextRun(rPr=cp, t=txt)])
    return Title(tx=Text(rich=RichText(p=[para])), overlay=False)


def grafico_barras(aba, col_cat, col_val, r0, r1, titulo_txt, horizontal=False, fmt="#,##0;-#,##0;;"):
    g = BarChart()
    g.type = "bar" if horizontal else "col"
    g.add_data(Reference(aba, min_col=col_val, min_row=r0, max_row=r1), titles_from_data=False)
    g.set_categories(Reference(aba, min_col=col_cat, min_row=r0, max_row=r1))
    g.title = _titulo(titulo_txt)
    g.legend = None
    g.roundedCorners = False
    g.width, g.height = 12.3, 7.5
    g.gapWidth = 60
    g.varyColors = False
    s = g.series[0]
    s.graphicalProperties.solidFill = COR_BARRA
    s.graphicalProperties.line.solidFill = COR_BARRA
    s.dLbls = DataLabelList()
    s.dLbls.showVal = True
    for k in ("showSerName", "showCatName", "showLegendKey", "showPercent"):
        setattr(s.dLbls, k, False)
    s.dLbls.numFmt = fmt
    s.dLbls.position = "outEnd"
    s.dLbls.txPr = _texto(800, cor="1F3A5F")
    # eixo de valores escondido (os rótulos já mostram os números) e sem linhas de grade
    g.y_axis.majorGridlines = None
    g.y_axis.delete = True
    g.x_axis.delete = False
    g.x_axis.majorGridlines = None
    g.x_axis.txPr = _texto(800)
    g.x_axis.tickLblPos = "low"
    if horizontal:
        g.x_axis.scaling.orientation = "maxMin"     # maior em cima
    return g


# ======================================================================================
# 5. Abas
# ======================================================================================
def aba_listas(lv: Livro):
    """Listas usadas nos filtros (aba escondida)."""
    ws = lv.wb.create_sheet("Listas")
    b = lv.b
    listas = {
        "Cliente": sorted(b["Cliente"].unique()),
        "Mês": sorted(b["Mês"].unique()),
        "Ano": sorted(b["Abertura"].dt.year.unique().tolist()),
        "Tipo": sorted(b["Tipo"].unique()),
        "Situação": ["Em aberto", "Encerrada", "Cancelada"] +
                    (["Outro status"] if (b["Situação"] == "Outro status").any() else []),
        "PSP de origem": sorted(b["PSP de origem"].unique()),
        "Faixa de valor": sorted(b["Faixa de valor"].unique()),
        "Atenção": ["Sim", "Para olhar um a um"],
    }
    refs = {}
    for j, (nome, vals) in enumerate(listas.items(), 1):
        ws.cell(1, j, nome)
        ws.cell(2, j, "Todos")
        for k, v in enumerate(vals):
            ws.cell(3 + k, j, int(v) if nome == "Ano" else v)
        refs[nome] = f"Listas!${L(j)}$2:${L(j)}${2 + len(vals)}"
    ws.sheet_state = "hidden"
    return refs


def aba_base(lv: Livro):
    ws = lv.wb.create_sheet("Base")
    cols = COLUNAS_BASE + COLUNAS_FILTRO
    ws.append(cols)
    c = lv.col
    for i, r in enumerate(lv.b.itertuples(index=False), start=2):
        linha = [valor_celula(v) for v in r]
        comum = (f'OR(fCliente="Todos",{c["Cliente"]}{i}=fCliente),'
                 f'OR(fTipo="Todos",{c["Tipo"]}{i}=fTipo),'
                 f'OR(fSituacao="Todos",{c["Situação"]}{i}=fSituacao),'
                 f'OR(fPSP="Todos",{c["PSP de origem"]}{i}=fPSP),'
                 f'OR(fFaixa="Todos",{c["Faixa de valor"]}{i}=fFaixa),'
                 f'OR(fAtencao="Todos",AND(fAtencao="Sim",{c["Qtd pontos"]}{i}>0),'
                 f'AND(fAtencao="Para olhar um a um",{c["Olhar um a um"]}{i}="Sim"))')
        datas = (f'OR(fDe="",{c["Abertura"]}{i}>=fDe),OR(fAte="",{c["Abertura"]}{i}<=fAte),'
                 f'OR(fMes="Todos",{c["Mês"]}{i}=fMes),OR(fAno="Todos",YEAR({c["Abertura"]}{i})=fAno)')
        linha.append(f"=IF(AND({comum}),1,0)")
        linha.append(f"=IF(AND({comum},{datas}),1,0)")
        ws.append(linha)
    fmts = {"Abertura": DATA, "Semana": DATA, "Requerido": BRL, "Bloqueado": BRL, "Bloqueado na base": BRL,
            "% bloqueado": PCT, "Transação (Brasília)": DATAHORA}
    larg = {"Identificador": 38, "End-to-end ID": 36, "Cliente": 32, "Tipo": 24,
            "PSP de origem": 24, "Pontos de atenção": 48, "Transação (Brasília)": 17}
    for i, cn in enumerate(cols, 1):
        ws.column_dimensions[L(i)].width = larg.get(cn, max(11, len(cn) + 3))
        if cn in fmts:
            for (cell,) in ws.iter_rows(min_row=2, max_row=lv.n, min_col=i, max_col=i):
                cell.number_format = fmts[cn]
    for row in ws.iter_rows(min_row=1, max_row=lv.n):
        for cell in row:
            cell.font = F(size=10, bold=cell.row == 1, color="FFFFFF" if cell.row == 1 else "000000")
    t = Table(displayName="tbMED", ref=f"A1:{L(len(cols))}{lv.n}")
    t.tableStyleInfo = TableStyleInfo(name="TableStyleMedium2", showRowStripes=True)
    ws.add_table(t)
    ws.freeze_panes = "D2"


def aba_calc(lv: Livro):
    """Tabelas que alimentam os gráficos do Painel e mudam com os filtros (aba escondida)."""
    ws = lv.wb.create_sheet("Calc")
    A = lv.R("Abertura")
    pos = {}

    # dias: 14 dias até a data final do filtro
    ws["A1"] = "Dia"; ws["B1"] = "MEDs"
    for k in range(14):
        r = 2 + k
        ws.cell(r, 1, f"=Painel!$P$2-{13 - k}").number_format = "dd/mm"
        ws.cell(r, 2, "=" + lv.cnt(A, f"A{r}"))
    pos["dia"] = (2, 15)

    def lista(col, rotulo, valores, crit_col, texto=True):
        ws.cell(1, col, rotulo); ws.cell(1, col + 1, "MEDs")
        for k, v in enumerate(valores):
            r = 2 + k
            ws.cell(r, col, v)
            ref = f"{L(col)}{r}"
            ws.cell(r, col + 1, "=" + lv.cnt(lv.R(crit_col), EQ(ref) if texto else ref))
        return 2, 1 + len(valores)

    pos["mes"] = lista(4, "Mês", sorted(lv.b["Mês"].unique()), "Mês")
    pos["tipo"] = lista(7, "Tipo", lv.b["Tipo"].value_counts().index.tolist(), "Tipo")
    pos["hora"] = lista(10, "Hora", list(range(24)), "Hora da transação", texto=False)
    for r in range(2, 26):
        ws.cell(r, 10).number_format = '00"h"'
    pos["tempo"] = lista(13, "Tempo até o MED", sorted(lv.b["Tempo até o MED"].unique()), "Tempo até o MED")
    pos["faixa"] = lista(16, "Faixa de valor", sorted(lv.b["Faixa de valor"].unique()), "Faixa de valor")

    def ranking(col, rotulo, valores, crit_col, top=10):
        """Ranking dinâmico (top N) sem funções novas do Excel: contagem + desempate pela linha."""
        ws.cell(1, col, rotulo); ws.cell(1, col + 1, "Contagem")
        n = len(valores)
        for k, v in enumerate(valores):
            r = 2 + k
            ws.cell(r, col, v)
            ws.cell(r, col + 1, f"={lv.cnt(lv.R(crit_col), EQ(f'{L(col)}{r}'))}+ROW()/1000000")
        rng_n = f"${L(col)}$2:${L(col)}${1 + n}"
        rng_v = f"${L(col + 1)}$2:${L(col + 1)}${1 + n}"
        ws.cell(1, col + 2, f"Top {top}"); ws.cell(1, col + 3, "MEDs")
        for k in range(min(top, n)):
            r = 2 + k
            ws.cell(r, col + 3, f"=INT(LARGE({rng_v},{k + 1}))")
            ws.cell(r, col + 2, f'=IF({L(col + 3)}{r}=0,"",INDEX({rng_n},MATCH(LARGE({rng_v},{k + 1}),{rng_v},0)))')
        return (col + 2, col + 3, 2, 1 + min(top, n)), rng_v

    pos["clientes"], pos["cli_cont"] = ranking(19, "Cliente", sorted(lv.b["Cliente"].unique()), "Cliente")
    pos["psp"], _ = ranking(24, "PSP de origem", sorted(lv.b["PSP de origem"].unique()), "PSP de origem")
    ws.sheet_state = "hidden"
    return pos


def aba_painel(lv: Livro, refs, calc, nome_base, hora_txt, destaques, logo):
    ws = lv.wb.create_sheet("Painel", 0)
    ws.sheet_view.showGridLines = False
    for c, w in zip("ABCDEFGHIJKLMNOP", [2, 21, 2, 21, 2, 21, 2, 21, 2, 21, 2, 21, 2, 2, 14, 12]):
        ws.column_dimensions[c].width = w
    ws.row_dimensions[1].height = 34
    por_logo(ws, logo, "B1", altura=40)
    ws["F1"] = "MED - Notificações de Infração recebidas"
    ws["F1"].font = F(bold=True, size=18, color=AZUL)
    ws["F1"].alignment = Alignment(vertical="center")
    nota(ws, "F2", f"Extração: {hora_txt}   |   Gerado em {datetime.now():%d/%m/%Y %H:%M}   |   Arquivo: {nome_base}")
    nota(ws, "F3", f"Período escolhido ao gerar: {PERIODO_TXT} ({INICIO:%d/%m/%Y} a {HOJE:%d/%m/%Y}). "
                   f"Mude os filtros abaixo para recalcular.")

    # apoio (colunas O e P): data final efetiva, data inicial efetiva
    ws["O1"] = "Data da base"; ws["P1"] = HOJE.to_pydatetime()
    # data final e inicial efetivas: combinam De/Até, mês e ano escolhidos, dentro do que existe na base
    ini_base = DT(lv.min_data)
    ws["O2"] = "Data final"
    ws["P2"] = ('=MIN($P$1,IF(fAte="",$P$1,fAte),'
                'IF(fMes="Todos",$P$1,DATE(LEFT(fMes,4),RIGHT(fMes,2)+1,0)),'
                'IF(fAno="Todos",$P$1,DATE(fAno,12,31)))')
    ws["O3"] = "Data inicial"
    ws["P3"] = (f'=MAX({ini_base},IF(fDe="",{ini_base},fDe),'
                f'IF(fMes="Todos",{ini_base},DATE(LEFT(fMes,4),RIGHT(fMes,2),1)),'
                f'IF(fAno="Todos",{ini_base},DATE(fAno,1,1)))')
    for r in (1, 2, 3):
        ws[f"P{r}"].number_format = DATA
        ws[f"O{r}"].font = F(size=8, color=CINZA); ws[f"P{r}"].font = F(size=8, color=CINZA)

    # ---- filtros
    ws["B5"] = "Filtros"
    ws["B5"].font = F(bold=True, size=12, color=AZUL)
    nota(ws, "D5", "Escolha na lista. 'Todos' não filtra. Datas em dd/mm/aaaa; deixe em branco para não limitar.")
    rotulos = {"fCliente": "Cliente", "fDe": "Data de", "fAte": "Data até", "fMes": "Mês (aaaa-mm)",
               "fAno": "Ano", "fTipo": "Tipo de infração", "fSituacao": "Situação", "fPSP": "PSP de origem",
               "fFaixa": "Faixa de valor", "fAtencao": "Pontos de atenção"}
    lista_de = {"fCliente": "Cliente", "fMes": "Mês", "fAno": "Ano", "fTipo": "Tipo", "fSituacao": "Situação",
                "fPSP": "PSP de origem", "fFaixa": "Faixa de valor", "fAtencao": "Atenção"}
    iniciais = {"fDe": INICIO.to_pydatetime(), "fAte": HOJE.to_pydatetime()}
    for nome, cel in FILTROS.items():
        col, lin = cel[0], int(cel[1:])
        ws[f"{col}{lin - 1}"] = rotulos[nome]
        ws[f"{col}{lin - 1}"].font = F(size=9, bold=True, color=CINZA)
        c = ws[cel]
        c.value = iniciais.get(nome, "Todos")
        c.fill = AMARELO
        c.border = BORDA
        c.font = F(size=10, bold=True)
        c.alignment = Alignment(horizontal="left", indent=1)
        if nome in lista_de:
            dv = DataValidation(type="list", formula1=f"={refs[lista_de[nome]]}", allow_blank=False,
                                showErrorMessage=True, errorTitle="Filtro", error="Escolha um item da lista.")
        else:
            c.number_format = DATA
            dv = DataValidation(type="date", operator="between", formula1="DATE(2020,1,1)",
                                formula2="DATE(2100,12,31)", allow_blank=True, showErrorMessage=True,
                                errorTitle="Data", error="Digite uma data no formato dd/mm/aaaa.")
        ws.add_data_validation(dv)
        dv.add(cel)
        lv.wb.defined_names[nome] = DefinedName(nome, attr_text=f"Painel!${col}${lin}")
    ws["J9"] = "Dias no filtro"
    ws["J9"].font = F(size=9, bold=True, color=CINZA)
    ws["J10"] = "=MAX(0,$P$2-$P$3+1)"
    ws["J10"].font = F(size=10, bold=True)
    ws["L9"] = "MEDs no filtro"
    ws["L9"].font = F(size=9, bold=True, color=CINZA)
    ws["L10"] = "=B13"
    ws["L10"].number_format = INT
    ws["L10"].font = F(size=10, bold=True)

    # ---- cartões
    A, Q, V, S = lv.R("Abertura"), "Requerido", "Bloqueado", lv.R("Situação")
    SS, P, DV = lv.R("Sem saldo"), lv.R("Qtd pontos"), lv.R("Dias para vencer")
    ini7, fim7 = '">="&($P$2-6)', '"<="&$P$2'
    ini14, fim14 = '">="&($P$2-13)', '"<="&($P$2-7)'
    cli_rng = calc["cli_cont"].replace("$", "")
    cartoes = [
        ("B", 12, "MEDs no filtro", "=" + lv.cnt(), INT,
         "Média por dia", "=IFERROR(B13/$J$10,0)", "0.0"),
        ("D", 12, "Valor requerido", "=" + lv.soma(Q), BRL0,
         "Sem contar canceladas", "=" + lv.soma(Q, S, '"<>Cancelada"'), BRL0),
        ("F", 12, "Valor bloqueado", "=" + lv.soma(V), BRL0, "% do requerido", "=IFERROR(F13/D13,0)", PCT),
        ("H", 12, "Sem valor bloqueado", "=" + lv.cnt(SS, '"Sim"'), INT, "% dos MEDs", "=IFERROR(H13/B13,0)", PCT),
        ("J", 12, "Em aberto", "=" + lv.cnt(S, '"Em aberto"'), INT,
         f"Vencidos ou vencem em {VENCENDO_DIAS}d", "=" + lv.cnt(S, '"Em aberto"', DV, f'"<={VENCENDO_DIAS}"'),
         INT),
        ("L", 12, "Com ponto de atenção", "=" + lv.cnt(P, '">0"'), INT,
         "Para olhar um a um", "=" + lv.cnt(lv.R("Olhar um a um"), '"Sim"'), INT),
        ("B", 17, "MEDs últimos 7 dias", "=" + lv.cnt(A, ini7, A, fim7, sem_data=True), INT,
         "7 dias anteriores", "=" + lv.cnt(A, ini14, A, fim14, sem_data=True), INT),
        ("D", 17, "Variação semanal", '=IF(B20=0,"n/d",B18/B20-1)', PCT,
         "Requerido nos 7 dias", "=" + lv.soma(Q, A, ini7, A, fim7, sem_data=True), BRL0),
        ("F", 17, "MEDs na data final", "=" + lv.cnt(A, "$P$2"), INT,
         "Requerido na data final", "=" + lv.soma(Q, A, "$P$2"), BRL),
        ("H", 17, "Canceladas", "=" + lv.cnt(S, '"Cancelada"'), INT, "% dos MEDs", "=IFERROR(H18/B13,0)", PCT),
        ("J", 17, "Clientes com MED",
         f'=COUNTIF(Calc!{cli_rng},">=1")-IF({lv.cnt(lv.R("Cliente"), chr(34) + SEM_CLIENTE + chr(34))}>0,1,0)', INT,
         "Peso do maior cliente", f"=IFERROR(Calc!$V$2/B13,0)", PCT),
        ("L", 17, "Bloqueio integral", "=" + lv.cnt(lv.R("Bloqueio"), '"Integral"'), INT,
         "% dos MEDs", "=IFERROR(L18/B13,0)", PCT),
    ]
    for c, r1, rot, f1, fm1, rot2, f2, fm2 in cartoes:
        for rr in range(r1, r1 + 4):
            ws[f"{c}{rr}"].fill = CLARO
            ws[f"{c}{rr}"].alignment = Alignment(horizontal="left", indent=1)
        ws[f"{c}{r1}"] = rot; ws[f"{c}{r1}"].font = F(size=9, color=CINZA)
        ws[f"{c}{r1+1}"] = f1; ws[f"{c}{r1+1}"].font = F(size=16, bold=True, color=AZUL)
        ws[f"{c}{r1+1}"].number_format = fm1
        ws[f"{c}{r1+2}"] = rot2; ws[f"{c}{r1+2}"].font = F(size=8, color=CINZA)
        ws[f"{c}{r1+3}"] = f2; ws[f"{c}{r1+3}"].font = F(size=10, bold=True)
        ws[f"{c}{r1+3}"].number_format = fm2
    ws.row_dimensions[13].height = 24
    ws.row_dimensions[18].height = 24
    ws.conditional_formatting.add("D18", CellIsRule(operator="greaterThan", formula=["0.2"],
                                                    font=Font(name=FONTE, color="C00000", bold=True, size=16)))
    ws.conditional_formatting.add("H15", CellIsRule(operator="greaterThan", formula=["0.3"],
                                                    font=Font(name=FONTE, color="C00000", bold=True)))
    nota(ws, "B21", "A comparação semanal respeita os filtros, menos as datas: olha os 7 dias até a data final "
                    "e os 7 anteriores.")

    # ---- gráficos (todos seguem os filtros)
    cs = lv.wb["Calc"]
    g0 = 23
    d0, d1 = calc["dia"]
    graficos = [
        (grafico_barras(cs, 1, 2, d0, d1, "MEDs por dia - 14 dias até a data final"), f"B{g0}"),
        (grafico_barras(cs, 4, 5, *calc["mes"], "MEDs por mês"), f"H{g0}"),
        (grafico_barras(cs, 21, 22, *calc["clientes"][2:], "Top 10 clientes", horizontal=True), f"B{g0+16}"),
        (grafico_barras(cs, 7, 8, *calc["tipo"], "MEDs por tipo de infração", horizontal=True), f"H{g0+16}"),
        (grafico_barras(cs, 10, 11, *calc["hora"], "Hora da transação notificada (Brasília)"), f"B{g0+32}"),
        (grafico_barras(cs, 26, 27, *calc["psp"][2:], "Top 10 PSPs de origem", horizontal=True), f"H{g0+32}"),
        (grafico_barras(cs, 13, 14, *calc["tempo"], "Tempo entre a transação e o MED"), f"B{g0+48}"),
        (grafico_barras(cs, 16, 17, *calc["faixa"], "Faixa de valor requerido"), f"H{g0+48}"),
    ]
    for g, ancora in graficos:
        ws.add_chart(g, ancora)

    # ---- destaques (texto fixo do período escolhido)
    r = g0 + 65
    ws[f"B{r}"] = "Destaques do período escolhido ao gerar"
    ws[f"B{r}"].font = F(bold=True, size=12, color=AZUL)
    nota(ws, f"B{r+1}", "Texto fixo: não muda com os filtros.")
    for k, t in enumerate(destaques):
        ws[f"B{r+2+k}"] = f"•  {t}"
        ws[f"B{r+2+k}"].font = F(size=10)

    ws.page_setup.orientation = "landscape"
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.print_area = f"A1:M{r + 2 + len(destaques)}"


def textos_destaque(lv: Livro, hora_base, hora_conhecida):
    """Frases do período escolhido ao gerar."""
    b, bt = lv.p, lv.b
    i7, i14 = HOJE - pd.Timedelta(days=6), HOJE - pd.Timedelta(days=13)
    u = bt[(bt["Abertura"] >= i7) & (bt["Abertura"] <= HOJE)]
    a = bt[(bt["Abertura"] >= i14) & (bt["Abertura"] < i7)]
    txt = []
    top = b.loc[b["Cliente"] != SEM_CLIENTE, "Cliente"].value_counts()
    if len(top):
        txt.append(f"{top.index[0]} concentra {top.iat[0] / len(b):.0%} dos MEDs do período "
                   f"({br(top.iat[0])} de {br(len(b))}).")
    if bt["Abertura"].min() <= i14:
        if len(a):
            v = len(u) / len(a) - 1
            txt.append(f"Nos últimos 7 dias foram {br(len(u))} MEDs, {abs(v):.0%} {'a mais' if v >= 0 else 'a menos'} "
                       f"que nos 7 dias anteriores ({br(len(a))})."
                       + (f" O dia da base vai até {hora_base:%H:%M}." if hora_conhecida else ""))
            uc, ac = u["Cliente"].value_counts(), a["Cliente"].value_counts()
            dif = (uc - ac.reindex(uc.index).fillna(0)).sort_values(ascending=False)
            if len(dif) and dif.iat[0] > 0:
                n = dif.index[0]
                txt.append(f"Maior alta: {n}, de {int(ac.get(n, 0))} para {int(uc[n])} MEDs na comparação entre "
                           f"as duas semanas.")
        else:
            txt.append(f"Nos últimos 7 dias foram {br(len(u))} MEDs; nos 7 dias anteriores não houve nenhum.")
    sem = b.loc[b["Situação"] != "Cancelada", "Sem saldo"].eq("Sim").mean() if len(b) else 0
    txt.append(f"{sem:.0%} dos MEDs não cancelados estão sem valor bloqueado registrado (ou com menos de "
               f"{BLOQUEIO_RESIDUAL:.0%} do requerido) na data da base.")
    ab = bt[bt["Situação"] == "Em aberto"]
    if len(ab):
        venc = int((ab["Dias para vencer"] <= VENCENDO_DIAS).sum())
        txt.append(f"{len(ab)} notificações em aberto; {venc} vencidas ou vencendo em até {VENCENDO_DIAS} dias. "
                   f"Detalhe na aba Fila em aberto.")
    novos = [n for n in lv.hist[lv.hist["novo"]].index if n != SEM_CLIENTE and n in set(b["Cliente"])]
    if novos:
        lista = ", ".join(novos)
        txt.append(f"Começaram a receber MED há menos de {HISTORICO_MINIMO} dias: {lista}"
                   + ("" if lista.endswith(".") else "."))
    psp = b["PSP de origem"].value_counts()
    if len(psp):
        txt.append(f"{psp.index[0]} é o PSP de origem de {psp.iat[0] / len(b):.0%} das transações notificadas.")
    return txt


def aba_ultimos_dias(lv: Livro, logo):
    ws = lv.wb.create_sheet("Últimos dias")
    titulo(ws, f"MEDs dos últimos {DIAS_ULTIMOS} dias",
           "Segue os filtros do Painel. O dia da base pode estar incompleto (vai até a hora da extração).", logo)
    nomes = ["Dia", "MEDs", "Requerido", "Bloqueado", "% bloqueado", "Sem saldo",
             "Em aberto", "Canceladas", "Clientes com MED", "Ticket médio", "Com ponto de atenção"]
    cabecalho(ws, 4, nomes, [13, 9, 15, 15, 11, 10, 10, 11, 11, 13, 12], fixos=("Clientes com MED",))
    A, S = lv.R("Abertura"), lv.R("Situação")
    for k in range(DIAS_ULTIMOS):
        d = HOJE - pd.Timedelta(days=k)
        r = 5 + k
        ws.cell(r, 1, d.to_pydatetime())
        ws.cell(r, 2, "=" + lv.cnt(A, f"A{r}"))
        ws.cell(r, 3, "=" + lv.soma("Requerido", A, f"A{r}"))
        ws.cell(r, 4, "=" + lv.soma("Bloqueado", A, f"A{r}"))
        ws.cell(r, 5, f"=IFERROR(D{r}/C{r},0)")
        ws.cell(r, 6, "=" + lv.cnt(A, f"A{r}", lv.R("Sem saldo"), '"Sim"'))
        ws.cell(r, 7, "=" + lv.cnt(A, f"A{r}", S, '"Em aberto"'))
        ws.cell(r, 8, "=" + lv.cnt(A, f"A{r}", S, '"Cancelada"'))
        sub = lv.b.loc[lv.b["Abertura"] == d, "Cliente"]
        ws.cell(r, 9, int(sub[sub != SEM_CLIENTE].nunique()))
        ws.cell(r, 10, f"=IFERROR(C{r}/B{r},0)")
        ws.cell(r, 11, "=" + lv.cnt(A, f"A{r}", lv.R("Qtd pontos"), '">0"'))
    fim = 4 + DIAS_ULTIMOS
    linhas(ws, 5, fim, len(nomes), {1: DATA, 2: INT, 3: BRL, 4: BRL, 5: PCT, 6: INT, 7: INT,
                                     8: INT, 9: INT, 10: BRL, 11: INT})
    r = fim + 1
    ws.cell(r, 1, "Total")
    for l in "BCDFGHK":
        ws[f"{l}{r}"] = f"=SUM({l}5:{l}{fim})"
    ws[f"E{r}"] = f"=IFERROR(D{r}/C{r},0)"
    ws[f"J{r}"] = f"=IFERROR(C{r}/B{r},0)"
    linhas(ws, r, r, len(nomes), {2: INT, 3: BRL, 4: BRL, 5: PCT, 6: INT, 7: INT, 8: INT, 10: BRL, 11: INT},
           zebra=False)
    for j in range(1, len(nomes) + 1):
        ws.cell(r, j).font = F(size=10, bold=True)
    ws.conditional_formatting.add(f"B5:B{fim}", DataBarRule(start_type="num", start_value=0,
                                                            end_type="max", color="5B8DB8"))
    nota(ws, f"A{r+1}", "Colunas de cabeçalho cinza são fixas (calculadas ao gerar) e não mudam com os filtros.")

    r0 = r + 5
    ws.cell(r0 - 1, 1, "Clientes nos últimos 7 dias (quantidade de MEDs por dia)").font = F(bold=True, size=11,
                                                                                          color=AZUL)
    ult7 = [HOJE - pd.Timedelta(days=i) for i in range(6, -1, -1)]
    cli = lv.b[lv.b["Abertura"] >= ult7[0]]["Cliente"].value_counts().index.tolist()
    cabecalho(ws, r0, ["Cliente"] + [d.strftime("%d/%m") for d in ult7] + ["Total 7 dias", "Média diária"],
              fixos=("Média diária",))
    ws.column_dimensions["A"].width = 34
    C = lv.R("Cliente")
    media = (lv.b.groupby("Cliente").size() / lv.hist["dias_media"]).to_dict()
    for k, c in enumerate(cli):
        rr = r0 + 1 + k
        ws.cell(rr, 1, c)
        for j, d in enumerate(ult7):
            ws.cell(rr, 2 + j, "=" + lv.cnt(C, EQ(f"$A{rr}"), A, DT(d)))
        ws.cell(rr, 9, f"=SUM(B{rr}:H{rr})")
        ws.cell(rr, 10, float(media.get(c, 0)))
    if cli:
        rf = r0 + len(cli)
        linhas(ws, r0 + 1, rf, 10, {**{j: INT for j in range(2, 10)}, 10: "0.0"})
        ws.conditional_formatting.add(
            f"B{r0+1}:H{rf}",
            FormulaRule(formula=[f"AND(B{r0+1}>={PICO_MINIMO},B{r0+1}>={PICO_MULTIPLICADOR}*$J{r0+1})"],
                        fill=ALERTA))
        nota(ws, f"A{rf+1}", f"Em vermelho: dia com {PICO_MINIMO} ou mais MEDs e {PICO_MULTIPLICADOR}x ou mais a "
                             f"média diária do cliente (média desde o primeiro MED dele na base).")
    else:
        ws.cell(r0 + 1, 1, "Nenhum MED nos últimos 7 dias.")

    # ---- mesma visão por valor requerido (R$), logo abaixo da tabela de quantidade
    rf_qtd = r0 + max(len(cli), 1)
    v0 = rf_qtd + 5
    ws.cell(v0 - 1, 1, "Clientes nos últimos 7 dias (valor requerido por dia, em R$)").font = F(bold=True, size=11,
                                                                                             color=AZUL)
    janela = lv.b[(lv.b["Abertura"] >= ult7[0]) & (lv.b["Abertura"] <= HOJE)]
    cli_v = janela.groupby("Cliente")["Requerido"].sum().sort_values(ascending=False).index.tolist()
    cabecalho(ws, v0, ["Cliente"] + [d.strftime("%d/%m") for d in ult7] +
              ["Total 7 dias", "Média diária", "Bloqueado 7 dias", "% bloqueado"], fixos=("Média diária",))
    for col in "BCDEFGHIJKL":                      # largura para caber valores em reais
        ws.column_dimensions[col].width = max(ws.column_dimensions[col].width or 0, 14)
    media_v = (lv.b.groupby("Cliente")["Requerido"].sum() / lv.hist["dias_media"]).to_dict()
    ini7 = f'">="&{DT(ult7[0])}'
    fim7 = f'"<="&{DT(HOJE)}'
    for k, c in enumerate(cli_v):
        rr = v0 + 1 + k
        ws.cell(rr, 1, c)
        for j, d in enumerate(ult7):
            ws.cell(rr, 2 + j, "=" + lv.soma("Requerido", C, EQ(f"$A{rr}"), A, DT(d)))
        ws.cell(rr, 9, f"=SUM(B{rr}:H{rr})")
        ws.cell(rr, 10, round(float(media_v.get(c, 0)), 2))
        ws.cell(rr, 11, "=" + lv.soma("Bloqueado", C, EQ(f"$A{rr}"), A, ini7, A, fim7))
        ws.cell(rr, 12, f"=IFERROR(K{rr}/I{rr},0)")
    if cli_v:
        vf = v0 + len(cli_v)
        fmt_v = {**{j: BRL0 for j in range(2, 12)}, 12: PCT}
        linhas(ws, v0 + 1, vf, 12, fmt_v)
        # linha de total do dia
        tt = vf + 1
        ws.cell(tt, 1, "Total do dia")
        for j in range(2, 12):
            if j == 10:
                continue
            ws.cell(tt, j, f"=SUM({L(j)}{v0+1}:{L(j)}{vf})")
        ws.cell(tt, 12, f"=IFERROR(K{tt}/I{tt},0)")
        dupla = Border(top=Side(style="medium", color=AZUL), bottom=fino, left=fino, right=fino)
        for j in range(1, 13):
            cel = ws.cell(tt, j)
            cel.font = F(size=10, bold=True, color=AZUL)
            cel.fill = PatternFill("solid", fgColor="DCE6F1")
            cel.border = dupla
            if fmt_v.get(j):
                cel.number_format = fmt_v[j]
        ws.conditional_formatting.add(
            f"B{v0+1}:H{vf}",
            FormulaRule(formula=[f"AND(B{v0+1}>={PICO_VALOR_MINIMO},B{v0+1}>={PICO_MULTIPLICADOR}*$J{v0+1})"],
                        fill=ALERTA, font=Font(name=FONTE, size=10, bold=True, color="C00000")))
        ws.conditional_formatting.add(f"I{v0+1}:I{vf}", DataBarRule(start_type="num", start_value=0,
                                                                      end_type="max", color="5B8DB8"))
        ws.conditional_formatting.add(f"L{v0+1}:L{vf}", CellIsRule(operator="lessThan", formula=["0.1"],
                                                                   font=Font(name=FONTE, size=10, color="C00000")))
        nota(ws, f"A{tt+1}", f"Ordenado pelo valor dos últimos 7 dias. Em vermelho: dia com R$ {br(PICO_VALOR_MINIMO)} "
                             f"ou mais e {PICO_MULTIPLICADOR}x ou mais a média diária do cliente. % bloqueado em "
                             f"vermelho: menos de 10% do valor requerido ficou bloqueado.")
    else:
        ws.cell(v0 + 1, 1, "Nenhum MED nos últimos 7 dias.")
    ws.freeze_panes = "B5"
    ws.page_setup.orientation = "landscape"
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0
    ws.sheet_properties.pageSetUpPr.fitToPage = True


def semana_parcial(seg):
    return seg < INICIO or seg + pd.Timedelta(days=6) > HOJE


def aba_consolidado(lv: Livro, logo):
    ws = lv.wb.create_sheet("Consolidado")
    titulo(ws, f"Consolidado - {PERIODO_TXT.lower()}", "Por mês, por semana e por dia. Segue os filtros do Painel.",
           logo)
    nomes = ["Período", "MEDs", "Requerido", "Bloqueado", "% bloqueado", "Sem saldo",
             "% sem saldo", "Canceladas", "Ticket médio", "Observação"]
    larg = [14, 9, 16, 16, 11, 10, 10, 11, 13, 30]
    fm = {2: INT, 3: BRL, 4: BRL, 5: PCT, 6: INT, 7: PCT, 8: INT, 9: BRL}
    S, SS = lv.R("Situação"), lv.R("Sem saldo")

    def bloco(r0, rotulo, chave_col, valores, fmt_periodo, texto=False, obs=None):
        ws.cell(r0 - 1, 1, rotulo).font = F(bold=True, size=11, color=AZUL)
        cabecalho(ws, r0, nomes, larg)
        K = lv.R(chave_col)
        for k, v in enumerate(valores):
            r = r0 + 1 + k
            ws.cell(r, 1, v)
            crit = EQ(f"A{r}") if texto else f"A{r}"
            ws.cell(r, 2, "=" + lv.cnt(K, crit))
            ws.cell(r, 3, "=" + lv.soma("Requerido", K, crit))
            ws.cell(r, 4, "=" + lv.soma("Bloqueado", K, crit))
            ws.cell(r, 5, f"=IFERROR(D{r}/C{r},0)")
            ws.cell(r, 6, "=" + lv.cnt(K, crit, SS, '"Sim"'))
            ws.cell(r, 7, f"=IFERROR(F{r}/B{r},0)")
            ws.cell(r, 8, "=" + lv.cnt(K, crit, S, '"Cancelada"'))
            ws.cell(r, 9, f"=IFERROR(C{r}/B{r},0)")
            if obs:
                ws.cell(r, 10, obs(v))
        rf = r0 + len(valores)
        linhas(ws, r0 + 1, rf, len(nomes), {1: fmt_periodo, **fm})
        return rf

    meses = sorted(lv.p["Mês"].dropna().unique())
    mf = bloco(5, "Por mês", "Mês", meses, "@", texto=True)
    semanas = pd.date_range(INICIO - pd.Timedelta(days=INICIO.weekday()), HOJE, freq="7D")

    def obs_sem(v):
        seg = pd.Timestamp(v)
        if not semana_parcial(seg):
            return None
        ini, fim = max(seg, INICIO), min(seg + pd.Timedelta(days=6), HOJE)
        return f"Semana parcial ({(fim - ini).days + 1} dias)"

    sf = bloco(mf + 4, "Por semana (início na segunda-feira)", "Semana",
               [s.to_pydatetime() for s in semanas], DATA, obs=obs_sem)
    dias = pd.date_range(INICIO, HOJE, freq="D")
    bloco(sf + 4, "Por dia", "Abertura", [d.to_pydatetime() for d in dias], DATA,
          obs=lambda v: "Dia da base (pode estar incompleto)" if pd.Timestamp(v) == HOJE else None)


def aba_dimensao(lv: Livro, ws, r0, rotulo, coluna, valores, col0=1, larg_rotulo=30, texto=True):
    ws.cell(r0 - 1, col0, rotulo).font = F(bold=True, size=11, color=AZUL)
    nomes = [coluna, "MEDs", "% dos MEDs", "Requerido", "Bloqueado", "% bloqueado",
             "Sem saldo", "% sem saldo", "Ticket médio"]
    cabecalho(ws, r0, nomes, [larg_rotulo, 9, 10, 16, 16, 11, 10, 10, 13], col0=col0)
    K, SS = lv.R(coluna), lv.R("Sem saldo")
    c = lambda j: L(col0 + j)
    rf = r0 + len(valores)
    for k, v in enumerate(valores):
        r = r0 + 1 + k
        ws.cell(r, col0, v)
        a = EQ(f"{c(0)}{r}") if texto else f"{c(0)}{r}"
        ws.cell(r, col0 + 1, "=" + lv.cnt(K, a))
        ws.cell(r, col0 + 2, f"=IFERROR({c(1)}{r}/SUM(${c(1)}${r0+1}:${c(1)}${rf}),0)")
        ws.cell(r, col0 + 3, "=" + lv.soma("Requerido", K, a))
        ws.cell(r, col0 + 4, "=" + lv.soma("Bloqueado", K, a))
        ws.cell(r, col0 + 5, f"=IFERROR({c(4)}{r}/{c(3)}{r},0)")
        ws.cell(r, col0 + 6, "=" + lv.cnt(K, a, SS, '"Sim"'))
        ws.cell(r, col0 + 7, f"=IFERROR({c(6)}{r}/{c(1)}{r},0)")
        ws.cell(r, col0 + 8, f"=IFERROR({c(3)}{r}/{c(1)}{r},0)")
    linhas(ws, r0 + 1, rf, len(nomes), {2: INT, 3: PCT, 4: BRL, 5: BRL, 6: PCT, 7: INT, 8: PCT, 9: BRL},
           col0=col0)
    ws.conditional_formatting.add(f"{c(1)}{r0+1}:{c(1)}{rf}",
                                  DataBarRule(start_type="num", start_value=0, end_type="max", color="5B8DB8"))
    return r0, rf


def aba_clientes(lv: Livro, logo):
    ws = lv.wb.create_sheet("Clientes")
    titulo(ws, "MEDs por cliente", "Segue os filtros do Painel. Ordenado pela quantidade de MEDs no período "
                                   "escolhido ao gerar.", logo)
    ordem = lv.p["Cliente"].value_counts()
    resto = [c for c in lv.b["Cliente"].value_counts().index if c not in ordem.index]
    clientes = ordem.index.tolist() + resto
    r0, rf = aba_dimensao(lv, ws, 5, "Visão geral", "Cliente", clientes, larg_rotulo=34)
    extras = ["Últimos 7 dias", "7 dias anteriores", "Variação", "Média diária", "Dias de histórico",
              "Canceladas", "Em aberto", "PSPs diferentes", "Tipo mais comum", "Com ponto de atenção"]
    fixos = ("Média diária", "Dias de histórico", "PSPs diferentes", "Tipo mais comum")
    cabecalho(ws, r0, extras, [11, 11, 10, 10, 10, 11, 10, 10, 26, 12], col0=10, fixos=fixos)
    C, A, S = lv.R("Cliente"), lv.R("Abertura"), lv.R("Situação")
    for k, cli in enumerate(clientes):
        r = r0 + 1 + k
        sub = lv.b[lv.b["Cliente"] == cli]
        q = EQ(f"$A{r}")
        ws.cell(r, 10, "=" + lv.cnt(C, q, A, '">="&(Painel!$P$2-6)', A, '"<="&Painel!$P$2', sem_data=True))
        ws.cell(r, 11, "=" + lv.cnt(C, q, A, '">="&(Painel!$P$2-13)', A, '"<="&(Painel!$P$2-7)', sem_data=True))
        ws.cell(r, 12, f'=IF(K{r}=0,IF(J{r}>0,"novo","-"),J{r}/K{r}-1)')
        ws.cell(r, 13, float(len(sub) / lv.hist.at[cli, "dias_media"]))
        ws.cell(r, 14, int(lv.hist.at[cli, "historico"]))
        ws.cell(r, 15, "=" + lv.cnt(C, q, S, '"Cancelada"'))
        ws.cell(r, 16, "=" + lv.cnt(C, q, S, '"Em aberto"'))
        ws.cell(r, 17, int(sub["PSP de origem"].nunique()))
        ws.cell(r, 18, sub["Tipo"].mode().iat[0] if len(sub) else "")
        ws.cell(r, 19, "=" + lv.cnt(C, q, lv.R("Qtd pontos"), '">0"'))
    linhas(ws, r0 + 1, rf, len(extras), {1: INT, 2: INT, 3: PCT, 4: "0.0", 5: INT, 6: INT, 7: INT, 8: INT, 10: INT},
           col0=10)
    ws.conditional_formatting.add(f"L{r0+1}:L{rf}", CellIsRule(operator="greaterThan", formula=["0.5"],
                                                               fill=ALERTA))
    nota(ws, f"A{rf+2}", "Últimos 7 dias: até a data final do filtro do Painel. Variação em vermelho: alta acima de "
                         "50%. 'novo': não teve MED na semana anterior. Cabeçalho cinza: valores fixos da base inteira.")

    tipos = lv.b["Tipo"].value_counts().index.tolist()
    t0 = rf + 6
    ws.cell(t0 - 1, 1, "Quantidade por tipo de infração").font = F(bold=True, size=11, color=AZUL)
    cabecalho(ws, t0, ["Cliente"] + tipos + ["Total"])
    T = lv.R("Tipo")
    for k, cli in enumerate(clientes):
        r = t0 + 1 + k
        ws.cell(r, 1, cli)
        for j in range(len(tipos)):
            ws.cell(r, 2 + j, "=" + lv.cnt(C, EQ(f"$A{r}"), T, EQ(f"{L(2+j)}${t0}")))
        ws.cell(r, 2 + len(tipos), f"=SUM(B{r}:{L(1+len(tipos))}{r})")
    linhas(ws, t0 + 1, t0 + len(clientes), len(tipos) + 2, {j: INT for j in range(2, len(tipos) + 3)})
    ws.freeze_panes = "B6"


def aba_perfil(lv: Livro, logo):
    ws = lv.wb.create_sheet("Perfil")
    titulo(ws, "Perfil das notificações", "Segue os filtros do Painel.", logo)
    b = lv.b
    r = 5
    for rot, col, vals in [
        ("Por tipo de infração", "Tipo", b["Tipo"].value_counts().index.tolist()),
        ("Por faixa de valor requerido", "Faixa de valor", sorted(b["Faixa de valor"].unique())),
        ("Por resultado do bloqueio", "Bloqueio", ["Integral", "Parcial", "Residual", "Sem valor bloqueado"]),
        ("Por situação", "Situação", ["Em aberto", "Encerrada", "Cancelada"] +
         (["Outro status"] if (b["Situação"] == "Outro status").any() else [])),
        ("Por status na base", "Status", b["Status"].value_counts().index.tolist()),
        ("Tempo entre a transação e a abertura do MED", "Tempo até o MED", sorted(b["Tempo até o MED"].unique())),
    ]:
        _, rf = aba_dimensao(lv, ws, r, rot, col, vals)
        r = rf + 4
    ws.cell(r - 1, 1, "Hora da transação (Brasília, pelo End-to-end ID)").font = F(bold=True, size=11, color=AZUL)
    cabecalho(ws, r, ["Hora", "MEDs", "Requerido", "Sem saldo"])
    H = lv.R("Hora da transação")
    for h in range(24):
        rr = r + 1 + h
        ws.cell(rr, 1, h)
        ws.cell(rr, 2, "=" + lv.cnt(H, f"A{rr}"))
        ws.cell(rr, 3, "=" + lv.soma("Requerido", H, f"A{rr}"))
        ws.cell(rr, 4, "=" + lv.cnt(H, f"A{rr}", lv.R("Sem saldo"), '"Sim"'))
    linhas(ws, r + 1, r + 24, 4, {1: '00"h"', 2: INT, 3: BRL, 4: INT})


def aba_psp(lv: Livro, logo):
    ws = lv.wb.create_sheet("PSP de origem")
    titulo(ws, "PSP de origem do Pix notificado", "Segue os filtros do Painel. ISPB tirado do End-to-end ID: "
                                                 "instituição que gerou a transação, normalmente o banco de quem pagou.",
           logo)
    psps = lv.b["PSP de origem"].value_counts().index.tolist()
    r0, rf = aba_dimensao(lv, ws, 5, "Ranking", "PSP de origem", psps, larg_rotulo=28)
    cabecalho(ws, r0, ["ISPB", "Clientes atingidos"], [11, 11], col0=10, fixos=("Clientes atingidos",))
    for k, p in enumerate(psps):
        sub = lv.b[lv.b["PSP de origem"] == p]
        ws.cell(r0 + 1 + k, 10, sub["ISPB de origem"].iat[0])
        ws.cell(r0 + 1 + k, 11, int(sub.loc[sub["Cliente"] != SEM_CLIENTE, "Cliente"].nunique()))
    linhas(ws, r0 + 1, rf, 2, {2: INT}, col0=10)
    ws.freeze_panes = "B6"


def escrever_tabela(ws, r, df: pd.DataFrame):
    for k, row in enumerate(df.itertuples(index=False)):
        for j, v in enumerate(row):
            ws.cell(r + k, 1 + j, valor_celula(v))


def aba_fila(lv: Livro, logo):
    ws = lv.wb.create_sheet("Fila em aberto")
    abertos = lv.b[lv.b["Situação"].eq("Em aberto")].sort_values(["Dias para vencer", "Requerido"],
                                                                 ascending=[True, False])
    titulo(ws, "Fila em aberto", f"{len(abertos)} notificações sem resposta na data da base, da mais urgente para a "
                                 f"menos urgente. Dias para vencer negativo = vencido. Lista fixa.", logo)
    cols = ["Abertura", "Dias para vencer", "Prazo/SLA", "Cliente", "Tipo", "Requerido", "Bloqueado",
            "Bloqueio", "PSP de origem", "Transação (Brasília)", "Dias até o MED", "End-to-end ID",
            "Identificador", "Pontos de atenção"]
    cabecalho(ws, 4, cols, [11, 9, 16, 32, 24, 13, 13, 18, 24, 16, 9, 35, 38, 45])
    escrever_tabela(ws, 5, abertos[cols])
    fim = 4 + max(len(abertos), 1)
    if abertos.empty:
        ws.cell(5, 1, "Nenhuma notificação em aberto.")
    linhas(ws, 5, fim, len(cols), {1: DATA, 2: "0", 6: BRL, 7: BRL, 10: DATAHORA, 11: "0"})
    ws.conditional_formatting.add(f"B5:B{fim}", CellIsRule(operator="lessThanOrEqual",
                                                           formula=[str(VENCENDO_DIAS)], fill=ALERTA))
    ws.freeze_panes = "A5"
    ws.auto_filter.ref = f"A4:{L(len(cols))}{fim}"


def aba_atencao(lv: Livro, picos, novos, lotes, repetidos, logo):
    ws = lv.wb.create_sheet("Pontos de atenção")
    titulo(ws, "Pontos de atenção", "Sinais que merecem uma olhada. Não é conclusão de fraude: é por onde começar "
                                    "a análise. O resumo segue os filtros; as listas abaixo são do período escolhido "
                                    "ao gerar.", logo)
    cabecalho(ws, 4, ["Ponto de atenção", "O que significa", "MEDs", "Requerido", "Bloqueado"],
              [34, 80, 9, 16, 16])
    P = lv.R("Pontos de atenção")
    rg = regras()
    for k, (nome, desc) in enumerate(rg):
        r = 5 + k
        ws.cell(r, 1, nome)
        ws.cell(r, 2, desc)
        crit = f'"*"&A{r}&"*"'
        ws.cell(r, 3, "=" + lv.cnt(P, crit))
        ws.cell(r, 4, "=" + lv.soma("Requerido", P, crit))
        ws.cell(r, 5, "=" + lv.soma("Bloqueado", P, crit))
    fim = 4 + len(rg)
    linhas(ws, 5, fim, 5, {3: INT, 4: BRL, 5: BRL})
    for r in range(5, fim + 1):
        ws.cell(r, 2).alignment = Alignment(wrap_text=True, vertical="center")
        ws.cell(r, 1).font = F(size=10, bold=True)

    def no_periodo(df):
        return df[(df["Abertura"] >= INICIO) & (df["Abertura"] <= HOJE)]

    def bloco(r, titulo_txt, nomes, dados, fmts, vazio, escrever):
        ws.cell(r, 1, titulo_txt).font = F(bold=True, size=11, color=AZUL)
        cabecalho(ws, r + 1, nomes)
        for k, x in enumerate(dados.itertuples(index=False)):
            escrever(r + 2 + k, x)
        rf = r + 1 + max(len(dados), 1)
        linhas(ws, r + 2, rf, len(nomes), fmts)
        if dados.empty:
            ws.cell(r + 2, 1, vazio)
        return rf + 3

    def w_pico(rr, x):
        ws.cell(rr, 1, x.Abertura.to_pydatetime()); ws.cell(rr, 2, x.Cliente); ws.cell(rr, 3, int(x.qtd))
        ws.cell(rr, 4, float(x.media)); ws.cell(rr, 5, f"=IFERROR(C{rr}/D{rr},0)")

    def w_novo(rr, x):
        ws.cell(rr, 1, x.Abertura.to_pydatetime()); ws.cell(rr, 2, x.Cliente); ws.cell(rr, 3, int(x.qtd))
        ws.cell(rr, 4, int(lv.hist.at[x.Cliente, "historico"]))
        ws.cell(rr, 5, lv.hist.at[x.Cliente, "primeiro"].to_pydatetime())

    def w_lote(rr, x):
        ws.cell(rr, 1, x.Abertura.to_pydatetime()); ws.cell(rr, 2, x.Cliente)
        ws.cell(rr, 3, int(x.qtd)); ws.cell(rr, 4, float(x.valor)); ws.cell(rr, 5, x[2])

    def w_rep(rr, x):
        ws.cell(rr, 1, x.Abertura.to_pydatetime()); ws.cell(rr, 2, x.Cliente)
        ws.cell(rr, 3, int(x.qtd)); ws.cell(rr, 4, float(x.Requerido)); ws.cell(rr, 5, f"=C{rr}*D{rr}")

    r = fim + 3
    r = bloco(r, "Picos de cliente por dia", ["Dia", "Cliente", "MEDs no dia", "Média diária do cliente",
                                              "Vezes a média"], no_periodo(picos),
              {1: DATA, 3: INT, 4: "0.0", 5: '0.0"x"'}, "Nenhum pico no período.", w_pico)
    r = bloco(r, "Clientes novos com volume alto", ["Dia", "Cliente", "MEDs no dia", "Dias de histórico",
                                                    "Primeiro MED na base"], no_periodo(novos),
              {1: DATA, 3: INT, 4: INT, 5: DATA}, "Nenhum cliente novo com volume alto.", w_novo)
    r = bloco(r, "Lotes do mesmo PSP de origem contra o mesmo cliente", ["Dia", "Cliente", "MEDs", "Requerido",
                                                                         "PSP de origem"], no_periodo(lotes),
              {1: DATA, 3: INT, 4: BRL}, "Nenhum lote no período.", w_lote)
    r = bloco(r, "Mesmo valor repetido no mesmo dia", ["Dia", "Cliente", "Vezes", "Valor requerido", "Total"],
              no_periodo(repetidos), {1: DATA, 3: INT, 4: BRL, 5: BRL}, "Nenhuma repetição no período.", w_rep)

    ind = lv.p[lv.p["Olhar um a um"].eq("Sim")].sort_values(["Qtd pontos", "Requerido"], ascending=[False, False])
    ws.cell(r, 1, f"Casos para olhar um a um ({len(ind)})").font = F(bold=True, size=11, color=AZUL)
    cols = ["Pontos de atenção", "Cliente", "Requerido", "Bloqueado", "Bloqueado na base", "Abertura", "Tipo",
            "Situação", "PSP de origem", "Transação (Brasília)", "Dias até o MED", "Ativas no E2E", "End-to-end ID"]
    cabecalho(ws, r + 1, cols)
    escrever_tabela(ws, r + 2, ind[cols])
    rf = r + 1 + max(len(ind), 1)
    linhas(ws, r + 2, rf, len(cols), {3: BRL, 4: BRL, 5: BRL, 6: DATA, 10: DATAHORA, 11: "0", 12: "0"})
    for j, w in enumerate([34, 80, 12, 16, 16, 11, 24, 11, 24, 16, 9, 10, 35], 1):
        ws.column_dimensions[L(j)].width = w


def nome_aba_alerta(valor):
    return f"Acima de R$ {br(valor)}"[:31]


def aba_acima(lv: Livro, valor, logo):
    """MEDs do período escolhido com Requerido a partir do valor de alerta (lista fixa)."""
    ws = lv.wb.create_sheet(nome_aba_alerta(valor))
    altos = lv.p[lv.p["Requerido"] >= valor].sort_values(["Requerido", "Abertura"], ascending=[False, False])
    titulo(ws, f"MEDs com valor requerido a partir de R$ {br(valor, 2)}",
           f"{len(altos)} notificações no período ({PERIODO_TXT.lower()}), somando R$ {br(altos['Requerido'].sum(), 2)} "
           f"requeridos. Ordenado do maior para o menor valor. Lista fixa.", logo)
    cols = ["Abertura", "Cliente", "Tipo", "Status", "Situação", "Requerido", "Bloqueado", "Bloqueio",
            "Prazo/SLA", "PSP de origem", "Transação (Brasília)", "End-to-end ID", "Identificador",
            "Pontos de atenção"]
    cabecalho(ws, 4, cols, [11, 32, 24, 16, 11, 14, 14, 18, 16, 24, 16, 35, 38, 45])
    escrever_tabela(ws, 5, altos[cols])
    fim = 4 + max(len(altos), 1)
    if altos.empty:
        ws.cell(5, 1, f"Nenhum MED a partir de R$ {br(valor, 2)} no período.")
    linhas(ws, 5, fim, len(cols), {1: DATA, 6: BRL, 7: BRL, 11: DATAHORA})
    if len(altos):
        r = fim + 1
        ws.cell(r, 5, "Total")
        ws.cell(r, 6, f"=SUM(F5:F{fim})")
        ws.cell(r, 7, f"=SUM(G5:G{fim})")
        for j in (5, 6, 7):
            ws.cell(r, j).font = F(size=10, bold=True)
            ws.cell(r, j).number_format = BRL if j > 5 else "General"
    ws.conditional_formatting.add(f"F5:F{fim}", DataBarRule(start_type="num", start_value=0,
                                                            end_type="max", color="5B8DB8"))
    ws.freeze_panes = "A5"
    ws.auto_filter.ref = f"A4:{L(len(cols))}{fim}"


def aba_notas(lv: Livro, nome_base, logo):
    ws = lv.wb.create_sheet("Como ler")
    titulo(ws, "Como ler este painel", "", logo)
    ws.column_dimensions["A"].width = 28
    ws.column_dimensions["B"].width = 115
    itens = [
        ("Base", f"Arquivo: {nome_base}. O painel usa sempre o CSV mais recente da pasta MED\\Bases. A aba Base "
                 f"traz todas as notificações do arquivo."),
        ("Filtros", "No topo do Painel: cliente, data de/até, mês, ano, tipo, situação, PSP de origem, faixa de valor "
                    "e pontos de atenção. 'Todos' não filtra. Painel, Últimos dias, Consolidado, Clientes, Perfil, "
                    "PSP de origem e o resumo dos Pontos de atenção recalculam sozinhos."),
        ("Período", f"{PERIODO_TXT} ({INICIO:%d/%m/%Y} a {HOJE:%d/%m/%Y}) foi o período escolhido ao gerar. Ele "
                    f"entra como filtro inicial de datas e define as listas fixas (Consolidado, listas dos Pontos "
                    f"de atenção e Destaques)."),
        ("O que é fixo", "Destaques do Painel, Fila em aberto, listas detalhadas dos Pontos de atenção e as colunas "
                         "com cabeçalho cinza são calculados ao gerar e não mudam com os filtros."),
        ("Visão", "Notificações recebidas contra contas dos nossos clientes (PSP Recebedor)."),
        ("Requerido", "Valor pedido na notificação. O total inclui as canceladas; o cartão mostra também o valor "
                      "sem elas."),
        ("Bloqueado", "Valor bloqueado registrado na base, limitado ao requerido de cada notificação. Quando a base "
                      "mostra '—', considerei zero. O valor original fica na coluna 'Bloqueado na base'."),
        ("Bloqueio", f"Integral: bloqueado igual ao requerido. Parcial: bloqueou parte. Residual: bloqueou menos de "
                     f"{BLOQUEIO_RESIDUAL:.0%} (normalmente centavos). Sem valor bloqueado: nada registrado."),
        ("Sem saldo", f"Sim quando não há valor bloqueado ou há menos de {BLOQUEIO_RESIDUAL:.0%} do requerido, "
                      f"sem contar canceladas. Mostra o que está registrado na data da base; não explica o motivo, e "
                      f"em casos em aberto o bloqueio ainda pode acontecer."),
        ("Situação", "Em aberto: Recebida ou Em Análise. Cancelada: CLOSED_CANCELLED. Encerrada: Fechada/Rejeitada "
                     "(a base não separa aceite de recusa). Status desconhecido vira 'Outro status'."),
        ("PSP de origem", "Tirado do End-to-end ID (caracteres 2 a 9 = ISPB de quem gerou a transação, normalmente o "
                          "banco do pagador). Não é necessariamente quem abriu o MED. Os nomes ficam na lista "
                          "ISPB_NOMES no começo do script."),
        ("Transação", "Data e hora também tiradas do End-to-end ID, que vem em UTC. Converti para Brasília (-3h)."),
        ("Dias até o MED", "Diferença entre a data da transação notificada e a data de abertura do MED."),
        ("Prazo/SLA", "Só preenchido para casos em aberto. Negativo em 'Dias para vencer' = vencido."),
        ("E2E repetido", "'Notificações no E2E' conta todas as notificações da transação; 'Ativas no E2E' só as não "
                         "canceladas."),
        ("Pontos de atenção", "Regras simples, explicadas na aba Pontos de atenção, calculadas sobre a base inteira. "
                              "Os cortes ficam no começo do script e podem ser alterados."),
        ("Limitação", "A base só traz os MEDs. Sem a base de transações não dá para calcular a taxa de MED sobre o "
                      "volume recebido por cliente."),
    ]
    for k, (a, t) in enumerate(itens):
        ws.cell(4 + k, 1, a).font = F(bold=True, size=10)
        c = ws.cell(4 + k, 2, t)
        c.font = F(size=10)
        c.alignment = Alignment(wrap_text=True, vertical="top")
    r = 5 + len(itens)
    ws.cell(r, 1, "Cortes usados").font = F(bold=True, size=11, color=AZUL)
    cortes = [("Pico do cliente", f"{PICO_MULTIPLICADOR}x a média diária e no mínimo {PICO_MINIMO} MEDs"),
              ("Pico por valor", f"{PICO_MULTIPLICADOR}x a média diária em R$ e no mínimo R$ {br(PICO_VALOR_MINIMO)} no dia"),
              ("Cliente novo", f"menos de {HISTORICO_MINIMO} dias de histórico"),
              ("Lote do mesmo PSP", f"{LOTE_PSP_MINIMO} ou mais no dia e {LOTE_PSP_MULTIPLICADOR}x o normal"),
              ("Valor repetido", f"{VALOR_REPETIDO_MINIMO} ou mais no dia"),
              ("Sem valor bloqueado", f"a partir de R$ {br(VALOR_SEM_BLOQUEIO)}"),
              ("Valor alto", f"a partir de R$ {br(VALOR_ALTO)}"),
              ("Prazo do MED", f"{PRAZO_MED_DIAS} dias após a transação"),
              ("Vencido ou vencendo", f"até {VENCENDO_DIAS} dias")]
    for k, (a, t) in enumerate(cortes):
        ws.cell(r + 1 + k, 1, a).font = F(size=10)
        ws.cell(r + 1 + k, 2, t).font = F(size=10)


# ======================================================================================
# 6. Execução
# ======================================================================================
def salvar(wb, pasta: Path, sufixo: str) -> Path:
    pasta.mkdir(parents=True, exist_ok=True)
    destino = pasta / f"Dash_MEDs_{datetime.now():%Y-%m-%d}_{sufixo}.xlsx"
    try:
        wb.save(destino)
    except PermissionError:
        # arquivo do dia aberto no Excel: salvo outra versão com a hora
        destino = pasta / f"Dash_MEDs_{datetime.now():%Y-%m-%d}_{sufixo}_{datetime.now():%H%M%S}.xlsx"
        wb.save(destino)
    return destino


def escolher_periodo(arg, b_total: pd.DataFrame) -> str:
    """Pergunta o período. Aceita também --periodo 7/30/60/90/completa para rodar sem perguntar."""
    if arg:
        return ATALHOS[arg]
    print(f"\nA base vai de {b_total['Abertura'].min():%d/%m/%Y} a {b_total['Abertura'].max():%d/%m/%Y}.")
    print("De quanto tempo você quer a análise?")
    for k, (_, t) in PERIODOS.items():
        print(f"  {k} - {t}" + ("  (padrão)" if k == PERIODO_PADRAO else ""))
    interativo = bool(sys.stdin) and sys.stdin.isatty()
    for _ in range(5 if interativo else 1):
        try:
            resp = input("Opção (Enter = padrão): ").strip().lower()
        except (EOFError, OSError):
            print(f"Sem como perguntar agora, seguindo com: {PERIODOS[PERIODO_PADRAO][1]}")
            return PERIODO_PADRAO
        resp = ATALHOS.get(resp, resp)
        if resp == "":
            return PERIODO_PADRAO
        if resp in PERIODOS:
            return resp
        print("Opção inválida. Digite 1 a 5 (ou 7, 30, 60, 90, completa).")
    print(f"Seguindo com o padrão: {PERIODOS[PERIODO_PADRAO][1]}")
    return PERIODO_PADRAO


def main():
    global JANELA_DIAS, DIAS_ULTIMOS, PERIODO_TXT, HOJE, INICIO
    ap = argparse.ArgumentParser(description="Dash de MEDs")
    ap.add_argument("--arquivo", help="CSV específico (se não informar, pega o mais novo da pasta Bases)")
    ap.add_argument("--saida", help="Pasta de saída (padrão: MED\\Dash_MEDs)")
    ap.add_argument("--periodo", choices=["7", "30", "60", "90", "completa"],
                    help="Período sem perguntar: 7, 30, 60, 90 ou completa")
    ap.add_argument("--logo", help="Pasta do logo (padrão: MED\\Utilidade)")
    ap.add_argument("--valor-alerta", type=float, default=VALOR_ALERTA,
                    help="Guia separada com os MEDs a partir deste valor requerido (padrão: 1000)")
    args, _ = ap.parse_known_args()     # ignora argumentos extras do Jupyter

    caminho = Path(args.arquivo) if args.arquivo else base_mais_recente(BASES)
    bruto = ler_base(caminho)
    b_total = tratar(bruto)
    if b_total.empty:
        sys.exit("A base não tem nenhuma linha com data de abertura válida.")

    # data da base: a do nome do arquivo; sem data no nome, o último dia com MED
    hora_base = data_no_nome(caminho)
    hora_conhecida = hora_base is not None
    if not hora_conhecida:
        hora_base = b_total["Abertura"].max().to_pydatetime()
        print("Aviso: o nome do arquivo não tem data; usei o último dia com MED como data da base.")
    HOJE = pd.Timestamp(hora_base.date())
    hora_txt = f"{hora_base:%d/%m/%Y %H:%M}" if hora_conhecida else f"{hora_base:%d/%m/%Y} (hora não informada)"
    print(f"Base: {caminho.name} (extração {hora_txt})")
    b_total = b_total[b_total["Abertura"] <= HOJE].copy()

    opcao = escolher_periodo(args.periodo, b_total)
    dias, PERIODO_TXT = PERIODOS[opcao]
    if dias is None:
        INICIO = min(b_total["Abertura"].min(), HOJE)
        JANELA_DIAS = (HOJE - INICIO).days + 1
        sufixo = "base_completa"
    else:
        JANELA_DIAS, sufixo = dias, f"{dias}d"
        INICIO = HOJE - pd.Timedelta(days=dias - 1)
    DIAS_ULTIMOS = min(DIAS_ULTIMOS_MAX, JANELA_DIAS)

    hist = historico_clientes(b_total)
    b_total, picos, novos, lotes, repetidos = marcar_alertas(b_total, hist)
    b = filtrar(b_total, dias)
    if b.empty:
        sys.exit(f"Nenhum MED em: {PERIODO_TXT}.")
    print(f"{PERIODO_TXT}: {len(b)} MEDs (de {len(b_total)} na base)")

    logo = achar_logo(Path(args.logo) if args.logo else UTILIDADE)
    if logo is None:
        print("Aviso: nenhuma imagem de logo na pasta MED\\Utilidade; o Excel sai sem o logo.")

    lv = Livro(b_total, b, hist)
    lv.wb.remove(lv.wb.active)
    refs = aba_listas(lv)
    aba_base(lv)
    calc = aba_calc(lv)
    aba_painel(lv, refs, calc, caminho.name, hora_txt, textos_destaque(lv, hora_base, hora_conhecida), logo)
    aba_ultimos_dias(lv, logo)
    aba_consolidado(lv, logo)
    aba_clientes(lv, logo)
    aba_perfil(lv, logo)
    aba_psp(lv, logo)
    aba_fila(lv, logo)
    aba_atencao(lv, picos, novos, lotes, repetidos, logo)
    aba_acima(lv, args.valor_alerta, logo)
    aba_notas(lv, caminho.name, logo)

    ordem = ["Painel", "Últimos dias", "Pontos de atenção", "Fila em aberto", nome_aba_alerta(args.valor_alerta),
             "Clientes", "Consolidado",
             "Perfil", "PSP de origem", "Base", "Como ler", "Calc", "Listas"]
    lv.wb._sheets = [lv.wb[n] for n in ordem]
    lv.wb.active = 0
    for n, cor in [("Painel", AZUL), ("Pontos de atenção", "C00000"), ("Fila em aberto", "E8A33D"),
                   (nome_aba_alerta(args.valor_alerta), "7B2C8F")]:
        lv.wb[n].sheet_properties.tabColor = cor
    lv.wb.calculation.fullCalcOnLoad = True

    textos = {caminho.name}
    for c in b_total.select_dtypes(include=["object", "string"]).columns:
        textos.update(b_total[c].dropna().astype(str))
    neutralizar_textos(lv.wb, textos)

    destino = salvar(lv.wb, Path(args.saida) if args.saida else DASH, sufixo)
    print(f"Painel salvo em: {destino}")
    print(f"DASH_ARQUIVO={destino}")   # linha lida pela automação (med_auto)
    return destino


if __name__ == "__main__":
    main()
