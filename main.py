"""
Automação de recusa de MED - Backoffice Empresa
------------------------------------------------
Fluxo (roda a cada 30 min pelo Agendador de Tarefas do Windows):
  1. Abre o Backoffice; se a sessão caiu, faz login (e-mail + senha do Gerenciador de Credenciais).
  2. Lê o código 2FA no Outlook Web (pasta "autent", e-mail mais recente que chegou DEPOIS do clique em Acessar).
  3. Digita o código e clica em "Verificar Código".
  4. MED > PSP Recebedor > Exportar > Exportar como CSV.
  5. Trata o CSV (colunas, acentuação), filtra Estado = Recebida / Em Análise e pega os End-to-end IDs.
  6. Roda o script de recusa (med_recusa.js) na página com essa lista - sem precisar de F12.
  7. Grava auditoria (CSV), log e o script de console gerado (para uso manual, se precisar).

Uso:
  python main.py                 -> execução normal (respeita dry_run do config.ini)
  python main.py --dry-run       -> força simulação nesta execução
  python main.py --configurar    -> salva e-mail e senha no Gerenciador de Credenciais do Windows
  python main.py --login-outlook -> abre o Outlook Web no perfil do robô para você logar uma vez
  python main.py --teste-outlook -> só lê o código mais recente da pasta autent (teste)
  python main.py --teste-login   -> faz só o login no Backoffice (teste do 2FA)
Para interromper uma execução: crie um arquivo PARAR.txt na pasta do projeto (ou CTRL+C na janela).
"""
from __future__ import annotations

import argparse
import asyncio
import configparser
import csv
import getpass
import io
import json
import logging
import os
import re
import sys
import subprocess
import time
import unicodedata
from dataclasses import dataclass
from datetime import datetime, timedelta
from decimal import Decimal, InvalidOperation
from pathlib import Path

BASE_DIR = Path(__file__).resolve().parent
PASTAS = {n: BASE_DIR / n for n in ("logs", "downloads", "auditoria", "estado", "screenshots", "scripts_gerados",
                                     "conferencia", "verificacao", "backups")}
PERFIL_NAVEGADOR = BASE_DIR / "perfil_navegador"
ARQ_PARAR = BASE_DIR / "PARAR.txt"
ARQ_HISTORICO = PASTAS["estado"] / "recusados_historico.csv"
SERVICO_CRED = "Empresa_Backoffice_MED"
STATUS_IGNORADOS = ["Fechada/Rejeitada", "CLOSED_CANCELLED", "Recusada", "Aceita", "Fechada/Aceita",
                    "Em Processamento", "IN_PROCESSING", "Cancelada", "Fechada/Cancelada"]
E2E_RE = re.compile(r"^[ED]\d{8}\d{12}[A-Za-z0-9]{11}$")

log = logging.getLogger("med")


# ============================== configuração ==============================
@dataclass
class Cfg:
    dry_run: bool
    valor_maximo: Decimal
    status_validos: list[str]
    max_por_execucao: int
    tempo_maximo_min: int
    justificativa: str
    canal: str
    headless: bool
    url_backoffice: str
    url_outlook: str
    pasta_codigo: str
    espera_codigo_seg: int
    # alertas / WhatsApp
    modo_janela: str = "visivel"
    valor_alerta: Decimal = Decimal("1000.00")
    whats_ativo: bool = False
    whats_grupo: str = ""
    whats_intervalo_min: int = 60
    whats_status: list = None
    whats_max_por_msg: int = 25
    whats_janela_horas: int = 24
    whats_somente_novos: bool = False
    # dash / Teams
    dash_ativo: bool = False
    dash_script: str = "dash_meds.py"
    dash_pasta_bases: str = ""
    dash_pasta_saida: str = ""
    dash_periodo: str = "30"
    dash_hora_inicio: str = "06:00"
    dash_hora_limite: str = "09:00"
    teams_ativo: bool = False
    teams_email: str = ""
    teams_nome: str = ""
    teams_email_teste: str = ""
    # relatório D-1 / parcial (detalhes de cada MED)
    rel_ativo: bool = False
    rel_horarios: list = None
    rel_janela_min: int = 90
    rel_grupo_whatsapp: str = ""
    rel_enviar_whatsapp: bool = True
    rel_enviar_teams: bool = True
    rel_teams_email: str = ""
    rel_teams_nome: str = ""
    rel_pasta_saida: str = ""
    rel_max_por_rodada: int = 120
    rel_tempo_max_min: int = 15
    rel_tempo_coleta_relatorio_min: int = 5
    rel_grupos_d1: list = None
    rel_grupos_parcial: list = None
    rel_teams_d1: list = None
    rel_teams_parcial: list = None
    acima_ativo: bool = True
    acima_teams: list = None
    resumo_grupos: list = None
    resumo_teams: list = None
    rel_top_pessoas: int = 10
    rel_max_transacoes_pessoa: int = 10
    # MED consolidado (por cliente, tipo e solicitante)
    cons_periodo: str = "novos"
    cons_teams: list = None
    cons_enviar_teams: bool = True
    cons_enviar_whatsapp: bool = True
    cons_grupos: list = None
    cons_pasta_saida: str = ""
    cons_tempo_coleta_min: int = 5
    cons_top_whatsapp: int = 10
    cons_clientes: list = None
    cons_clientes_excluir: list = None
    rec_clientes_incluir: list = None
    rec_clientes_excluir: list = None
    limpeza_dias: int = 30
    limpeza_dias_minimo: int = 7
    limpeza_limite_mb: int = 2048
    verif_teams: list = None
    verif_grupos: list = None
    verif_intervalos: dict = None
    verif_horas_fila: int = 24
    espera_busca_seg: int = 25
    passadas_recusa: int = 3
    teams_grupo: str = ""
    teams_copiar_grupo: object = False
    dash_teams: list = None


# config.ini organizado (nov/2026): seções por assunto. Cada chave nova é traduzida para a chave antiga que o
# código usa; um config.ini no formato antigo continua funcionando igual. Chave nova vence a antiga.
MAPA_CONFIG = {
    # [tela]
    ("tela", "modo_janela"): ("navegador", "modo_janela"),
    ("tela", "navegador"): ("navegador", "canal"),
    # [acesso]
    ("acesso", "backoffice"): ("urls", "backoffice"),
    ("acesso", "outlook"): ("urls", "outlook"),
    ("acesso", "pasta_codigo"): ("urls", "pasta_codigo"),
    ("acesso", "espera_codigo_seg"): ("geral", "espera_codigo_seg"),
    # [recusa]
    ("recusa", "simulacao"): ("geral", "dry_run"),
    ("recusa", "status_validos"): ("geral", "status_validos"),
    ("recusa", "justificativa"): ("geral", "justificativa"),
    ("recusa", "max_por_execucao"): ("geral", "max_por_execucao"),
    ("recusa", "tempo_maximo_min"): ("geral", "tempo_maximo_min"),
    ("recusa", "espera_busca_seg"): ("geral", "espera_busca_seg"),
    ("recusa", "passadas"): ("geral", "passadas"),
    # [limites]
    ("limites", "recusa_ate"): ("geral", "valor_maximo"),
    ("limites", "alerta_a_partir_de"): ("alertas", "valor_alerta"),
    # [clientes]
    ("clientes", "recusa_somente"): ("geral", "clientes_incluir"),
    ("clientes", "recusa_exceto"): ("geral", "clientes_excluir"),
    ("clientes", "consolidado_somente"): ("med_consolidado", "clientes"),
    ("clientes", "consolidado_exceto"): ("med_consolidado", "clientes_excluir"),
    # [horarios]
    ("horarios", "relatorios"): ("relatorio_d1", "horarios"),
    ("horarios", "relatorios_tolerancia_min"): ("relatorio_d1", "janela_min"),
    ("horarios", "dash_a_partir_de"): ("dash", "hora_inicio"),
    ("horarios", "dash_ate"): ("dash", "hora_limite"),
    ("horarios", "alerta_intervalo_min"): ("whatsapp", "intervalo_min"),
    # [whatsapp] — destinos
    ("whatsapp", "grupo_padrao"): ("whatsapp", "grupo"),
    ("whatsapp", "d1"): ("relatorio_d1", "grupos_whatsapp_d1"),
    ("whatsapp", "parcial"): ("relatorio_d1", "grupos_whatsapp_parcial"),
    ("whatsapp", "resumo"): ("resumo_geral", "grupos_whatsapp"),
    ("whatsapp", "consolidado"): ("med_consolidado", "grupos_whatsapp"),
    ("whatsapp", "verificacao"): ("verificacao", "grupos_whatsapp"),
    # [teams] — destinos
    ("teams", "teste"): ("teams", "email_teste"),
    ("teams", "dash"): ("dash", "teams"),
    ("teams", "d1"): ("relatorio_d1", "teams_d1"),
    ("teams", "parcial"): ("relatorio_d1", "teams_parcial"),
    ("teams", "planilha_acima"): ("relatorio_d1", "planilha_acima_teams"),
    ("teams", "resumo"): ("resumo_geral", "teams"),
    ("teams", "consolidado"): ("med_consolidado", "teams"),
    ("teams", "verificacao"): ("verificacao", "teams"),
    ("teams", "grupo"): ("teams", "grupo_teams"),
    ("teams", "copiar_para_grupo"): ("teams", "copiar_tudo_para_grupo"),
    # [alerta]
    ("alerta", "janela_horas"): ("whatsapp", "janela_horas"),
    ("alerta", "somente_novos"): ("whatsapp", "somente_novos"),
    ("alerta", "status"): ("whatsapp", "status"),
    ("alerta", "max_casos_por_mensagem"): ("whatsapp", "max_casos_por_mensagem"),
    # [relatorios]
    ("relatorios", "ativo"): ("relatorio_d1", "ativo"),
    ("relatorios", "enviar_whatsapp"): ("relatorio_d1", "enviar_whatsapp"),
    ("relatorios", "enviar_teams"): ("relatorio_d1", "enviar_teams"),
    ("relatorios", "planilha_acima_ativo"): ("relatorio_d1", "planilha_acima_ativo"),
    ("relatorios", "pasta_saida"): ("relatorio_d1", "pasta_saida"),
    ("relatorios", "max_meds_por_rodada"): ("relatorio_d1", "max_meds_por_rodada"),
    ("relatorios", "tempo_max_coleta_min"): ("relatorio_d1", "tempo_max_coleta_min"),
    ("relatorios", "tempo_coleta_no_relatorio_min"): ("relatorio_d1", "tempo_coleta_no_relatorio_min"),
    ("relatorios", "top_pessoas_whatsapp"): ("relatorio_d1", "top_pessoas_whatsapp"),
    ("relatorios", "max_transacoes_por_pessoa"): ("relatorio_d1", "max_transacoes_por_pessoa"),
    # [consolidado]
    ("consolidado", "enviar_whatsapp"): ("med_consolidado", "enviar_whatsapp"),
    ("consolidado", "enviar_teams"): ("med_consolidado", "enviar_teams"),
    ("consolidado", "pasta_saida"): ("med_consolidado", "pasta_saida"),
    ("consolidado", "tempo_coleta_min"): ("med_consolidado", "tempo_coleta_min"),
    ("consolidado", "top_clientes_whatsapp"): ("med_consolidado", "top_clientes_whatsapp"),
}


def ler_config_ini() -> configparser.ConfigParser:
    """Lê o config.ini (formato novo organizado ou antigo) e devolve sempre as seções/chaves que o código usa."""
    cp = configparser.ConfigParser(interpolation=None, strict=False)
    cp.read(BASE_DIR / "config.ini", encoding="utf-8-sig")
    for (s_n, k_n), (s_a, k_a) in MAPA_CONFIG.items():
        if cp.has_option(s_n, k_n):
            if not cp.has_section(s_a):
                cp.add_section(s_a)
            cp.set(s_a, k_a, cp.get(s_n, k_n))
    if cp.has_option("teams", "destinatario"):          # e-mail ou nome numa chave só
        v = cp.get("teams", "destinatario").strip()
        cp.set("teams", "destinatario_email" if "@" in v else "destinatario_nome", v)
    for s_ in ("geral", "navegador", "urls"):
        if not cp.has_section(s_):
            cp.add_section(s_)
    return cp


def carregar_config() -> Cfg:
    cp = ler_config_ini()
    g, n, u = cp["geral"], cp["navegador"], cp["urls"]
    cfg_ = Cfg(
        dry_run=g.getboolean("dry_run", True),
        valor_maximo=_valor_cfg(g.get("valor_maximo", "100.00"), "[geral] valor_maximo"),
        status_validos=[s.strip() for s in g.get("status_validos", "Recebida").split(";") if s.strip()],
        max_por_execucao=g.getint("max_por_execucao", 150),
        tempo_maximo_min=g.getint("tempo_maximo_min", 25),
        justificativa=g.get("justificativa").strip(),
        canal=n.get("canal", "msedge").strip(),
        headless=n.getboolean("headless", False),
        modo_janela=str(n.get("modo_janela", "")).strip().lower() or ("oculta" if n.getboolean("headless", False) else "visivel"),
        url_backoffice=u.get("backoffice").rstrip("/"),
        url_outlook=u.get("outlook"),
        pasta_codigo=u.get("pasta_codigo", "autent").strip(),
        espera_codigo_seg=g.getint("espera_codigo_seg", 150),
        **_cfg_extras(cp),
    )
    TEAMS_CFG["grupo"], TEAMS_CFG["copiar"] = cfg_.teams_grupo, cfg_.teams_copiar_grupo
    return cfg_


RELATORIOS_TEAMS = ["d1", "parcial", "planilha_acima", "resumo", "consolidado", "alerta", "verificacao"]


def _valor_cfg(txt, onde: str) -> Decimal:
    """Valor do config.ini aceitando 10000 / 10000.00 / 10.000,00 / R$ 10.000. Erro claro se não for número."""
    t = str(txt).replace("R$", "").replace(" ", "").strip()
    if re.fullmatch(r"\d{1,3}(\.\d{3})+(,\d{1,2})?", t):
        t = t.replace(".", "").replace(",", ".")
    elif "," in t:
        t = t.replace(".", "").replace(",", ".")
    try:
        return Decimal(t)
    except InvalidOperation:
        raise RuntimeError(f"config.ini: {onde} = '{txt}' não é um número (ex.: 10000.00)") from None


def _intervalos_cfg(txt) -> dict:
    out = {}
    for x in str(txt or "").split(";"):
        if ":" not in x:
            continue
        k, v = x.split(":", 1)
        m = re.search(r"\d+(?:[.,]\d+)?", v)
        if m:
            out[k.strip()] = float(m.group(0).replace(",", "."))
        else:
            logging.getLogger("med").warning("config.ini [verificacao]: '%s' ignorado (use tarefa:horas)", x.strip())
    return out


def _copiar_grupo(t) -> object:
    """[teams] copiar_tudo_para_grupo: true (todos menos dash e verificação) | false | lista: d1; parcial; resumo..."""
    v = str(t.get("copiar_tudo_para_grupo", "false")).strip()
    if normalizar(v) in ("true", "sim", "1", "yes", "on"):
        return {"d1", "parcial", "planilha_acima", "resumo", "consolidado"}
    if normalizar(v) in ("", "false", "nao", "0", "no", "off"):
        return False
    return {normalizar(x).replace(" ", "_").replace("-", "_") for x in v.split(";") if x.strip()}


def _cfg_extras(cp) -> dict:
    secoes = {re.sub(r"[^a-z0-9_]", "", sem_acento(n).strip().lower()): cp[n] for n in cp.sections()}
    sec = lambda nome: secoes.get(nome, {})
    a, w, d, t, r = sec("alertas"), sec("whatsapp"), sec("dash"), sec("teams"), sec("relatorio_d1")
    rg = sec("resumo_geral")
    mc = sec("med_consolidado")
    sim = lambda sec, k, pad: str(sec.get(k, pad)).strip().lower() in ("1", "true", "sim", "yes", "on")
    lista = lambda txt: [x.strip() for x in str(txt or "").split(";") if x.strip()]
    return dict(
        valor_alerta=_valor_cfg(a.get("valor_alerta", "1000.00"), "[alertas] valor_alerta"),
        whats_ativo=sim(w, "ativo", "false"),
        whats_grupo=str(w.get("grupo", "")).strip(),
        whats_intervalo_min=int(w.get("intervalo_min", 60)),
        whats_status=[x.strip() for x in str(w.get("status", "Recebida; Em Análise")).split(";") if x.strip()],
        whats_max_por_msg=int(w.get("max_casos_por_mensagem", 25)),
        whats_janela_horas=int(w.get("janela_horas", 24)),
        whats_somente_novos=sim(w, "somente_novos", "false"),
        dash_ativo=sim(d, "ativo", "false"),
        dash_script=str(d.get("script", "dash_meds.py")).strip(),
        dash_pasta_bases=str(d.get("pasta_bases", "")).strip(),
        dash_pasta_saida=str(d.get("pasta_saida", "")).strip(),
        dash_periodo=str(d.get("periodo", "30")).strip(),
        dash_hora_inicio=str(d.get("hora_inicio", "06:00")).strip(),
        dash_hora_limite=str(d.get("hora_limite", "09:00")).strip(),
        teams_ativo=sim(t, "ativo", "false"),
        teams_email=str(t.get("destinatario_email", "")).strip(),
        teams_nome=str(t.get("destinatario_nome", "")).strip(),
        teams_email_teste=str(t.get("email_teste", "")).strip(),
        rel_ativo=sim(r, "ativo", "false"),
        rel_horarios=[x.strip() for x in str(r.get("horarios", "08:00; 13:00; 18:00")).split(";") if x.strip()],
        rel_janela_min=int(r.get("janela_min", 90)),
        rel_grupo_whatsapp=(str(r.get("grupo_whatsapp", "")).strip()
                            or (lista(r.get("grupos_whatsapp_d1", "")) or [""])[0]),
        rel_enviar_whatsapp=sim(r, "enviar_whatsapp", "true"),
        rel_enviar_teams=sim(r, "enviar_teams", "true"),
        rel_teams_email=str(r.get("teams_email", "")).strip(),
        rel_teams_nome=str(r.get("teams_nome", "")).strip(),
        rel_pasta_saida=str(r.get("pasta_saida", "")).strip(),
        rel_max_por_rodada=int(r.get("max_meds_por_rodada", 120)),
        rel_tempo_max_min=int(r.get("tempo_max_coleta_min", 10)),
        rel_tempo_coleta_relatorio_min=int(r.get("tempo_coleta_no_relatorio_min", 5)),
        rel_grupos_d1=lista(r.get("grupos_whatsapp_d1", "")),
        rel_grupos_parcial=lista(r.get("grupos_whatsapp_parcial", "")),
        rel_teams_d1=lista(r.get("teams_d1", "")),
        rel_teams_parcial=lista(r.get("teams_parcial", "")),
        acima_ativo=sim(r, "planilha_acima_ativo", "true"),
        acima_teams=lista(r.get("planilha_acima_teams", "")),
        resumo_grupos=lista(rg.get("grupos_whatsapp", "")),
        resumo_teams=lista(rg.get("teams", "")),
        rel_top_pessoas=int(r.get("top_pessoas_whatsapp", 10)),
        rel_max_transacoes_pessoa=int(r.get("max_transacoes_por_pessoa", 10)),
        cons_periodo=str(mc.get("periodo", "novos")).strip().lower() or "novos",
        cons_teams=lista(mc.get("teams", "")),
        cons_enviar_teams=sim(mc, "enviar_teams", "true"),
        cons_enviar_whatsapp=sim(mc, "enviar_whatsapp", "true"),
        cons_grupos=lista(mc.get("grupos_whatsapp", "")),
        cons_pasta_saida=str(mc.get("pasta_saida", "")).strip(),
        cons_tempo_coleta_min=int(mc.get("tempo_coleta_min", 5)),
        cons_top_whatsapp=int(mc.get("top_clientes_whatsapp", 10)),
        cons_clientes=lista(mc.get("clientes", "")),
        cons_clientes_excluir=lista(mc.get("clientes_excluir", "")),
        rec_clientes_incluir=lista(sec("geral").get("clientes_incluir", "")),
        rec_clientes_excluir=lista(sec("geral").get("clientes_excluir", "")),
        limpeza_dias=int(sec("limpeza").get("dias", 30)),
        limpeza_dias_minimo=int(sec("limpeza").get("dias_minimo", 7)),
        limpeza_limite_mb=int(sec("limpeza").get("limite_mb", 2048)),
        verif_teams=lista(sec("verificacao").get("teams", "")),
        verif_grupos=lista(sec("verificacao").get("grupos_whatsapp", "")),
        verif_intervalos=_intervalos_cfg(sec("verificacao").get(
            "intervalo_maximo_horas", "recusa:26; coleta:2; alerta:3; consolidado:6; resumo:6; dash:26; "
            "relatorio-d1:26; relatorio-parcial:26")),
        verif_horas_fila=int(sec("verificacao").get("alerta_fila_horas", 24)),
        espera_busca_seg=int(sec("geral").get("espera_busca_seg", 25)),
        passadas_recusa=int(sec("geral").get("passadas", 3)),
        teams_grupo=str(t.get("grupo_teams", "")).strip(),
        teams_copiar_grupo=_copiar_grupo(t),
        dash_teams=lista(d.get("teams", "")),
    )


def preparar_pastas_e_log(nome: str = "med") -> None:
    for p in PASTAS.values():
        p.mkdir(exist_ok=True)
    log.setLevel(logging.INFO)
    fmt = logging.Formatter("%(asctime)s | %(levelname)s | %(message)s", "%d/%m/%Y %H:%M:%S")
    fh = logging.FileHandler(PASTAS["logs"] / f"{nome}_{datetime.now():%Y%m%d}.log", encoding="utf-8")
    fh.setFormatter(fmt)
    sh = logging.StreamHandler(sys.stdout)
    sh.setFormatter(fmt)
    log.handlers[:] = [fh, sh]
    if not any(isinstance(f, _MascaraDados) for f in log.filters):
        log.addFilter(_MascaraDados())
    organizar_raiz()


def organizar_raiz() -> None:
    """Deixa na pasta principal só o que a automação executa: backups do cadastro vão para a pasta backups."""
    for a in BASE_DIR.glob("clientes_backup_*.csv"):
        try:
            os.replace(a, PASTAS["backups"] / a.name)
        except OSError:
            pass                    # aberto em outro programa: tenta de novo na próxima execução


# ============================== segurança (licença da máquina + assinatura dos arquivos) ==============================
if str(BASE_DIR) not in sys.path:
    sys.path.insert(0, str(BASE_DIR))
import seguranca  # noqa: E402

SEG = seguranca.Seguranca(
    BASE_DIR, "MED",
    padroes=["*.py", "*.js", "*.bat", "*.vbs", "requirements.txt", "config.ini", "clientes.csv"],
    configs=["config.ini", "clientes.csv"],
    ignorar=["clientes_backup_*"])


class _MascaraDados(logging.Filter):
    """Mascara CPF nos logs (123.456.789-01 ou 12345678901 -> ***.***.789-**)."""
    _cpf = re.compile(r"(?<![\w.])(\d{3})\.?(\d{3})\.?(\d{3})-?(\d{2})(?![\w])")

    def filter(self, record):
        try:
            msg = record.getMessage()
            novo = self._cpf.sub(lambda m: f"***.***.{m.group(3)}-**", msg)
            if novo != msg:
                record.msg, record.args = novo, ()
        except Exception:
            pass
        return True


# ============================== credenciais ==============================
def configurar_credenciais() -> None:
    import keyring
    email = input("E-mail do Backoffice: ").strip()
    senha = getpass.getpass("Senha do Backoffice (não aparece ao digitar): ")
    if not email or not senha:
        print("E-mail e senha são obrigatórios. Nada foi alterado.")
        return
    antigo = keyring.get_password(SERVICO_CRED, "__email__")
    keyring.set_password(SERVICO_CRED, "__email__", email)
    keyring.set_password(SERVICO_CRED, email, senha)
    if antigo and antigo.lower() != email.lower():
        try:
            keyring.delete_password(SERVICO_CRED, antigo)      # não deixa a senha da conta antiga guardada
        except Exception:
            pass
    liberar_login("credenciais atualizadas pela opção 1")
    if not antigo or antigo.lower() != email.lower():
        ARQ_TROCA_CONTA.parent.mkdir(exist_ok=True)
        ARQ_TROCA_CONTA.write_text(email, encoding="utf-8")   # próxima execução sai da sessão da conta antiga
    print("Credenciais salvas no Gerenciador de Credenciais do Windows. Login automático liberado.")


# ---------- proteção contra bloqueio de conta (troca de senha, senha expirada, código errado) ----------
ARQ_LOGIN_BLOQ = BASE_DIR / "estado" / "login_suspenso.json"
ARQ_LOGIN_FALHAS = BASE_DIR / "estado" / "login_falhas.json"
ARQ_TROCA_CONTA = BASE_DIR / "estado" / "trocar_conta_backoffice.txt"
MAX_FALHAS_LOGIN = 2        # depois de 2 tentativas sem sucesso seguidas, para de tentar até você liberar
RX_ERRO_LOGIN = re.compile(r"senha (inv[aá]lida|incorreta|errada)|credenciais? inv[aá]lid|usu[aá]rio ou senha|"
                           r"e-?mail ou senha|n[aã]o autorizado|conta (bloqueada|suspensa|desativada)|bloquead|"
                           r"tentativas|senha expirad|alterar (a )?senha|trocar (a )?senha|redefin|nova senha", re.I)
RX_ERRO_CODIGO = re.compile(r"c[oó]digo (inv[aá]lido|incorreto|expirado)|token (inv[aá]lido|expirado)", re.I)


def login_suspenso() -> dict | None:
    try:
        return json.loads(ARQ_LOGIN_BLOQ.read_text(encoding="utf-8"))
    except Exception:
        return None


def suspender_login(motivo: str) -> None:
    ARQ_LOGIN_BLOQ.parent.mkdir(exist_ok=True)
    ARQ_LOGIN_BLOQ.write_text(json.dumps({"motivo": motivo, "desde": datetime.now().strftime("%d/%m/%Y %H:%M")},
                                         ensure_ascii=False), encoding="utf-8")
    log.error("LOGIN AUTOMÁTICO SUSPENSO: %s. Nenhuma nova tentativa será feita até rodar configurar.bat > 1 "
              "(atualizar senha) ou > 27 (liberar login).", motivo)


def liberar_login(motivo: str = "") -> None:
    for a in (ARQ_LOGIN_BLOQ, ARQ_LOGIN_FALHAS, BASE_DIR / "estado" / "aviso_login_suspenso.txt"):
        try:
            a.unlink()
        except FileNotFoundError:
            pass
    if motivo:
        log.info("Login automático liberado (%s).", motivo)


def registrar_falha_login(motivo: str) -> None:
    try:
        n = json.loads(ARQ_LOGIN_FALHAS.read_text(encoding="utf-8")).get("falhas", 0)
    except Exception:
        n = 0
    n += 1
    ARQ_LOGIN_FALHAS.parent.mkdir(exist_ok=True)
    ARQ_LOGIN_FALHAS.write_text(json.dumps({"falhas": n, "ultima": motivo}, ensure_ascii=False), encoding="utf-8")
    if n >= MAX_FALHAS_LOGIN:
        suspender_login(f"{n} tentativas de login seguidas sem sucesso (última: {motivo})")


def ler_credenciais() -> tuple[str, str]:
    import keyring
    email = keyring.get_password(SERVICO_CRED, "__email__")
    senha = keyring.get_password(SERVICO_CRED, email) if email else None
    if not email or not senha:
        raise RuntimeError("Credenciais não encontradas. Rode configurar.bat (opção 1).")
    return email, senha


# ============================== tratamento do CSV ==============================
def sem_acento(s: str) -> str:
    return "".join(c for c in unicodedata.normalize("NFKD", s) if not unicodedata.combining(c))


def normalizar(s: str) -> str:
    return re.sub(r"\s+", " ", sem_acento(str(s)).strip().lower())


def corrigir_mojibake(txt: str) -> str:
    """Conserta 'AnÃ¡lise' -> 'Análise' (UTF-8 lido como Latin-1/CP1252)."""
    if "Ã" not in txt and "Â" not in txt:
        return txt
    for enc in ("cp1252", "latin-1"):
        try:
            return txt.encode(enc).decode("utf-8")
        except (UnicodeEncodeError, UnicodeDecodeError):
            continue
    return txt


def ler_texto_csv(caminho: Path) -> str:
    bruto = caminho.read_bytes()
    for enc in ("utf-8-sig", "cp1252"):
        try:
            return corrigir_mojibake(bruto.decode(enc))
        except UnicodeDecodeError:
            continue
    return bruto.decode("latin-1")


def valor_br(s: str) -> Decimal | None:
    """'R$ 1.234,56' -> Decimal('1234.56')."""
    s = str(s or "").replace("R$", "").replace("\xa0", "").strip()
    if not s:
        return None
    if "," in s:
        s = s.replace(".", "").replace(",", ".")
    try:
        return Decimal(s)
    except InvalidOperation:
        return None


def achar_coluna(colunas: list[str], *candidatos: str) -> str | None:
    norm = {c: re.sub(r"[^a-z0-9]", "", normalizar(c)) for c in colunas}
    for cand in candidatos:  # ordem = prioridade
        alvo = re.sub(r"[^a-z0-9]", "", normalizar(cand))
        for c, n in norm.items():
            if n == alvo:
                return c
    for cand in candidatos:
        alvo = re.sub(r"[^a-z0-9]", "", normalizar(cand))
        for c, n in norm.items():
            if alvo in n:
                return c
    return None


def tratar_csv(caminho: Path, cfg: Cfg, ja_recusados: set[str]) -> list[str]:
    import pandas as pd

    texto = ler_texto_csv(caminho)
    primeira = texto.splitlines()[0] if texto else ""
    sep = max([";", ",", "\t", "|"], key=primeira.count)
    df = pd.read_csv(io.StringIO(texto), sep=sep, dtype=str, keep_default_na=False, quotechar='"')
    df.columns = [str(c).strip().strip('"').strip() for c in df.columns]
    for c in df.columns:
        df[c] = df[c].astype(str).str.strip()

    col_status = achar_coluna(list(df.columns), "Status", "Estado", "Status da Solicitação")
    col_e2e = achar_coluna(list(df.columns), "End-to-end ID", "EndToEndId", "End to end", "E2E")
    col_req = achar_coluna(list(df.columns), "Requerido", "Valor Requerido")
    col_cli = achar_coluna(list(df.columns), "Cliente", "Recebedor", "Nome do Cliente")
    log.info("CSV: %d linhas | separador '%s' | colunas: %s", len(df), sep, list(df.columns))
    if not col_status or not col_e2e:
        raise RuntimeError(f"Não achei a coluna de status ou de End-to-end no CSV. Colunas: {list(df.columns)}")
    log.info("Coluna status = '%s' | coluna E2E = '%s' | coluna valor = '%s'", col_status, col_e2e, col_req)

    # planilha tratada (cada informação na coluna certa) para auditoria
    ts = caminho.stem.replace("med_export_", "")
    try:
        df.to_excel(PASTAS["downloads"] / "med_tratado_ultimo.xlsx", index=False)   # só o último (economiza espaço)
    except Exception as e:  # não impede a execução
        log.warning("Não consegui salvar a planilha tratada: %s", e)

    norm_status = lambda s: normalizar(corrigir_mojibake(str(s)).replace("_", " "))  # "Em AnÃ¡lise", "EM_ANALISE" -> "em analise"
    validos = {norm_status(s) for s in cfg.status_validos}
    contagem = df[col_status].value_counts().to_dict()
    log.info("Contagem por status: %s", contagem)
    conhecidos = validos | {norm_status(s) for s in STATUS_IGNORADOS}
    novos = [s for s in contagem if norm_status(s) not in conhecidos]
    if novos:
        log.warning("ATENÇÃO: status novo(s) no CSV, não processados: %s (se for 'Em Análise' escrito de outro jeito, inclua em status_validos)", novos)
    filtrado = df[df[col_status].map(norm_status).isin(validos)]

    contagem_e2e = filtrado[col_e2e].str.strip().value_counts()
    repetidos = contagem_e2e[contagem_e2e > 1]
    if len(repetidos):
        log.info("E2E com mais de uma notificação pendente (todas serão tratadas): %s", repetidos.to_dict())
    col_ab = achar_coluna(list(df.columns), "Abertura")
    col_sla = achar_coluna(list(df.columns), "Prazo/SLA", "Prazo", "SLA")
    filtro_cli = cfg.rec_clientes_incluir or []
    excl_cli = cfg.rec_clientes_excluir or []
    if (filtro_cli or excl_cli) and not col_cli:
        log.warning("Filtro de clientes configurado, mas o CSV não tem coluna de cliente; filtro ignorado.")
    elif filtro_cli or excl_cli:
        log.info("Recusa | clientes incluídos: %s | excluídos: %s", "; ".join(filtro_cli) or "todos",
                 "; ".join(excl_cli) or "nenhum")
    cads = carregar_clientes()

    # agrupa as notificações pendentes por E2E (um E2E pode ter várias)
    grupos_e2e: dict[str, dict] = {}
    cont = {"formato": 0, "valor": 0, "filtro": 0, "cadastro": 0}
    for _, row in filtrado.iterrows():
        e2e = row[col_e2e].strip()
        if not E2E_RE.match(e2e):
            cont["formato"] += 1
            continue
        g = grupos_e2e.setdefault(e2e, {"cli": row[col_cli].strip() if col_cli else "", "valores": [],
                                        "prio": None})
        v = valor_br(row[col_req]) if col_req else None
        g["valores"].append(v)
        p_ = _prioridade(row[col_sla] if col_sla else "", row[col_ab] if col_ab else "")
        if p_ and (g["prio"] is None or p_ < g["prio"]):
            g["prio"] = p_

    lista_p, limites, por_cliente = [], {}, {}
    for e2e, g in grupos_e2e.items():
        cli = g["cli"]
        if (filtro_cli or excl_cli) and col_cli and not cliente_escolhido(cli, filtro_cli, excl_cli):
            cont["filtro"] += 1
            continue
        cad = cadastro_do_cliente(cli, cads) if cli else None
        if cad is not None and not cad.recusa:
            cont["cadastro"] += 1
            continue
        limite = cad.limite if (cad is not None and cad.limite is not None) else cfg.valor_maximo
        vals = [v for v in g["valores"] if v is not None]
        if vals and min(vals) > limite:
            cont["valor"] += 1
            continue
        if limite != cfg.valor_maximo:
            limites[e2e] = float(limite)
        lista_p.append((g["prio"] or datetime.max, e2e))
        por_cliente[cli or "(sem cliente)"] = por_cliente.get(cli or "(sem cliente)", 0) + 1

    # mais urgente primeiro (Prazo/SLA; sem prazo = abertura mais antiga). E2E que já falhou 3+ vezes vai para o fim,
    # para não gastar o tempo da execução sempre nos mesmos casos travados.
    try:
        tent = json.loads(ARQ_TENTATIVAS.read_text(encoding="utf-8")) if ARQ_TENTATIVAS.exists() else {}
    except Exception:
        tent = {}
    lista_p = [((tent.get(e, {}).get("falhas", 0) >= 3), p_, e) for p_, e in lista_p]
    lista_p.sort()
    lista_p = [(p_, e) for _, p_, e in lista_p]
    lista = [e for _, e in lista_p]
    log.info("Status %s: %d linhas -> %d E2E para processar (fora do formato: %d | acima do limite: %d | "
             "cliente fora do filtro: %d | recusa desligada no cadastro: %d)",
             cfg.status_validos, len(filtrado), len(lista), cont["formato"], cont["valor"], cont["filtro"],
             cont["cadastro"])
    if por_cliente:
        def _lim(k):
            c_ = cadastro_do_cliente(k, cads)
            return br_valor(c_.limite) if (c_ and c_.limite is not None) else "geral"
        log.info("A recusar por cliente (limite): %s", "; ".join(f"{k}: {v} ({_lim(k)})" for k, v in
                                                                 sorted(por_cliente.items(), key=lambda x: -x[1])))
    if len(lista) > cfg.max_por_execucao:
        log.warning("Lista limitada a %d nesta execução (os mais urgentes primeiro; o restante fica para a próxima).",
                    cfg.max_por_execucao)
        lista = lista[: cfg.max_por_execucao]
    LIMITES_RECUSA.clear()
    LIMITES_RECUSA.update({e: v for e, v in limites.items() if e in set(lista)})
    return lista


LIMITES_RECUSA: dict[str, float] = {}


def _prioridade(sla: str, abertura: str):
    """Data/hora para ordenar (mais urgente primeiro). Prazo/SLA vem como 'Vencido há 5d', '7 dias restantes',
    '3h restantes' ou data; sem prazo, usa a data de abertura."""
    from datetime import timedelta
    t = normalizar(sla or "")
    m = re.search(r"(\d+)\s*(semanas?|meses|mes|dias?|d|horas?|h|min(?:utos?)?|m)\b", t)
    if m:
        n = int(m.group(1))
        un = m.group(2)
        delta = (timedelta(weeks=n) if un.startswith("sem") else timedelta(days=30 * n) if un.startswith("mes")
                 else timedelta(days=n) if un.startswith("d") else timedelta(hours=n) if un.startswith("h")
                 else timedelta(minutes=n))
        if "vencid" in t or "atras" in t:
            return datetime.now() - delta
        return datetime.now() + delta
    if "hoje" in t:
        return datetime.now()
    if "vencid" in t or "atrasad" in t:          # "Vencido" sem número: trata como vencido há 1 dia
        return datetime.now() - timedelta(days=1)
    for txt in (sla, abertura):
        t = str(txt or "").strip()
        for fmt in ("%d/%m/%Y %H:%M:%S", "%d/%m/%Y %H:%M", "%d/%m/%Y", "%Y-%m-%dT%H:%M:%S", "%Y-%m-%d %H:%M:%S",
                    "%Y-%m-%d"):
            try:
                return datetime.strptime(t[:19], fmt)
            except ValueError:
                pass
    return None


# ============================== histórico / auditoria ==============================
def carregar_historico() -> set[str]:
    if not ARQ_HISTORICO.exists():
        return set()
    with ARQ_HISTORICO.open(encoding="utf-8") as f:
        return {r["e2e"] for r in csv.DictReader(f, delimiter=";")}


def gravar_resultados(resultados: list[dict], modo: str, inicio: datetime) -> None:
    arq = PASTAS["auditoria"] / f"auditoria_{inicio:%Y%m}.csv"
    novo = not arq.exists()
    with arq.open("a", encoding="utf-8-sig", newline="") as f:
        w = csv.writer(f, delimiter=";")
        if novo:
            w.writerow(["execucao", "modo", "n", "e2e", "resultado", "detalhe", "hora"])
        for r in resultados:
            w.writerow([f"{inicio:%d/%m/%Y %H:%M}", modo, r.get("n"), r.get("e2e"), r.get("resultado"), r.get("detalhe"), r.get("hora")])
    recusados = [r for r in resultados if r.get("resultado") == "RECUSADO"]
    if recusados:
        novo = not ARQ_HISTORICO.exists()
        with ARQ_HISTORICO.open("a", encoding="utf-8", newline="") as f:
            w = csv.writer(f, delimiter=";")
            if novo:
                w.writerow(["e2e", "data"])
            for r in recusados:
                w.writerow([r["e2e"], f"{datetime.now():%d/%m/%Y %H:%M}"])


# ============================== Outlook Web (2FA) ==============================
def extrair_codigo(texto: str) -> str | None:
    m = re.search(r"minutos?\.?\s*([\d\s​]+)", texto, re.I)
    if m:
        dig = re.sub(r"\D", "", m.group(1))
        if len(dig) == 6:
            return dig
    m = re.search(r"c[oó]digo de verifica[cç][aã]o[^\n]*\n(?:[^\n]*\n){0,6}?\s*((?:\d[ \t​]*\n?\s*){6})(?!\d)", texto, re.I)
    if m:
        dig = re.sub(r"\D", "", m.group(1))
        if len(dig) == 6:
            return dig
    return None


async def abrir_pasta_codigo(owa, cfg: Cfg) -> None:
    if "outlook" not in owa.url or "/mail" not in owa.url:
        await owa.goto(cfg.url_outlook, wait_until="domcontentloaded")
    await asyncio.sleep(2)
    if "login.microsoftonline" in owa.url or "login.live" in owa.url:
        raise RuntimeError("Sessão do Outlook Web expirou. Rode configurar.bat (opção 2) e faça login de novo.")
    pasta = owa.get_by_role("treeitem", name=re.compile(rf"^\s*{re.escape(cfg.pasta_codigo)}\b", re.I)).first
    await pasta.wait_for(timeout=60000)
    await pasta.click()
    await owa.locator('[role="listbox"] [role="option"]').first.wait_for(timeout=30000)
    await asyncio.sleep(1)


async def topo_da_pasta(owa) -> tuple[object, str]:
    item = owa.locator('[role="listbox"] [role="option"]').first
    txt = (await item.get_attribute("aria-label")) or (await item.inner_text())
    return item, re.sub(r"\s+", " ", txt or "").strip()


async def ler_codigo_do_item(owa, item) -> str | None:
    await item.click()
    corpo = owa.locator('[aria-label="Corpo da mensagem"], [aria-label="Message body"], [role="document"]').first
    for _ in range(30):
        try:
            if await corpo.count():
                cod = extrair_codigo(await corpo.inner_text())
                if cod:
                    return cod
            cod = extrair_codigo(await owa.locator('[role="main"]').first.inner_text())
            if cod:
                return cod
        except Exception:
            pass
        await asyncio.sleep(0.5)
    return None


async def esperar_codigo_novo(owa, page_bo, cfg: Cfg, antes: str) -> str:
    t0, reenviou = time.time(), False
    while time.time() - t0 < cfg.espera_codigo_seg:
        if ARQ_PARAR.exists():
            raise RuntimeError("PARAR.txt encontrado")
        item, atual = await topo_da_pasta(owa)
        if atual and atual != antes:
            cod = await ler_codigo_do_item(owa, item)
            if cod:
                log.info("Código 2FA lido do e-mail mais recente da pasta '%s'.", cfg.pasta_codigo)
                return cod
        if not reenviou and time.time() - t0 > cfg.espera_codigo_seg / 2:
            log.warning("Código não chegou ainda; clicando em 'Reenviar código'.")
            try:
                await page_bo.get_by_text(re.compile(r"Reenviar c[oó]digo", re.I)).first.click()
            except Exception:
                pass
            reenviou = True
        await asyncio.sleep(3)
    raise RuntimeError("Não chegou e-mail novo com código de verificação no tempo limite.")


# ============================== Backoffice ==============================
CAMPO_BUSCA_MED = re.compile(r"End-to-end", re.I)


async def precisa_login(page, cfg: Cfg) -> bool:
    await page.goto(f"{cfg.url_backoffice}/portal/med", wait_until="domcontentloaded")
    for _ in range(60):
        senha = page.locator('input[type="password"]')
        if await senha.count() and await senha.first.is_visible():
            return True
        if await page.get_by_placeholder(CAMPO_BUSCA_MED).count():
            return False
        await asyncio.sleep(0.5)
    raise RuntimeError("Backoffice não carregou (nem login, nem tela de MED).")


async def digitar_otp(page, codigo: str) -> None:
    caixas = page.locator('input[maxlength="1"]:visible')
    if await caixas.count() != 6:
        todos = page.locator('input:visible:not([type="password"]):not([type="email"]):not([type="hidden"])')
        n = await todos.count()
        idx = list(range(max(0, n - 6), n))
        caixas_lista = [todos.nth(i) for i in idx]
    else:
        caixas_lista = [caixas.nth(i) for i in range(6)]
    if len(caixas_lista) != 6:
        raise RuntimeError("Não achei as 6 caixas do código de verificação.")
    await caixas_lista[0].click()
    await page.keyboard.type(codigo, delay=120)
    await asyncio.sleep(0.5)
    valores = "".join([await c.input_value() for c in caixas_lista])
    if valores != codigo:  # componente não avançou sozinho: preenche caixa a caixa
        for c, d in zip(caixas_lista, codigo):
            await c.fill(d)
        valores = "".join([await c.input_value() for c in caixas_lista])
    if valores != codigo:
        raise RuntimeError("Código não ficou preenchido corretamente nas caixas.")


async def _texto_tela(page) -> str:
    try:
        return await page.locator("body").inner_text(timeout=5000)
    except Exception:
        return ""


async def _esperar_resultado(page, ok_rx, timeout_s: int, antes: str = "") -> tuple[str, str]:
    """Espera a próxima tela do login: ('ok', '') ou ('erro', mensagem) ou ('timeout', '').
    Só considera como erro as linhas que APARECERAM depois do clique (textos fixos da tela, como
    'Esqueceu a senha? Redefinir', não contam)."""
    ja = {l.strip().lower() for l in antes.splitlines() if l.strip()}
    fim = time.time() + timeout_s
    while time.time() < fim:
        try:
            txt = await page.locator("body").inner_text(timeout=5000)
        except Exception:
            txt = ""
        if ok_rx(page, txt):
            return "ok", ""
        novas = "\n".join(l for l in txt.splitlines() if l.strip() and l.strip().lower() not in ja)
        m = RX_ERRO_LOGIN.search(novas) or RX_ERRO_CODIGO.search(novas)
        if m:
            linha = next((l for l in novas.splitlines() if m.group(0).lower() in l.lower()), m.group(0))
            return "erro", linha.strip()[:150]
        await asyncio.sleep(1)
    return "timeout", ""


async def login_backoffice(ctx, page, cfg: Cfg) -> None:
    """Login com proteção contra bloqueio de conta: uma única tentativa por execução; senha recusada, senha
    expirada ou código recusado SUSPENDEM o login automático na hora (sem nova tentativa); 2 falhas seguidas
    de qualquer outro tipo também suspendem. Libera com configurar.bat > 1 (nova senha) ou > 27."""
    try:
        lim_ = (agora - timedelta(hours=24)).strftime("%Y-%m-%d %H:%M:%S")
        inc = [json.loads(l) for l in ARQ_INCLUIDOS_AUTO.read_text(encoding="utf-8").splitlines() if l.strip()]
        inc = [x for x in inc if x.get("quando", "") >= lim_]
        if inc:
            atencao.append(f"{len(inc)} cliente(s) novo(s) incluído(s) sozinho(s) no clientes.csv nas últimas 24h "
                           f"(grupo/Teams padrão; confira se é o destino certo): " +
                           "; ".join(x["cliente"] for x in inc[-10:]))
    except Exception:
        pass
    try:
        lim = (agora - timedelta(hours=24)).strftime("%Y-%m-%d %H:%M:%S")
        fc = [json.loads(l) for l in ARQ_FALHAS_COPIA.read_text(encoding="utf-8").splitlines() if l.strip()]
        fc = [x for x in fc if x.get("quando", "") >= lim]
        if fc:
            atencao.append(f"{len(fc)} cópia(s) para o grupo do Teams '{fc[-1]['grupo']}' falharam nas últimas 24h "
                           "(o envio principal foi feito). Veja screenshots\\teams_nao_achou_*")
    except Exception:
        pass
    susp = login_suspenso()
    if susp:
        raise RuntimeError(f"Login automático suspenso desde {susp.get('desde')}: {susp.get('motivo')}. "
                           "Atualize a senha (configurar.bat > 1) ou libere (configurar.bat > 27).")
    email, senha = ler_credenciais()
    owa = await ctx.new_page()
    try:
        # Outlook primeiro: se a sessão do e-mail (MFA) caiu, para ANTES de digitar a senha no Backoffice
        await abrir_pasta_codigo(owa, cfg)
        _, antes = await topo_da_pasta(owa)  # e-mail mais recente ANTES de pedir o código

        await page.bring_to_front()
        campo_email = page.locator('input[type="email"], input[placeholder*="exemplo" i], input[name*="mail" i]').first
        await campo_email.fill(email)
        await page.locator('input[type="password"]').first.fill(senha)
        tela = await _texto_tela(page)
        await page.get_by_role("button", name=re.compile(r"^\s*Acessar\s*$", re.I)).click()
        res, msg = await _esperar_resultado(page, lambda p, t: bool(re.search(r"C[oó]digo de verifica", t, re.I)), 30, tela)
        if res == "erro":
            suspender_login(f"Backoffice recusou o login de {email}: \"{msg}\" (senha trocada/expirada?)")
            raise RuntimeError(f"Backoffice recusou a senha: {msg}. Login automático suspenso para não bloquear a conta.")
        if res == "timeout":
            registrar_falha_login("tela do código de verificação não apareceu")
            raise RuntimeError("Tela do código de verificação não apareceu depois do login.")
        log.info("Login enviado; aguardando e-mail com código.")

        await owa.bring_to_front()
        try:
            codigo = await esperar_codigo_novo(owa, page, cfg, antes)
        except RuntimeError as e:
            if "PARAR" not in str(e):
                registrar_falha_login(f"código não chegou no e-mail ({cfg.pasta_codigo})")
            raise

        await page.bring_to_front()
        await digitar_otp(page, codigo)
        tela = await _texto_tela(page)
        await page.get_by_role("button", name=re.compile(r"Verificar C[oó]digo", re.I)).click()
        res, msg = await _esperar_resultado(page, lambda p, t: "/portal" in p.url, 60, tela)
        if res == "erro":
            suspender_login(f"Backoffice recusou o código de verificação: \"{msg}\"")
            raise RuntimeError(f"Código de verificação recusado: {msg}. Login automático suspenso.")
        if res == "timeout":
            registrar_falha_login("não entrou no portal depois do código")
            raise RuntimeError("Não entrou no portal depois de digitar o código.")
        liberar_login()
        log.info("Login no Backoffice concluído.")
    finally:
        await owa.close()


async def ir_para_med(page, cfg: Cfg, recarregar: bool = False) -> None:
    if recarregar or "/portal/med" not in page.url:
        await page.goto(f"{cfg.url_backoffice}/portal/med", wait_until="domcontentloaded")
    await page.get_by_placeholder(CAMPO_BUSCA_MED).first.wait_for(timeout=60000)
    aba = page.get_by_role("tab", name=re.compile(r"^\s*PSP Recebedor\s*$", re.I))
    if await aba.count():
        await aba.first.click()
    else:
        await page.get_by_text("PSP Recebedor", exact=True).first.click()
    await page.wait_for_load_state("networkidle", timeout=60000)
    await asyncio.sleep(2)


async def _limpar_busca_med(page) -> bool:
    """Zera o campo de busca por E2E. A recusa deixa o último E2E digitado ali e, com ele preenchido,
    o 'Exportar' baixa só aquela notificação (foi o que gerou o dash de 25/11 com 1 MED)."""
    campo = page.get_by_placeholder(CAMPO_BUSCA_MED).first
    try:
        valor = (await campo.input_value(timeout=5000)).strip()
    except Exception:
        return False
    if not valor:
        return False
    await campo.fill("")
    await campo.press("Enter")
    await page.wait_for_load_state("networkidle", timeout=60000)
    await asyncio.sleep(3)
    return True


def _linhas_csv(caminho: Path) -> int:
    try:
        return len(ler_df_csv(caminho))
    except Exception:
        return 0


# ---------- validação da base exportada (nenhuma rotina pode usar base filtrada) ----------
ARQ_BASE_REF = PASTAS["estado"] / "base_referencia.json"
COLS_OBRIGATORIAS = ("Identificador", "End-to-end", "Cliente", "Status", "Requerido", "Abertura")


def perfil_base(caminho: Path) -> dict:
    """Retrato da base: linhas, datas, clientes, status e colunas. Usado para detectar export filtrado."""
    import pandas as pd
    df = ler_df_csv(caminho)
    cols = list(df.columns)
    faltam = [c for c in COLS_OBRIGATORIAS if not achar_coluna(cols, c)]
    c_ab, c_cli, c_st = achar_coluna(cols, "Abertura"), achar_coluna(cols, "Cliente"), achar_coluna(cols, "Status")
    datas = pd.to_datetime(df[c_ab].str.strip().str[:10], format="%d/%m/%Y", errors="coerce") if c_ab else pd.Series([], dtype="datetime64[ns]")
    return {"linhas": int(len(df)), "faltam": faltam,
            "min": datas.min().strftime("%Y-%m-%d") if datas.notna().any() else "",
            "max": datas.max().strftime("%Y-%m-%d") if datas.notna().any() else "",
            "clientes": int(df[c_cli].str.strip().nunique()) if c_cli else 0,
            "status": int(df[c_st].str.strip().nunique()) if c_st else 0}


def base_referencia() -> dict | None:
    try:
        return json.loads(ARQ_BASE_REF.read_text(encoding="utf-8"))
    except Exception:
        pass
    # sem referência gravada (1ª vez nesta versão): usa a MAIOR base entre os últimos exports, nunca a mais nova
    perfis = []
    for a in sorted(PASTAS["downloads"].glob("med_export_*.csv"), key=lambda x: x.stat().st_mtime)[-8:]:
        try:
            perfis.append(perfil_base(a))
        except Exception:
            continue
    perfis = [x for x in perfis if not x["faltam"] and x["linhas"]]
    if not perfis:
        return None
    ref = max(perfis, key=lambda x: x["linhas"])
    gravar_referencia(ref)
    return ref


def validar_base(caminho: Path, ref: dict | None = None) -> tuple[bool, str, dict]:
    """Compara a base com a última base completa aceita. Regras (base de MED é cumulativa):
       - colunas obrigatórias presentes e pelo menos 1 linha;
       - não pode ter menos de 90% das linhas da referência (busca, filtro de status/cliente/data);
       - a data mais antiga não pode 'pular' mais de 7 dias para frente (filtro de período);
       - não pode cair de vários clientes/status para 1 só (filtro de cliente/status)."""
    from datetime import date
    p = perfil_base(caminho)
    ref = base_referencia() if ref is None else ref
    if p["faltam"]:
        return False, f"colunas ausentes: {', '.join(p['faltam'])}", p
    if p["linhas"] == 0:
        return False, "base vazia", p
    if not ref:
        return True, "primeira base (sem referência)", p
    if p["linhas"] < ref["linhas"] * 0.9:
        return False, f"{p['linhas']} MEDs contra {ref['linhas']} da última base completa", p
    if ref.get("min") and p["min"]:
        pulo = (date.fromisoformat(p["min"]) - date.fromisoformat(ref["min"])).days
        if pulo > 7 and p["linhas"] <= ref["linhas"]:    # começou mais tarde E não cresceu = filtro de período
            return False, f"data mais antiga {p['min']} (a última base começava em {ref['min']}) — export com filtro de período", p
    if ref.get("clientes", 0) >= 3 and p["clientes"] <= 1:
        return False, "só 1 cliente na base — export com filtro de cliente", p
    if ref.get("status", 0) >= 3 and p["status"] <= 1:
        return False, "só 1 status na base — export com filtro de status", p
    return True, "ok", p


def gravar_referencia(p: dict) -> None:
    ARQ_BASE_REF.write_text(json.dumps({**p, "quando": datetime.now().isoformat(timespec="seconds")}), encoding="utf-8")


def exigir_base_completa(caminho: Path, uso: str, aceita_pendentes: bool = False) -> None:
    """Trava final antes de gerar/enviar qualquer coisa: se a base estiver filtrada, para com erro.
    Base só de pendentes (export por status) só passa onde aceita_pendentes=True (alerta)."""
    if caminho.name.startswith("med_pendentes"):
        if not aceita_pendentes:
            raise RuntimeError(f"{uso}: base {caminho.name} tem só pendentes (export por status); "
                               "este uso exige a base completa. Nada foi gerado nem enviado.")
        ok, motivo = validar_pendentes(caminho)
        if not ok:
            raise RuntimeError(f"{uso}: base {caminho.name} recusada ({motivo}). Nada foi gerado nem enviado.")
        log.warning("%s usando base SÓ COM PENDENTES (%s): casos já tratados não aparecem nela.", uso, caminho.name)
        return
    ok, motivo, _ = validar_base(caminho)
    if not ok:
        raise RuntimeError(f"{uso}: base {caminho.name} recusada ({motivo}). Nada foi gerado nem enviado.")


ARQ_EXPORT_PREF = PASTAS["estado"] / "export_formato.json"
RX_ERRO_EXPORT = re.compile(r"Internal Error|Erro interno|Erro ao exportar|Não foi possível exportar|"
                            r"Nao foi possivel exportar|Something went wrong", re.I)


def _formatos_export() -> list[str]:
    """CSV primeiro. Se o CSV falhou nas últimas 2h, começa direto pelo Excel (não perde 1-2 min por rodada)."""
    try:
        ate = datetime.fromisoformat(json.loads(ARQ_EXPORT_PREF.read_text(encoding="utf-8"))["excel_ate"])
        if datetime.now() < ate:
            return ["excel", "csv"]
    except Exception:
        pass
    return ["csv", "excel"]


def _marcar_formato(fmt_ok: str, csv_falhou: bool) -> None:
    try:
        if csv_falhou:
            ARQ_EXPORT_PREF.write_text(json.dumps({"excel_ate": (datetime.now() + timedelta(hours=2)).isoformat()}),
                                       encoding="utf-8")
        elif fmt_ok == "csv":
            ARQ_EXPORT_PREF.unlink(missing_ok=True)
    except OSError:
        pass


def _celula_csv(v) -> str:
    """Deixa a célula do Excel igual ao que o CSV do Backoffice traz (datas dd/mm/aaaa, valores 'R$ 1.234,56')."""
    if v is None:
        return ""
    if isinstance(v, datetime):
        return v.strftime("%d/%m/%Y") if (v.hour, v.minute, v.second) == (0, 0, 0) else v.strftime("%d/%m/%Y %H:%M:%S")
    if hasattr(v, "strftime"):                      # date
        return v.strftime("%d/%m/%Y")
    if isinstance(v, bool):
        return "Sim" if v else "Não"
    if isinstance(v, (int, float, Decimal)):
        return "R$ " + f"{float(v):,.2f}".replace(",", "X").replace(".", ",").replace("X", ".")
    return str(v).strip()


COLS_ESPERADAS_BASE = ("identificador", "endtoend", "cliente", "tipo", "status", "prazo", "requerido", "bloqueado",
                       "abertura")


# nomes que o Excel pode usar -> nome da coluna no CSV do Backoffice (o resto da automação usa os nomes do CSV)
SINONIMOS_BASE = (
    ("End-to-end ID", ("endtoend", "e2e", "idfimafim", "fimafim")),
    ("Identificador", ("identificador", "id", "idnotificacao", "notificacao", "idinfracao")),
    ("Cliente", ("cliente", "recebedor", "nomedocliente", "razaosocial", "empresa")),
    ("Status", ("status", "situacao", "estado")),
    ("Requerido", ("requerido", "valorrequerido", "valorsolicitado", "valor")),
    ("Bloqueado", ("bloqueado", "valorbloqueado")),
    ("Abertura", ("abertura", "dataabertura", "datadeabertura", "abertaem", "criadoem", "datacriacao", "data")),
    ("Prazo/SLA", ("prazo", "sla")),
    ("Tipo", ("tipo", "motivo")),
)


def _nome_canonico(titulo: str) -> str | None:
    c = re.sub(r"[^a-z0-9]", "", normalizar(titulo))
    if not c:
        return None
    for canon, sins in SINONIMOS_BASE:                 # primeiro igualdade, depois começo do nome
        if c in sins:
            return canon
    for canon, sins in SINONIMOS_BASE:
        if any(c.startswith(x) for x in sins if len(x) >= 4):
            return canon
    return None


def _pontos_cabecalho(txt: list[str]) -> int:
    return len({_nome_canonico(t) for t in txt if t} - {None})


def excel_para_csv(xlsx: Path, destino: Path) -> int:
    """Converte o export em Excel para o mesmo formato do export CSV (colunas, separador vírgula, UTF-8).
    Procura, em todas as abas, a linha de cabeçalho com mais colunas conhecidas (Identificador, End-to-end...)."""
    from openpyxl import load_workbook
    wb = load_workbook(xlsx, read_only=False, data_only=True)    # read_only=False: lê células mescladas/abas sem dimensão
    try:
        melhor = None                                   # (pontos, aba, nº da linha, cabeçalho)
        resumo = []
        for ws in wb.worksheets:
            for i, r in enumerate(ws.iter_rows(min_row=1, max_row=40, values_only=True), start=1):
                txt = [str(x).strip() if x is not None else "" for x in r]
                pts = _pontos_cabecalho(txt)
                if pts and (melhor is None or pts > melhor[0]):
                    melhor = (pts, ws, i, txt)
            resumo.append(f"{ws.title}: {ws.max_row} linhas x {ws.max_column} colunas")
        if not melhor or melhor[0] < 3:
            raise RuntimeError("não achei o cabeçalho da base no Excel (" + "; ".join(resumo) + ")")
        _, ws, lin_cab, cab = melhor
        n_col = max(i for i, c in enumerate(cab) if c) + 1
        original = cab[:n_col]
        usados, cab = set(), []
        for c in original:                              # renomeia para os nomes do CSV (sem repetir)
            k = _nome_canonico(c)
            if k and k not in usados:
                usados.add(k)
                cab.append(k)
            else:
                cab.append(c)
        col_valor = {i for i, c in enumerate(cab) if c in ("Requerido", "Bloqueado")}
        n = 0
        with destino.open("w", encoding="utf-8", newline="") as f:
            w = csv.writer(f, delimiter=",", lineterminator="\n")
            w.writerow(cab)
            for r in ws.iter_rows(min_row=lin_cab + 1, values_only=True):
                vals = list(r[:n_col]) + [None] * (n_col - len(r[:n_col]))
                if all(v is None or str(v).strip() == "" for v in vals):
                    continue
                out = []
                for i, v in enumerate(vals):
                    if i not in col_valor and isinstance(v, (int, float)) and not isinstance(v, bool):
                        out.append(str(int(v)) if float(v).is_integer() else str(v))   # número que não é valor
                    else:
                        out.append(_celula_csv(v))
                w.writerow(out)
                n += 1
        log.info("Excel: aba '%s', cabeçalho na linha %d: %s", ws.title, lin_cab,
                 " | ".join(o if o == c else f"{o} -> {c}" for o, c in zip(original, cab)))
        return n
    finally:
        wb.close()


async def _baixar_export(page, formato: str, destino_parcial: Path) -> None:
    """Clica em Exportar > Exportar como CSV/Excel e salva em destino_parcial (sempre como CSV).
    Se o Backoffice mostrar erro (ex.: 'erro interno do servidor'), falha na hora."""
    rx_item = re.compile(r"Exportar como CSV", re.I) if formato == "csv" else \
        re.compile(r"Exportar como (Excel|XLSX|XLS)\b", re.I)
    # espera o aviso de erro da tentativa anterior sumir (senão um aviso novo igual não seria percebido)
    for _ in range(10):
        if not await page.get_by_text(RX_ERRO_EXPORT).count():
            break
        await asyncio.sleep(1)
    antes_erro = await page.get_by_text(RX_ERRO_EXPORT).count()
    erros_rede: list[str] = []

    def _resposta(r):
        try:
            if r.status >= 500:
                erros_rede.append(f"HTTP {r.status}")
        except Exception:
            pass
    await page.get_by_role("button", name=re.compile(r"^\s*Exportar\s*$", re.I)).first.click()
    item = page.get_by_text(rx_item).first
    await item.wait_for(timeout=15000)
    espera = asyncio.ensure_future(page.wait_for_event("download", timeout=180000))
    page.on("response", _resposta)
    try:
        await item.click()
        while not espera.done():
            await asyncio.sleep(1)
            if await page.get_by_text(RX_ERRO_EXPORT).count() > antes_erro:
                msg = (await page.get_by_text(RX_ERRO_EXPORT).last.inner_text()).strip()[:150]
                raise RuntimeError(f"Backoffice respondeu erro no export {formato.upper()}: {msg}")
            if erros_rede and not espera.done():
                await asyncio.sleep(3)                  # dá tempo do download começar, se o erro foi de outra chamada
                if not espera.done():
                    raise RuntimeError(f"Backoffice respondeu erro no export {formato.upper()} ({erros_rede[0]})")
        download = espera.result()
    finally:
        page.remove_listener("response", _resposta)
        if not espera.done():
            espera.cancel()
        try:
            await page.keyboard.press("Escape")
        except Exception:
            pass
    if formato == "csv":
        await download.save_as(destino_parcial)
        return
    xlsx = destino_parcial.with_name(destino_parcial.stem + "_excel_tmp.xlsx")
    await download.save_as(xlsx)
    n = -1
    try:
        n = excel_para_csv(xlsx, destino_parcial)
        log.info("Export em Excel convertido para CSV (%d linhas).", n)
    finally:
        if n <= 0:                  # guarda o Excel que não converteu, para diagnóstico
            guarda = PASTAS["downloads"] / f"excel_nao_convertido_{datetime.now():%Y%m%d_%H%M%S}.xlsx"
            try:
                os.replace(xlsx, guarda)
                log.warning("Excel guardado para conferência: %s", guarda)
            except OSError:
                pass
        else:
            try:
                xlsx.unlink()
            except OSError:
                pass


async def exportar_csv(page, inicio: datetime, prefixo: str = "med_export", tentativas: int = 2) -> Path:
    """Exporta a base COMPLETA de MED. Tenta CSV; se o Backoffice der erro, exporta em Excel e converte para CSV
    (mesmas colunas e formato). Recusa export filtrado/truncado: limpa a busca, recarrega e tenta de novo."""
    destino = PASTAS["downloads"] / f"{prefixo}_{inicio:%Y%m%d_%H%M}.csv"
    motivo = ""
    for tentativa in range(1, tentativas + 1):
        if tentativa >= 2:
            await page.goto(page.url.split("?")[0], wait_until="domcontentloaded")
            await page.get_by_placeholder(CAMPO_BUSCA_MED).first.wait_for(timeout=60000)
            aba = page.get_by_role("tab", name=re.compile(r"^\s*PSP Recebedor\s*$", re.I))
            if await aba.count():
                await aba.first.click()
            await page.wait_for_load_state("networkidle", timeout=60000)
            await asyncio.sleep(3)
        if await _limpar_busca_med(page):
            log.info("Campo de busca estava preenchido; limpei antes de exportar.")
        parcial = destino.with_suffix(".part")
        fmt_ok, csv_falhou, erros = None, False, []
        for fmt in _formatos_export():
            try:
                await _baixar_export(page, fmt, parcial)
                fmt_ok = fmt
                break
            except Exception as e:
                erros.append(f"{fmt.upper()}: {e}")
                if fmt == "csv":
                    csv_falhou = True
                log.warning("Export em %s falhou (%s)%s", fmt.upper(), str(e)[:200],
                            "; tentando o outro formato." if len(erros) == 1 else ".")
                await asyncio.sleep(3)
        if not fmt_ok:
            motivo = " | ".join(x[:200] for x in erros)
            log.warning("Export falhou nos dois formatos. Tentativa %d de %d.", tentativa, tentativas)
            continue
        _marcar_formato(fmt_ok, csv_falhou)
        ok, motivo, perfil = validar_base(parcial)
        if ok:
            os.replace(parcial, destino)        # só aparece para as outras tarefas quando estiver completo
            gravar_referencia(perfil)
            log.info("CSV exportado%s: %s (%d MEDs, %d clientes, abertura de %s a %s)",
                     " (via Excel)" if fmt_ok == "excel" else "", destino.name, perfil["linhas"],
                     perfil["clientes"], perfil["min"], perfil["max"])
            try:
                incluir_clientes_novos_auto(destino)
            except Exception as e:      # nunca atrapalha a tarefa: quem não entrou fica para a próxima rodada
                log.warning("Inclusão automática de clientes novos não foi feita agora: %s", e)
            return destino
        log.warning("Export recusado (%s). Tentativa %d de %d.", motivo, tentativa, tentativas)
        try:
            parcial.unlink()
        except OSError:
            pass
    raise RuntimeError(f"Export do Backoffice falhou ou veio filtrado/incompleto ({motivo}). "
                       "Nada foi gerado com base parcial. Confira a tela de MED (busca, filtros, aba PSP Recebedor).")


# ---------- export por status (plano C): só para a recusa e o alerta ----------
# Quando o Backoffice não entrega a base completa (nem CSV nem Excel), filtra "Status da Solicitação" = Recebida,
# exporta; depois = Em análise, exporta; e junta as duas. Essa base tem SÓ os pendentes: serve para recusar e para o
# alerta; relatórios, consolidado, resumo e dash continuam exigindo a base completa.
STATUS_PENDENTES = ("Recebida", "Em análise")          # como aparecem na lista do filtro
CAB_BASE = ["Identificador", "End-to-end ID", "Cliente", "Tipo", "Status", "Prazo/SLA", "Requerido", "Bloqueado",
            "Abertura"]
ARQ_COMPLETO_FALHOU = PASTAS["estado"] / "export_completo_falhou.txt"
RX_SEM_RESULTADO = re.compile(r"nenhum(a)? (resultado|registro|notifica|item)|sem resultados|não encontr|nao encontr|"
                              r"no results|nada encontrado", re.I)


def _chave_status(s: str) -> str:
    return re.sub(r"[^a-z]", "", normalizar(str(s or "")))


def eh_base_pendentes(caminho: Path | None) -> bool:
    return bool(caminho) and caminho.name.startswith("med_pendentes")


def validar_base_status(caminho: Path, status: str) -> tuple[bool, str, int]:
    """Base exportada com filtro: TODAS as linhas têm de estar no status filtrado (senão o filtro não pegou)."""
    df = ler_df_csv(caminho)
    cols = list(df.columns)
    faltam = [c for c in ("Identificador", "End-to-end", "Cliente", "Status", "Requerido") if not achar_coluna(cols, c)]
    if faltam:
        return False, "colunas ausentes: " + ", ".join(faltam), 0
    st = df[achar_coluna(cols, "Status")].astype(str).map(_chave_status)
    outros = sorted(set(df[achar_coluna(cols, "Status")].astype(str)[st != _chave_status(status)]))
    if outros:
        return False, f"veio com outros status além de '{status}': {', '.join(outros[:6])}", len(df)
    return True, "ok", len(df)


def validar_pendentes(caminho: Path) -> tuple[bool, str]:
    df = ler_df_csv(caminho)
    cols = list(df.columns)
    faltam = [c for c in ("Identificador", "End-to-end", "Cliente", "Status", "Requerido") if not achar_coluna(cols, c)]
    if faltam:
        return False, "colunas ausentes: " + ", ".join(faltam)
    validos = {_chave_status(x) for x in STATUS_PENDENTES}
    ruins = sorted({x for x in df[achar_coluna(cols, "Status")].astype(str) if _chave_status(x) not in validos})
    if ruins:
        return False, "status fora de Recebida/Em análise: " + ", ".join(ruins[:6])
    return True, "ok"


def ultimo_pendentes(max_idade_min: float) -> Path | None:
    arqs = sorted((a for a in PASTAS["downloads"].glob("med_pendentes_*.csv") if "_conf_" not in a.name),
                  key=lambda a: a.stat().st_mtime)      # a da conferência é pós-recusa: o alerta perderia casos
    if not arqs:
        return None
    a = arqs[-1]
    if (time.time() - a.stat().st_mtime) > max_idade_min * 60:
        return None
    ok, motivo = validar_pendentes(a)
    if not ok:
        log.warning("Ignorando %s: %s.", a.name, motivo)
        return None
    return a


async def _clicavel(loc) -> bool:
    """True se o elemento está realmente na frente (nada cobrindo o meio dele). O painel de filtros do Backoffice
    fica no HTML mesmo fechado/animando; 'visível' para o Playwright não quer dizer que dá para clicar."""
    try:
        if not await loc.count():
            return False
        await loc.scroll_into_view_if_needed(timeout=3000)
        return await loc.evaluate("""e => {
            const r = e.getBoundingClientRect();
            if (r.width < 2 || r.height < 2) return false;
            const x = r.left + r.width / 2, y = r.top + r.height / 2;
            if (x < 0 || y < 0 || x > innerWidth || y > innerHeight) return false;
            const t = document.elementFromPoint(x, y);
            return !!t && (t === e || e.contains(t) || t.contains(e));
        }""")
    except Exception:
        return False


async def _esperar_clicavel(loc, segundos: float) -> bool:
    fim = time.time() + segundos
    while time.time() < fim:
        if await _clicavel(loc):
            return True
        await asyncio.sleep(0.4)
    return False


def _loc_campo_status(page):
    por_id = page.locator("#status-filter")
    rot = page.get_by_text(re.compile(r"^\s*Status da Solicita", re.I)).first
    por_rotulo = rot.locator("xpath=following::*[self::select or @role='combobox' or self::button][1]")
    return por_id, por_rotulo


async def _campo_status_solicitacao(page):
    por_id, por_rotulo = _loc_campo_status(page)
    return por_id.first if await por_id.count() else por_rotulo


async def _painel_filtros(page):
    """Abre o painel de Filtros e só devolve quando o campo de status e o 'Aplicar Filtro' dá para clicar de verdade
    (espera a animação de abrir). Se o painel estava aberto e o clique fechou, clica de novo."""
    aplicar = page.get_by_role("button", name=re.compile(r"^\s*Aplicar Filtro\s*$", re.I)).first
    campo = await _campo_status_solicitacao(page)
    if await _clicavel(campo) and await _clicavel(aplicar):
        return aplicar
    bt = page.get_by_role("button", name=re.compile(r"^\s*Filtros?\s*$", re.I)).first
    for _ in range(3):
        await page.evaluate("window.scrollTo(0, 0)")
        await bt.click()
        await asyncio.sleep(0.8)                            # animação de abrir (duration-300)
        campo = await _campo_status_solicitacao(page)
        if await _esperar_clicavel(campo, 5) and await _esperar_clicavel(aplicar, 3):
            return aplicar
    raise RuntimeError("não consegui abrir o painel de Filtros (o campo Status da Solicitação continua coberto)")


async def _abrir_lista_status(page, campo) -> None:
    """Abre a lista do campo (Radix Select): clique normal; se algo cobrir, pelo teclado (foco + Enter)."""
    try:
        await campo.click(timeout=5000)
    except Exception:
        await campo.focus()
        await page.keyboard.press("Enter")
    try:
        await page.get_by_role("listbox").first.wait_for(state="visible", timeout=4000)
    except Exception:
        await campo.focus()
        await page.keyboard.press("ArrowDown")
        await page.get_by_role("listbox").first.wait_for(state="visible", timeout=4000)


async def _selecionar_status(page, status: str) -> None:
    """Escolhe o status no campo 'Status da Solicitação' e confere que ficou escolhido."""
    campo = await _campo_status_solicitacao(page)
    alvo = _chave_status(status)
    tag = (await campo.evaluate("e => e.tagName")).lower()
    if tag == "select":
        textos = await campo.evaluate("e => Array.from(e.options).map(o => o.text)")
        certo = next((t for t in textos if _chave_status(t) == alvo), None)
        if not certo:
            raise RuntimeError(f"opção '{status}' não existe no filtro (opções: {', '.join(textos)})")
        await campo.select_option(label=certo)
    else:
        await _abrir_lista_status(page, campo)
        rx = re.compile(rf"^\s*{re.escape(status)}\s*$", re.I)
        opcao = page.get_by_role("option", name=rx)
        if not await opcao.count():
            opcao = page.get_by_role("listbox").get_by_text(rx)
        if not await opcao.count():
            nomes = await page.get_by_role("option").all_inner_texts()
            raise RuntimeError(f"opção '{status}' não apareceu na lista do filtro (opções: {', '.join(nomes)})")
        try:
            await opcao.first.click(timeout=5000)
        except Exception:                               # Radix: escolhe pelo teclado se o clique for bloqueado
            await opcao.first.focus()
            await page.keyboard.press("Enter")
        await asyncio.sleep(0.5)
        try:
            if await page.get_by_role("listbox").count() and await page.get_by_role("listbox").first.is_visible():
                await page.keyboard.press("Escape")
        except Exception:
            pass
    # conferência do que ficou no campo
    if tag == "select":
        escolhido = await campo.evaluate("e => e.options[e.selectedIndex] ? e.options[e.selectedIndex].text : ''")
        escolhidos = [escolhido]
    else:
        escolhido = (await campo.inner_text()).strip()
        escolhidos = [x for x in re.split(r"[,;\n]+", escolhido) if x.strip()]
    chaves = {_chave_status(x) for x in escolhidos} - {"", "selecione", "x"}
    if chaves != {alvo}:
        raise RuntimeError(f"o filtro de status ficou como '{escolhido}' em vez de '{status}'")


async def _clicar(page, loc, nome: str) -> None:
    """Clique que não fica rolando a tela: se algo cobrir o botão, usa o teclado (foco + Enter)."""
    try:
        await loc.click(timeout=5000)
    except Exception:
        try:
            await loc.focus()
            await page.keyboard.press("Enter")
        except Exception as e:
            raise RuntimeError(f"não consegui clicar em '{nome}': {e}")


async def _estados_na_tabela(page) -> list[str]:
    """Lê a coluna 'Estado' (ou 'Status') de todas as linhas visíveis da tabela de MED."""
    return await page.evaluate(r"""() => {
      const norm = s => (s || '').normalize('NFD').replace(/[\u0300-\u036f]/g, '').toLowerCase().trim();
      for (const t of document.querySelectorAll('table')) {
        const ths = Array.from(t.querySelectorAll('thead th, thead td'));
        let idx = ths.findIndex(h => ['estado', 'status'].includes(norm(h.innerText)));
        if (idx < 0) continue;
        return Array.from(t.querySelectorAll('tbody tr'))
          .map(tr => tr.querySelectorAll('td')[idx])
          .filter(td => td)
          .map(td => td.innerText.trim());
      }
      return null;
    }""")


# status da lista do filtro -> como pode aparecer na tela/arquivo (o CSV usa nomes internos em alguns casos)
EQUIV_STATUS = {
    "recebida": {"recebida"},
    "emanalise": {"emanalise"},
    "emprocessamento": {"emprocessamento"},
    "aceite": {"aceite", "aceita", "aceito", "fechadaaceita", "fechadaaceite", "closedaccepted", "accepted"},
    "recusada": {"recusada", "rejeitada", "fechadarejeitada", "closedrejected", "rejected"},
    "canceladapelobacen": {"canceladapelobacen", "cancelada", "closedcancelled", "cancelled", "canceled"},
}


def _compativel(status: str, valor: str) -> bool:
    a, b = _chave_status(status), _chave_status(valor)
    return b == a or b in EQUIV_STATUS.get(a, set())


async def _aguardar_tabela_filtrada(page, status: str, espera_s: int = 45, flexivel: bool = False) -> tuple[int, str]:
    """Só segue quando TODAS as linhas da tela estão num status só (2 leituras iguais seguidas) e esse status é o
    filtrado (flexivel=True aceita um nome diferente na tela, desde que todas as linhas tenham o MESMO status).
    Tabela vazia ou sem tabela (o Backoffice troca a tabela por um aviso quando não há resultado) por ~12 s
    = 0 casos. Devolve (linhas na tela, status visto)."""
    ultimo, iguais, vazias, fim = None, 0, 0, time.time() + espera_s
    while time.time() < fim:
        await asyncio.sleep(1.5)
        estados = await _estados_na_tabela(page)
        if not estados:
            vazias += 1
            try:
                vazio = await page.get_by_text(RX_SEM_RESULTADO).count()
            except Exception:
                vazio = 0
            if vazio or vazias >= 8:
                return 0, ""
            continue
        vazias = 0
        unicos = {_chave_status(e) for e in estados}
        ok = len(unicos) == 1 and (flexivel or _compativel(status, estados[0]))
        assinatura = (ok, tuple(estados))
        iguais = iguais + 1 if assinatura == ultimo else 0
        ultimo = assinatura
        if ok and iguais >= 1:
            return len(estados), estados[0]
    vistos = sorted(set(ultimo[1])) if ultimo else []
    raise RuntimeError(f"o filtro '{status}' não ficou aplicado na tela"
                       + (f" (estados na tela: {', '.join(vistos[:5])})" if vistos else " (tabela não carregou)"))


async def _limpar_filtros(page) -> None:
    """Clica em 'Limpar Filtro' só se o botão estiver de fato na frente (painel aberto)."""
    try:
        bt = page.get_by_role("button", name=re.compile(r"^\s*Limpar Filtros?\s*$", re.I)).first
        if await _clicavel(bt):
            await bt.click(timeout=5000)
            await page.wait_for_load_state("networkidle", timeout=30000)
            await asyncio.sleep(1)
    except Exception:
        pass


STATUS_TODOS = ("Recebida", "Em análise", "Em Processamento", "Aceite", "Recusada", "Cancelada pelo Bacen")
STATUS_NOMES_CONHECIDOS = ("Recebida", "Em análise", "Em Processamento")   # mesmo nome na tela e no arquivo
ARQ_COMPLETO_DESDE = PASTAS["estado"] / "export_completo_falhou_desde.txt"


def _marcar_falha_completo(e: Exception) -> None:
    ARQ_COMPLETO_FALHOU.write_text(f"{datetime.now():%d/%m/%Y %H:%M} {e}"[:500], encoding="utf-8")
    if not ARQ_COMPLETO_DESDE.exists():
        ARQ_COMPLETO_DESDE.write_text(f"{datetime.now():%d/%m/%Y %H:%M}", encoding="utf-8")


def _marcar_ok_completo() -> None:
    ARQ_COMPLETO_FALHOU.unlink(missing_ok=True)
    ARQ_COMPLETO_DESDE.unlink(missing_ok=True)


def contingencia_desde() -> str:
    try:
        return ARQ_COMPLETO_DESDE.read_text(encoding="utf-8").strip()
    except OSError:
        return ""


async def _recarregar_med(page) -> None:
    await page.goto(page.url.split("?")[0], wait_until="domcontentloaded")
    await page.get_by_placeholder(CAMPO_BUSCA_MED).first.wait_for(timeout=60000)
    aba = page.get_by_role("tab", name=re.compile(r"^\s*PSP Recebedor\s*$", re.I))
    if await aba.count():
        await aba.first.click()
    await page.wait_for_load_state("networkidle", timeout=60000)
    await asyncio.sleep(2)


async def _aplicar_filtro_status(page, status: str, flexivel: bool) -> tuple[int, str]:
    await _limpar_filtros(page)                     # parte do zero (o campo pode aceitar mais de um status)
    aplicar = await _painel_filtros(page)
    await _selecionar_status(page, status)
    await _clicar(page, aplicar, "Aplicar Filtro")
    await page.wait_for_load_state("networkidle", timeout=60000)
    return await _aguardar_tabela_filtrada(page, status, flexivel=flexivel)


async def _exportar_um_status(page, status: str, inicio: datetime, prefixo: str, flexivel: bool,
                              usados: dict[str, str]) -> tuple[list, list | None]:
    """Filtra um status, confere a tela, baixa (CSV; se der erro, Excel) e confere o arquivo:
    todas as linhas num status só, compatível com o filtro, e que não seja o mesmo de outro filtro."""
    n_tela, v_tela = await _aplicar_filtro_status(page, status, flexivel)
    log.info("Filtro '%s' aplicado e conferido na tela (%d linha(s) visíveis%s).", status, n_tela,
             f"; estado na tela: {v_tela}" if n_tela and _chave_status(v_tela) != _chave_status(status) else "")
    if n_tela == 0:
        return [], None
    parcial = PASTAS["downloads"] / f"{prefixo}_{_chave_status(status)}_{inicio:%Y%m%d_%H%M}.part"
    erros = []
    for fmt in ("csv", "excel"):
        try:
            await _baixar_export(page, fmt, parcial)
            df = ler_df_csv(parcial)
            cols = list(df.columns)
            faltam = [c for c in ("Identificador", "End-to-end", "Cliente", "Status", "Requerido")
                      if not achar_coluna(cols, c)]
            if faltam:
                raise RuntimeError("colunas ausentes: " + ", ".join(faltam))
            vals = sorted(set(df[achar_coluna(cols, "Status")].astype(str).str.strip()))
            if len(vals) != 1:
                raise RuntimeError(f"veio com mais de um status ({', '.join(vals[:6])}): o filtro não pegou")
            v = vals[0]
            conhecido = status in STATUS_NOMES_CONHECIDOS or not flexivel
            if conhecido and not _compativel(status, v):
                raise RuntimeError(f"veio com o status '{v}' em vez de '{status}'")
            if not conhecido and not _compativel(status, v):
                log.info("Status '%s' aparece no arquivo como '%s'.", status, v)
            dono = next((k for k, x in usados.items() if _chave_status(x) == _chave_status(v)), None)
            if dono:
                raise RuntimeError(f"veio com o mesmo status do filtro '{dono}' ({v}): o filtro não pegou")
            if len(df) < n_tela:
                raise RuntimeError(f"arquivo com {len(df)} linha(s), menos que as {n_tela} da tela")
            usados[status] = v
            with parcial.open(encoding="utf-8-sig", newline="") as f:
                rd = list(csv.reader(f))
            parcial.unlink(missing_ok=True)
            return rd[1:], rd[0]
        except Exception as e:
            erros.append(f"{fmt.upper()}: {str(e)[:200]}")
            parcial.unlink(missing_ok=True)
            log.warning("Export '%s' em %s falhou (%s)%s", status, fmt.upper(), str(e)[:200],
                        "; tentando Excel." if fmt == "csv" else ".")
            try:                                     # o filtro pode ter se perdido: confere de novo
                await _aguardar_tabela_filtrada(page, status, espera_s=20, flexivel=flexivel)
            except Exception:
                await _aplicar_filtro_status(page, status, flexivel)
    raise RuntimeError(f"export de '{status}' falhou: " + " | ".join(erros))


async def _exportar_por_status(page, inicio: datetime, prefixo: str, lista: tuple, flexivel: bool) -> tuple:
    if await _limpar_busca_med(page):
        log.info("Campo de busca estava preenchido; limpei antes de exportar.")
    linhas_total, cab, contagem, usados = [], None, {}, {}
    try:
        for status in lista:
            rows, cab_ = await _exportar_um_status(page, status, inicio, prefixo, flexivel, usados)
            contagem[status] = len(rows)
            if cab_ is None:
                continue
            if cab is None:
                cab = cab_
            elif [_chave_status(c) for c in cab_] != [_chave_status(c) for c in cab]:
                raise RuntimeError("os exports por status vieram com colunas diferentes")
            linhas_total += rows
    finally:
        await _limpar_filtros(page)
    return linhas_total, cab or CAB_BASE, contagem


async def exportar_pendentes(page, inicio: datetime, prefixo: str = "med_pendentes") -> Path:
    """Contingência da recusa/alerta: Recebida + Em análise (CSV; se der erro, Excel), conferindo o filtro na tela
    ANTES de baixar e o arquivo DEPOIS (todas as linhas no status filtrado)."""
    destino = PASTAS["downloads"] / f"{prefixo}_{inicio:%Y%m%d_%H%M}.csv"
    linhas_total, cab, contagem = await _exportar_por_status(page, inicio, prefixo, STATUS_PENDENTES, False)
    tmp = destino.with_suffix(".part")
    with tmp.open("w", encoding="utf-8", newline="") as f:
        w = csv.writer(f, delimiter=",", lineterminator="\n")
        w.writerow(cab)
        w.writerows(linhas_total)
    ok, motivo = validar_pendentes(tmp)
    if not ok:
        tmp.unlink(missing_ok=True)
        raise RuntimeError(f"base de pendentes recusada: {motivo}")
    os.replace(tmp, destino)
    log.warning("Base SÓ COM PENDENTES gerada (export completo indisponível): %s | %s. "
                "Usada só na recusa e no alerta.", destino.name,
                " + ".join(f"{k}: {v}" for k, v in contagem.items()))
    return destino


async def exportar_todos_status(page, inicio: datetime, prefixo: str = "med_export") -> Path:
    """Contingência dos relatórios: exporta CADA status separado e junta numa base completa. Só vale se passar
    na mesma checagem da base completa normal (tamanho, período, clientes, status)."""
    destino = PASTAS["downloads"] / f"{prefixo}_{inicio:%Y%m%d_%H%M}.csv"
    linhas_total, cab, contagem = await _exportar_por_status(page, inicio, prefixo, STATUS_TODOS, True)
    tmp = destino.with_suffix(".part")
    with tmp.open("w", encoding="utf-8", newline="") as f:
        w = csv.writer(f, delimiter=",", lineterminator="\n")
        w.writerow(cab)
        w.writerows(linhas_total)
    ok, motivo, perfil = validar_base(tmp)
    if not ok:
        tmp.unlink(missing_ok=True)
        raise RuntimeError(f"base montada por status recusada ({motivo}); contagem: "
                           + ", ".join(f"{k}: {v}" for k, v in contagem.items()))
    os.replace(tmp, destino)
    gravar_referencia(perfil)
    log.warning("CSV exportado POR STATUS (contingência): %s (%d MEDs, %d clientes, abertura de %s a %s) | %s",
                destino.name, perfil["linhas"], perfil["clientes"], perfil["min"], perfil["max"],
                " + ".join(f"{k}: {v}" for k, v in contagem.items()))
    try:
        incluir_clientes_novos_auto(destino)
    except Exception as e:
        log.warning("Inclusão automática de clientes novos não foi feita agora: %s", e)
    return destino


async def exportar_base_completa(page, inicio: datetime, prefixo: str = "med_export") -> Path:
    """Relatórios, dash, coleta, consolidado: base completa (CSV -> Excel); se o Backoffice não entregar,
    usa uma base completa recente (até 25 min) ou monta a base completa status por status."""
    recente = False
    try:
        recente = (time.time() - ARQ_COMPLETO_FALHOU.stat().st_mtime) < 2 * 3600
    except OSError:
        pass
    try:
        arq = await exportar_csv(page, inicio, prefixo, tentativas=1 if recente else 2)
        _marcar_ok_completo()
        return arq
    except Exception as e:
        _marcar_falha_completo(e)
        log.warning("Export completo indisponível (%s). Contingência: base completa por status.", str(e)[:250])
    a = ultimo_export(25)
    if a:
        log.info("Usando base completa recente (contingência): %s", a.name)
        return a
    await _recarregar_med(page)
    return await exportar_todos_status(page, inicio, prefixo)


async def exportar_para_tratamento(page, inicio: datetime, prefixo: str = "med_export") -> Path:
    """Recusa e alerta: base completa (CSV -> Excel); se o Backoffice não entregar, base por status (só pendentes)."""
    recente = False
    try:
        recente = (time.time() - ARQ_COMPLETO_FALHOU.stat().st_mtime) < 2 * 3600
    except OSError:
        pass
    try:
        arq = await exportar_csv(page, inicio, prefixo, tentativas=1 if recente else 2)
        _marcar_ok_completo()
        return arq
    except Exception as e:
        _marcar_falha_completo(e)
        log.warning("Export completo indisponível (%s). Indo para o export por status (Recebida / Em análise).",
                    str(e)[:300])
    await _recarregar_med(page)
    return await exportar_pendentes(page, inicio, "med_pendentes" if prefixo == "med_export" else "med_pendentes_conf")


async def rodar_script_recusa(page, cfg: Cfg, lista: list[str], inicio: datetime,
                              prazo_final: float | None = None) -> dict:
    js = (BASE_DIR / "med_recusa.js").read_text(encoding="utf-8").strip().rstrip(";")
    payload = {"dryRun": cfg.dry_run, "valorMaximo": float(cfg.valor_maximo),
               "justificativa": cfg.justificativa, "lista": lista,
               "statusValidos": cfg.status_validos,
               "limites": {e: LIMITES_RECUSA[e] for e in lista if e in LIMITES_RECUSA},
               "esperaBuscaSeg": cfg.espera_busca_seg}
    # cópia pronta para colar no console (F12), caso precise rodar manualmente
    (PASTAS["scripts_gerados"] / f"console_{inicio:%Y%m%d_%H%M}.js").write_text(
        f"({js})({json.dumps(payload, ensure_ascii=False, indent=1)}).then(r => console.table(r.resultados));\n",
        encoding="utf-8")

    tarefa = asyncio.create_task(page.evaluate(js, payload))
    limite = prazo_final if prazo_final else time.time() + cfg.tempo_maximo_min * 60
    while not tarefa.done():
        if ARQ_PARAR.exists() or time.time() > limite:
            log.warning("Interrompendo o script (%s).", "PARAR.txt" if ARQ_PARAR.exists() else "tempo máximo")
            try:
                await page.evaluate("window.PARAR_MED = true")
            except Exception:
                pass
            break
        await asyncio.sleep(2)
    return await tarefa



# ============================== rotinas extras: alerta WhatsApp, dash, Teams ==============================
ARQ_ALERTA_ULT = PASTAS["estado"] / "whatsapp_ultimo_envio.txt"
ARQ_ALERTA_ENVIADOS = PASTAS["estado"] / "whatsapp_enviados.csv"


def br_valor(v) -> str:
    s = f"{Decimal(v):,.2f}"
    return "R$ " + s.replace(",", "X").replace(".", ",").replace("X", ".")


def br_int(n: int) -> str:
    return f"{n:,}".replace(",", ".")


def ler_df_csv(caminho: Path):
    import pandas as pd
    texto = ler_texto_csv(caminho)
    primeira = texto.splitlines()[0] if texto else ""
    sep = max([";", ",", "\t", "|"], key=primeira.count)
    df = pd.read_csv(io.StringIO(texto), sep=sep, dtype=str, keep_default_na=False, quotechar='"')
    df.columns = [str(c).strip().strip('"').strip() for c in df.columns]
    return df


def _hora(txt: str):
    h, m = txt.split(":")
    return int(h) * 60 + int(m)


# ---------- seleção dos casos de valor alto ----------
def casos_valor_alto(arq_csv: Path, cfg: Cfg) -> list[dict]:
    df = ler_df_csv(arq_csv)
    cols = list(df.columns)
    c_id = achar_coluna(cols, "Identificador")
    c_e2e = achar_coluna(cols, "End-to-end ID")
    c_st = achar_coluna(cols, "Status", "Estado")
    c_req = achar_coluna(cols, "Requerido")
    c_cli = achar_coluna(cols, "Cliente")
    c_tipo = achar_coluna(cols, "Tipo")
    c_ab = achar_coluna(cols, "Abertura")
    if not all([c_id, c_e2e, c_st, c_req]):
        raise RuntimeError(f"CSV sem as colunas necessárias para o alerta. Colunas: {cols}")
    norm_st = lambda x: normalizar(corrigir_mojibake(str(x)).replace("_", " "))
    validos = {norm_st(x) for x in (cfg.whats_status or [])}
    casos = []
    cads = carregar_clientes()
    for _, r in df.iterrows():
        if validos and norm_st(r[c_st]) not in validos:
            continue
        v = valor_br(r[c_req])
        cad = cadastro_do_cliente(r[c_cli], cads) if c_cli else None
        corte_v = cad.valor_alerta if (cad and cad.valor_alerta is not None) else cfg.valor_alerta
        if v is None or v < corte_v:
            continue
        casos.append({"id": r[c_id].strip(), "e2e": r[c_e2e].strip(), "status": corrigir_mojibake(r[c_st]),
                      "valor": v, "cliente": r[c_cli] if c_cli else "", "tipo": r[c_tipo] if c_tipo else "",
                      "abertura": r[c_ab] if c_ab else ""})
    casos.sort(key=lambda c: c["valor"], reverse=True)
    return casos


def ids_ja_enviados() -> set[str]:
    if not ARQ_ALERTA_ENVIADOS.exists():
        return set()
    with ARQ_ALERTA_ENVIADOS.open(encoding="utf-8") as f:
        return {r["id"] for r in csv.DictReader(f, delimiter=";")}


def registrar_enviados(casos: list[dict]) -> None:
    novo = not ARQ_ALERTA_ENVIADOS.exists()
    with ARQ_ALERTA_ENVIADOS.open("a", encoding="utf-8", newline="") as f:
        w = csv.writer(f, delimiter=";")
        if novo:
            w.writerow(["id", "e2e", "valor", "enviado_em"])
        for c in casos:
            w.writerow([c["id"], c["e2e"], str(c["valor"]), f"{datetime.now():%d/%m/%Y %H:%M}"])


def montar_mensagens_alerta(casos: list[dict], cfg: Cfg) -> list[str]:
    msgs, n = [], cfg.whats_max_por_msg
    partes = [casos[i:i + n] for i in range(0, len(casos), n)]
    for k, parte in enumerate(partes, 1):
        clientes = sorted({c["cliente"] for c in casos if c["cliente"]})
        tipo_txt = "novo(s)" if cfg.whats_somente_novos else f"nas últimas {cfg.whats_janela_horas}h"
        cab = (f"*MEDs a partir de {br_valor(cfg.valor_alerta)}* - {datetime.now():%d/%m/%Y %H:%M}\n"
               + (f"{clientes[0]}\n" if len(clientes) == 1 else "")
               + f"{len(casos)} caso(s) {tipo_txt}, total requerido {br_valor(sum(c['valor'] for c in casos))}"
               + (f" (parte {k}/{len(partes)})" if len(partes) > 1 else "") + "\n")
        linhas_msg = [cab]
        varios = len(clientes) > 1
        for c in parte:
            origem = c.get("origem") or "origem ainda não coletada"
            quando = c.get("quando") or f"aberto {c['abertura']}"
            linhas_msg.append(f"• {br_valor(c['valor'])} | {origem} | {c['tipo']} | {c['status']} | {quando}"
                              + (f"\n  Recebedor: {c['cliente']}" if varios else "")
                              + f"\n  E2E: {c['e2e']}")
        msgs.append("\n".join(linhas_msg))
    return msgs


# ---------- WhatsApp Web ----------
async def _digitar_multilinha(page, texto: str) -> None:
    linhas_txt = texto.split("\n")
    for i, l in enumerate(linhas_txt):
        if l:
            await page.keyboard.insert_text(l)
        if i < len(linhas_txt) - 1:
            await page.keyboard.press("Shift+Enter")


async def _whatsapp_abrir(ctx):
    page = await ctx.new_page()
    await page.goto("https://web.whatsapp.com/", wait_until="domcontentloaded")
    for _ in range(120):
        if await page.locator("#side").count():
            break
        if await page.locator("canvas").count() and await page.get_by_text(
                re.compile(r"QR|escane|scan|vincul|link", re.I)).count():
            await page.close()
            raise RuntimeError("WhatsApp Web desconectado. Rode configurar.bat (opção 6) e leia o QR Code.")
        await asyncio.sleep(1)
    else:
        await page.close()
        raise RuntimeError("WhatsApp Web não carregou em 2 minutos.")
    await asyncio.sleep(3)
    return page


async def _whatsapp_mandar_no_grupo(page, grupo: str, mensagens: list[str]) -> None:
    busca = page.locator('#side [contenteditable="true"], #side input[type="text"]').first
    await busca.click()
    await page.keyboard.press("Control+A")
    await page.keyboard.press("Backspace")
    await page.keyboard.insert_text(grupo)
    alvo = page.locator(f'#pane-side span[title="{grupo}"]').first
    await alvo.wait_for(timeout=30000)
    await alvo.click()
    await page.locator("#main").wait_for(timeout=30000)
    await asyncio.sleep(1)
    cab = (await page.locator("#main header").first.inner_text()).strip()
    if grupo.lower() not in cab.lower():
        raise RuntimeError(f"Conversa aberta não é o grupo '{grupo}' (cabeçalho: '{cab[:60]}').")
    caixa = page.locator('#main footer [contenteditable="true"]').last
    for msg in mensagens:
        await caixa.click()
        await _digitar_multilinha(page, msg)
        await page.keyboard.press("Enter")
        await asyncio.sleep(2.5)
    await asyncio.sleep(3)   # tempo para as mensagens saírem
    log.info("WhatsApp: %d mensagem(ns) enviada(s) para '%s'.", len(mensagens), grupo)


async def whatsapp_enviar_varios(ctx, envios: dict[str, list[str]]) -> dict[str, bool]:
    """Manda {grupo: [mensagens]} numa só sessão do WhatsApp Web. Devolve {grupo: enviado?}."""
    ok = {g: False for g in envios}
    if not envios:
        return ok
    page = await _whatsapp_abrir(ctx)
    try:
        for grupo, msgs in envios.items():
            try:
                await _whatsapp_mandar_no_grupo(page, grupo, msgs)
                ok[grupo] = True
            except Exception as e:
                log.error("WhatsApp: falha no grupo '%s': %s", grupo, e)
                try:
                    await page.screenshot(path=str(PASTAS["screenshots"] /
                                                   f"erro_whatsapp_{datetime.now():%Y%m%d_%H%M%S}.png"))
                except Exception:
                    pass
    finally:
        await page.close()
    return ok


async def whatsapp_enviar(ctx, grupo: str, mensagens: list[str]) -> None:
    if not grupo:
        raise RuntimeError("Grupo do WhatsApp não configurado no config.ini.")
    if not (await whatsapp_enviar_varios(ctx, {grupo: mensagens}))[grupo]:
        raise RuntimeError(f"Não consegui enviar no grupo '{grupo}' (veja o print em screenshots).")


# ---------- grupos por cliente ----------
ARQ_GRUPOS = BASE_DIR / "grupos_whatsapp.csv"
ARQ_SEM_GRUPO = PASTAS["estado"] / "clientes_sem_grupo.csv"
_SUFIXOS = {"LTDA", "SA", "S", "A", "ME", "EPP", "EIRELI", "MEI"}


def norm_cliente(nome: str) -> str:
    t = re.sub(r"[^A-Z0-9 ]", " ", sem_acento(str(nome or "")).upper())
    return " ".join(w for w in t.split() if w not in _SUFIXOS)


# ---------- cadastro de clientes (clientes.csv) ----------
ARQ_CLIENTES = BASE_DIR / "clientes.csv"
COLS_CLIENTES = ["Cliente", "Data_entrada", "Grupo_WhatsApp", "Teams", "Envios_ativos", "Recusa_automatica", "Limite_recusa",
                 "Valor_alerta", "Recebe_alerta", "Recebe_consolidado", "Recebe_resumo", "MEDs na base", "Observacao"]


@dataclass
class ClienteCad:
    nome: str
    chave: str
    grupos: list
    teams: list
    envios: bool = True
    recusa: bool = True
    limite: Decimal | None = None
    valor_alerta: Decimal | None = None
    alerta: bool = True
    consolidado: bool = True
    resumo: bool = False
    obs: str = ""


AVISOS_CADASTRO: list[str] = []


def _sn(v, padrao: bool, onde: str = "", se_invalido: bool | None = None) -> bool:
    """Sim/Não do cadastro. Texto que não é claramente Sim ou Não vira `se_invalido` (padrão: `padrao`) e gera aviso."""
    t = normalizar(str(v or "").replace("\ufffd", "a"))
    if not t:
        return padrao
    if t in ("sim", "s", "yes", "y", "1", "true", "on", "ligado", "ativo", "x"):
        return True
    if t in ("nao", "na", "n", "no", "0", "false", "off", "desligado", "inativo", "desativado"):
        return False
    res = padrao if se_invalido is None else se_invalido
    AVISOS_CADASTRO.append(f"{onde}: valor '{v}' não reconhecido (use Sim ou Não); considerado {'Sim' if res else 'Não'}")
    return res


def valor_cadastro(v, onde: str = "") -> tuple[Decimal | None, bool]:
    """Valor digitado no cadastro: '500', '500,00', '1.000', '1.000,00', 'R$ 5.000'. Devolve (valor, ok)."""
    t = str(v or "").replace("R$", "").replace("\xa0", "").replace(" ", "").strip()
    if not t:
        return None, True
    if re.fullmatch(r"\d{1,3}(\.\d{3})+", t):          # 1.000 / 10.000 = milhar
        t = t.replace(".", "")
    if re.fullmatch(r"\d{1,3}(,\d{3})+\.\d{1,2}", t):  # 1,000.00 (formato americano)
        t = t.replace(",", "")
    elif "," in t:
        t = t.replace(".", "").replace(",", ".")
    try:
        d = Decimal(t)
        if d < 0:
            raise InvalidOperation
        return d, True
    except InvalidOperation:
        AVISOS_CADASTRO.append(f"{onde}: valor '{v}' não é um número")
        return None, False


def ler_texto_tabela(arq: Path) -> str:
    """Lê CSV salvo pelo Excel em UTF-8 (com ou sem BOM) ou ANSI (cp1252)."""
    b = arq.read_bytes()
    for enc in ("utf-8-sig", "cp1252"):
        try:
            return b.decode(enc)
        except UnicodeDecodeError:
            continue
    return b.decode("utf-8", errors="replace")


def _multi(v) -> list[str]:
    return [x.strip() for x in re.split(r"\s*\|\s*", str(v or "")) if x.strip()]


_CACHE_CLIENTES: dict = {}


def carregar_clientes() -> list[ClienteCad]:
    """Lê clientes.csv (ou o antigo grupos_whatsapp.csv). Colunas extras são opcionais; vários grupos/destinos com |."""
    arq = ARQ_CLIENTES
    if not arq.exists():
        if ARQ_GRUPOS.exists():
            log.warning("Ainda existe só o grupos_whatsapp.csv: rode configurar.bat > 15 para migrar para o clientes.csv.")
            arq = ARQ_GRUPOS
        else:
            return []
    mt = arq.stat().st_mtime
    if _CACHE_CLIENTES.get("arq") == (arq, mt):
        return _CACHE_CLIENTES["dados"]
    out = []
    AVISOS_CADASTRO.clear()
    for r in ler_linhas_cadastro(arq):
        cli = r.get("cliente", "")
        if not cli:
            continue
        onde = f"{arq.name} / {cli}"
        lim, ok_lim = valor_cadastro(r.get("limiterecusa", ""), onde + " / Limite_recusa")
        va, _ = valor_cadastro(r.get("valoralerta", ""), onde + " / Valor_alerta")
        recusa = _sn(r.get("recusaautomatica") or r.get("recusa"), True, onde + " / Recusa_automatica", se_invalido=False)
        if not ok_lim:
            recusa = False                # limite ilegível: por segurança não recusa esse cliente
            AVISOS_CADASTRO.append(f"{onde}: recusa DESLIGADA até corrigir o Limite_recusa")
        out.append(ClienteCad(
            nome=cli, chave=norm_cliente(cli),
            grupos=_multi(r.get("grupowhatsapp") or r.get("grupo") or r.get("whatsapp")),
            teams=_multi(r.get("teams")),
            envios=_sn(r.get("enviosativos") or r.get("ativo"), True, onde + " / Envios_ativos", se_invalido=False),
            recusa=recusa, limite=lim, valor_alerta=va,
            alerta=_sn(r.get("recebealerta"), True, onde + " / Recebe_alerta"),
            consolidado=_sn(r.get("recebeconsolidado"), True, onde + " / Recebe_consolidado"),
            resumo=_sn(r.get("receberesumo"), False, onde + " / Recebe_resumo"),
            obs=r.get("observacao", "")))
    for a in AVISOS_CADASTRO:
        log.warning("Cadastro de clientes: %s", a)
    _CACHE_CLIENTES.update(arq=(arq, mt), dados=out)
    return out


def ler_linhas_cadastro(arq: Path) -> list[dict]:
    """Linhas do clientes.csv/grupos_whatsapp.csv com chaves normalizadas (cliente, grupowhatsapp, ...)."""
    txt = ler_texto_tabela(arq)
    linhas_ = [l for l in txt.splitlines() if l.strip()]
    if not linhas_:
        return []
    cab = linhas_[0]
    sep = max([";", ",", "\t"], key=cab.count)
    out = []
    for r in csv.DictReader(io.StringIO("\n".join(linhas_)), delimiter=sep):
        out.append({re.sub(r"[^a-z0-9]", "", normalizar(k or "")): (v or "").strip() for k, v in r.items() if k})
    if out and "cliente" not in out[0]:
        raise RuntimeError(f"{arq.name}: não achei a coluna 'Cliente' (cabeçalho: {cab[:120]}). Corrija o arquivo.")
    return out


def casa_nome(chave: str, n: str) -> bool:
    """Nome do cadastro x nome do cliente: igual, ou um contém o outro em PALAVRAS INTEIRAS
    ('ALFA' casa com 'ALFA PAGAMENTOS SEGUROS', mas 'PAG' não casa com 'ALFA PAGAMENTOS' e 'BET' não casa com 'BETAX')."""
    if not chave or not n:
        return False
    return chave == n or f" {chave} " in f" {n} " or f" {n} " in f" {chave} "


def cadastro_do_cliente(cliente: str, cads: list | None = None) -> ClienteCad | None:
    """Acha o cadastro do cliente: nome igual primeiro; senão o cadastro cujo nome está contido (o mais longo)."""
    cads = carregar_clientes() if cads is None else cads
    n = norm_cliente(cliente)
    if not n:
        return None
    for c in cads:
        if c.chave == n:
            return c
    parecidos = [(len(c.chave), i) for i, c in enumerate(cads) if casa_nome(c.chave, n)]
    return cads[max(parecidos)[1]] if parecidos else None


def carregar_grupos() -> list[tuple[str, str, str]]:
    """Compatibilidade: [(chave, grupo, cliente)] de quem tem envios ativos (um item por grupo)."""
    return [(c.chave, g, c.nome) for c in carregar_clientes() if c.envios for g in c.grupos]


def grupo_do_cliente(cliente: str, grupos: list, padrao: str = "") -> str:
    n = norm_cliente(cliente)
    for chave, grp, _ in grupos:
        if chave == n:
            return grp
    parecidos = [(len(chave), grp) for chave, grp, _ in grupos if casa_nome(chave, n)]
    return max(parecidos)[1] if parecidos else padrao


def grupos_do_cliente(cliente: str, padrao: str = "", recurso: str = "") -> list[str]:
    """Todos os grupos de WhatsApp do cliente (recurso = alerta/consolidado/resumo respeita a coluna Recebe_*)."""
    c = cadastro_do_cliente(cliente)
    if c is None:
        return [padrao] if padrao else []
    if not c.envios or (recurso and not getattr(c, recurso, True)):
        return []
    return list(c.grupos) or ([padrao] if padrao else [])


def teams_do_cliente(cliente: str, recurso: str = "") -> list[str]:
    c = cadastro_do_cliente(cliente)
    if c is None or not c.envios or (recurso and not getattr(c, recurso, True)):
        return []
    return list(c.teams)


def _int(v) -> int:
    try:
        return int(str(v or "0").replace(".", "").strip() or 0)
    except ValueError:
        return 0


def _padroes_novos_clientes() -> tuple[str, str]:
    """[clientes] grupo_whatsapp_padrao / teams_padrao do config.ini (padrão: Alerta MED / Equipe)."""
    try:
        cp = ler_config_ini()
    except Exception:
        cp = configparser.ConfigParser()
    g = cp.get("clientes", "grupo_whatsapp_padrao", fallback="Alerta MED").strip()
    t = cp.get("clientes", "teams_padrao", fallback="Equipe").strip()
    return g, t


ARQ_INCLUIDOS_AUTO = PASTAS["estado"] / "clientes_incluidos_auto.jsonl"


def _inclusao_auto_ligada() -> bool:
    try:
        cp = ler_config_ini()
        return cp.getboolean("clientes", "incluir_novos_automatico", fallback=True)
    except Exception:
        return True


def incluir_clientes_novos_auto(arq_csv: Path) -> list[str]:
    """Cliente que aparece na base e não está no clientes.csv entra sozinho, com os padrões do config.ini
    ([clientes] grupo_whatsapp_padrao / teams_padrao, recusa e alertas ligados, limites do config).
    Só ACRESCENTA linhas no fim do arquivo e só aprova esse acréscimo (seguranca.aprovar_acrescimo): se houver
    qualquer outra alteração não aprovada, não faz nada. Nome parecido com um já cadastrado não entra (aviso)."""
    if not _inclusao_auto_ligada() or not ARQ_CLIENTES.exists():
        return []
    if SEG.verificar():
        log.info("Inclusão automática de clientes: há alteração não aprovada; aguardando a opção 31.")
        return []
    import pandas as pd
    df = ler_df_csv(arq_csv)
    c_cli, c_ab = achar_coluna(list(df.columns), "Cliente"), achar_coluna(list(df.columns), "Abertura")
    if not c_cli:
        return []
    nomes = df[c_cli].astype(str).str.strip()
    cont = nomes.value_counts().to_dict()
    primeira = {}
    if c_ab:
        datas = pd.to_datetime(df[c_ab].astype(str).str.strip().str[:10], format="%d/%m/%Y", errors="coerce")
        primeira = {k: v.strftime("%d/%m/%Y") for k, v in datas.groupby(nomes).min().items() if pd.notna(v)}
    cads = carregar_clientes()
    chaves = {c.chave for c in cads}
    novos, parecidos = [], []
    for nome, q in sorted(cont.items(), key=lambda x: -x[1]):
        if nome.strip("'").strip() in ("", "-", "—", "nan"):
            continue
        k = norm_cliente(nome)
        if not k or k in chaves or any(n_ == k for n_, _ in novos):
            continue
        if any(casa_nome(c, k) for c in chaves):
            parecidos.append(nome)
            continue
        novos.append((k, nome))
    if parecidos:
        log.info("Clientes com nome parecido com um já cadastrado (não incluídos sozinhos; confira na opção 15): %s",
                 "; ".join(parecidos))
    if not novos:
        return []
    antes = ARQ_CLIENTES.read_bytes()
    txt = ler_texto_tabela(ARQ_CLIENTES)
    enc = "utf-8" if antes.startswith(b"\xef\xbb\xbf") else ("utf-8" if _decodifica(antes, "utf-8") else "cp1252")
    cab = txt.splitlines()[0]
    sep = max([";", ",", "\t"], key=cab.count)
    colunas = next(csv.reader([cab], delimiter=sep))
    chave_col = {re.sub(r"[^a-z0-9]", "", normalizar(c)): c for c in colunas}
    grupo_pad, teams_pad = _padroes_novos_clientes()
    quando = f"{datetime.now():%d/%m/%Y %H:%M}"
    buf = io.StringIO()
    w = csv.writer(buf, delimiter=sep, lineterminator="\r\n")
    for k, nome in novos:
        valores = {"cliente": nome, "dataentrada": primeira.get(nome, ""), "grupowhatsapp": grupo_pad,
                   "teams": teams_pad, "enviosativos": "Sim", "recusaautomatica": "Sim", "limiterecusa": "",
                   "valoralerta": "", "recebealerta": "Sim", "recebeconsolidado": "Sim", "receberesumo": "Não",
                   "medsnabase": str(int(cont.get(nome, 0))), "observacao": f"incluído automaticamente em {quando}"}
        linha = {c: "" for c in colunas}
        for kk, v in valores.items():
            if kk in chave_col:
                linha[chave_col[kk]] = v
        w.writerow([linha[c] for c in colunas])
    extra = buf.getvalue()
    if not antes.endswith((b"\n", b"\r")) and antes:
        extra = "\r\n" + extra
    try:
        with ARQ_CLIENTES.open("ab") as f:
            f.write(extra.encode(enc, errors="replace"))
    except PermissionError:
        log.warning("Cliente(s) novo(s) %s: o clientes.csv está aberto (Excel?); incluo na próxima rodada.",
                    "; ".join(n for _, n in novos))
        return []
    try:
        SEG.aprovar_acrescimo("clientes.csv", antes, "clientes novos: " + "; ".join(n for _, n in novos))
    except Exception as e:
        ARQ_CLIENTES.write_bytes(antes)          # não deixa o arquivo diferente do aprovado: volta como estava
        log.warning("Inclusão automática desfeita (%s); use a opção 15 + 31.", e)
        return []
    _CACHE_CLIENTES.clear()
    with ARQ_INCLUIDOS_AUTO.open("a", encoding="utf-8") as f:
        for _, nome in novos:
            f.write(json.dumps({"quando": f"{datetime.now():%Y-%m-%d %H:%M:%S}", "cliente": nome,
                                "grupo": grupo_pad, "teams": teams_pad}, ensure_ascii=False) + "\n")
    log.warning("Cliente(s) novo(s) incluído(s) automaticamente no clientes.csv (grupo %s | Teams %s): %s",
                grupo_pad or "-", teams_pad or "-", "; ".join(n for _, n in novos))
    return [n for _, n in novos]


def _decodifica(b: bytes, enc: str) -> bool:
    try:
        b.decode(enc)
        return True
    except UnicodeDecodeError:
        return False


def gerar_lista_grupos() -> Path:
    """Cria/atualiza o clientes.csv — ÚNICO cadastro de clientes. Junta o antigo grupos_whatsapp.csv (que depois
    vai para estado/ como backup e deixa de existir), inclui os clientes novos da base completa mais recente com
    grupo/Teams padrão e preenche Data_entrada (data do 1º MED do cliente na base)."""
    grupo_pad, teams_pad = _padroes_novos_clientes()
    cands = sorted(list(PASTAS["downloads"].glob("med_export_*.csv")) + list(PASTAS["downloads"].glob("notificacoes-infracao-*.csv")),
                   key=lambda a: a.stat().st_mtime)[-6:]
    tam = {a: _linhas_csv(a) for a in cands}
    validos = [a for a in cands if validar_base(a)[0]]
    if not validos:
        print("ERRO: nenhuma base completa recente na pasta downloads (rode a recusa ou a coleta antes). Nada foi alterado.")
        return ARQ_CLIENTES
    contagem = {}
    primeira_data = {}
    if validos:
        print(f"Base usada: {validos[-1].name} ({tam[validos[-1]]} MEDs, de {datetime.fromtimestamp(validos[-1].stat().st_mtime):%d/%m %H:%M})")
        df = ler_df_csv(validos[-1])
        c_cli = achar_coluna(list(df.columns), "Cliente")
        c_ab = achar_coluna(list(df.columns), "Abertura")
        if c_cli:
            contagem = df[c_cli].str.strip().value_counts().to_dict()
            if c_ab:
                import pandas as pd
                datas = pd.to_datetime(df[c_ab].str.strip().str[:10], format="%d/%m/%Y", errors="coerce")
                primeiro = datas.groupby(df[c_cli].str.strip()).min()
                primeira_data = {norm_cliente(k): v.strftime("%d/%m/%Y") for k, v in primeiro.items() if pd.notna(v)}
    existentes = {}
    chave_col = {re.sub(r"[^a-z0-9]", "", normalizar(c)): c for c in COLS_CLIENTES}
    chave_col.update({"grupo": "Grupo_WhatsApp", "whatsapp": "Grupo_WhatsApp", "ativo": "Envios_ativos",
                      "recusa": "Recusa_automatica"})
    origens = [a for a in (ARQ_GRUPOS, ARQ_CLIENTES) if a.exists()]   # clientes.csv por último = prevalece
    migrados = 0
    for origem in origens:
        for r in ler_linhas_cadastro(origem):          # mesmo leitor da automação (; ou , | UTF-8 ou ANSI)
            if not r.get("cliente"):
                continue
            if origem == ARQ_GRUPOS:
                k_ = norm_cliente(r["cliente"])
                if k_ in existentes:
                    continue
                migrados += 1
            linha = {c: "" for c in COLS_CLIENTES}
            linha.update({"Envios_ativos": "Sim", "Recusa_automatica": "Sim", "Recebe_alerta": "Sim",
                          "Recebe_consolidado": "Sim", "Recebe_resumo": "Não"})
            for k, v in r.items():
                if k in chave_col and v != "":
                    linha[chave_col[k]] = v
            existentes[norm_cliente(r["cliente"])] = linha
    novos = 0
    for cli, q in contagem.items():
        cli = str(cli).strip()
        if cli.strip("'").strip() in ("", "-", "—"):
            continue
        k = norm_cliente(cli)
        if k not in existentes:      # cadastro com nome parecido (ex.: "GAMMA" para "GAMMA GAMING LTDA")
            parecidos = [(len(e), e) for e in existentes if casa_nome(e, k)]
            if parecidos:
                k = max(parecidos)[1]
                print(f"  - '{cli}' ({int(q)} MEDs) foi considerado o MESMO cliente do cadastro "
                      f"'{existentes[k].get('Cliente')}' (nome contido). Se for outro cliente, renomeie a linha do "
                      "cadastro com o nome completo e rode a 15 de novo.")
        if k in existentes:
            d_ = primeira_data.get(norm_cliente(cli), "")
            atual = str(existentes[k].get("Data_entrada", "")).strip()
            if d_ and (not atual or existentes[k].get("_data_auto")):
                if not atual or datetime.strptime(d_, "%d/%m/%Y") < datetime.strptime(atual, "%d/%m/%Y"):
                    existentes[k]["Data_entrada"] = d_
                existentes[k]["_data_auto"] = "1"
            existentes[k]["MEDs na base"] = str(int(q) + _int(existentes[k].get("MEDs na base"))
                                                if existentes[k].get("_contado") else int(q))
            existentes[k]["_contado"] = "1"
            continue
        existentes[k] = {"Cliente": cli, "Data_entrada": primeira_data.get(norm_cliente(cli), ""),
                         "Grupo_WhatsApp": grupo_pad, "Teams": teams_pad, "Envios_ativos": "Sim",
                         "Recusa_automatica": "Sim", "Limite_recusa": "", "Valor_alerta": "", "Recebe_alerta": "Sim",
                         "Recebe_consolidado": "Sim", "Recebe_resumo": "Não", "MEDs na base": str(int(q)),
                         "Observacao": ""}
        novos += 1
    for k, v in existentes.items():
        if not str(v.get("Data_entrada", "")).strip():
            v["Data_entrada"] = primeira_data.get(k, "")
    if ARQ_CLIENTES.exists():
        bak = PASTAS["backups"] / f"clientes_backup_{datetime.now():%Y%m%d_%H%M%S}.csv"
        bak.write_bytes(ARQ_CLIENTES.read_bytes())
    try:
        _f = ARQ_CLIENTES.open("w", encoding="utf-8-sig", newline="")
    except PermissionError:
        print("ERRO: o clientes.csv está aberto no Excel. Feche o arquivo e rode a opção 15 de novo. Nada foi alterado.")
        return ARQ_CLIENTES
    with _f as f:
        w = csv.writer(f, delimiter=";")
        w.writerow(COLS_CLIENTES)
        for v in sorted(existentes.values(), key=lambda x: -_int(x.get("MEDs na base"))):
            v.pop("_contado", None)
            v.pop("_data_auto", None)
            w.writerow([v.get(k, "") for k in COLS_CLIENTES])
    _CACHE_CLIENTES.clear()
    if ARQ_GRUPOS.exists():          # o cadastro agora é um só: o antigo vira backup em estado/
        destino_bak = PASTAS["estado"] / f"grupos_whatsapp_migrado_{datetime.now():%Y%m%d_%H%M%S}.csv"
        try:
            destino_bak.write_bytes(ARQ_GRUPOS.read_bytes())       # backup primeiro
            ARQ_GRUPOS.unlink()
            print(f"grupos_whatsapp.csv incorporado ao clientes.csv ({migrados} cliente(s) vieram dele) e guardado em {destino_bak}.")
        except PermissionError:
            print("AVISO: o grupos_whatsapp.csv está aberto em outro programa (Excel?) e não pôde ser retirado da pasta.\n"
                  "       O clientes.csv já foi atualizado e é o único usado. Feche o arquivo e rode a opção 15 de novo\n"
                  "       para ele ir para a pasta estado (ou apague-o você mesmo).")
    print(f"{len(contagem)} cliente(s) na base | {len(existentes)} no cadastro.")
    print(f"{novos} cliente(s) novo(s) incluídos em {ARQ_CLIENTES} (grupo: {grupo_pad or '-'} | Teams: {teams_pad or '-'}).")
    print("Preencha Grupo_WhatsApp / Teams (vários separados por |). Limite_recusa e Valor_alerta em branco = valor do config.ini.")
    print("Depois de salvar o clientes.csv, APROVE as alterações (configurar.bat > Segurança > Aprovar alterações).")
    return ARQ_CLIENTES


def _instante_med(c: dict, det: dict):
    """Data/hora do MED: a do MED Analyzer quando já coletada; senão só a data de abertura."""
    d = det.get(c["id"])
    dh = dh_analyzer(d.get("analyzer_data_hora", "")) if d else None
    if dh:
        return dh, True
    try:
        return datetime.strptime(c["abertura"], "%d/%m/%Y"), False
    except ValueError:
        return None, False


async def rotina_alerta(ctx, cfg: Cfg, arq_csv: Path, forcar: bool = False) -> None:
    exigir_base_completa(arq_csv, "Alerta", aceita_pendentes=True)
    from datetime import timedelta
    if not cfg.whats_ativo and not forcar:
        return
    if not forcar and ARQ_ALERTA_ULT.exists():
        try:
            ult = datetime.strptime(ARQ_ALERTA_ULT.read_text(encoding="utf-8").strip(), "%Y-%m-%d %H:%M")
            if (datetime.now() - ult).total_seconds() < (cfg.whats_intervalo_min - 5) * 60:
                return
        except ValueError:
            pass
    agora = datetime.now()
    corte = agora - timedelta(hours=cfg.whats_janela_horas)
    det = carregar_detalhes()
    casos, fora = [], 0
    for c in casos_valor_alto(arq_csv, cfg):
        quando, exato = _instante_med(c, det)
        d = det.get(c["id"]) or {}
        c["origem"] = (d.get("origem_nome") or "").strip()
        if exato:
            c["quando"] = f"aberto {quando:%d/%m %H:%M}"
        dentro = quando is not None and (quando >= corte if exato else quando.date() >= corte.date())
        if dentro:
            casos.append(c)
        else:
            fora += 1
    enviados = ids_ja_enviados()
    if cfg.whats_somente_novos:
        novos = [c for c in casos if c["id"] not in enviados]
    else:
        novos = list(casos)        # fase de calibração: reenvia tudo das últimas X horas
        log.info("Alerta em modo calibração (somente_novos = false): reenviando todos os casos das últimas %dh.",
                 cfg.whats_janela_horas)
    por_grupo, sem_grupo, por_teams, desligados = {}, {}, {}, 0
    for c in novos:
        cad = cadastro_do_cliente(c["cliente"])
        if cad is not None and (not cad.envios or not cad.alerta):
            desligados += 1           # cliente com alerta desligado no clientes.csv
            continue
        gs = grupos_do_cliente(c["cliente"], cfg.whats_grupo, "alerta")
        for g in gs:
            por_grupo.setdefault(g, []).append(c)
        for t_ in teams_do_cliente(c["cliente"], "alerta"):
            por_teams.setdefault(t_, []).append(c)
        if not gs and not teams_do_cliente(c["cliente"], "alerta"):
            if cfg.whats_grupo:                 # sem destino no cadastro: vai para o grupo padrão (não fica preso)
                por_grupo.setdefault(cfg.whats_grupo, []).append(c)
                log.info("Alerta: cliente '%s' sem grupo no clientes.csv; enviando no grupo padrão '%s'.",
                         c["cliente"], cfg.whats_grupo)
            else:
                sem_grupo[c["cliente"]] = sem_grupo.get(c["cliente"], 0) + 1
    if desligados:
        log.info("Alerta: %d caso(s) de clientes com alerta desligado no clientes.csv.", desligados)
    log.info("Alerta: %d caso(s) >= %s nas últimas %dh (%d mais antigos ignorados); %d para enviar; %d grupo(s) de destino; "
             "%d cliente(s) sem grupo.", len(casos), br_valor(cfg.valor_alerta), cfg.whats_janela_horas, fora,
             len(novos), len(por_grupo), len(sem_grupo))
    if sem_grupo:
        with ARQ_SEM_GRUPO.open("w", encoding="utf-8-sig", newline="") as f:
            w = csv.writer(f, delimiter=";")
            w.writerow(["Cliente", "Casos aguardando grupo", "Atualizado em"])
            for cli, q in sorted(sem_grupo.items(), key=lambda x: -x[1]):
                w.writerow([cli, q, f"{agora:%d/%m/%Y %H:%M}"])
        log.warning("Clientes sem grupo no clientes.csv (casos ficam pendentes): %s", list(sem_grupo)[:10])
    sem_novo = [g for g, cs in por_grupo.items() if not any(c["id"] not in enviados for c in cs)]
    for g in sem_novo:
        por_grupo.pop(g)
    arq_t = PASTAS["estado"] / "alerta_teams_enviados.json"
    try:
        env_t = json.loads(arq_t.read_text(encoding="utf-8")) if arq_t.exists() else {}
    except Exception:
        env_t = {}
    for t_, cs in list(por_teams.items()):    # Teams do cliente (clientes.csv): controle separado do WhatsApp
        ja = set(env_t.get(t_, []))
        if not any(c["id"] not in ja for c in cs):
            continue
        try:
            txt = "\n\n".join(montar_mensagens_alerta(cs, cfg)).replace("*", "")
            await teams_enviar(ctx, t_ if "@" in t_ else "", "" if "@" in t_ else t_, None, txt, copiar_grupo=False)
            env_t[t_] = sorted(ja | {c["id"] for c in cs})[-5000:]
        except Exception as e:
            log.warning("Alerta: falha no Teams '%s' (tenta de novo na próxima rodada): %s", t_, e)
    arq_t.write_text(json.dumps(env_t, ensure_ascii=False), encoding="utf-8")
    if sem_novo:
        log.info("Alerta: %d grupo(s) sem caso novo desde o último envio; nada enviado para eles.", len(sem_novo))
    if not por_grupo:
        log.info("Alerta: nenhum caso novo; nada enviado.")
        ARQ_ALERTA_ULT.write_text(f"{agora:%Y-%m-%d %H:%M}", encoding="utf-8")
        return
    envios = {g: montar_mensagens_alerta(cs, cfg) for g, cs in por_grupo.items()}
    resultado = await whatsapp_enviar_varios(ctx, envios)
    for g, ok in resultado.items():
        if ok:
            registrar_enviados(por_grupo[g])
    ARQ_ALERTA_ULT.write_text(f"{agora:%Y-%m-%d %H:%M}", encoding="utf-8")


# ---------- Dash ----------
def resumo_dia_anterior(arq_csv: Path, data_base) -> dict:
    """Conta MEDs abertas ontem e anteontem (coluna Abertura) e o total da base."""
    from datetime import timedelta
    df = ler_df_csv(arq_csv)
    c_ab = achar_coluna(list(df.columns), "Abertura")
    datas = df[c_ab].str.strip()
    ontem, anteontem = data_base - timedelta(days=1), data_base - timedelta(days=2)
    return {"ontem": ontem, "anteontem": anteontem,
            "q_ontem": int((datas == f"{ontem:%d/%m/%Y}").sum()),
            "q_anteontem": int((datas == f"{anteontem:%d/%m/%Y}").sum()),
            "total": int(len(df))}


def mensagem_teams(r: dict) -> str:
    q1, q0 = r["q_ontem"], r["q_anteontem"]
    d1, d0 = f"{r['ontem']:%d/%m}", f"{r['anteontem']:%d/%m}"
    base = f"Ontem ({d1}) foram abertas {br_int(q1)} MEDs, contra {br_int(q0)} no dia anterior ({d0})"
    if q0 == 0:
        comp = f"{base}."
    elif q1 == q0:
        comp = f"{base}: mesma quantidade do dia anterior."
    else:
        dif = q1 - q0
        pct = f"{abs(dif) / q0 * 100:.1f}".replace(".", ",")
        tipo = "um acréscimo" if dif > 0 else "uma redução"
        sinal = "+" if dif > 0 else "-"
        comp = f"{base}: {tipo} de {br_int(abs(dif))} MEDs ({sinal}{pct}%)."
    return ("Bom Dia! Segue relatório das MEDs de ontem.\n"
            f"{comp}\n"
            f"No total, a base soma {br_int(r['total'])} MEDs.")


def gerar_dash(arq_csv: Path, cfg: Cfg, inicio: datetime) -> Path:
    exigir_base_completa(arq_csv, "Dash")
    import shutil
    import subprocess
    script = Path(cfg.dash_script)
    if not script.is_absolute():
        script = BASE_DIR / script
    if not script.exists():
        raise RuntimeError(f"Script do dash não encontrado: {script}")
    pasta_bases = Path(cfg.dash_pasta_bases) if cfg.dash_pasta_bases else PASTAS["downloads"]
    pasta_bases.mkdir(parents=True, exist_ok=True)
    copia = pasta_bases / f"notificacoes-infracao-{inicio:%Y%m%d-%H%M%S}.csv"
    shutil.copy2(arq_csv, copia)
    with (PASTAS["estado"] / "bases_copiadas.txt").open("a", encoding="utf-8") as f:   # a limpeza só apaga estas
        f.write(str(copia) + "\n")
    cmd = [sys.executable, str(script), "--arquivo", str(copia), "--periodo", cfg.dash_periodo,
           "--valor-alerta", str(cfg.valor_alerta)]
    if cfg.dash_pasta_saida:
        cmd += ["--saida", cfg.dash_pasta_saida]
    log.info("Gerando dash: %s", copia.name)
    env = dict(os.environ, PYTHONIOENCODING="utf-8")
    proc = subprocess.run(cmd, capture_output=True, text=True, encoding="utf-8", errors="replace",
                          timeout=900, env=env, stdin=subprocess.DEVNULL)
    for linha in (proc.stdout or "").splitlines():
        log.info("[dash] %s", linha)
    if proc.returncode != 0:
        raise RuntimeError(f"Dash falhou (código {proc.returncode}): {(proc.stderr or '')[-800:]}")
    m = re.search(r"^DASH_ARQUIVO=(.+)$", proc.stdout or "", re.M)
    if not m:
        raise RuntimeError("Dash rodou, mas não informou o arquivo gerado.")
    destino = Path(m.group(1).strip())
    if not destino.is_absolute():
        destino = script.parent / destino
    return destino


# ---------- Teams Web ----------
TEAMS_CFG: dict = {"grupo": "", "copiar": False}
_TEAMS_COPIADOS: set = set()


ARQ_FALHAS_COPIA = BASE_DIR / "estado" / "teams_copia_falhas.jsonl"


def registrar_falha_copia(grupo: str, relatorio: str, erro: str) -> None:
    try:
        with ARQ_FALHAS_COPIA.open("a", encoding="utf-8") as f:
            f.write(json.dumps({"quando": datetime.now().strftime("%Y-%m-%d %H:%M:%S"), "grupo": grupo,
                                "relatorio": relatorio, "erro": erro[:300]}, ensure_ascii=False) + "\n")
    except Exception:
        pass


async def teams_enviar(ctx, email: str, nome: str, arquivo: Path | None, mensagem: str,
                       copiar_grupo: bool = True, relatorio: str = "") -> None:
    """Envia para a pessoa/conversa e, se [teams] copiar_tudo_para_grupo = true, uma cópia para o grupo_teams
    (uma vez por mensagem, mesmo que a mensagem vá para várias pessoas)."""
    await _teams_enviar_um(ctx, email, nome, arquivo, mensagem)
    g = TEAMS_CFG.get("grupo") or ""
    copiar = TEAMS_CFG.get("copiar")
    if isinstance(copiar, (set, list)):
        copiar = bool(relatorio) and relatorio in copiar
    if copiar_grupo and copiar and g and norm_cliente(g) != norm_cliente(nome or ""):
        chave = (str(arquivo or ""), mensagem)
        if chave not in _TEAMS_COPIADOS:
            _TEAMS_COPIADOS.add(chave)
            try:
                await _teams_enviar_um(ctx, "", g, arquivo, mensagem)
            except Exception as e:
                # a CÓPIA falhou, mas o envio principal já foi: não reenvia o relatório inteiro por causa dela
                log.error("Teams: a cópia para o grupo '%s' falhou (o envio principal foi feito): %s", g, str(e)[:200])
                registrar_falha_copia(g, relatorio, str(e))


async def _abrir_conversa_por_nome(page, nome: str) -> None:
    """Abre um chat em grupo, chat de reunião ou canal pelo nome. Canal: 'Equipe > Canal'."""
    if ">" in nome:
        equipe, canal = [x.strip() for x in nome.split(">", 1)]
        await page.get_by_role("button", name=re.compile(r"^(Equipes|Teams)\b", re.I)).first.click(timeout=60000)
        await asyncio.sleep(2)
        eq = page.get_by_role("treeitem", name=re.compile(re.escape(equipe), re.I)).first
        await eq.click(timeout=30000)
        await asyncio.sleep(1)
        await page.get_by_role("treeitem", name=re.compile(re.escape(canal), re.I)).first.click(timeout=30000)
        return
    # Regra de segurança: só abre a conversa cujo TÍTULO é exatamente o nome configurado ("ALFA" não abre "SAFE 2").
    exato = re.compile(r"^\s*" + re.escape(nome) + r"\s*$", re.I)
    comeca = re.compile(r"^\s*" + re.escape(nome) + r"(\s*$|[\s,.:;\-–(])", re.I)
    palavra = re.compile(r"(^|[\s,.:;\-–(])" + re.escape(nome) + r"($|[\s,.:;\-–)])", re.I)

    async def _clicar(cands, onde: str) -> bool:
        n = await cands.count()
        if n == 0:
            return False
        if n > 1:
            log.warning("Teams: %d conversas com o título '%s' (%s); usando a primeira.", n, nome, onde)
        await cands.first.click(timeout=10000)
        await asyncio.sleep(3)
        return True

    # 1) lista de chats: item cujo texto de título é exatamente o nome (o rótulo acessível do Teams costuma
    #    vir com prefixos como "Chat em grupo"/"Reunião" e horário/prévia da última mensagem)
    try:
        await page.get_by_role("button", name=re.compile(r"^Chat\b", re.I)).first.click(timeout=20000)
        await asyncio.sleep(3)
        lista = page.get_by_role("treeitem")
        if await _clicar(lista.filter(has=page.get_by_text(exato)), "lista de chats"):
            return
        if await _clicar(page.get_by_role("treeitem", name=comeca), "lista de chats"):
            return
        # Teams novo: a lista nem sempre usa treeitem; clica no texto exato do título NA BARRA LATERAL
        # (não no cabeçalho de uma conversa já aberta nem em outros painéis)
        lateral = page.locator('[role="tree"], [role="navigation"], nav, [data-tid*="chat-list" i], '
                               '[aria-label*="Lista de chats" i], [aria-label*="Chat list" i]')
        if await _clicar(lateral.get_by_text(exato).filter(visible=True), "barra lateral"):
            return
        todos = page.get_by_text(exato).filter(visible=True)
        if await todos.count() == 1 and await _clicar(todos, "lista de chats (texto)"):
            return
    except Exception as e:
        log.info("Teams: '%s' não encontrado direto na lista de chats (%s); tentando pela pesquisa.", nome, type(e).__name__)
    # 2) pesquisa do Teams (pessoas, chats, reuniões e canais)
    busca = page.get_by_role("combobox", name=re.compile(r"Pesquis|Search", re.I)).or_(
        page.get_by_role("searchbox", name=re.compile(r"Pesquis|Search", re.I))).first
    await busca.click(timeout=60000)
    await page.keyboard.press("Control+A")
    await page.keyboard.insert_text(nome)
    await asyncio.sleep(4)
    opcoes = page.get_by_role("option")
    for cands in (opcoes.filter(has=page.get_by_text(exato)), page.get_by_role("option", name=comeca),
                  opcoes.filter(has_text=palavra)):
        try:
            if await _clicar(cands, "pesquisa"):
                return
        except Exception:
            continue
    try:
        await page.screenshot(path=str(PASTAS["screenshots"] / f"teams_nao_achou_{datetime.now():%Y%m%d_%H%M%S}.png"))
    except Exception:
        pass
    raise RuntimeError(f"Teams: não encontrei a conversa '{nome}' (nem na lista de chats nem na pesquisa). "
                       "Confira o nome EXATO no config.ini e se a conta usada está nesse chat/canal. "
                       "Print salvo em screenshots (teams_nao_achou_*).")


def link_teams(nome: str) -> str:
    """Link da conversa do Teams cadastrado em [teams_links] do config.ini (ex.: EQUIPE = https://teams...)."""
    try:
        cp = ler_config_ini()
        if not cp.has_section("teams_links"):
            return ""
        alvo = normalizar(nome.split(">")[-1].strip())
        for k, v in cp.items("teams_links"):
            if normalizar(k) == alvo and v.strip().lower().startswith("https://"):
                return v.strip()
    except Exception:
        pass
    return ""


async def _teams_enviar_um(ctx, email: str, nome: str, arquivo: Path | None, mensagem: str) -> None:
    page = await ctx.new_page()
    try:
        if email:
            await page.goto(f"https://teams.microsoft.com/l/chat/0/0?users={email}", wait_until="domcontentloaded")
        else:
            await page.goto("https://teams.microsoft.com/v2/", wait_until="domcontentloaded")
        # página de "abrir no aplicativo?" -> usar a versão web
        try:
            web = page.get_by_role("button", name=re.compile(r"aplicativo Web|web app|navegador|browser", re.I)).or_(
                page.get_by_role("link", name=re.compile(r"aplicativo Web|web app|navegador|browser", re.I)))
            await web.first.click(timeout=15000)
        except Exception:
            pass
        await asyncio.sleep(3)
        if "login.microsoftonline" in page.url:
            raise RuntimeError("Teams Web desconectado. Rode configurar.bat (opção 7) e faça login.")
        if not email:
            if not nome:
                raise RuntimeError("Destinatário do Teams não configurado ([teams] destinatario_email).")
            exato_ = re.compile(r"^\s*" + re.escape(nome.split(">")[-1].strip()) + r"\s*$", re.I)
            titulo = page.get_by_role("heading").filter(has_text=exato_).or_(
                page.locator("h1, h2, [data-tid*='title' i]").filter(has_text=exato_))
            pelo_link = False
            link = link_teams(nome)
            if link:                                    # 1º: pelo link da conversa (não depende do nome)
                try:
                    await page.goto(link, wait_until="domcontentloaded")
                    try:
                        web = page.get_by_role("button", name=re.compile(r"aplicativo Web|web app|navegador|browser", re.I)).or_(
                            page.get_by_role("link", name=re.compile(r"aplicativo Web|web app|navegador|browser", re.I)))
                        await web.first.click(timeout=10000)
                    except Exception:
                        pass
                    await titulo.first.wait_for(timeout=30000)
                    pelo_link = True
                    log.info("Teams: conversa '%s' aberta pelo link.", nome)
                except Exception as e:
                    log.warning("Teams: não abriu '%s' pelo link (%s); tentando pela busca do nome.", nome, str(e)[:120])
                    await page.goto("https://teams.microsoft.com/v2/", wait_until="domcontentloaded")
                    await asyncio.sleep(3)
            if not pelo_link:                           # 2º: como antes (lista de conversas / busca)
                await _abrir_conversa_por_nome(page, nome)
                try:
                    await titulo.first.wait_for(timeout=15000)
                except Exception:
                    raise RuntimeError(f"Teams: a conversa aberta não tem o título '{nome}'; nada foi enviado para não "
                                       "mandar no lugar errado.") from None
        caixa = page.get_by_role("textbox", name=re.compile(r"mensagem|message|postagem|post|resposta|reply", re.I)).last
        try:
            await caixa.wait_for(timeout=30000)
        except Exception:      # canal: precisa clicar em "Iniciar uma postagem"
            await page.get_by_role("button", name=re.compile(r"Iniciar uma postagem|Nova postagem|Start a post|New post|Postar", re.I)).first.click(timeout=30000)
            await caixa.wait_for(timeout=60000)
        await caixa.click()

        if arquivo is not None:
            if not arquivo.exists():
                raise RuntimeError(f"Arquivo para anexar não encontrado: {arquivo}")
            escolhido = asyncio.get_running_loop().create_future()

            async def ao_escolher(fc):
                try:
                    await fc.set_files(str(arquivo))
                    if not escolhido.done():
                        escolhido.set_result(True)
                except Exception as e:
                    if not escolhido.done():
                        escolhido.set_exception(e)
            page.on("filechooser", lambda fc: asyncio.ensure_future(ao_escolher(fc)))

            anexar = page.get_by_role("button", name=re.compile(r"Anexar|Attach", re.I))
            if await anexar.count():
                await anexar.last.click()
            else:
                await page.get_by_role("button", name=re.compile(r"Ações e aplicativos|Actions and apps|Mais opções|More options", re.I)).last.click()
                await page.get_by_role("menuitem", name=re.compile(r"Anexar|Attach", re.I)).first.click(timeout=15000)
            try:
                await asyncio.wait_for(asyncio.shield(escolhido), timeout=4)
            except asyncio.TimeoutError:
                await page.get_by_role("menuitem", name=re.compile(r"deste dispositivo|this device|Carregar|Upload", re.I)).first.click(timeout=15000)
                await asyncio.wait_for(escolhido, timeout=20)
            await page.get_by_text(arquivo.stem, exact=False).first.wait_for(timeout=180000)
            await asyncio.sleep(5)   # termina o upload
            await caixa.click()

        await _digitar_multilinha(page, mensagem)
        await asyncio.sleep(1)
        enviar = page.get_by_role("button", name=re.compile(r"^\s*(Enviar|Send)", re.I))
        if await enviar.count():
            await enviar.last.click()
        else:
            await page.keyboard.press("Enter")
        await asyncio.sleep(8)
        log.info("Teams: mensagem enviada para %s%s.", email or nome, " com anexo" if arquivo else "")
    except Exception:
        try:
            await page.screenshot(path=str(PASTAS["screenshots"] / f"erro_teams_{datetime.now():%Y%m%d_%H%M%S}.png"))
        except Exception:
            pass
        raise
    finally:
        await page.close()


def _estado_dash(dia) -> Path:
    return PASTAS["estado"] / f"dash_{dia:%Y%m%d}.json"


async def rotina_dash(ctx, cfg: Cfg, arq_csv: Path, inicio: datetime, forcar: bool = False) -> None:
    if not cfg.dash_ativo and not forcar:
        return
    agora = inicio.hour * 60 + inicio.minute
    if not forcar and not (_hora(cfg.dash_hora_inicio) <= agora < _hora(cfg.dash_hora_limite)):
        return
    est_arq = _estado_dash(inicio)
    est = json.loads(est_arq.read_text(encoding="utf-8")) if est_arq.exists() else {}
    if not forcar and est.get("teams_ok"):
        return
    if forcar or not est.get("arquivo") or not Path(est["arquivo"]).exists():
        destino = gerar_dash(arq_csv, cfg, inicio)
        est = {"arquivo": str(destino), "csv": str(arq_csv),
               "resumo": {k: (f"{v:%d/%m/%Y}" if hasattr(v, "strftime") else v)
                          for k, v in resumo_dia_anterior(arq_csv, inicio.date()).items()},
               "teams_ok": False}
        est_arq.write_text(json.dumps(est, ensure_ascii=False, indent=1), encoding="utf-8")
        log.info("Dash gerado: %s", destino)
    if not cfg.teams_ativo and not forcar:
        return
    r = dict(est["resumo"])
    for k in ("ontem", "anteontem"):
        r[k] = datetime.strptime(r[k], "%d/%m/%Y")
    msg = mensagem_teams(r)
    log.info("Mensagem do Teams:\n%s", msg)
    await _enviar_dash_teams(ctx, cfg, Path(est["arquivo"]), msg)
    est["teams_ok"] = True
    est_arq.write_text(json.dumps(est, ensure_ascii=False, indent=1), encoding="utf-8")



# ============================== relatório D-1 / parcial com detalhes de cada MED ==============================
ARQ_DETALHES = PASTAS["estado"] / "detalhes_med.jsonl"
PERIODOS_DIA = [("Madrugada", 0, 5), ("Manhã", 6, 11), ("Tarde", 12, 17), ("Noite", 18, 23)]


# ---------- controle de "casos novos" (não envia nada quando não há caso novo) ----------
def ids_meds(arq_csv: Path, dias=None) -> set[str]:
    return {m["id"] for m in meds_do_csv(arq_csv) if dias is None or m["abertura"] in dias}


def _arq_vistos(chave: str) -> Path:
    return PASTAS["estado"] / f"vistos_{chave}.json"


def ids_vistos(chave: str) -> set[str] | None:
    a = _arq_vistos(chave)
    if not a.exists():
        return None
    try:
        return set(json.loads(a.read_text(encoding="utf-8")))
    except Exception:
        return None


def marcar_vistos(chave: str, ids: set[str]) -> None:
    ant = ids_vistos(chave) or set()
    _arq_vistos(chave).write_text(json.dumps(sorted(ant | set(ids))), encoding="utf-8")


def periodo_da_hora(h: int) -> str:
    for nome, a, b in PERIODOS_DIA:
        if a <= h <= b:
            return nome
    return "?"


def _linhas_txt(texto: str) -> list[str]:
    return [re.sub(r"\s+", " ", l).strip() for l in (texto or "").splitlines() if l.strip()]


def _idx(linhas_t: list[str], padrao: str, ini: int = 0) -> int:
    rx = re.compile(padrao, re.I)
    for i in range(ini, len(linhas_t)):
        if rx.search(linhas_t[i]):
            return i
    return -1


def _valor_rotulo(linhas_t: list[str], rotulo: str, ini: int, fim: int | None = None) -> str:
    """Valor de um campo 'Rótulo' dentro do trecho [ini, fim): mesmo linha (Rótulo  valor) ou linha seguinte."""
    fim = len(linhas_t) if fim is None or fim < 0 else fim
    rx = re.compile(rf"^{rotulo}\s*:?\s*(.*)$", re.I)
    for i in range(max(ini, 0), fim):
        m = rx.match(linhas_t[i])
        if m:
            resto = m.group(1).strip()
            if resto:
                return resto
            return linhas_t[i + 1] if i + 1 < len(linhas_t) else ""
    return ""


def parse_detalhes(texto: str) -> dict:
    L_ = _linhas_txt(texto)
    i_an = _idx(L_, r"MED Analyzer")
    i_val = _idx(L_, r"^Valores$")
    i_cont = _idx(L_, r"Informa..es para Contato|Descri..o do Ocorrido")
    i_dados = _idx(L_, r"^Dados da Transa")
    i_ori = _idx(L_, r"^ORIGEM")
    i_des = _idx(L_, r"^DESTINO")
    fim_an = min([x for x in (i_val, i_cont, i_dados) if x > i_an] or [len(L_)])
    d = {
        "analyzer_data_hora": _valor_rotulo(L_, r"Data/Hora", i_an, fim_an) if i_an >= 0 else "",
        "motivo": _valor_rotulo(L_, r"Motivo", i_an, fim_an) if i_an >= 0 else "",
        "requerido": _valor_rotulo(L_, r"Requerido", max(i_val, 0)),
        "bloqueado": _valor_rotulo(L_, r"Bloqueado", max(i_val, 0)),
        "descricao": "",
        "origem_nome": _valor_rotulo(L_, r"Nome", i_ori, i_des) if i_ori >= 0 else "",
        "origem_doc": _valor_rotulo(L_, r"CPF/CNPJ", i_ori, i_des) if i_ori >= 0 else "",
        "origem_inst": _valor_rotulo(L_, r"Institui..o", i_ori, i_des) if i_ori >= 0 else "",
        "destino_nome": _valor_rotulo(L_, r"Nome", i_des) if i_des >= 0 else "",
        "destino_doc": _valor_rotulo(L_, r"CPF/CNPJ", i_des) if i_des >= 0 else "",
        "destino_inst": _valor_rotulo(L_, r"Institui..o", i_des) if i_des >= 0 else "",
        "status_painel": "",
        "topo_data": "", "topo_hora": "",
    }
    i_desc = _idx(L_, r"^Descri..o do Ocorrido")
    if i_desc >= 0 and i_desc + 1 < len(L_):
        d["descricao"] = L_[i_desc + 1].lstrip("•● ").strip()
    for l in L_[:6]:
        if l in ("Recebida", "Recusada", "Aceita", "Em Análise", "Fechada", "Cancelada", "Rejeitada"):
            d["status_painel"] = l
    i_topo = _idx(L_, r"^\d{1,2} de [a-zç]+ de \d{4}$")
    if 0 <= i_topo < 12:
        d["topo_data"] = L_[i_topo]
        if i_topo + 1 < len(L_) and re.match(r"^\d{2}:\d{2}$", L_[i_topo + 1]):
            d["topo_hora"] = L_[i_topo + 1]
    return d


def dh_analyzer(txt: str):
    m = re.search(r"(\d{2}/\d{2}/\d{4})\D+(\d{2}:\d{2})", txt or "")
    return datetime.strptime(f"{m.group(1)} {m.group(2)}", "%d/%m/%Y %H:%M") if m else None


def dh_transacao(e2e: str):
    """Data/hora da transação pelo End-to-end ID (vem em UTC; converte para Brasília)."""
    from datetime import timedelta
    if not E2E_RE.match(e2e or ""):
        return None
    try:
        return datetime.strptime(e2e[9:21], "%Y%m%d%H%M") - timedelta(hours=3)
    except ValueError:
        return None


def carregar_detalhes() -> dict:
    out = {}
    if ARQ_DETALHES.exists():
        for l in ARQ_DETALHES.read_text(encoding="utf-8").splitlines():
            try:
                r = json.loads(l)
                out[r["id"]] = r
            except Exception:
                continue
    return out


def salvar_detalhes(novos: list[dict]) -> None:
    with ARQ_DETALHES.open("a", encoding="utf-8") as f:
        for r in novos:
            f.write(json.dumps(r, ensure_ascii=False) + "\n")


def meds_do_csv(arq_csv: Path) -> list[dict]:
    df = ler_df_csv(arq_csv)
    cols = list(df.columns)
    c = {k: achar_coluna(cols, *v) for k, v in {
        "id": ("Identificador",), "e2e": ("End-to-end ID",), "st": ("Status", "Estado"), "tipo": ("Tipo",),
        "cli": ("Cliente",), "req": ("Requerido",), "bloq": ("Bloqueado",), "ab": ("Abertura",)}.items()}
    out = []
    for _, r in df.iterrows():
        try:
            ab = datetime.strptime(r[c["ab"]].strip(), "%d/%m/%Y").date()
        except Exception:
            continue
        out.append({"id": r[c["id"]].strip(), "e2e": r[c["e2e"]].strip(), "status": corrigir_mojibake(r[c["st"]]),
                    "tipo": r[c["tipo"]] if c["tipo"] else "", "cliente": r[c["cli"]] if c["cli"] else "",
                    "req_csv": r[c["req"]] if c["req"] else "", "bloq_csv": r[c["bloq"]] if c["bloq"] else "",
                    "abertura": ab})
    return out


async def coletar_detalhes(page, cfg: Cfg, arq_csv: Path, datas: list, limite: int | None = None,
                           tempo_max_min: int | None = None) -> int:
    """Abre no Backoffice os MEDs das datas pedidas que ainda não têm detalhe salvo."""
    feitos = carregar_detalhes()
    pend = [m for m in meds_do_csv(arq_csv) if m["abertura"] in datas and m["id"] not in feitos
            and E2E_RE.match(m["e2e"])]
    pend.sort(key=lambda m: datas.index(m["abertura"]))
    limite = cfg.rel_max_por_rodada if limite is None else limite
    if not pend:
        return 0
    lote = pend[:limite]
    log.info("Detalhes: %d MED(s) sem detalhe nas datas %s; coletando %d nesta rodada.",
             len(pend), [f"{d:%d/%m}" for d in datas], len(lote))
    await ir_para_med(page, cfg)
    js = (BASE_DIR / "med_detalhes.js").read_text(encoding="utf-8").strip().rstrip(";")
    por_m = {m["id"]: m for m in lote}
    tarefa = asyncio.create_task(page.evaluate(js, {"itens": [{"id": m["id"], "e2e": m["e2e"]} for m in lote]}))
    limite_t = time.time() + (tempo_max_min or cfg.rel_tempo_max_min) * 60
    while not tarefa.done():
        if ARQ_PARAR.exists() or time.time() > limite_t:
            try:
                await page.evaluate("window.PARAR_MED = true")
            except Exception:
                pass
            break
        await asyncio.sleep(2)
    ret = await tarefa
    novos, erros = [], 0
    for r in ret.get("resultados", []):
        m = por_m.get(r["id"])
        if not m:
            continue
        if not r.get("ok"):
            erros += 1
            continue
        d = parse_detalhes(r["texto"])
        novos.append({"id": m["id"], "e2e": m["e2e"], "abertura": f"{m['abertura']:%d/%m/%Y}",
                      "status": m["status"], "tipo": m["tipo"], "cliente": m["cliente"],
                      "coletado_em": f"{datetime.now():%d/%m/%Y %H:%M}", **d, "texto": r["texto"]})
    salvar_detalhes(novos)
    log.info("Detalhes: %d coletado(s), %d com erro (tentam de novo na próxima rodada).", len(novos), erros)
    return len(novos)


def montar_base_relatorio(arq_csv: Path, data_ref, ate: datetime | None = None):
    """Junta o CSV (lista de MEDs do dia) com os detalhes coletados. Devolve (DataFrame, total_do_dia)."""
    import pandas as pd
    det = carregar_detalhes()
    meds = [m for m in meds_do_csv(arq_csv) if m["abertura"] == data_ref]
    linhas_r = []
    for m in meds:
        d = det.get(m["id"])
        if not d:
            continue
        dh = dh_analyzer(d.get("analyzer_data_hora", ""))
        if ate is not None and dh is not None and dh > ate:
            continue
        req = valor_br(d.get("requerido")) if d.get("requerido") else valor_br(m["req_csv"])
        blq = valor_br(d.get("bloqueado")) if d.get("bloqueado") else valor_br(m["bloq_csv"])
        tx = dh_transacao(m["e2e"])
        linhas_r.append({
            "Data/hora MED Analyzer": dh, "Hora": dh.hour if dh else None,
            "Período": periodo_da_hora(dh.hour) if dh else "Sem horário",
            "Origem - Nome": (d.get("origem_nome") or "").strip() or "(sem nome)",
            "Origem - CPF/CNPJ": d.get("origem_doc", ""), "Origem - Instituição": d.get("origem_inst", ""),
            "Destino - Nome": d.get("destino_nome", ""), "Destino - CPF/CNPJ": d.get("destino_doc", ""),
            "Requerido": float(req or 0), "Bloqueado": float(blq or 0),
            "Transação (Brasília)": tx, "Tipo": m["tipo"], "Descrição": d.get("descricao", ""),
            "Status": m["status"], "Cliente": m["cliente"], "End-to-end ID": m["e2e"], "Identificador": m["id"],
            "Topo do painel": f"{d.get('topo_data', '')} {d.get('topo_hora', '')}".strip(),
        })
    return pd.DataFrame(linhas_r), len(meds)


def ranking_pessoas(df):
    chave = df["Origem - CPF/CNPJ"].where(df["Origem - CPF/CNPJ"].str.strip() != "", df["Origem - Nome"])
    g = df.assign(_k=chave).groupby("_k").agg(
        Nome=("Origem - Nome", "first"), CPF=("Origem - CPF/CNPJ", "first"), MEDs=("Identificador", "count"),
        Requerido=("Requerido", "sum"), Bloqueado=("Bloqueado", "sum"),
        Primeiro=("Data/hora MED Analyzer", "min"), Ultimo=("Data/hora MED Analyzer", "max"),
        Destinos=("Destino - Nome", lambda x: len(set(v for v in x if v)))).reset_index(drop=True)
    g["% bloqueado"] = (g["Bloqueado"] / g["Requerido"]).where(g["Requerido"] > 0, 0)
    return g


def gerar_excel_relatorio(df, total_dia: int, titulo_txt: str, destino: Path) -> Path:
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
    from openpyxl.utils import get_column_letter as CL
    AZ = "1F3A5F"
    cab_fill = PatternFill("solid", fgColor=AZ)
    zebra = PatternFill("solid", fgColor="EEF3F8")
    fino = Side(style="thin", color="D0D7E2")
    borda = Border(top=fino, bottom=fino, left=fino, right=fino)
    BRLF, DH, PCTF = '"R$" #,##0.00', "dd/mm/yyyy hh:mm", "0.0%"
    wb = Workbook()
    wb.remove(wb.active)

    def aba(nome, titulo2, sub, colunas, linhas_v, larg, fmts):
        ws = wb.create_sheet(nome)
        ws.sheet_view.showGridLines = False
        ws["A1"] = titulo2; ws["A1"].font = Font(name="Arial", bold=True, size=14, color=AZ)
        ws["A2"] = sub; ws["A2"].font = Font(name="Arial", italic=True, size=9, color="666666")
        for j, (cn, w) in enumerate(zip(colunas, larg), 1):
            c = ws.cell(4, j, cn)
            c.font = Font(name="Arial", bold=True, color="FFFFFF", size=10); c.fill = cab_fill; c.border = borda
            c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
            ws.column_dimensions[CL(j)].width = w
        def conv(v):
            if v is None:
                return None
            if hasattr(v, "to_pydatetime"):
                return None if v != v else v.to_pydatetime()
            if hasattr(v, "item"):
                v = v.item()
            if isinstance(v, float) and v != v:
                return None
            return v
        for i, row in enumerate(linhas_v):
            for j, v in enumerate(row, 1):
                c = ws.cell(5 + i, j, conv(v))
                c.font = Font(name="Arial", size=10); c.border = borda
                if i % 2:
                    c.fill = zebra
                if fmts.get(j):
                    c.number_format = fmts[j]
        ws.freeze_panes = "A5"
        if linhas_v:
            ws.auto_filter.ref = f"A4:{CL(len(colunas))}{4 + len(linhas_v)}"
        return ws

    cobertura = f"Detalhe coletado de {len(df)} de {total_dia} MEDs do período."
    tot_req, tot_blq = float(df["Requerido"].sum()) if len(df) else 0, float(df["Bloqueado"].sum()) if len(df) else 0
    # Resumo
    per = [(n, int((df["Período"] == n).sum()) if len(df) else 0,
            float(df.loc[df["Período"] == n, "Requerido"].sum()) if len(df) else 0) for n, _, _ in PERIODOS_DIA]
    resumo = [("MEDs no período", len(df), None), ("Valor requerido", tot_req, BRLF), ("Valor bloqueado", tot_blq, BRLF),
              ("% bloqueado", (tot_blq / tot_req) if tot_req else 0, PCTF),
              ("Pessoas (CPF de origem) diferentes", int(df["Origem - CPF/CNPJ"].nunique()) if len(df) else 0, None)]
    ws = aba("Resumo", titulo_txt, cobertura, ["Indicador", "Valor"], [(a, b) for a, b, _ in resumo], [38, 20], {})
    for i, (_, _, f) in enumerate(resumo):
        if f:
            ws.cell(5 + i, 2).number_format = f
    r0 = 6 + len(resumo)
    ws.cell(r0, 1, "Por período").font = Font(name="Arial", bold=True, size=11, color=AZ)
    for j, cn in enumerate(["Período", "MEDs", "Requerido"], 1):
        c = ws.cell(r0 + 1, j, cn); c.font = Font(name="Arial", bold=True, color="FFFFFF"); c.fill = cab_fill
    for i, (n, q, v) in enumerate(per):
        ws.cell(r0 + 2 + i, 1, n); ws.cell(r0 + 2 + i, 2, q); ws.cell(r0 + 2 + i, 3, v).number_format = BRLF
    ws.cell(r0 + 7, 1, "Madrugada 00h-05h59 | Manhã 06h-11h59 | Tarde 12h-17h59 | Noite 18h-23h59 "
                       "(horário do MED Analyzer)").font = Font(name="Arial", italic=True, size=9, color="666666")
    ws.column_dimensions["C"].width = 18

    if len(df):
        rk = ranking_pessoas(df)
        cols_rk = ["Nome", "CPF", "MEDs", "Requerido", "Bloqueado", "% bloqueado", "Primeiro", "Ultimo", "Destinos"]
        nomes_rk = ["Nome (origem)", "CPF/CNPJ", "MEDs", "Requerido", "Bloqueado", "% bloqueado",
                    "Primeiro MED", "Último MED", "Destinos diferentes"]
        fm_rk = {4: BRLF, 5: BRLF, 6: PCTF, 7: DH, 8: DH}
        larg_rk = [34, 17, 8, 15, 15, 11, 16, 16, 11]
        q = rk.sort_values(["MEDs", "Requerido", "Bloqueado"], ascending=False)
        aba("Por quantidade", "Quem mais abriu MED (por CPF de origem)", "Ordenado pela quantidade de MEDs.",
            nomes_rk, [tuple(x) for x in q[cols_rk].itertuples(index=False)], larg_rk, fm_rk)
        v = rk.sort_values(["Requerido", "Bloqueado", "MEDs"], ascending=False)
        aba("Por valor", "Maior valor requerido (por CPF de origem)",
            "Ordenado pelo valor requerido e, no empate, pelo bloqueado.",
            nomes_rk, [tuple(x) for x in v[cols_rk].itertuples(index=False)], larg_rk, fm_rk)
        hrs = [(f"{h:02d}h", int((df["Hora"] == h).sum()), float(df.loc[df["Hora"] == h, "Requerido"].sum()),
                periodo_da_hora(h)) for h in range(24)]
        aba("Por hora", "MEDs por hora (MED Analyzer)", cobertura, ["Hora", "MEDs", "Requerido", "Período"], hrs,
            [8, 9, 16, 12], {3: BRLF})
        cols_d = ["Data/hora MED Analyzer", "Período", "Origem - Nome", "Origem - CPF/CNPJ", "Origem - Instituição",
                  "Destino - Nome", "Destino - CPF/CNPJ", "Requerido", "Bloqueado", "Transação (Brasília)", "Tipo",
                  "Descrição", "Status", "Cliente", "End-to-end ID", "Identificador", "Topo do painel"]
        det = df.sort_values(["Requerido", "Data/hora MED Analyzer"], ascending=[False, True])
        aba("Detalhe", "Todos os MEDs com detalhe", cobertura, cols_d,
            [tuple(None if (isinstance(x, float) and x != x) else x for x in r) for r in det[cols_d].itertuples(index=False)],
            [16, 11, 30, 17, 22, 30, 17, 14, 14, 16, 22, 24, 12, 28, 36, 38, 20], {1: DH, 8: BRLF, 9: BRLF, 10: DH})
    destino.parent.mkdir(parents=True, exist_ok=True)
    try:
        wb.save(destino)
    except PermissionError:
        destino = destino.with_name(destino.stem + f"_{datetime.now():%H%M%S}" + destino.suffix)
        wb.save(destino)
    return destino


def meds_txt(n: int) -> str:
    return f"{br_int(n)} MED" + ("" if n == 1 else "s")


def pct_br(x: float, sinal: bool = False) -> str:
    t = f"{x * 100:+.1f}" if sinal else f"{x * 100:.1f}"
    return t.replace(".", ",") + "%"


def resumo_detalhado(arq_csv: Path, data_ref, titulo_txt: str, df_det=None, parcial: bool = False) -> list[str]:
    """Resumo do dia: total x dia anterior x média de 7 dias, valores, em aberto, top 5 clientes com comparação,
    clientes fora do normal, tipos e maior MED. Usa o CSV inteiro (não depende da coleta de detalhes)."""
    from datetime import timedelta
    df = ler_df_csv(arq_csv)
    cols = list(df.columns)
    c_ab, c_cli = achar_coluna(cols, "Abertura"), achar_coluna(cols, "Cliente")
    c_req, c_blq = achar_coluna(cols, "Requerido"), achar_coluna(cols, "Bloqueado")
    c_st, c_tipo = achar_coluna(cols, "Status", "Estado"), achar_coluna(cols, "Tipo")
    import pandas as pd
    b = pd.DataFrame({
        "dia": pd.to_datetime(df[c_ab].str.strip(), format="%d/%m/%Y", errors="coerce").dt.date,
        "cli": df[c_cli].str.strip().replace({"": "(sem cliente)", "-": "(sem cliente)"}),
        "req": [float(valor_br(x) or 0) for x in df[c_req]],
        "blq": [float(valor_br(x) or 0) for x in df[c_blq]] if c_blq else 0.0,
        "st": df[c_st].map(lambda x: normalizar(corrigir_mojibake(str(x)).replace("_", " "))),
        "tipo": df[c_tipo].map(lambda x: corrigir_mojibake(str(x)).strip()) if c_tipo else "",
    })
    ant = data_ref - timedelta(days=1)
    sete = [data_ref - timedelta(days=k) for k in range(1, 8)]
    hoje_b, ant_b, sete_b = b[b["dia"] == data_ref], b[b["dia"] == ant], b[b["dia"].isin(sete)]
    q, q_ant = len(hoje_b), len(ant_b)
    media7 = len(sete_b) / 7
    rot_ant = "ontem no dia todo" if parcial else "dia anterior"
    var = f" | {pct_br(q / q_ant - 1, True)}" if q_ant else ""
    req, blq = hoje_b["req"].sum(), hoje_b["blq"].sum()
    abertos = int(hoje_b["st"].isin(["recebida", "em analise"]).sum())
    L_ = [f"*{titulo_txt}*",
          f"*Total:* {meds_txt(q)} ({rot_ant}: {br_int(q_ant)}{var}) | média dos 7 dias anteriores: "
          f"{br_int(round(media7))}",
          f"*Valores:* requerido {br_valor(req)} | bloqueado {br_valor(blq)} "
          f"({pct_br(blq / req) if req else '0,0%'} do requerido)",
          f"*Em aberto (sem resposta):* {br_int(abertos)}"]
    if df_det is not None and len(df_det):
        per = " | ".join(f"{n} {int((df_det['Período'] == n).sum())}" for n, _, _ in PERIODOS_DIA)
        L_.append(f"*Por período:* {per}" + (f" (de {len(df_det)} MEDs com horário)" if len(df_det) < q else ""))
    if q:
        qc = hoje_b.groupby("cli").agg(q=("req", "size"), v=("req", "sum"))
        qa = ant_b.groupby("cli").size()
        m7 = sete_b.groupby("cli").size() / 7
        qc["ant"] = qc.index.map(lambda c: int(qa.get(c, 0)))
        qc["m7"] = qc.index.map(lambda c: float(m7.get(c, 0)))
        fator = 1 if not parcial else max(0.25, (datetime.now().hour * 60 + datetime.now().minute) / 1440)

        def marca(r):
            if r.q >= 10 and r.m7 > 0 and r.q >= 2 * r.m7 * fator:
                return f" - ACIMA DO NORMAL ({r.q / r.m7:.1f}x a média diária)".replace(".", ",")
            if r.q >= 5 and r.m7 == 0:
                return " - NOVO (sem MED nos 7 dias anteriores)"
            return ""
        top = qc.sort_values(["q", "v"], ascending=False).head(5)
        L_.append("")
        L_.append("*Top 5 clientes*")
        for i, (cli, r) in enumerate(top.iterrows(), 1):
            v = f", {pct_br(r.q / r.ant - 1, True)}" if r.ant else ""
            L_.append(f"{i}) {cli}: {meds_txt(int(r.q))} ({rot_ant} {br_int(int(r.ant))}{v}) | "
                      f"{br_valor(r.v)}{marca(r)}")
        fora = [(cli, r) for cli, r in qc.sort_values("q", ascending=False).iterrows()
                if cli not in top.index and marca(r)][:5]
        if fora:
            L_.append("")
            L_.append("*Outros clientes fora do normal*")
            for cli, r in fora:
                L_.append(f"• {cli}: {meds_txt(int(r.q))} ({rot_ant} {br_int(int(r.ant))}){marca(r)}")
        tipos = hoje_b["tipo"].value_counts().head(3)
        L_.append("")
        L_.append("*Tipos:* " + " | ".join(f"{t} {pct_br(n / q)}" for t, n in tipos.items()))
        mx = hoje_b.loc[hoje_b["req"].idxmax()]
        L_.append(f"*Maior MED:* {br_valor(mx['req'])} - {mx['cli']}")
    return L_


def mensagens_whatsapp_relatorio(df, total_dia: int, titulo_txt: str, cfg: Cfg, resumo: list[str]) -> list[str]:
    cab = list(resumo)
    if len(df) < total_dia:
        cab.append(f"(detalhe por pessoa coletado de {len(df)} de {total_dia} MEDs)")
    msgs = ["\n".join(cab)]
    if not len(df):
        return msgs
    rk = ranking_pessoas(df).sort_values(["MEDs", "Requerido"], ascending=False).head(cfg.rel_top_pessoas)
    blocos = []
    for k, p in enumerate(rk.itertuples(index=False), 1):
        chave = p.CPF if str(p.CPF).strip() else p.Nome
        txs = df[(df["Origem - CPF/CNPJ"] == chave) | ((df["Origem - CPF/CNPJ"].str.strip() == "") &
                                                      (df["Origem - Nome"] == chave))]
        txs = txs.sort_values("Transação (Brasília)")
        varios_receb = txs["Cliente"].nunique() > 1
        linhas_p = [f"{k}) *{p.Nome}* abriu {meds_txt(int(p.MEDs))} no valor total de {br_valor(p.Requerido)} "
                    f"(bloqueado {br_valor(p.Bloqueado)})"]
        for t in txs.head(cfg.rel_max_transacoes_pessoa).to_dict("records"):
            tx = t.get("Transação (Brasília)")
            quando = f"{tx:%d/%m %H:%M}" if tx is not None and tx == tx else "s/ data"
            linhas_p.append(f"• {quando} - {br_valor(t['Requerido'])} - {t.get('Tipo') or 'tipo não informado'}"
                            + (f" - recebedor {t.get('Cliente')}" if varios_receb else ""))
        if len(txs) > cfg.rel_max_transacoes_pessoa:
            linhas_p.append(f"• ... e mais {len(txs) - cfg.rel_max_transacoes_pessoa} transação(ões)")
        blocos.append("\n".join(linhas_p))
    titulo_rk = f"*Quem mais abriu MED (top {len(blocos)})*"
    for i in range(0, len(blocos), 5):
        msgs.append(("" if i else titulo_rk + "\n\n") + "\n\n".join(blocos[i:i + 5]))
    return msgs


def _estado_rel(dia, slot: str) -> Path:
    return PASTAS["estado"] / f"relatorio_{dia:%Y%m%d}_{slot.replace(':', '')}.json"


def slot_devido(cfg: Cfg, agora: datetime) -> tuple[int, str] | None:
    m = agora.hour * 60 + agora.minute
    for i, h in enumerate(cfg.rel_horarios or []):
        if _hora(h) <= m < _hora(h) + cfg.rel_janela_min:
            return i, h
    return None


def gerar_excel_acima(arq_csv: Path, cfg: Cfg, data_ref, ate: datetime | None, titulo_dia: str, destino: Path) -> Path:
    """Planilha com todas as transações (MEDs) com Requerido >= valor_alerta: do dia do relatório e da base toda."""
    det = carregar_detalhes()
    linhas_all = []
    for m in meds_do_csv(arq_csv):
        v = valor_br(m["req_csv"])
        if v is None or v < cfg.valor_alerta:
            continue
        d = det.get(m["id"]) or {}
        dh = dh_analyzer(d.get("analyzer_data_hora", ""))
        if ate is not None and m["abertura"] == data_ref and dh is not None and dh > ate:
            continue
        linhas_all.append({
            "Abertura": datetime.combine(m["abertura"], datetime.min.time()), "Hora (MED Analyzer)": dh,
            "Recebedor (cliente)": m["cliente"], "Origem - Nome": d.get("origem_nome", ""),
            "Origem - CPF/CNPJ": d.get("origem_doc", ""), "Origem - Instituição": d.get("origem_inst", ""),
            "Destino - Nome": d.get("destino_nome", ""), "Tipo": m["tipo"], "Status": m["status"],
            "Requerido": float(v), "Bloqueado": float(valor_br(m["bloq_csv"]) or 0),
            "Transação (Brasília)": dh_transacao(m["e2e"]), "End-to-end ID": m["e2e"], "Identificador": m["id"],
            "_dia": m["abertura"]})
    import pandas as pd
    df = pd.DataFrame(linhas_all)
    cols = [c for c in (df.columns if len(df) else []) if c != "_dia"]
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
    from openpyxl.utils import get_column_letter as CL
    AZ = "1F3A5F"
    fino = Side(style="thin", color="D0D7E2")
    wb = Workbook()
    wb.remove(wb.active)
    larg = [11, 16, 30, 30, 17, 22, 28, 22, 16, 14, 14, 16, 36, 38]
    fmts = {"Abertura": "dd/mm/yyyy", "Hora (MED Analyzer)": "dd/mm/yyyy hh:mm", "Transação (Brasília)": "dd/mm/yyyy hh:mm",
            "Requerido": '"R$" #,##0.00', "Bloqueado": '"R$" #,##0.00'}

    def aba(nome, titulo2, sub):
        ws = wb.create_sheet(nome)
        ws.sheet_view.showGridLines = False
        ws["A1"] = titulo2; ws["A1"].font = Font(name="Arial", bold=True, size=14, color=AZ)
        ws["A2"] = sub; ws["A2"].font = Font(name="Arial", italic=True, size=9, color="666666")
        return ws

    for nome, filtro, titulo2 in (("Do dia", lambda x: x["_dia"] == data_ref, f"{titulo_dia}"),
                                  ("Base completa", lambda x: x["_dia"] == x["_dia"], "Todos os MEDs da base")):
        parte = df[filtro(df)].sort_values(["Requerido", "Abertura"], ascending=False) if len(df) else df
        tot = float(parte["Requerido"].sum()) if len(parte) else 0
        ws = aba(nome, f"MEDs a partir de {br_valor(cfg.valor_alerta)} - {titulo2}",
                 f"{len(parte)} transação(ões), somando {br_valor(tot)} requeridos. Nome de origem preenchido "
                 f"quando o MED já teve o detalhe coletado.")
        for j, cn in enumerate(cols, 1):
            c = ws.cell(4, j, cn)
            c.font = Font(name="Arial", bold=True, color="FFFFFF", size=10)
            c.fill = PatternFill("solid", fgColor=AZ)
            c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
            ws.column_dimensions[CL(j)].width = larg[j - 1] if j <= len(larg) else 14
        for i, r in enumerate(parte.to_dict("records") if len(parte) else []):
            for j, cn in enumerate(cols, 1):
                v = r[cn]
                if v is not None and hasattr(v, "to_pydatetime"):
                    v = None if v != v else v.to_pydatetime()
                elif isinstance(v, float) and v != v:
                    v = None
                c = ws.cell(5 + i, j, v)
                c.font = Font(name="Arial", size=10)
                c.border = Border(top=fino, bottom=fino, left=fino, right=fino)
                if i % 2:
                    c.fill = PatternFill("solid", fgColor="EEF3F8")
                if cn in fmts:
                    c.number_format = fmts[cn]
        if not len(parte):
            ws.cell(5, 1, "Nenhuma transação neste recorte.")
        ws.freeze_panes = "A5"
        if len(parte):
            ws.auto_filter.ref = f"A4:{CL(len(cols))}{4 + len(parte)}"
    destino.parent.mkdir(parents=True, exist_ok=True)
    try:
        wb.save(destino)
    except PermissionError:
        destino = destino.with_name(destino.stem + f"_{datetime.now():%H%M%S}" + destino.suffix)
        wb.save(destino)
    return destino


def valor_curto(v: Decimal) -> str:
    v = Decimal(v)
    return f"{int(v / 1000)}k" if v >= 1000 and v % 1000 == 0 else br_valor(v)


async def enviar_relatorio(ctx, cfg: Cfg, arq_csv: Path, tipo: str, inicio: datetime) -> None:
    """Monta a planilha e o resumo com os detalhes já coletados e manda no WhatsApp e no Teams.
    tipo: 'd1' (ontem fechado) ou 'parcial' (hoje até agora)."""
    exigir_base_completa(arq_csv, "Relatório D-1/parcial")
    from datetime import timedelta
    hoje = inicio.date()
    if tipo == "d1":
        data_ref, ate = hoje - timedelta(days=1), None
        titulo_txt = f"Relatório de MEDs - D-1 ({data_ref:%d/%m/%Y})"
        nome_arq = f"Relatorio_MEDs_D-1_{data_ref:%Y-%m-%d}.xlsx"
    else:
        data_ref, ate = hoje, inicio
        titulo_txt = f"Parcial de MEDs de hoje ({hoje:%d/%m/%Y}) até {inicio:%H:%M}"
        nome_arq = f"Relatorio_MEDs_parcial_{hoje:%Y-%m-%d}_{inicio:%H%M}.xlsx"
    ids_ref = ids_meds(arq_csv, [data_ref])
    chave_v = f"relatorio_{tipo}_{data_ref:%Y%m%d}"
    vistos = ids_vistos(chave_v) or set()
    if not (ids_ref - vistos):
        log.info("Relatório %s: nenhum caso novo desde o último envio (%d MEDs no dia); nada enviado.",
                 tipo, len(ids_ref))
        return
    df, total_dia = montar_base_relatorio(arq_csv, data_ref, ate)
    resumo = resumo_detalhado(arq_csv, data_ref, titulo_txt, df, parcial=(tipo != "d1"))
    pasta = Path(cfg.rel_pasta_saida) if cfg.rel_pasta_saida else PASTAS["downloads"]
    xlsx = gerar_excel_relatorio(df, total_dia, titulo_txt, pasta / nome_arq)
    log.info("Relatório gerado: %s (%d de %d MEDs com detalhe)", xlsx, len(df), total_dia)
    falhas = []
    grupos = (cfg.rel_grupos_d1 if tipo == "d1" else cfg.rel_grupos_parcial) or \
        ([cfg.rel_grupo_whatsapp] if cfg.rel_grupo_whatsapp else [])
    pessoas = (cfg.rel_teams_d1 if tipo == "d1" else cfg.rel_teams_parcial) or \
        [cfg.rel_teams_email or cfg.teams_email or cfg.rel_teams_nome or cfg.teams_nome]
    pessoas = [x for x in pessoas if x]
    eh_email = lambda x: "@" in x
    if cfg.rel_enviar_whatsapp:
        if not grupos:
            log.warning("Relatório %s: nenhum grupo de WhatsApp configurado; vai só pelo Teams.", tipo)
        else:
            msgs = mensagens_whatsapp_relatorio(df, total_dia, titulo_txt, cfg, resumo)
            res = await whatsapp_enviar_varios(ctx, {g: msgs for g in grupos})
            falhas += [f"WhatsApp '{g}'" for g, ok in res.items() if not ok]
    if cfg.rel_enviar_teams:
        msg = "\n".join(["Segue o relatório de MEDs. Detalhes por CPF, valor e hora na planilha.", ""] +
                        [l.replace("*", "") for l in resumo])
        for pss in pessoas:
            try:
                await teams_enviar(ctx, pss if eh_email(pss) else "", "" if eh_email(pss) else pss, xlsx, msg, relatorio=tipo)
            except Exception as e:
                falhas.append(f"Teams {pss}: {e}")
    if cfg.acima_ativo:
        try:
            nome_ac = f"MEDs_acima_{int(cfg.valor_alerta)}_{'D-1_' + f'{data_ref:%Y-%m-%d}' if tipo == 'd1' else f'parcial_{hoje:%Y-%m-%d}_{inicio:%H%M}'}.xlsx"
            xl_ac = gerar_excel_acima(arq_csv, cfg, data_ref, ate, titulo_txt, pasta / nome_ac)
            log.info("Planilha de transações acima de %s: %s", br_valor(cfg.valor_alerta), xl_ac)
            frase = f"Segue levantamento de todas as transações acima de {valor_curto(cfg.valor_alerta)}"
            for pss in (cfg.acima_teams or [cfg.teams_email or cfg.teams_nome]):
                if pss:
                    await teams_enviar(ctx, pss if eh_email(pss) else "", "" if eh_email(pss) else pss, xl_ac, frase, relatorio="planilha_acima")
        except Exception as e:
            falhas.append(f"Planilha acima de {valor_curto(cfg.valor_alerta)}: {e}")
    if not falhas:          # com falha, os casos continuam "novos" e o relatório sai de novo na próxima rodada
        marcar_vistos(chave_v, ids_ref)
    if falhas:
        raise RuntimeError("Relatório gerado, mas houve falha no envio (será reenviado na próxima rodada): " + " | ".join(falhas))


# ============================== resumo geral (a cada 4 horas) ==============================
def classe_status(st: str) -> str:
    n = normalizar(corrigir_mojibake(str(st)).replace("_", " "))
    if n in ("recebida", "em analise"):
        return "aberto"
    if "rejeit" in n or "recus" in n:
        return "recusado"
    if "cancel" in n:
        return "cancelado"
    if "aceit" in n:
        return "aceito"
    return "outro"


def resumo_geral_texto(arq_csv: Path, cfg: Cfg, agora: datetime) -> list[str]:
    df = ler_df_csv(arq_csv)
    cols = list(df.columns)
    c_ab, c_cli = achar_coluna(cols, "Abertura"), achar_coluna(cols, "Cliente")
    c_req, c_st = achar_coluna(cols, "Requerido"), achar_coluna(cols, "Status", "Estado")
    import pandas as pd
    b = pd.DataFrame({
        "dia": pd.to_datetime(df[c_ab].str.strip(), format="%d/%m/%Y", errors="coerce").dt.date,
        "cli": df[c_cli].str.strip().replace({"": "(sem recebedor)", "-": "(sem recebedor)", "'-": "(sem recebedor)"}),
        "req": [float(valor_br(x) or 0) for x in df[c_req]],
        "cl": df[c_st].map(classe_status)})
    va = float(cfg.valor_alerta)
    vtxt = br_valor(cfg.valor_alerta)
    h = b[b["dia"] == agora.date()]
    tot, ab = len(h), int((h["cl"] == "aberto").sum())
    trat = tot - ab
    abaixo, acima = h[h["req"] < va], h[h["req"] >= va]
    fila = b[b["cl"] == "aberto"]
    det_trat = " | ".join(f"{n} {k}" for k, n in (("recusados", int((h["cl"] == "recusado").sum())),
                                                    ("cancelados", int((h["cl"] == "cancelado").sum())),
                                                    ("aceitos", int((h["cl"] == "aceito").sum())),
                                                    ("outros", int((h["cl"] == "outro").sum()))) if n)
    L_ = [f"*Resumo geral de MEDs* - {agora:%d/%m/%Y %H:%M}",
          "",
          f"*Hoje até agora:* {br_int(tot)} recebidos | {br_int(trat)} tratados | {br_int(ab)} em aberto",
          f"*Tratados:* {det_trat or 'nenhum'}",
          f"*Abaixo de {vtxt}:* {br_int(len(abaixo))} ({br_valor(abaixo['req'].sum())})",
          f"*A partir de {vtxt}:* {br_int(len(acima))} ({br_valor(acima['req'].sum())})",
          f"*Fila em aberto (todas as datas):* {br_int(len(fila))} ({br_valor(fila['req'].sum())})"]
    if tot:
        g = h.groupby("cli").agg(rec=("req", "size"),
                                 ab=("cl", lambda x: int((x == "aberto").sum())),
                                 ab1k=("req", lambda x: int((x < va).sum())),
                                 ac1k=("req", lambda x: int((x >= va).sum()))).sort_values("rec", ascending=False)
        L_ += ["", "*Por recebedor (hoje)*"]
        for i, (cli, r) in enumerate(g.iterrows(), 1):
            L_.append(f"{i}) {cli}: {br_int(int(r.rec))} recebidos | {br_int(int(r.rec - r.ab))} tratados | "
                      f"{br_int(int(r.ab))} em aberto | abaixo de {valor_curto(cfg.valor_alerta)}: {br_int(int(r.ab1k))} | "
                      f"a partir de {valor_curto(cfg.valor_alerta)}: {br_int(int(r.ac1k))}")
    fila_ant = fila[fila["dia"] != agora.date()]
    if len(fila_ant):
        gf = fila_ant.groupby("cli").size().sort_values(ascending=False)
        L_ += ["", "*Em aberto de dias anteriores*"]
        L_ += [f"• {cli}: {br_int(int(q))}" for cli, q in gf.items()]
    return L_


def resumo_cliente_texto(arq_csv: Path, cfg: Cfg, agora: datetime, cad) -> str:
    """Resumo de um cliente (para o canal dele, quando Recebe_resumo = Sim no clientes.csv)."""
    import pandas as pd
    df = ler_df_csv(arq_csv)
    cols = list(df.columns)
    c_ab, c_cli = achar_coluna(cols, "Abertura"), achar_coluna(cols, "Cliente")
    c_req, c_st = achar_coluna(cols, "Requerido"), achar_coluna(cols, "Status", "Estado")
    m = df[c_cli].map(lambda c: cadastro_do_cliente(c) is cad)
    d = df[m]
    dia = pd.to_datetime(d[c_ab].str.strip(), format="%d/%m/%Y", errors="coerce").dt.date
    cl = d[c_st].map(classe_status)
    req = [float(valor_br(x) or 0) for x in d[c_req]]
    hoje = d[dia == agora.date()]
    ab_h = int((cl[dia == agora.date()] == "aberto").sum())
    fila = int((cl == "aberto").sum())
    return (f"*Resumo de MEDs - {cad.nome}* - {agora:%d/%m/%Y %H:%M}\n"
            f"Hoje até agora: {br_int(len(hoje))} recebidos | {br_int(len(hoje) - ab_h)} tratados | {br_int(ab_h)} em aberto\n"
            f"Fila em aberto (todas as datas): {br_int(fila)} | valor total na base: {br_valor(sum(req))}")


async def tarefa_resumo(cfg: Cfg, inicio: datetime) -> None:
    arq = await garantir_export(cfg, 20)
    exigir_base_completa(arq, "Resumo")
    ids_hoje = ids_meds(arq, [inicio.date()])
    chave_v = f"resumo_{inicio:%Y%m%d}"
    if not (ids_hoje - (ids_vistos(chave_v) or set())):
        log.info("Resumo geral: nenhum caso novo desde o último envio; nada enviado.")
        return
    linhas_r = resumo_geral_texto(arq, cfg, inicio)
    log.info("Resumo geral:\n%s", "\n".join(linhas_r))
    grupos = cfg.resumo_grupos or ([cfg.rel_grupo_whatsapp] if cfg.rel_grupo_whatsapp else [])
    pessoas = cfg.resumo_teams or [cfg.teams_email or cfg.teams_nome]
    falhas = []
    async with Trava("mensagens", espera_min=25):
        async with navegador_mensagens(cfg) as ctx:
            if grupos:
                res = await whatsapp_enviar_varios(ctx, {g: ["\n".join(linhas_r)] for g in grupos})
                falhas += [f"WhatsApp '{g}'" for g, ok in res.items() if not ok]
            else:
                log.warning("Resumo geral: nenhum grupo de WhatsApp configurado em [resumo_geral]; vai só pelo Teams.")
            txt = "\n".join(l.replace("*", "") for l in linhas_r)
            for pss in [x for x in pessoas if x]:
                try:
                    await teams_enviar(ctx, pss if "@" in pss else "", "" if "@" in pss else pss, None, txt, relatorio="resumo")
                except Exception as e:
                    falhas.append(f"Teams {pss}: {e}")
            n_falhas_gerais = len(falhas)
    falha_geral_resumo = n_falhas_gerais > 0
    # resumo individual nos canais de cada cliente com Recebe_resumo = Sim
    cli_res = []
    meds_hoje = [m for m in meds_do_csv(arq) if m["abertura"] == inicio.date()] if any(
        c.resumo for c in carregar_clientes()) else []
    for c in carregar_clientes():
        if not (c.resumo and c.envios and (c.grupos or c.teams)):
            continue
        ids_c = {m["id"] for m in meds_hoje if cadastro_do_cliente(m["cliente"]) is c}
        chave_c = f"resumo_cli_{re.sub(r'[^A-Za-z0-9]+', '_', c.chave)[:40]}_{inicio:%Y%m%d}"
        if ids_c - (ids_vistos(chave_c) or set()):      # só manda para o cliente que teve caso novo
            cli_res.append((c, chave_c, ids_c))
    if cli_res:
        async with Trava("mensagens", espera_min=25):
            async with navegador_mensagens(cfg) as ctx:
                for cad, chave_c, ids_c in cli_res:
                    txt_c = resumo_cliente_texto(arq, cfg, inicio, cad)
                    ok_cli = True
                    if cad.grupos:
                        res = await whatsapp_enviar_varios(ctx, {g: [txt_c] for g in cad.grupos})
                        falhas += [f"WhatsApp '{g}' ({cad.nome})" for g, ok in res.items() if not ok]
                        ok_cli = ok_cli and all(res.values())
                    for t_ in cad.teams:
                        if norm_cliente(t_) in {norm_cliente(x) for x in pessoas if x}:
                            continue    # esse destino já recebeu o resumo geral
                        try:
                            await teams_enviar(ctx, t_ if "@" in t_ else "", "" if "@" in t_ else t_, None,
                                               txt_c.replace("*", ""), copiar_grupo=False)
                        except Exception as e:
                            falhas.append(f"Teams {t_} ({cad.nome}): {e}")
                            ok_cli = False
                    if ok_cli:          # só marca como enviado o que foi enviado de fato
                        marcar_vistos(chave_c, ids_c)
    if not falha_geral_resumo:
        marcar_vistos(chave_v, ids_hoje)
    else:
        log.warning("Resumo geral: envio geral falhou; os casos de hoje continuam pendentes para a próxima execução.")
    if falhas:
        raise RuntimeError("Falha no envio do resumo geral: " + " | ".join(falhas))



# ============================== MED consolidado (cliente, tipo e solicitante) ==============================
def periodo_consolidado(periodo: str, agora: datetime):
    """Devolve (data_inicial, data_final, texto). periodo: d1 | hoje | semana | mes | mes_anterior | dias:N | tudo"""
    from datetime import timedelta
    hoje = agora.date()
    p = (periodo or "d1").strip().lower()
    if p == "hoje":
        return hoje, hoje, f"hoje ({hoje:%d/%m/%Y}) até {agora:%H:%M}"
    if p == "semana":
        ini = hoje - timedelta(days=7)
        fim = hoje - timedelta(days=1)
        return ini, fim, f"últimos 7 dias ({ini:%d/%m} a {fim:%d/%m/%Y})"
    if p == "mes":
        ini = hoje.replace(day=1)
        return ini, hoje, f"mês atual ({ini:%d/%m} a {hoje:%d/%m/%Y})"
    if p == "mes_anterior":
        fim = hoje.replace(day=1) - timedelta(days=1)
        ini = fim.replace(day=1)
        return ini, fim, f"mês anterior ({ini:%d/%m} a {fim:%d/%m/%Y})"
    if p.startswith("dias:"):
        n = max(1, int(p.split(":", 1)[1]))
        ini, fim = hoje - timedelta(days=n), hoje - timedelta(days=1)
        return ini, fim, f"últimos {n} dias ({ini:%d/%m} a {fim:%d/%m/%Y})"
    if p == "tudo":
        from datetime import date
        return date(2000, 1, 1), hoje, "toda a base exportada"
    d = hoje - timedelta(days=1)
    return d, d, f"D-1 ({d:%d/%m/%Y})"


def base_consolidado(arq_csv: Path, ini, fim):
    """Todos os MEDs do período (valores do CSV) + quem abriu (detalhe coletado no Backoffice, quando houver)."""
    import pandas as pd
    det = carregar_detalhes()
    linhas_r = []
    for m in meds_do_csv(arq_csv):
        if not (ini <= m["abertura"] <= fim):
            continue
        d = det.get(m["id"]) or {}
        req = valor_br(m["req_csv"]) if m["req_csv"] else valor_br(d.get("requerido", ""))
        blq = valor_br(m["bloq_csv"]) if m["bloq_csv"] else valor_br(d.get("bloqueado", ""))
        cli = (m["cliente"] or "").strip()
        nome = (d.get("origem_nome") or "").strip()
        linhas_r.append({
            "Abertura": datetime.combine(m["abertura"], datetime.min.time()),
            "Cliente": cli if cli not in ("", "-", "'-") else "(sem cliente)",
            "Tipo": (m["tipo"] or "").strip() or "(sem tipo)",
            "Status": m["status"], "Situação": classe_status(m["status"]),
            "Requerido": float(req or 0), "Bloqueado": float(blq or 0),
            "Solicitante - Nome": nome if d else "", "Solicitante - CPF/CNPJ": (d.get("origem_doc") or "").strip(),
            "Com detalhe": "Sim" if d else "Não",
            "MED Analyzer": dh_analyzer(d.get("analyzer_data_hora", "")) if d else None,
            "End-to-end ID": m["e2e"], "Identificador": m["id"],
        })
    return pd.DataFrame(linhas_r)


def tabelas_consolidado(df):
    """Monta as tabelas do consolidado a partir da base."""
    import pandas as pd
    t = {}
    tot_n, tot_req = len(df), df["Requerido"].sum()
    tipos = sorted(df["Tipo"].unique())
    # por cliente
    g = df.groupby("Cliente").agg(MEDs=("Identificador", "count"), Requerido=("Requerido", "sum"),
                                  Bloqueado=("Bloqueado", "sum"),
                                  Em_aberto=("Situação", lambda x: int((x == "aberto").sum())),
                                  Solicitantes=("Solicitante - CPF/CNPJ", lambda x: len(set(v for v in x if v))))
    g["% dos MEDs"] = g["MEDs"] / tot_n if tot_n else 0
    g["% bloqueado"] = (g["Bloqueado"] / g["Requerido"]).where(g["Requerido"] > 0, 0)
    g["Ticket médio"] = g["Requerido"] / g["MEDs"]
    pv = df.pivot_table(index="Cliente", columns="Tipo", values="Identificador", aggfunc="count", fill_value=0)
    g = g.join(pv).fillna(0).sort_values(["MEDs", "Requerido"], ascending=False).reset_index()
    novos_col = []
    if "Novo no período" in df.columns:
        g["Novos no período"] = g["Cliente"].map(df[df["Novo no período"] == "Sim"].groupby("Cliente").size()).fillna(0).astype(int)
        novos_col = ["Novos no período"]
    t["cliente"] = g[["Cliente", "MEDs"] + novos_col + ["% dos MEDs", "Requerido", "Bloqueado", "% bloqueado", "Ticket médio",
                      "Em_aberto", "Solicitantes"] + tipos].rename(columns={"Em_aberto": "Em aberto",
                                                                            "Solicitantes": "Solicitantes identificados"})
    # por tipo
    gt = df.groupby("Tipo").agg(MEDs=("Identificador", "count"), Requerido=("Requerido", "sum"),
                                Bloqueado=("Bloqueado", "sum"), Clientes=("Cliente", "nunique"))
    gt["% dos MEDs"] = gt["MEDs"] / tot_n if tot_n else 0
    gt["% do valor"] = gt["Requerido"] / tot_req if tot_req else 0
    gt["% bloqueado"] = (gt["Bloqueado"] / gt["Requerido"]).where(gt["Requerido"] > 0, 0)
    t["tipo"] = gt.sort_values("MEDs", ascending=False).reset_index()[
        ["Tipo", "MEDs", "% dos MEDs", "Requerido", "% do valor", "Bloqueado", "% bloqueado", "Clientes"]]
    # cliente x tipo
    ct = df.groupby(["Cliente", "Tipo"]).agg(MEDs=("Identificador", "count"), Requerido=("Requerido", "sum"),
                                             Bloqueado=("Bloqueado", "sum")).reset_index()
    ordem = {c: i for i, c in enumerate(t["cliente"]["Cliente"])}
    ct["_o"] = ct["Cliente"].map(ordem)
    t["cliente_tipo"] = ct.sort_values(["_o", "MEDs"], ascending=[True, False]).drop(columns="_o")
    # quem abriu (só MEDs com detalhe)
    dd = df[df["Com detalhe"] == "Sim"].copy()
    if len(dd):
        dd["_k"] = dd["Solicitante - CPF/CNPJ"].where(dd["Solicitante - CPF/CNPJ"] != "", dd["Solicitante - Nome"])
        dd["_k"] = dd["_k"].replace("", "(sem identificação)")
        dd["Solicitante - Nome"] = dd["Solicitante - Nome"].replace("", "(sem nome)")
        def tipos_txt(x):
            vc = x.value_counts()
            return "; ".join(f"{k}: {v}" for k, v in vc.items())
        s_ = dd.groupby(["Cliente", "_k"]).agg(
            Nome=("Solicitante - Nome", "first"), CPF=("Solicitante - CPF/CNPJ", "first"),
            MEDs=("Identificador", "count"), Requerido=("Requerido", "sum"), Bloqueado=("Bloqueado", "sum"),
            Tipos=("Tipo", tipos_txt), Primeira=("Abertura", "min"), Ultima=("Abertura", "max")).reset_index()
        s_["_o"] = s_["Cliente"].map(ordem)
        t["solicitante"] = s_.sort_values(["_o", "MEDs", "Requerido"], ascending=[True, False, False]).rename(
            columns={"Nome": "Solicitante", "CPF": "CPF/CNPJ", "Tipos": "Tipos solicitados",
                     "Primeira": "Primeira abertura", "Ultima": "Última abertura"})[
            ["Cliente", "Solicitante", "CPF/CNPJ", "MEDs", "Requerido", "Bloqueado", "Tipos solicitados",
             "Primeira abertura", "Última abertura"]]
        st = dd.groupby(["_k", "Tipo"]).agg(Nome=("Solicitante - Nome", "first"),
                                            CPF=("Solicitante - CPF/CNPJ", "first"),
                                            Clientes=("Cliente", lambda x: "; ".join(sorted(set(x)))),
                                            MEDs=("Identificador", "count"), Requerido=("Requerido", "sum"),
                                            Bloqueado=("Bloqueado", "sum")).reset_index()
        tot_p = st.groupby("_k")["MEDs"].transform("sum")
        t["solicitante_tipo"] = st.assign(_t=tot_p).sort_values(["_t", "_k", "MEDs"], ascending=[False, True, False]) \
            .rename(columns={"Nome": "Solicitante", "CPF": "CPF/CNPJ", "Clientes": "Cliente(s)"})[
            ["Solicitante", "CPF/CNPJ", "Tipo", "MEDs", "Requerido", "Bloqueado", "Cliente(s)"]]
        rk = dd.groupby("_k").agg(Nome=("Solicitante - Nome", "first"), CPF=("Solicitante - CPF/CNPJ", "first"),
                                  MEDs=("Identificador", "count"), Requerido=("Requerido", "sum"),
                                  Bloqueado=("Bloqueado", "sum"), Clientes=("Cliente", "nunique"),
                                  Tipos=("Tipo", tipos_txt))
        t["ranking"] = rk.sort_values(["MEDs", "Requerido"], ascending=False).reset_index(drop=True).rename(
            columns={"Nome": "Solicitante", "CPF": "CPF/CNPJ", "Clientes": "Nº de clientes",
                     "Tipos": "Tipos solicitados"})
    else:
        vazio = pd.DataFrame()
        t["solicitante"] = t["solicitante_tipo"] = t["ranking"] = vazio
    return t


def gerar_excel_consolidado(df, tabs: dict, titulo_txt: str, destino: Path) -> Path:
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
    from openpyxl.utils import get_column_letter as CL
    AZ = "1F3A5F"
    cab_fill, zebra = PatternFill("solid", fgColor=AZ), PatternFill("solid", fgColor="EEF3F8")
    tot_fill = PatternFill("solid", fgColor="D9E1EC")
    fino = Side(style="thin", color="D0D7E2")
    borda = Border(top=fino, bottom=fino, left=fino, right=fino)
    BRLF, PCTF, DF = '"R$" #,##0.00', "0.0%", "dd/mm/yyyy"
    VAL = {"Requerido", "Bloqueado", "Ticket médio"}
    PCT = {"% dos MEDs", "% bloqueado", "% do valor"}
    DATAS = {"Abertura", "Primeira abertura", "Última abertura"}
    wb = Workbook()
    ws0 = wb.active
    ws0.title = "Resumo"

    def conv(v):
        if v is None:
            return None
        if hasattr(v, "to_pydatetime"):
            return None if v != v else v.to_pydatetime()
        if hasattr(v, "item"):
            v = v.item()
        if isinstance(v, float) and v != v:
            return None
        return v

    def aba(nome, titulo2, sub, tab, total=False, larg=None):
        ws = wb.create_sheet(nome)
        ws.sheet_view.showGridLines = False
        ws["A1"] = titulo2; ws["A1"].font = Font(name="Arial", bold=True, size=14, color=AZ)
        ws["A2"] = sub; ws["A2"].font = Font(name="Arial", italic=True, size=9, color="666666")
        if tab is None or len(tab) == 0:
            ws["A4"] = "Sem dados no período (detalhes ainda não coletados)."
            return ws
        cols = list(tab.columns)
        for j, cn in enumerate(cols, 1):
            c = ws.cell(4, j, cn)
            c.font = Font(name="Arial", bold=True, color="FFFFFF", size=10); c.fill = cab_fill; c.border = borda
            c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
            w = (larg or {}).get(cn) or (38 if cn in ("Cliente", "Solicitante", "Tipos solicitados", "Cliente(s)")
                                          else 26 if cn == "Tipo" else 16 if cn in VAL or cn in DATAS else 12)
            ws.column_dimensions[CL(j)].width = w
        for i, row in enumerate(tab.itertuples(index=False), 5):
            for j, (cn, v) in enumerate(zip(cols, row), 1):
                c = ws.cell(i, j, conv(v))
                c.font = Font(name="Arial", size=10); c.border = borda
                if (i - 5) % 2:
                    c.fill = zebra
                if cn in VAL:
                    c.number_format = BRLF
                elif cn in PCT:
                    c.number_format = PCTF
                elif cn in DATAS:
                    c.number_format = DF
        ult = 4 + len(tab)
        if total:
            r = ult + 1
            ws.cell(r, 1, "TOTAL")
            for j, cn in enumerate(cols, 1):
                L = CL(j)
                if j > 1 and (cn in VAL - {"Ticket médio"} or cn == "MEDs" or cn == "Em aberto" or
                              (cn not in PCT and cn not in DATAS and str(tab[cn].dtype).startswith(("int", "float"))
                               and cn not in ("Solicitantes identificados", "Clientes", "Nº de clientes"))):
                    ws.cell(r, j, f"=SUM({L}5:{L}{ult})")
                    if cn in VAL:
                        ws.cell(r, j).number_format = BRLF
            for j in range(1, len(cols) + 1):
                c = ws.cell(r, j); c.font = Font(name="Arial", bold=True, size=10); c.fill = tot_fill; c.border = borda
        ws.freeze_panes = "B5"
        ws.auto_filter.ref = f"A4:{CL(len(cols))}{ult}"
        return ws

    n, req, blq = len(df), df["Requerido"].sum() if len(df) else 0, df["Bloqueado"].sum() if len(df) else 0
    com_det = int((df["Com detalhe"] == "Sim").sum()) if n else 0
    ws0.sheet_view.showGridLines = False
    ws0["A1"] = "MED consolidado"; ws0["A1"].font = Font(name="Arial", bold=True, size=16, color=AZ)
    ws0["A2"] = titulo_txt; ws0["A2"].font = Font(name="Arial", italic=True, size=10, color="666666")
    itens = [("MEDs abertos", n, None), ("Valor total solicitado", req, BRLF), ("Valor total bloqueado", blq, BRLF),
             ("% bloqueado", (blq / req) if req else 0, PCTF),
             ("Clientes com MED", int(df["Cliente"].nunique()) if n else 0, None),
             ("Em aberto (Recebida/Em análise)", int((df["Situação"] == "aberto").sum()) if n else 0, None),
             ("Solicitantes identificados", len(tabs.get("ranking", [])), None),
             ("MEDs com detalhe de quem abriu", com_det, None),
             ("Cobertura do detalhe", (com_det / n) if n else 0, PCTF)]
    for i, (k, v, f) in enumerate(itens, 4):
        a, b = ws0.cell(i, 1, k), ws0.cell(i, 2, conv(v))
        a.font = Font(name="Arial", bold=True, size=10); b.font = Font(name="Arial", size=10)
        a.border = b.border = borda
        if f:
            b.number_format = f
    ws0.column_dimensions["A"].width, ws0.column_dimensions["B"].width = 36, 20
    r0 = 4 + len(itens) + 1
    ws0.cell(r0, 1, "Abas: Por cliente | Por tipo | Cliente x Tipo | Quem abriu por cliente | Ranking quem abriu | "
                    "Quem abriu x Tipo | Base").font = Font(name="Arial", italic=True, size=9, color="666666")
    ws0.cell(r0 + 1, 1, "Quantidades e valores vêm da exportação do Backoffice (todos os MEDs do período). As abas de "
                        "quem abriu usam só os MEDs com detalhe coletado.").font = Font(name="Arial", italic=True, size=9, color="666666")

    aba("Por cliente", "MEDs por cliente", f"{titulo_txt} | colunas à direita = quantidade por tipo de MED",
        tabs["cliente"], total=True)
    aba("Por tipo", "MEDs por tipo", titulo_txt, tabs["tipo"], total=True)
    aba("Cliente x Tipo", "Quantidade e valor por cliente e tipo de MED", titulo_txt, tabs["cliente_tipo"])
    aba("Quem abriu por cliente", "Quem abriu MED em cada cliente",
        f"{titulo_txt} | {br_int(com_det)} de {br_int(n)} MEDs com detalhe", tabs["solicitante"])
    aba("Ranking quem abriu", "Ranking de quem abriu MED (todos os clientes)",
        f"{titulo_txt} | {br_int(com_det)} de {br_int(n)} MEDs com detalhe", tabs["ranking"])
    aba("Quem abriu x Tipo", "Tipos de MED por quem abriu", titulo_txt, tabs["solicitante_tipo"])
    base = df.copy()
    if len(base):
        base = base.drop(columns=["Situação"])
    aba("Base", "Base do período", titulo_txt, base, larg={"End-to-end ID": 36, "Identificador": 38, "Status": 18,
                                                           "MED Analyzer": 17})
    if "Base" in wb.sheetnames and len(base):
        wsb = wb["Base"]
        jm = list(base.columns).index("MED Analyzer") + 1
        for i in range(5, 5 + len(base)):
            wsb.cell(i, jm).number_format = "dd/mm/yyyy hh:mm"
    destino.parent.mkdir(parents=True, exist_ok=True)
    wb.save(destino)
    return destino


def mensagem_consolidado(df, tabs: dict, titulo_txt: str, cfg: Cfg, whatsapp: bool, novos=None) -> str:
    b = (lambda x: f"*{x}*") if whatsapp else (lambda x: x)
    n = len(df)
    if not n:
        return f"{b('MED consolidado')} - {titulo_txt}\nNenhum MED no período."
    req, blq = df["Requerido"].sum(), df["Bloqueado"].sum()
    L_ = [f"{b('MED consolidado')} - {titulo_txt}", ""]
    if novos is not None:
        if len(novos):
            L_ += [f"{b('Novos no período:')} {meds_txt(len(novos))} | solicitado {br_valor(novos['Requerido'].sum())} | "
                   f"bloqueado {br_valor(novos['Bloqueado'].sum())}",
                   "Por cliente (novos): " + " | ".join(f"{k}: {br_int(int(v))}" for k, v in
                                                         novos["Cliente"].value_counts().head(cfg.cons_top_whatsapp).items())]
        else:
            L_ += [f"{b('Novos no período:')} {SEM_NOVOS.lower()}"]
        L_ += ["", b(f"Histórico completo (desde {df['Abertura'].min():%d/%m/%Y} até {datetime.now():%d/%m/%Y %H:%M})")]
    L_ += [f"{b('Total:')} {meds_txt(n)} | solicitado {br_valor(req)} | bloqueado {br_valor(blq)} "
           f"({pct_br(blq / req if req else 0)})", "", b("Por cliente")]
    for i, r in enumerate(tabs["cliente"].head(cfg.cons_top_whatsapp).itertuples(index=False), 1):
        L_.append(f"{i}) {r[0]}: {meds_txt(int(r[1]))} | {br_valor(r[3])} solicitado | {br_valor(r[4])} bloqueado")
    resto = len(tabs["cliente"]) - cfg.cons_top_whatsapp
    if resto > 0:
        L_.append(f"... e mais {resto} cliente(s) na planilha")
    L_ += ["", b("Por tipo")]
    for r in tabs["tipo"].itertuples(index=False):
        L_.append(f"• {r[0]}: {meds_txt(int(r[1]))} ({pct_br(r[2])}) | {br_valor(r[3])}")
    rk = tabs.get("ranking")
    if rk is not None and len(rk):
        rep = rk[rk["MEDs"] > 1]
        com_det = int((df["Com detalhe"] == "Sim").sum())
        L_ += ["", f"{b('Quem abriu')} ({br_int(com_det)} de {br_int(n)} MEDs com detalhe): {br_int(len(rk))} pessoa(s), "
                   f"{br_int(len(rep))} com mais de 1 MED"]
        for r in rk.head(5).itertuples(index=False):
            if int(r[2]) > 1:
                L_.append(f"• {r[0]} abriu {meds_txt(int(r[2]))} no valor total de {br_valor(r[3])}")
    return "\n".join(L_)


ARQ_CONS_ULT = PASTAS["estado"] / "consolidado_ultimo_envio.txt"
SEM_NOVOS = "Sem novos casos no período"


def bloco_cliente(dh, dn, cliente: str, so_um: bool) -> list[str]:
    """Texto do WhatsApp para um cliente (sem CPF). dh = histórico completo do cliente; dn = novos no período."""
    tit = [] if so_um else [f"*{cliente}*"]
    if dh is None or not len(dh):
        return tit + [SEM_NOVOS]
    if dn is None or not len(dn):
        dn = dh.iloc[0:0]
        L_ = tit + [f"Novos no período: {SEM_NOVOS.lower()}"]
    else:
        L_ = tit + [f"Novos no período: {meds_txt(len(dn))} | solicitado {br_valor(dn['Requerido'].sum())} | "
                    f"bloqueado {br_valor(dn['Bloqueado'].sum())}"]
    req, blq = dh["Requerido"].sum(), dh["Bloqueado"].sum()
    ini = dh["Abertura"].min()
    L_.append(f"Histórico total (desde {ini:%d/%m/%Y} até agora): {meds_txt(len(dh))} | solicitado {br_valor(req)} | "
              f"bloqueado {br_valor(blq)}")
    tp = dh["Tipo"].value_counts()
    L_.append("Por tipo (histórico): " + " | ".join(f"{k}: {br_int(int(v))}" for k, v in tp.items()))
    com = dh[dh["Com detalhe"] == "Sim"].copy()
    if len(com):
        com["Solicitante - Nome"] = com["Solicitante - Nome"].replace("", "(sem nome)")
        com["_k"] = com["Solicitante - CPF/CNPJ"].where(com["Solicitante - CPF/CNPJ"] != "", com["Solicitante - Nome"])
        novos_k = set(com[com["Identificador"].isin(set(dn["Identificador"]))]["_k"])
        g = com.groupby("_k").agg(nome=("Solicitante - Nome", "first"), q=("Identificador", "count"),
                                  v=("Requerido", "sum"),
                                  t=("Tipo", lambda x: ", ".join(f"{k} {n}" for k, n in x.value_counts().items())))
        g = g.sort_values(["q", "v"], ascending=False)
        L_.append("Quem abriu (histórico):")
        for k, (key, r) in enumerate(g.head(10).iterrows(), 1):
            marca = " [novo no período]" if key in novos_k else ""
            L_.append(f"{k}) {r.nome} abriu {meds_txt(int(r.q))} no valor total de {br_valor(r.v)} ({r.t}){marca}")
        if len(g) > 10:
            L_.append(f"... e mais {len(g) - 10} pessoa(s) na planilha")
    falta = len(dh) - len(com)
    if falta:
        L_.append(f"({br_int(falta)} MED(s) do histórico ainda sem o detalhe de quem abriu; a coleta completa aos poucos)")
    return L_


def cliente_escolhido(cliente: str, filtro: list | None, excluir: list | None = None) -> bool:
    """filtro vazio = todos; excluir = nunca estes. Aceita parte do nome: 'ALFA' pega 'ALFA PAGAMENTOS SEGUROS LTDA'."""
    n = norm_cliente(cliente)
    if excluir and any(casa_nome(norm_cliente(f), n) for f in excluir):
        return False
    if not filtro:
        return True
    return any(casa_nome(norm_cliente(f), n) for f in filtro)


def _do_cliente(serie, cli: str):
    """Máscara das linhas que pertencem ao cliente `cli` (nome do cadastro ou nome real sem cadastro)."""
    cad = cadastro_do_cliente(cli)
    if cad is None:
        n = norm_cliente(cli)
        return serie.map(lambda c: norm_cliente(c) == n)
    cache = {}
    return serie.map(lambda c: cache.setdefault(c, cadastro_do_cliente(c) is cad))


async def tarefa_consolidado(cfg: Cfg, inicio: datetime, periodo: str | None = None) -> None:
    from datetime import timedelta
    filtro = CLIENTES_CLI or cfg.cons_clientes or []
    excl = [] if CLIENTES_CLI else (cfg.cons_clientes_excluir or [])
    if filtro or excl:
        log.info("MED consolidado | clientes: %s | excluídos: %s", "; ".join(filtro) or "todos", "; ".join(excl) or "nenhum")
    modo = (periodo or "novos").strip().lower()   # agendador = novos; --periodo só para rodar na mão
    hoje = inicio.date()
    async with Trava("backoffice", espera_min=30):
        async with navegador_backoffice(cfg) as (ctx, page):
            arq = ultimo_export(20)
            if not arq:
                await ir_para_med(page, cfg)
                arq = await exportar_base_completa(page, inicio)
            if cfg.cons_tempo_coleta_min > 0:
                if modo == "novos":      # histórico inteiro, dos dias mais recentes para os mais antigos
                    datas = sorted({m["abertura"] for m in meds_do_csv(arq)}, reverse=True)
                else:
                    ini_c, fim_c, _ = periodo_consolidado(modo, inicio)
                    datas, d = [], fim_c
                    while d >= ini_c and len(datas) < 62:
                        datas.append(d)
                        d -= timedelta(days=1)
                await coletar_detalhes(page, cfg, arq, datas, limite=600, tempo_max_min=cfg.cons_tempo_coleta_min)

    exigir_base_completa(arq, "MED consolidado")     # base filtrada faria o histórico e os "novos" saírem errados
    # ---- quais MEDs entram ----
    if modo == "novos":
        try:
            ult = datetime.strptime(ARQ_CONS_ULT.read_text(encoding="utf-8").strip(), "%Y-%m-%d %H:%M")
        except Exception:
            ult = None
        vistos = ids_vistos("consolidado")
        from datetime import date
        hist = base_consolidado(arq, date(2000, 1, 1), hoje)       # todo o histórico da base
        if vistos is None:      # primeira vez: considera novos os MEDs abertos hoje
            novos = hist[hist["Abertura"].dt.date == hoje] if len(hist) else hist
        else:
            novos = hist[~hist["Identificador"].isin(vistos)] if len(hist) else hist
        de = f"{ult:%d/%m %H:%M}" if ult else f"{hoje:%d/%m} 00:00"
        titulo = f"execução de {inicio:%d/%m/%Y %H:%M} (novos desde {de})"
        ids_marcar = set(hist["Identificador"]) if len(hist) else set()
        if len(hist):
            hist["Novo no período"] = hist["Identificador"].isin(set(novos["Identificador"])).map({True: "Sim", False: "Não"})
        df = novos
    else:
        ini, fim, titulo = periodo_consolidado(modo, inicio)
        df = base_consolidado(arq, ini, fim)
        hist = df
        ids_marcar = None
    novos_todos = set(df["Identificador"]) if len(df) else set()
    if filtro or excl:
        if len(hist):
            hist = hist[hist["Cliente"].map(lambda c: cliente_escolhido(c, filtro, excl))]
        if len(df):
            df = df[df["Cliente"].map(lambda c: cliente_escolhido(c, filtro, excl))]
        if len(hist) == 0:
            log.warning("MED consolidado: nenhum MED encontrado com o filtro de clientes. Confira os nomes.")
        if filtro:
            titulo += " | cliente(s): " + "; ".join(filtro)
        if excl:
            titulo += " | exceto: " + "; ".join(excl)
    log.info("MED consolidado | %s | %d MED(s)", titulo, len(df))

    falhas = []
    falha_geral = False
    clientes_falhos: set = set()
    por_grupo_env: dict = {}
    teams_cli_nomes: dict = {}
    xlsx = None
    tabs = None
    if len(hist):
        tabs = tabelas_consolidado(hist)
        pasta = Path(cfg.cons_pasta_saida or cfg.rel_pasta_saida) if (cfg.cons_pasta_saida or cfg.rel_pasta_saida) \
            else PASTAS["downloads"]
        xlsx = gerar_excel_consolidado(hist, tabs, f"Histórico completo da base | {meds_txt(len(df))} novo(s): {titulo}", pasta / f"MED_consolidado_{inicio:%Y-%m-%d_%H%M}.xlsx")
        log.info("MED consolidado gerado: %s", xlsx)

    # ---- WhatsApp: uma mensagem por grupo, com os clientes daquele grupo ----
    envios = {}
    if cfg.cons_enviar_whatsapp:
        cab = [f"*MED consolidado* - {inicio:%d/%m/%Y %H:%M}", f"Novos considerados desde {de}" if modo == "novos" else f"Período: {titulo}", ""]
        grupos = carregar_grupos()
        padrao = cfg.whats_grupo
        por_grupo: dict[str, list[str]] = {}
        for _, g, cli in grupos:
            if not cliente_escolhido(cli, filtro, excl):
                continue
            cad_ = cadastro_do_cliente(cli)
            if cad_ is not None and not cad_.consolidado:
                continue
            if cli not in por_grupo.setdefault(g, []):
                por_grupo[g].append(cli)
        if len(df):     # clientes com caso que não estão na lista vão para o grupo padrão
            for cli in df["Cliente"].unique():
                if not grupo_do_cliente(cli, grupos):
                    if padrao:
                        por_grupo.setdefault(padrao, [])
                        if cli not in por_grupo[padrao]:
                            por_grupo[padrao].append(cli)
                    else:
                        log.warning("MED consolidado: cliente sem grupo no clientes.csv: %s", cli)
        for g, clientes in por_grupo.items():
            so_um = len(clientes) == 1 and g != padrao
            corpo = []
            for cli in clientes:
                dn = df[_do_cliente(df["Cliente"], cli)] if len(df) else None
                dh = hist[_do_cliente(hist["Cliente"], cli)] if len(hist) else None
                corpo += bloco_cliente(dh, dn, cli, so_um) + ([""] if not so_um else [])
            envios[g] = ["\n".join(cab + corpo).rstrip()]
            por_grupo_env[g] = list(clientes)
        for g in cfg.cons_grupos or []:      # grupos que recebem o consolidado de todos os clientes
            if len(hist):
                envios[g] = [mensagem_consolidado(hist, tabs, titulo, cfg, whatsapp=True, novos=df)]
            else:
                envios[g] = ["\n".join(cab + [SEM_NOVOS])]
        if not envios:
            log.warning("MED consolidado: nenhum grupo de WhatsApp (preencha o clientes.csv ou grupos_whatsapp no config).")
    pessoas = [x for x in (cfg.cons_teams or [cfg.teams_email or cfg.teams_nome]) if x] if cfg.cons_enviar_teams else []
    # Teams de cada cliente (clientes.csv): o bloco do cliente + planilha só dele
    teams_cli: dict[str, list] = {}
    for cad_ in carregar_clientes():
        if not cad_.teams or not cad_.envios or not cad_.consolidado or not cliente_escolhido(cad_.nome, filtro, excl):
            continue
        dh_ = hist[_do_cliente(hist["Cliente"], cad_.nome)] if len(hist) else hist
        dn_ = df[df["Identificador"].isin(set(dh_["Identificador"]))] if len(df) and len(dh_) else None
        texto_ = "\n".join([f"MED consolidado - {cad_.nome} - {inicio:%d/%m/%Y %H:%M}"] +
                            bloco_cliente(dh_ if len(dh_) else None, dn_, cad_.nome, True)).replace("*", "")
        anexo_ = None
        if len(dh_):
            try:
                anexo_ = gerar_excel_consolidado(dh_, tabelas_consolidado(dh_), f"{cad_.nome} | {titulo}",
                                                 (xlsx.parent if xlsx else PASTAS["downloads"]) /
                                                 f"MED_consolidado_{re.sub(r'[^A-Za-z0-9]+', '_', cad_.nome)[:40]}_{inicio:%Y-%m-%d_%H%M}.xlsx")
            except Exception as e:
                log.warning("Consolidado: não gerei a planilha de %s: %s", cad_.nome, e)
        for t_ in cad_.teams:
            if norm_cliente(t_) in {norm_cliente(x) for x in pessoas}:
                continue        # esse destino já recebe o consolidado geral: não manda o mesmo conteúdo de novo por cliente
            teams_cli.setdefault(t_, []).append((texto_, anexo_))
            teams_cli_nomes.setdefault(t_, []).append(cad_.nome)
    if envios or pessoas or teams_cli:
        async with Trava("mensagens", espera_min=25):
            async with navegador_mensagens(cfg) as ctx:
                if envios:
                    res = await whatsapp_enviar_varios(ctx, envios)
                    falhas += [f"WhatsApp '{g}'" for g, ok in res.items() if not ok]
                    for g, ok in res.items():
                        if not ok:
                            if g in (cfg.cons_grupos or []):
                                falha_geral = True
                            else:
                                clientes_falhos.update(por_grupo_env.get(g, []))
                if pessoas:
                    if len(hist):
                        msg_t = "Segue o MED consolidado com o histórico completo por cliente, tipo e solicitante.\n\n" + \
                            mensagem_consolidado(hist, tabs, titulo, cfg, whatsapp=False, novos=df)
                    else:
                        msg_t = f"MED consolidado - {inicio:%d/%m/%Y %H:%M}\n{SEM_NOVOS}"
                    for pss in pessoas:
                        try:
                            await teams_enviar(ctx, pss if "@" in pss else "", "" if "@" in pss else pss, xlsx, msg_t, relatorio="consolidado")
                        except Exception as e:
                            falhas.append(f"Teams {pss}: {e}")
                            falha_geral = True
                for t_, itens in teams_cli.items():
                    for texto_, anexo_ in itens:
                        try:
                            await teams_enviar(ctx, t_ if "@" in t_ else "", "" if "@" in t_ else t_, anexo_, texto_,
                                               copiar_grupo=False)
                        except Exception as e:
                            falhas.append(f"Teams do cliente {t_}: {e}")
                            clientes_falhos.update(teams_cli_nomes.get(t_, []))
    if ids_marcar is not None:
        if filtro or excl:     # os novos dos clientes que não foram escolhidos continuam pendentes para a próxima rodada
            ids_marcar = ids_marcar - (novos_todos - (set(df["Identificador"]) if len(df) else set()))
        # envio que falhou NÃO marca como visto: os casos voltam na próxima execução (melhor repetir que perder)
        if falha_geral:
            ids_marcar = ids_marcar - novos_todos
            log.warning("MED consolidado: falha em envio geral; os %d caso(s) novo(s) continuam pendentes.", len(novos_todos))
        elif clientes_falhos and len(df):
            mask_ = None
            for x in clientes_falhos:
                m_ = _do_cliente(df["Cliente"], x)
                mask_ = m_ if mask_ is None else (mask_ | m_)
            pend_ = set(df[mask_]["Identificador"]) if mask_ is not None else set()
            ids_marcar = ids_marcar - pend_
            log.warning("MED consolidado: %d caso(s) de %s continuam pendentes por falha no envio.", len(pend_), ", ".join(sorted(clientes_falhos)))
        marcar_vistos("consolidado", ids_marcar)
        ARQ_CONS_ULT.write_text(f"{inicio:%Y-%m-%d %H:%M}", encoding="utf-8")
    if falhas:
        raise RuntimeError("MED consolidado gerado, mas houve falha no envio: " + " | ".join(falhas))


# ============================== execução: navegadores, travas e tarefas ==============================
PERFIL_MENSAGENS = BASE_DIR / "perfil_mensagens"


def _manter_sessao_chromium(perfil: Path) -> None:
    """Liga 'Continuar de onde parou' no perfil do Chromium. Assim os cookies de sessão (login da Microsoft quando a
    empresa não oferece 'Manter conectado') sobrevivem ao fechar/abrir o navegador entre uma execução e outra."""
    arq = perfil / "Default" / "Preferences"
    try:
        arq.parent.mkdir(parents=True, exist_ok=True)
        prefs = json.loads(arq.read_text(encoding="utf-8")) if arq.exists() else {}
        sess = prefs.setdefault("session", {})
        if sess.get("restore_on_startup") != 1:
            sess["restore_on_startup"] = 1
            prefs.setdefault("profile", {})["exit_type"] = "Normal"
            arq.write_text(json.dumps(prefs), encoding="utf-8")
    except Exception as e:
        log.warning("Não consegui ajustar a sessão do Chromium (%s); faça login de novo se ele pedir.", e)


async def abrir_navegador(p, cfg: Cfg, headless: bool | None = None, perfil: Path = PERFIL_NAVEGADOR):
    # modo_janela: visivel (normal) | escondida (abre fora da tela, funciona igual) | oculta (headless)
    modo = "visivel" if headless is False else ("oculta" if headless else (cfg.modo_janela or "visivel"))
    chromium = (cfg.canal or "").strip().lower() == "chromium"
    if chromium:
        # Chromium usa perfis próprios, sem ligação com a conta do Windows (o Edge da empresa é "conta gerenciada"
        # e entra sozinho com a conta pessoal). Os perfis do Edge ficam intactos como estão.
        perfil = perfil.with_name(perfil.name + "_chromium")
        _manter_sessao_chromium(perfil)
    kwargs = dict(user_data_dir=str(perfil), headless=(modo == "oculta"),
                  accept_downloads=True, viewport={"width": 1600, "height": 900}, locale="pt-BR")
    if modo == "escondida":
        kwargs["args"] = ["--window-position=-32000,-32000", "--start-minimized"]
    if cfg.canal and not chromium:
        kwargs["channel"] = cfg.canal
    try:
        ctx = await p.chromium.launch_persistent_context(**kwargs)
    except Exception as e:
        if not (chromium and "Executable doesn't exist" in str(e)):
            raise
        log.info("Chromium ainda não instalado: baixando (só na primeira vez)...")
        r = subprocess.run([sys.executable, "-m", "playwright", "install", "chromium"], capture_output=True, text=True)
        if r.returncode != 0:
            raise RuntimeError("Não consegui instalar o Chromium: " + (r.stderr or r.stdout)[-300:]) from e
        ctx = await p.chromium.launch_persistent_context(**kwargs)
    if chromium:
        await _guardar_sessao(ctx, perfil)
    return ctx


async def _guardar_sessao(ctx, perfil: Path) -> None:
    """Sem 'Manter conectado' (política da empresa), o login da Microsoft fica em cookies de sessão, que o
    navegador descarta ao fechar. Aqui eles são guardados ao fechar (criptografados com a proteção do Windows,
    só este usuário nesta máquina abre) e devolvidos na próxima abertura."""
    arq = perfil / "sessao_guardada.dat"
    if arq.exists():
        try:
            cookies = json.loads(seguranca._dpapi(arq.read_bytes(), False).decode("utf-8"))
            if cookies:
                await ctx.add_cookies(cookies)
        except Exception as e:
            log.warning("Sessão guardada não pôde ser restaurada (%s); pode ser preciso logar de novo.", type(e).__name__)
    fechar_original = ctx.close

    async def fechar(*a, **k):
        try:
            sess = [c for c in await ctx.cookies() if c.get("expires", -1) in (-1, None)]
            arq.write_bytes(seguranca._dpapi(json.dumps(sess).encode("utf-8"), True))
        except Exception as e:
            log.warning("Não consegui guardar a sessão do navegador (%s).", type(e).__name__)
        return await fechar_original(*a, **k)
    ctx.close = fechar


class Ocupado(Exception):
    pass


def _pid_vivo(pid: int, desde: float | None = None) -> bool:
    """True se o processo existe. Com `desde` (hora da trava), um processo criado DEPOIS dela é outro programa que
    reaproveitou o número (ex.: depois de reiniciar o computador) e conta como morto."""
    if pid <= 0:
        return False
    if os.name == "nt":
        import ctypes
        from ctypes import wintypes
        k = ctypes.windll.kernel32
        h = k.OpenProcess(0x1000, False, pid)          # PROCESS_QUERY_LIMITED_INFORMATION
        if not h:
            return False
        try:
            code = wintypes.DWORD()
            k.GetExitCodeProcess(h, ctypes.byref(code))
            if code.value != 259:                       # STILL_ACTIVE
                return False
            if desde:
                c, e, kt, ut = (wintypes.FILETIME() for _ in range(4))
                if k.GetProcessTimes(h, ctypes.byref(c), ctypes.byref(e), ctypes.byref(kt), ctypes.byref(ut)):
                    criado = ((c.dwHighDateTime << 32) + c.dwLowDateTime - 116444736000000000) / 1e7
                    if criado > desde + 5:
                        return False
            return True
        finally:
            k.CloseHandle(h)
    try:
        os.kill(pid, 0)
        return True
    except OSError:
        return False


class Trava:
    """Trava entre processos (arquivo). Quem chega depois ESPERA até `espera_min`. A trava só é liberada à força
    quando o processo dono não existe mais (nunca de um processo vivo)."""

    def __init__(self, nome: str, espera_min: float = 20, validade_min: float = 90):
        self.arq = PASTAS["estado"] / f"trava_{nome}.lock"
        self.nome, self.espera, self.validade = nome, espera_min * 60, validade_min * 60
        self.token = ""

    def _liberar_se_morta(self) -> bool:
        """Remove a trava de um processo morto. Usa rename (só um processo consegue) e confere o conteúdo."""
        try:
            conteudo = self.arq.read_text(encoding="utf-8", errors="ignore")
            mtime = self.arq.stat().st_mtime
        except FileNotFoundError:
            return True
        partes = conteudo.split()
        pid = int(partes[0]) if partes and partes[0].isdigit() else 0
        if pid and _pid_vivo(pid, mtime):
            if time.time() - mtime > self.validade:
                log.warning("Trava '%s' está com o processo %d há mais de %d min. Se nada estiver rodando, "
                            "use o controle.bat opção 5.", self.nome, pid, int(self.validade // 60))
            return False
        if not pid and time.time() - mtime < 60:          # arquivo sendo criado agora
            return False
        tmp = self.arq.with_name(f"{self.arq.name}.{os.getpid()}.velha")
        try:
            os.rename(self.arq, tmp)
        except OSError:
            return False                                  # outro processo chegou antes
        try:
            if tmp.read_text(encoding="utf-8", errors="ignore") != conteudo:   # pegou a trava nova de outro: devolve
                try:
                    os.rename(tmp, self.arq)
                except OSError:
                    pass
                return False
            log.warning("Trava '%s' era do processo %s, que já terminou; liberando.", self.nome, pid or "?")
            return True
        finally:
            tmp.unlink(missing_ok=True)

    async def __aenter__(self):
        t0 = time.time()
        avisou = False
        while True:
            try:
                fd = os.open(self.arq, os.O_CREAT | os.O_EXCL | os.O_WRONLY)
                self.token = f"{os.getpid()} {datetime.now():%d/%m/%Y %H:%M:%S} {os.urandom(4).hex()}"
                os.write(fd, self.token.encode())
                os.close(fd)
                return self
            except FileExistsError:
                if self._liberar_se_morta():
                    continue
                if time.time() - t0 >= self.espera:
                    raise Ocupado(f"'{self.nome}' ocupado por outra tarefa")
                if not avisou:
                    try:
                        info = self.arq.read_text(encoding="utf-8", errors="ignore").strip()
                    except Exception:
                        info = "?"
                    log.info("Aguardando '%s' liberar (em uso pelo processo %s). Se nada estiver rodando, "
                             "use o controle.bat opção 5.", self.nome, info)
                    avisou = True
                if ARQ_PARAR.exists():
                    raise RuntimeError("PARAR.txt encontrado")
                await asyncio.sleep(5)

    async def __aexit__(self, *exc):
        try:
            if self.arq.read_text(encoding="utf-8", errors="ignore") == self.token:   # só apaga a própria trava
                self.arq.unlink(missing_ok=True)
        except FileNotFoundError:
            pass
        return False


_RE_MSG_ROBO = re.compile(r"^(MED:|\d+/\d+ [ED]\d|Parando|Interrompido|Busca|Ignorados|Detalhes|Coleta|\[)")


def _msg_do_robo(txt: str) -> bool:
    """Só registra no log as mensagens dos scripts da automação (não o que o site escreve no console)."""
    return bool(_RE_MSG_ROBO.match(str(txt or "")))


def ultimo_export(max_idade_min: float | None = None, minimo: datetime | None = None) -> Path | None:
    arqs = sorted(PASTAS["downloads"].glob("med_export_*.csv"), key=lambda a: a.stat().st_mtime)
    if not arqs:
        return None
    a = arqs[-1]
    t = datetime.fromtimestamp(a.stat().st_mtime)
    if max_idade_min is not None and (datetime.now() - t).total_seconds() > max_idade_min * 60:
        return None
    if minimo is not None and t < minimo:
        return None
    # export filtrado não serve de base para nada: devolve None para forçar um export novo
    ok, motivo, _ = validar_base(a)
    if not ok:
        log.warning("Ignorando %s: %s.", a.name, motivo)
        return None
    if max_idade_min is not None and (datetime.now() - t).total_seconds() > max_idade_min * 60:
        return None
    if minimo is not None and t < minimo:
        return None
    return a


from contextlib import asynccontextmanager  # noqa: E402

PAUSAR_PARA_CONFERIR = False      # testar.bat: segura o navegador aberto até apertar ENTER


async def _pausa_para_conferir(onde: str) -> None:
    if PAUSAR_PARA_CONFERIR:
        print(f"\n>>> {onde}: confira a tela do navegador. Aperte ENTER para fechar e seguir. "
              "(Não demore: as tarefas agendadas esperam o teste terminar.)")
        await asyncio.get_event_loop().run_in_executor(None, input)


async def _conta_logada(page) -> str:
    """Tenta descobrir qual conta Microsoft está aberta na página (Outlook/Teams). O certo é conferir na tela."""
    for sel in ("#mectrl_headerPicture", "#O365_MainLink_Me", "button[id^='mectrl']",
                "[data-tid='me-control-avatar-trigger']", "#idna-me-control-avatar-trigger",
                "button[aria-label*='Gerenciador de contas']", "button[aria-label*='Account manager']"):
        try:
            loc = page.locator(sel).first
            if await loc.count():
                await loc.click(timeout=5000)
                break
        except Exception:
            continue
    await asyncio.sleep(3)
    achados = []
    for sel in ("#mectrl_currentAccount_secondary", "[data-tid='me-control-account-email']",
                "[data-tid*='account-email']", "#mectrl_currentAccount_primary"):
        try:
            loc = page.locator(sel).first
            if await loc.count():
                t = (await loc.inner_text()).strip()
                if t:
                    achados.append(t)
        except Exception:
            pass
    if not any("@" in a for a in achados):
        try:
            attrs = await page.evaluate("""() => Array.from(document.querySelectorAll('[aria-label],[title]'))
                .map(e => (e.getAttribute('aria-label') || '') + ' ' + (e.getAttribute('title') || ''))
                .filter(t => t.includes('@')).slice(0, 30)""")
            for t in attrs:
                achados += re.findall(r"[\w.+-]+@empresa\.com\.br", t, re.I)
        except Exception:
            pass
    try:
        await page.keyboard.press("Escape")
    except Exception:
        pass
    vistos = []
    for a in achados:
        if a not in vistos:
            vistos.append(a)
    return " | ".join(vistos[:3]) or "(não consegui ler; confira na tela)"



@asynccontextmanager
async def navegador_backoffice(cfg: Cfg):
    """Abre o navegador do Backoffice (já logado). Use dentro de Trava('backoffice')."""
    from playwright.async_api import async_playwright
    async with async_playwright() as p:
        ctx = await abrir_navegador(p, cfg, perfil=PERFIL_NAVEGADOR)
        page = ctx.pages[0] if ctx.pages else await ctx.new_page()
        page.on("console", lambda m: log.info("[navegador] %s", m.text)
                if m.type in ("log", "warning") and _msg_do_robo(m.text) else None)
        try:
            if ARQ_TROCA_CONTA.exists():
                # conta do Backoffice trocada na opção 1: derruba a sessão da conta antiga antes de tudo
                await page.goto(cfg.url_backoffice, wait_until="domcontentloaded")
                try:
                    await page.evaluate("() => { try { localStorage.clear(); sessionStorage.clear(); } catch (e) {} }")
                except Exception:
                    pass
                dominio = re.sub(r"^https?://", "", cfg.url_backoffice).split("/")[0]
                for c in await ctx.cookies():
                    d_ = c.get("domain", "").lstrip(".")
                    if d_ and (dominio.endswith(d_) and d_.count(".") >= 2 or d_.endswith(dominio.split(".", 1)[-1])):
                        try:
                            await ctx.clear_cookies(name=c["name"], domain=c["domain"])
                        except TypeError:       # Playwright antigo: sem filtro por cookie
                            log.warning("Playwright antigo: atualize (instalar.bat) para trocar de conta sem perder o Outlook.")
                            break
                log.info("Conta do Backoffice trocada: sessão anterior encerrada; vai entrar com %s.",
                         ARQ_TROCA_CONTA.read_text(encoding="utf-8").strip())
            if await precisa_login(page, cfg):
                await login_backoffice(ctx, page, cfg)
                ARQ_TROCA_CONTA.unlink(missing_ok=True)
            else:
                log.info("Sessão do Backoffice ainda ativa; login não necessário.")
            yield ctx, page
        except Exception:
            arq = PASTAS["screenshots"] / f"erro_{datetime.now():%Y%m%d_%H%M%S}.png"
            try:
                await page.screenshot(path=str(arq), full_page=True)
                log.error("Print do erro: %s", arq.name)
                podar_prints()
            except Exception:
                pass
            raise
        finally:
            await _pausa_para_conferir("Backoffice")
            await ctx.close()


def preparar_perfil_mensagens() -> None:
    """Na primeira vez, copia o perfil do robô (com WhatsApp e Teams já logados) para o perfil de mensagens."""
    import shutil
    if PERFIL_MENSAGENS.exists() or not PERFIL_NAVEGADOR.exists():
        return
    log.info("Criando o navegador de mensagens a partir do perfil atual (WhatsApp e Teams continuam logados)...")
    try:
        shutil.copytree(PERFIL_NAVEGADOR, PERFIL_MENSAGENS, dirs_exist_ok=True,
                        ignore=shutil.ignore_patterns("Singleton*", "lockfile", "LOCK", "*Cache*", "Crashpad"))
    except shutil.Error as e:
        log.warning("Alguns arquivos do perfil não foram copiados (normal se estavam em uso): %d", len(e.args[0]))


@asynccontextmanager
async def navegador_mensagens(cfg: Cfg):
    """Navegador separado para WhatsApp Web e Teams Web. Use dentro de Trava('mensagens')."""
    from playwright.async_api import async_playwright
    async with async_playwright() as p:
        ctx = await abrir_navegador(p, cfg, perfil=PERFIL_MENSAGENS)
        try:
            yield ctx
        finally:
            await _pausa_para_conferir("WhatsApp/Teams")
            await ctx.close()


async def garantir_export(cfg: Cfg, max_idade_min: float, minimo: datetime | None = None,
                          aceita_pendentes: bool = False) -> Path:
    """Usa o CSV exportado mais recente; se estiver velho, exporta (esperando o Backoffice ficar livre).
    aceita_pendentes=True (só o alerta): se não houver base completa, serve a base só de pendentes."""
    def recente():
        a_ = ultimo_export(max_idade_min, minimo)
        if not a_ and aceita_pendentes:
            a_ = ultimo_pendentes(max_idade_min)
        return a_
    a = recente()
    if a:
        log.info("Usando export recente: %s", a.name)
        return a
    async with Trava("backoffice", espera_min=25):
        a = recente()                                  # outra tarefa pode ter exportado enquanto esperava
        if a:
            log.info("Usando export recente: %s", a.name)
            return a
        async with navegador_backoffice(cfg) as (ctx, page):
            await ir_para_med(page, cfg)
            if aceita_pendentes:
                return await exportar_para_tratamento(page, datetime.now())
            return await exportar_base_completa(page, datetime.now())


ARQ_TENTATIVAS = PASTAS["estado"] / "recusa_tentativas.json"
RES_RETENTAR = {"NAO_ENCONTRADO", "ERRO_CONFIRMAR", "E2E_DIVERGENTE", "ID_DIVERGENTE", "ERRO", "SEM_CAMPO_JUSTIFICATIVA",
                "JUSTIFICATIVA_NAO_PREENCHIDA", "SEM_BOTAO_CONFIRMAR", "VALOR_NAO_LIDO", ""}
RES_OK = {"RECUSADO", "SIMULADO_OK", "PULADO_VALOR", "SEM_PENDENTE"}


def _registrar_tentativas(resultados: list[dict], quando: datetime) -> None:
    """Guarda, por E2E, quantas vezes falhou: E2E que falha várias vezes aparece na verificação para tratar na mão."""
    try:
        dados = json.loads(ARQ_TENTATIVAS.read_text(encoding="utf-8")) if ARQ_TENTATIVAS.exists() else {}
    except Exception:
        dados = {}
    por = {}
    for r in resultados:
        por.setdefault(r["e2e"], []).append(r.get("resultado", ""))
    for e2e, rs in por.items():
        if "RECUSADO" in rs or "SIMULADO_OK" in rs:
            dados.pop(e2e, None)
            continue
        d = dados.setdefault(e2e, {"falhas": 0, "primeira": f"{quando:%d/%m/%Y %H:%M}"})
        d["falhas"] += 1
        d["ultimo"] = rs[-1]
        d["ultima"] = f"{quando:%d/%m/%Y %H:%M}"
    corte = datetime.now().timestamp() - 15 * 86400
    dados = {k: v for k, v in dados.items()
             if datetime.strptime(v.get("ultima", v["primeira"]), "%d/%m/%Y %H:%M").timestamp() >= corte}
    ARQ_TENTATIVAS.write_text(json.dumps(dados, ensure_ascii=False, indent=1), encoding="utf-8")


def _gravar_conferencia(inicio: datetime, resultados: list[dict], info: dict, conferidos: dict,
                       cfg: Cfg | None = None) -> Path:
    """conferencia/recusa_AAAAMMDD.csv (+ .xlsx com filtros): uma linha por notificação tratada."""
    arq = PASTAS["conferencia"] / f"recusa_{inicio:%Y%m%d}.csv"
    novo = not arq.exists()
    geral = float(cfg.valor_maximo) if cfg else None
    with arq.open("a", encoding="utf-8-sig", newline="") as f:
        w = csv.writer(f, delimiter=";")
        if novo:
            w.writerow(["Execução", "Hora", "Passada", "E2E", "Notificação", "Cliente", "Valor", "Limite aplicado",
                        "Resultado", "Detalhe", "Conferência no Backoffice", "Precisa ação manual"])
        for r in resultados:
            e2e = r.get("e2e", "")
            m = re.search(r"R\$ ([\d.]+)", r.get("detalhe", ""))
            valor = m.group(1).replace(".", ",") if m else ""
            lim = LIMITES_RECUSA.get(e2e, geral)
            conf = conferidos.get(e2e, "")
            manual = "Sim" if (r.get("resultado") not in RES_OK or conf.startswith("NÃO")) else ""
            if r.get("resultado") == "PULADO_VALOR":
                manual = "Sim (acima do limite)"
            w.writerow([f"{inicio:%d/%m/%Y %H:%M}", r.get("hora", ""), r.get("passada", ""), e2e,
                        r.get("notificacao", ""), info.get(e2e, ""), valor,
                        f"{lim:.2f}".replace(".", ",") if lim is not None else "", r.get("resultado", ""),
                        r.get("detalhe", ""), conf, manual])
    try:                                   # cópia em Excel com filtro, para conferir o dia
        import pandas as pd
        df = pd.read_csv(arq, sep=";", dtype=str, encoding="utf-8-sig", keep_default_na=False)
        xl = arq.with_suffix(".xlsx")
        with pd.ExcelWriter(xl, engine="openpyxl") as wr:
            df.to_excel(wr, index=False, sheet_name="Recusas do dia")
            ws = wr.sheets["Recusas do dia"]
            ws.auto_filter.ref = ws.dimensions
            ws.freeze_panes = "A2"
            for col, larg in zip("ABCDEFGHIJKL", (16, 10, 8, 36, 26, 34, 12, 14, 18, 30, 40, 20)):
                ws.column_dimensions[col].width = larg
    except Exception as e:
        log.warning("Não gerei a planilha de conferência: %s", e)
    return arq


def _pendentes_por_e2e(arq_csv: Path, cfg: Cfg) -> tuple[dict, dict]:
    """{e2e: nº de notificações ainda pendentes} e {e2e: cliente} a partir de um export."""
    df = ler_df_csv(arq_csv)
    cols = list(df.columns)
    c_e2e, c_st, c_cli = achar_coluna(cols, "End-to-end ID"), achar_coluna(cols, "Status", "Estado"), achar_coluna(cols, "Cliente")
    norm_st = lambda x: normalizar(corrigir_mojibake(str(x)).replace("_", " "))
    validos = {norm_st(x) for x in cfg.status_validos}
    pend, cli = {}, {}
    for _, r in df.iterrows():
        e = str(r[c_e2e]).strip()
        if c_cli:
            cli[e] = str(r[c_cli]).strip()
        if norm_st(r[c_st]) in validos:
            pend[e] = pend.get(e, 0) + 1
    return pend, cli


async def _ler_resultados_parciais(page) -> tuple[list, list]:
    """Se o script caiu no meio, lê o que ele já tinha feito (window.RESULTADO_MED / TENTADOS_MED)."""
    try:
        r = await page.evaluate("() => [window.RESULTADO_MED || [], window.TENTADOS_MED || []]")
        return list(r[0] or []), list(r[1] or [])
    except Exception:
        return [], []


async def tarefa_recusa(cfg: Cfg, inicio: datetime) -> None:
    modo = "SIMULACAO" if cfg.dry_run else "PRODUCAO"
    log.info("Recusa | modo %s | limite geral R$ %s | status %s | até %d E2E e %d min por execução", modo,
             cfg.valor_maximo, cfg.status_validos, cfg.max_por_execucao, cfg.tempo_maximo_min)
    if cfg.dry_run:
        log.warning("ATENÇÃO: dry_run = true no config.ini -> NADA é recusado de verdade.")
    prazo_final = time.time() + cfg.tempo_maximo_min * 60
    todos_res: list[dict] = []
    gravados = 0
    pend_antes, cli_de, conferidos = {}, {}, {}

    def salvar():                          # grava o que já foi feito (chamado depois de cada passada e no fim)
        nonlocal gravados
        novos = todos_res[gravados:]
        if novos:
            gravar_resultados(novos, modo, inicio)
            _registrar_tentativas(novos, inicio)
            gravados = len(todos_res)

    try:
        async with Trava("backoffice", espera_min=20):
            async with navegador_backoffice(cfg) as (ctx, page):
                await ir_para_med(page, cfg)
                arq_csv = await exportar_para_tratamento(page, inicio)
                lista = tratar_csv(arq_csv, cfg, set())
                pend_antes, cli_de = _pendentes_por_e2e(arq_csv, cfg)
                METRICAS.update(a_recusar=len(lista), pendentes_inicio=sum(pend_antes.values()))
                if not lista:
                    log.info("Nada para recusar nesta execução.")
                    return
                restante = list(lista)
                for passada in range(1, max(1, cfg.passadas_recusa) + 1):
                    if not restante or time.time() > prazo_final - 60 or ARQ_PARAR.exists():
                        break
                    if passada > 1:
                        log.info("Passada %d: %d E2E para tentar de novo (tela recarregada).", passada, len(restante))
                        await asyncio.sleep(5)
                        await ir_para_med(page, cfg, recarregar=True)
                    try:
                        ret = await rodar_script_recusa(page, cfg, restante, inicio, prazo_final)
                    except Exception as e:      # página caiu / sessão expirou no meio: aproveita o que foi feito
                        res_p, tent_p = await _ler_resultados_parciais(page)
                        log.warning("Passada %d interrompida (%s). %d resultado(s) aproveitados.", passada, e, len(res_p))
                        ret = {"ok": True, "resultados": res_p, "tentados": tent_p, "erro_pagina": str(e)}
                    if not ret.get("ok"):
                        log.warning("Script de recusa não rodou na passada %d: %s", passada, ret.get("erro"))
                        await ir_para_med(page, cfg)
                        continue
                    res = ret.get("resultados") or []
                    for r in res:
                        r["passada"] = passada
                    todos_res += res
                    salvar()
                    resumo_p = {}
                    for r in res:
                        resumo_p[r.get("resultado", "")] = resumo_p.get(r.get("resultado", ""), 0) + 1
                    log.info("Passada %d: %s%s%s", passada, resumo_p,
                             " | busca travada: a tela será recarregada" if ret.get("buscaTravada") else "",
                             " | parou por falhas seguidas" if ret.get("falhasSeguidas") else "")
                    if ret.get("parado"):
                        break
                    por = {}
                    for r in res:
                        por.setdefault(r["e2e"], []).append(r.get("resultado", ""))
                    tentados = set(ret.get("tentados") or [])
                    nao_tentados = [e for e in restante if e not in tentados]
                    # tenta de novo o E2E que teve QUALQUER notificação com falha (mesmo se outra foi recusada)
                    falhou = [e for e in restante if e in por and any(x in RES_RETENTAR for x in por[e])]
                    restante = nao_tentados + falhou

                # conferência: novo export e comparação com a fila do início
                tentados_tudo = {r["e2e"] for r in todos_res}
                if tentados_tudo and not cfg.dry_run:
                    try:
                        await asyncio.sleep(10)
                        await ir_para_med(page, cfg, recarregar=True)
                        arq2 = await exportar_para_tratamento(page, datetime.now(), prefixo="med_conferencia")
                        pend2, _ = _pendentes_por_e2e(arq2, cfg)
                        conferidos.update(_conferir(todos_res, pend_antes, pend2))
                    except Exception as e:
                        log.warning("Não consegui fazer a conferência pós-recusa: %s", e)
    finally:
        salvar()
        if todos_res:
            resumo = {}
            for r in todos_res:
                resumo[r.get("resultado", "")] = resumo.get(r.get("resultado", ""), 0) + 1
            arq_conf = _gravar_conferencia(inicio, todos_res, cli_de, conferidos, cfg)
            problema = sum(1 for v in conferidos.values() if v.startswith("NÃO"))
            extra = sum(1 for v in conferidos.values() if v.startswith("recusado apesar"))
            METRICAS.update(resumo=resumo, recusados=resumo.get("RECUSADO", 0) + extra,
                            conferencia_pendente=problema, arquivo_conferencia=str(arq_conf))
            log.info("Resumo final: %s | conferência: %d ok, %d com problema, %d recusados apesar do erro de tela | "
                     "detalhe por notificação em %s", resumo,
                     sum(1 for v in conferidos.values() if v == "ok"), problema, extra, arq_conf)


def _conferir(resultados: list[dict], antes: dict, depois: dict) -> dict:
    """Compara quantas notificações pendentes cada E2E tinha antes e depois.
    ok = todas as recusadas saíram | NÃO CONFIRMADO = marcou recusado mas continua igual na fila |
    recusado apesar do erro = a tela deu erro, mas a notificação saiu da fila."""
    por = {}
    for r in resultados:
        por.setdefault(r["e2e"], []).append(r.get("resultado", ""))
    out = {}
    for e2e, rs in por.items():
        n_rec = rs.count("RECUSADO")
        a, d = antes.get(e2e, 0), depois.get(e2e, 0)
        saiu = max(0, a - d)
        if n_rec and saiu >= n_rec:
            out[e2e] = "ok" if d == 0 else f"ok ({d} notificação(ões) ainda pendente(s), fora do limite ou não tratadas)"
        elif n_rec:
            out[e2e] = f"NÃO CONFIRMADO: {n_rec} recusada(s) na tela, {saiu} saíram da fila"
        elif saiu:
            out[e2e] = f"recusado apesar do erro de tela ({saiu} saíram da fila)"
        else:
            out[e2e] = "continua pendente" if d else "não está mais pendente"
    ok = sum(1 for v in out.values() if v.startswith("ok"))
    log.info("Conferência: %d E2E ok | %d NÃO confirmados | %d recusados apesar do erro de tela | %d continuam pendentes.",
             ok, sum(1 for v in out.values() if v.startswith("NÃO")),
             sum(1 for v in out.values() if v.startswith("recusado apesar")),
             sum(1 for v in out.values() if v == "continua pendente"))
    return out


async def tarefa_coleta(cfg: Cfg, inicio: datetime) -> None:
    from datetime import timedelta
    hoje = inicio.date()
    async with Trava("backoffice", espera_min=25):
        async with navegador_backoffice(cfg) as (ctx, page):
            arq = ultimo_export(40)
            if not arq:
                await ir_para_med(page, cfg)
                arq = await exportar_base_completa(page, inicio)
            await coletar_detalhes(page, cfg, arq, [hoje - timedelta(days=1), hoje])


async def tarefa_alerta(cfg: Cfg, inicio: datetime) -> None:
    arq = await garantir_export(cfg, 70, aceita_pendentes=True)
    async with Trava("mensagens", espera_min=25):
        async with navegador_mensagens(cfg) as ctx:
            await rotina_alerta(ctx, cfg, arq, forcar=True)


def _enviar_dash_teams(ctx, cfg: Cfg, arquivo: Path, msg: str):
    """Dash vai só para as pessoas do [dash] teams (vazio = destinatário do [teams]); nunca copia para o grupo."""
    async def _f():
        pessoas = cfg.dash_teams or [cfg.teams_email or cfg.teams_nome]
        for pss in [x for x in pessoas if x]:
            await teams_enviar(ctx, pss if "@" in pss else "", "" if "@" in pss else pss, arquivo, msg,
                               copiar_grupo=False)
    return _f()


async def tarefa_dash(cfg: Cfg, inicio: datetime) -> None:
    h, m = (int(x) for x in cfg.dash_hora_inicio.split(":"))
    marco = inicio.replace(hour=h, minute=m, second=0, microsecond=0)
    arq = await garantir_export(cfg, 40, marco if inicio >= marco else None)
    destino = gerar_dash(arq, cfg, inicio)
    log.info("Dash gerado: %s", destino)
    r = resumo_dia_anterior(arq, inicio.date())
    msg = mensagem_teams({**r, "ontem": datetime.combine(r["ontem"], datetime.min.time()),
                          "anteontem": datetime.combine(r["anteontem"], datetime.min.time())})
    log.info("Mensagem do Teams:\n%s", msg)
    async with Trava("mensagens", espera_min=25):
        async with navegador_mensagens(cfg) as ctx:
            await _enviar_dash_teams(ctx, cfg, destino, msg)


async def tarefa_relatorio(cfg: Cfg, inicio: datetime, tipo: str) -> None:
    from datetime import timedelta
    data_ref = inicio.date() - timedelta(days=1) if tipo == "d1" else inicio.date()
    async with Trava("backoffice", espera_min=30):
        async with navegador_backoffice(cfg) as (ctx, page):
            arq = ultimo_export(20)
            if not arq:
                await ir_para_med(page, cfg)
                arq = await exportar_base_completa(page, inicio)
            # só completa o que faltar por poucos minutos; o resto do trabalho fica com a tarefa de coleta.
            # Os totais do resumo vêm do CSV inteiro, então não dependem disso.
            await coletar_detalhes(page, cfg, arq, [data_ref], limite=400,
                                   tempo_max_min=cfg.rel_tempo_coleta_relatorio_min)
    async with Trava("mensagens", espera_min=25):
        async with navegador_mensagens(cfg) as ctx:
            await enviar_relatorio(ctx, cfg, arq, tipo, inicio)


async def executar_teste(cfg: Cfg, modo: str, inicio: datetime) -> None:
    from datetime import timedelta
    if modo == "contas":
        await teste_contas(cfg)
        return
    if modo == "dash":
        arq = await garantir_export(cfg, 40)
        destino = gerar_dash(arq, cfg, inicio)
        email = cfg.teams_email_teste or cfg.teams_email
        log.info("Dash de teste gerado: %s (vai só para %s)", destino, email)
        async with Trava("mensagens", espera_min=10):
            async with navegador_mensagens(cfg) as ctx:
                await teams_enviar(ctx, email if "@" in email else "", "" if "@" in email else email, destino,
                                   f"TESTE do dash - {datetime.now():%d/%m/%Y %H:%M}", copiar_grupo=False)
        return
    if modo in ("whatsapp", "teams"):
        async with Trava("mensagens", espera_min=10):
            async with navegador_mensagens(cfg) as ctx:
                if modo == "whatsapp":
                    grupos = [g for _, g, _ in carregar_grupos()]
                    alvo = cfg.whats_grupo or cfg.rel_grupo_whatsapp or (grupos[0] if grupos else "")
                    await whatsapp_enviar(ctx, alvo, [f"Teste da automação de MED - {datetime.now():%d/%m/%Y %H:%M}"])
                    return
                email = cfg.teams_email_teste or cfg.teams_email
                if not email:
                    raise RuntimeError("Preencha email_teste em [teams] no config.ini.")
                ultimo = sorted(PASTAS["estado"].glob("dash_*.json"))
                anexo = None
                if ultimo:
                    a = Path(json.loads(ultimo[-1].read_text(encoding="utf-8")).get("arquivo", ""))
                    anexo = a if a.exists() else None
                await teams_enviar(ctx, email, "", anexo, f"Teste da automação de MED - {datetime.now():%d/%m/%Y %H:%M}")
        return
    async with Trava("backoffice", espera_min=10):
        if modo == "outlook":
            from playwright.async_api import async_playwright
            async with async_playwright() as p:
                ctx = await abrir_navegador(p, cfg, perfil=PERFIL_NAVEGADOR)
                try:
                    owa = await ctx.new_page()
                    await abrir_pasta_codigo(owa, cfg)
                    item, txt = await topo_da_pasta(owa)
                    log.info("E-mail mais recente: %s", txt[:120])
                    log.info("Código lido: %s", await ler_codigo_do_item(owa, item))
                    log.info("Conta aberta no Outlook do robô: %s", await _conta_logada(owa))
                finally:
                    await _pausa_para_conferir("Outlook")
                    await ctx.close()
            return
        async with navegador_backoffice(cfg) as (ctx, page):
            if modo == "login":
                return
            if modo == "api":
                await descobrir_api(page, cfg, inicio)
                return
            n = int(modo.split(":")[1])
            await ir_para_med(page, cfg)
            arq_csv = await exportar_base_completa(page, inicio)
            ontem = inicio.date() - timedelta(days=1)
            meds = [m for m in meds_do_csv(arq_csv) if m["abertura"] == ontem][:n]
            await ir_para_med(page, cfg)
            js = (BASE_DIR / "med_detalhes.js").read_text(encoding="utf-8").strip().rstrip(";")
            ret = await page.evaluate(js, {"itens": [{"id": m["id"], "e2e": m["e2e"]} for m in meds]})
            saida = [{**r, "lido": parse_detalhes(r.get("texto", "")) if r.get("ok") else None}
                     for r in ret.get("resultados", [])]
            arq = PASTAS["logs"] / f"teste_detalhes_{inicio:%Y%m%d_%H%M}.json"
            arq.write_text(json.dumps(saida, ensure_ascii=False, indent=1), encoding="utf-8")
            for r in saida:
                log.info("%s -> %s %s", r["e2e"], "OK" if r["ok"] else r["erro"],
                         {k: r["lido"][k] for k in ("analyzer_data_hora", "requerido", "bloqueado", "origem_nome",
                                                    "destino_nome")} if r["lido"] else "")
            log.info("Texto completo salvo em %s (mande esse arquivo se algum campo vier vazio).", arq.name)


async def teste_contas(cfg: Cfg) -> None:
    """Mostra em qual conta cada parte do robô está: Backoffice (senha salva), Outlook e Teams (lidos da tela)."""
    from playwright.async_api import async_playwright
    try:
        import keyring
        em = keyring.get_password(SERVICO_CRED, "__email__")
    except Exception:
        em = None
    res = {"Backoffice (e-mail salvo na opção 1)": em or "(não configurado)"}
    async with Trava("backoffice", espera_min=10):
        async with async_playwright() as p:
            ctx = await abrir_navegador(p, cfg, perfil=PERFIL_NAVEGADOR)
            try:
                pg = ctx.pages[0] if ctx.pages else await ctx.new_page()
                await pg.goto(cfg.url_outlook, wait_until="domcontentloaded")
                await asyncio.sleep(8)
                if "login." in pg.url:
                    res["Outlook do robô"] = "NÃO LOGADO (rode a opção 2)"
                else:
                    res["Outlook do robô"] = await _conta_logada(pg)
                await pg.screenshot(path=str(PASTAS["screenshots"] / f"teste_conta_outlook_{datetime.now():%Y%m%d_%H%M}.png"))
            finally:
                await _pausa_para_conferir("Outlook")
                await ctx.close()
    preparar_perfil_mensagens()
    async with Trava("mensagens", espera_min=10):
        async with async_playwright() as p:
            ctx = await abrir_navegador(p, cfg, perfil=PERFIL_MENSAGENS)
            try:
                pg = ctx.pages[0] if ctx.pages else await ctx.new_page()
                await pg.goto("https://teams.microsoft.com/v2/", wait_until="domcontentloaded")
                await asyncio.sleep(15)
                if "login." in pg.url:
                    res["Teams do robô"] = "NÃO LOGADO (rode a opção 7)"
                else:
                    res["Teams do robô"] = await _conta_logada(pg)
                await pg.screenshot(path=str(PASTAS["screenshots"] / f"teste_conta_teams_{datetime.now():%Y%m%d_%H%M}.png"))
            finally:
                await _pausa_para_conferir("Teams")
                await ctx.close()
    print("\n===== Contas usadas pelo robô =====")
    for k, v in res.items():
        print(f"  {k}: {v}")
        log.info("Conta | %s: %s", k, v)
    print("Prints em screenshots\\teste_conta_*.png")


async def descobrir_api(page, cfg: Cfg, inicio: datetime) -> None:
    """Abre 2 MEDs pela tela e grava as chamadas de API que o site faz (endereços e respostas JSON).
    Serve para trocar a coleta pela leitura direta da API, muito mais rápida."""
    from datetime import timedelta
    capturas = []

    async def ao_responder(resp):
        try:
            if resp.request.resource_type not in ("xhr", "fetch"):
                return
            corpo = await resp.text()
            if len(corpo) > 300000:
                corpo = corpo[:300000]
            capturas.append({"metodo": resp.request.method, "url": resp.url, "status": resp.status,
                             "tipo": resp.headers.get("content-type", ""), "corpo": corpo})
        except Exception:
            pass
    page.on("response", lambda r: asyncio.ensure_future(ao_responder(r)))
    await ir_para_med(page, cfg)
    arq_csv = ultimo_export(60) or await exportar_base_completa(page, inicio)
    ontem = inicio.date() - timedelta(days=1)
    meds = [m for m in meds_do_csv(arq_csv) if m["abertura"] in (ontem, inicio.date())][:2]
    js = (BASE_DIR / "med_detalhes.js").read_text(encoding="utf-8").strip().rstrip(";")
    await page.evaluate(js, {"itens": [{"id": m["id"], "e2e": m["e2e"]} for m in meds]})
    await asyncio.sleep(3)
    # mascara CPF/CNPJ no arquivo para poder ser enviado com segurança
    mascarar = lambda t: re.sub(r"\b(\d{3})\.?\d{3}\.?\d{3}-?(\d{2})\b", r"\1.***.***-\2", t)
    for c in capturas:
        c["corpo"] = mascarar(c["corpo"])
    arq = PASTAS["logs"] / f"descoberta_api_{inicio:%Y%m%d_%H%M}.json"
    arq.write_text(json.dumps({"meds": [m["e2e"] for m in meds], "chamadas": capturas}, ensure_ascii=False, indent=1),
                   encoding="utf-8")
    log.info("%d chamada(s) de API gravadas em %s. Mande esse arquivo para eu montar a coleta direta.",
             len(capturas), arq.name)


# ---------- deslogar das ferramentas Microsoft (Outlook / Teams) ----------
ARQ_RELOGIN = PASTAS["estado"] / "relogin_microsoft.json"
DOMINIOS_MICROSOFT = ("microsoftonline.com", "microsoft.com", "microsoft365.com", "office.com", "office365.com",
                      "office.net", "live.com", "live.net", "outlook.com", "sharepoint.com", "skype.com", "msauth.net",
                      "msftauth.net", "msauthimages.net", "cloud.microsoft", "windows.net", "microsoftazuread-sso.com",
                      "onmicrosoft.com", "teams.cdn.office.net")
ORIGENS_MICROSOFT = ("https://login.microsoftonline.com", "https://login.microsoft.com", "https://login.live.com",
                     "https://outlook.office.com", "https://outlook.office365.com", "https://outlook.cloud.microsoft",
                     "https://outlook.live.com", "https://teams.microsoft.com", "https://teams.cloud.microsoft",
                     "https://teams.live.com", "https://www.office.com", "https://www.microsoft365.com",
                     "https://m365.cloud.microsoft", "https://account.microsoft.com", "https://myaccount.microsoft.com",
                     "https://mysignins.microsoft.com", "https://aadcdn.msauth.net", "https://autologon.microsoftazuread-sso.com")


def _eh_microsoft(dominio: str) -> bool:
    d = (dominio or "").lstrip(".").lower()
    return any(d == x or d.endswith("." + x) for x in DOMINIOS_MICROSOFT)


def relogin_pendente() -> list[str]:
    """Ferramentas Microsoft que ainda esperam o novo login (vazio = nada pendente)."""
    try:
        return list(json.loads(ARQ_RELOGIN.read_text(encoding="utf-8")).get("pendente", []))
    except Exception:
        return []


def concluir_relogin(ferramenta: str) -> None:
    pend = relogin_pendente()
    if ferramenta not in pend:
        return
    pend.remove(ferramenta)
    if pend:
        dados = json.loads(ARQ_RELOGIN.read_text(encoding="utf-8"))
        dados["pendente"] = pend
        ARQ_RELOGIN.write_text(json.dumps(dados, ensure_ascii=False), encoding="utf-8")
        print(f"Login do {ferramenta.capitalize()} registrado. Ainda falta: {', '.join(x.capitalize() for x in pend)}.")
    else:
        ARQ_RELOGIN.unlink(missing_ok=True)
        print("Logins Microsoft concluídos: a automação volta a rodar no próximo horário.")


async def _limpar_microsoft_perfil(cfg: Cfg, perfil: Path) -> tuple[int, int]:
    """Apaga, em um perfil do robô, só os cookies e dados guardados (tokens, cache) dos sites da Microsoft.
    WhatsApp, Backoffice e o resto do perfil ficam como estão. Devolve (cookies apagados, sites limpos)."""
    from playwright.async_api import async_playwright
    async with async_playwright() as p:
        ctx = await abrir_navegador(p, cfg, headless=True, perfil=perfil)
        try:
            page = ctx.pages[0] if ctx.pages else await ctx.new_page()
            todos = await ctx.cookies()
            ms = [c for c in todos if _eh_microsoft(c.get("domain", ""))]
            manter = [c for c in todos if not _eh_microsoft(c.get("domain", ""))]
            origens = set(ORIGENS_MICROSOFT) | {"https://" + c["domain"].lstrip(".") for c in ms if c.get("domain")}
            if cfg.url_outlook:
                origens.add("/".join(cfg.url_outlook.split("/")[:3]))
            limpos = 0
            try:
                cdp = await ctx.new_cdp_session(page)
                for o in sorted(origens):
                    try:
                        await cdp.send("Storage.clearDataForOrigin", {"origin": o, "storageTypes": "all"})
                        limpos += 1
                    except Exception:
                        pass
            except Exception as e:
                log.warning("Limpeza dos dados guardados pelo navegador não disponível (%s); só os cookies serão apagados.", e)
            # cookies: apaga tudo e devolve só os que não são da Microsoft (funciona em qualquer versão do Playwright)
            await ctx.clear_cookies()
            if manter:
                campos = ("name", "value", "domain", "path", "expires", "httpOnly", "secure", "sameSite")
                limpos_c = [{k: c[k] for k in campos if k in c and c[k] is not None} for c in manter]
                for c in limpos_c:
                    if c.get("expires", -1) in (-1, None):
                        c.pop("expires", None)
                try:
                    await ctx.add_cookies(limpos_c)
                except Exception:
                    for c in limpos_c:          # um cookie problemático não derruba os outros
                        try:
                            await ctx.add_cookies([c])
                        except Exception:
                            pass
            restantes = [c for c in await ctx.cookies() if _eh_microsoft(c.get("domain", ""))]
            if restantes:
                raise RuntimeError(f"{len(restantes)} cookie(s) da Microsoft não saíram do perfil {perfil.name}")
            return len(ms), limpos
        finally:
            await ctx.close()


async def deslogar_microsoft(cfg: Cfg) -> bool:
    """Opção 29: sai do Outlook e do Teams nos navegadores do robô e pausa a automação até o novo login."""
    perfis = [x for x in (PERFIL_NAVEGADOR, PERFIL_MENSAGENS,
                          PERFIL_NAVEGADOR.with_name(PERFIL_NAVEGADOR.name + "_chromium"),
                          PERFIL_MENSAGENS.with_name(PERFIL_MENSAGENS.name + "_chromium")) if x.exists()]
    if not perfis:
        print("Nenhum perfil de navegador do robô encontrado: não há login Microsoft para desfazer.")
        return False
    print("Esperando terminar o que estiver rodando no Backoffice e nas mensagens (até 15 min)...")
    async with Trava("backoffice", espera_min=15):
        async with Trava("mensagens", espera_min=15):
            # grava antes de limpar: se algo der errado no meio, nenhuma tarefa tenta usar uma sessão pela metade
            ARQ_RELOGIN.write_text(json.dumps({"pendente": ["outlook", "teams"], "desde": f"{datetime.now():%d/%m/%Y %H:%M}"},
                                              ensure_ascii=False), encoding="utf-8")
            ok = True
            for perfil in perfis:
                canal_orig = cfg.canal
                if perfil.name.endswith("_chromium"):
                    if (cfg.canal or "").lower() != "chromium":
                        cfg.canal = "chromium"
                    alvo = perfil.with_name(perfil.name[: -len("_chromium")])   # abrir_navegador acrescenta _chromium
                    # a sessão guardada é regravada ao fechar, já sem os cookies da Microsoft (WhatsApp continua)
                else:
                    if (cfg.canal or "").lower() == "chromium":
                        cfg.canal = "msedge"
                    alvo = perfil
                try:
                    n_c, n_s = await _limpar_microsoft_perfil(cfg, alvo)
                    print(f"  {perfil.name}: {n_c} cookie(s) da Microsoft apagados, {n_s} site(s) limpos.")
                    log.info("Deslogar Microsoft: %s | %d cookies | %d sites", perfil.name, n_c, n_s)
                except Exception as e:
                    ok = False
                    print(f"  {perfil.name}: ERRO - {e}")
                    log.error("Deslogar Microsoft: %s falhou: %s", perfil.name, e)
                finally:
                    cfg.canal = canal_orig
    return ok


async def login_manual(cfg: Cfg, url: str, instrucao: str, perfil: Path = PERFIL_NAVEGADOR) -> None:
    from playwright.async_api import async_playwright
    async with async_playwright() as p:
        ctx = await abrir_navegador(p, cfg, headless=False, perfil=perfil)
        page = ctx.pages[0] if ctx.pages else await ctx.new_page()
        await page.goto(url)
        print("\n" + instrucao)
        print("Quando terminar, volte aqui e aperte ENTER.")
        await asyncio.get_event_loop().run_in_executor(None, input)
        await ctx.close()



def gerar_mapa_envios(cfg: Cfg) -> Path:
    """MAPA_DE_ENVIOS.txt: o que vai para onde, por relatório e por cliente, com avisos de configuração."""
    j = lambda xs: " | ".join(x for x in (xs or []) if x) or "-"
    padrao_teams = cfg.teams_email or cfg.teams_nome
    copia = TEAMS_CFG.get("copiar") or set()
    copia_txt = lambda k: ("Sim -> " + cfg.teams_grupo) if (cfg.teams_grupo and isinstance(copia, set) and k in copia) else "Não"
    grp_rel = [cfg.rel_grupo_whatsapp] if cfg.rel_grupo_whatsapp else []
    rel_t = [cfg.rel_teams_email or cfg.teams_email or cfg.rel_teams_nome or cfg.teams_nome]
    linhas_r = [
        ("Recusa automática", "agendador (recusa)", "-", "-", "-"),
        ("Alerta de valor alto", "agendador (alerta)", f"grupo de cada cliente (clientes.csv); sem cadastro: {cfg.whats_grupo or 'fica pendente'}",
         "Teams de cada cliente (clientes.csv)", "Não"),
        ("Dash diário", f"1ª extração entre {cfg.dash_hora_inicio} e {cfg.dash_hora_limite}", "-", j(cfg.dash_teams or [padrao_teams]), "Não (nunca)"),
        ("Relatório D-1", (cfg.rel_horarios or ["08:00"])[0], j(cfg.rel_grupos_d1 or grp_rel) if cfg.rel_enviar_whatsapp else "desligado",
         j(cfg.rel_teams_d1 or rel_t) if cfg.rel_enviar_teams else "desligado", copia_txt("d1")),
        ("Relatório parcial", " / ".join((cfg.rel_horarios or [])[1:]) or "-", j(cfg.rel_grupos_parcial or grp_rel) if cfg.rel_enviar_whatsapp else "desligado",
         j(cfg.rel_teams_parcial or rel_t) if cfg.rel_enviar_teams else "desligado", copia_txt("parcial")),
        (f"Planilha acima de {br_valor(cfg.valor_alerta)}", "junto com D-1/parcial", "-",
         j(cfg.acima_teams or [padrao_teams]) if cfg.acima_ativo else "desligado", copia_txt("planilha_acima")),
        ("Resumo geral", "a cada 4h", j(cfg.resumo_grupos or grp_rel), j(cfg.resumo_teams or [padrao_teams]),
         copia_txt("resumo")),
        ("Resumo por cliente", "junto com o resumo geral", "grupos dos clientes com Recebe_resumo = Sim",
         "Teams dos clientes com Recebe_resumo = Sim", "Não"),
        ("MED consolidado", "6x por dia", ("grupos dos clientes" + (f" + todos os clientes em: {j(cfg.cons_grupos)}" if cfg.cons_grupos else ""))
         if cfg.cons_enviar_whatsapp else "desligado",
         (j(cfg.cons_teams or [padrao_teams]) + " + Teams dos clientes") if cfg.cons_enviar_teams else "desligado",
         copia_txt("consolidado")),
        ("Verificação da automação", "06h/12h/19h", j(cfg.verif_grupos), j(cfg.verif_teams or [cfg.teams_email_teste or cfg.teams_email]),
         copia_txt("verificacao")),
    ]
    L_ = [f"MAPA DE ENVIOS DA AUTOMAÇÃO DE MED - gerado em {datetime.now():%d/%m/%Y %H:%M}", "",
          "CONFIGURAÇÃO GERAL",
          f"  Recusa: {'SIMULAÇÃO (não recusa)' if cfg.dry_run else 'PRODUÇÃO'} | limite geral {br_valor(cfg.valor_maximo)} | "
          f"status {', '.join(cfg.status_validos)} | até {cfg.max_por_execucao} E2E e {cfg.tempo_maximo_min} min por execução",
          f"  Clientes na recusa: incluir {j(cfg.rec_clientes_incluir)} | excluir {j(cfg.rec_clientes_excluir)}",
          f"  Valor de alerta geral: {br_valor(cfg.valor_alerta)} | alerta só casos novos: {'sim' if cfg.whats_somente_novos else 'não (calibração)'}",
          f"  Cópia para o grupo do Teams: {cfg.teams_grupo or '-'} | relatórios copiados: {', '.join(sorted(copia)) if isinstance(copia, set) and copia else 'nenhum'}",
          f"  Limpeza: mantém {cfg.limpeza_dias} dias (até {cfg.limpeza_dias_minimo} se passar de {cfg.limpeza_limite_mb} MB)",
          "", "RELATÓRIOS INTERNOS", ""]
    cab = ("Relatório", "Quando", "WhatsApp", "Teams", "Cópia grupo Teams")
    larg = [min(90, max(len(str(r[k])) for r in [cab] + linhas_r)) for k in range(5)]
    L_.append(" | ".join(c.ljust(w) for c, w in zip(cab, larg)))
    L_.append("-+-".join("-" * w for w in larg))
    for r in linhas_r:
        L_.append(" | ".join(str(c)[:w].ljust(w) for c, w in zip(r, larg)))
    cads = carregar_clientes()
    L_ += ["", f"CLIENTES ({ARQ_CLIENTES.name if ARQ_CLIENTES.exists() else ARQ_GRUPOS.name}: {len(cads)} cadastrados)", ""]
    cab2 = ("Cliente", "Recusa", "Limite recusa", "Valor alerta", "WhatsApp", "Teams", "Alerta", "Consol", "Resumo", "Envios")
    sn = lambda b: "Sim" if b else "Não"
    rows2 = []
    for c in cads:
        incl_excl = cliente_escolhido(c.nome, cfg.rec_clientes_incluir or [], cfg.rec_clientes_excluir or [])
        rec = "Sim" if (c.recusa and incl_excl) else ("Não" if not c.recusa else "Filtro")
        row = (c.nome, rec, br_valor(c.limite) if c.limite is not None else f"geral",
               br_valor(c.valor_alerta) if c.valor_alerta is not None else "geral", j(c.grupos), j(c.teams),
               sn(c.alerta), sn(c.consolidado), sn(c.resumo), sn(c.envios))
        rows2.append(row)
    larg2 = [min(70, max(len(str(r[k])) for r in [cab2] + rows2)) for k in range(len(cab2))]
    L_.append(" | ".join(c.ljust(w) for c, w in zip(cab2, larg2)))
    L_.append("-+-".join("-" * w for w in larg2))
    for row in rows2:
        L_.append(" | ".join(str(x)[:w].ljust(w) for x, w in zip(row, larg2)))
    L_.append("Recusa: Sim = recusa automática | Não = desligada no clientes.csv | Filtro = excluído pelo config.ini")
    # avisos
    avisos = list(AVISOS_CADASTRO)
    arq = ultimo_export(None)
    if arq:
        try:
            df = ler_df_csv(arq)
            c_cli = achar_coluna(list(df.columns), "Cliente")
            if c_cli:
                sem = sorted({str(x).strip() for x in df[c_cli] if str(x).strip() not in ("", "-", "'-")
                              and cadastro_do_cliente(x, cads) is None})
                if sem:
                    avisos.append(f"{len(sem)} cliente(s) do último export sem cadastro (rode a opção 15): {', '.join(sem[:10])}")
        except Exception:
            pass
    for c in cads:
        if c.envios and not c.grupos and not c.teams:
            avisos.append(f"{c.nome}: sem grupo de WhatsApp nem Teams (alerta e consolidado ficam sem destino)")
    if isinstance(copia, set) and copia and not cfg.teams_grupo:
        avisos.append("copiar_tudo_para_grupo está ligado, mas grupo_teams está vazio")
    if not padrao_teams:
        avisos.append("[teams] destinatario_email vazio: relatórios sem destinatário no Teams")
    L_ += ["", "AVISOS"] + ([f"  - {a}" for a in avisos] or ["  nenhum"])
    # agenda do Windows
    if os.name == "nt":
        try:
            import subprocess
            out = subprocess.run(["schtasks", "/Query", "/FO", "CSV", "/V"], capture_output=True, text=True,
                                 encoding="cp850", errors="replace", timeout=60).stdout
            rd = list(csv.reader(io.StringIO(out)))
            if rd:
                cab_ = rd[0]
                i_n = 1
                i_p = next((k for k, c in enumerate(cab_) if "xima" in c or "Next" in c), 2)
                i_s = next((k for k, c in enumerate(cab_) if c.strip().lower() in ("status", "estado")), 3)
                ag = sorted({(r[i_n].strip("\\"), r[i_p], r[i_s]) for r in rd[1:] if len(r) > max(i_n, i_p, i_s)
                             and "Empresa_MED" in r[i_n]})
                L_ += ["", "AGENDADOR DO WINDOWS (tarefas Empresa_MED)"] + [f"  {n} | próxima: {p_} | {st}" for n, p_, st in ag]
        except Exception as e:
            L_ += ["", f"AGENDADOR: não consegui ler ({e})"]
    arq_m = BASE_DIR / "MAPA_DE_ENVIOS.txt"
    arq_m.write_text("\n".join(L_), encoding="utf-8")
    print("\n".join(L_))
    print(f"\nSalvo em {arq_m}")
    return arq_m


# ============================== registro das execuções, verificação e limpeza ==============================
ARQ_EXECUCOES = PASTAS["estado"] / "execucoes.jsonl"
ARQ_LIMPEZA_ULT = PASTAS["estado"] / "limpeza_ultima.txt"
METRICAS: dict = {}


def registrar_execucao(nome: str, inicio: datetime, status: str, erro: str = "") -> None:
    reg = {"tarefa": nome, "inicio": f"{inicio:%Y-%m-%d %H:%M:%S}", "fim": f"{datetime.now():%Y-%m-%d %H:%M:%S}",
           "duracao_s": int((datetime.now() - inicio).total_seconds()), "status": status, "erro": erro[:500],
           "metricas": {k: v for k, v in METRICAS.items() if isinstance(v, (int, float, str, dict, list))}}
    try:
        with ARQ_EXECUCOES.open("a", encoding="utf-8") as f:
            f.write(json.dumps(reg, ensure_ascii=False) + "\n")
    except Exception as e:
        log.warning("Não consegui registrar a execução: %s", e)


def ler_execucoes(horas: float = 48) -> list[dict]:
    if not ARQ_EXECUCOES.exists():
        return []
    corte = datetime.now().timestamp() - horas * 3600
    out = []
    for linha in ARQ_EXECUCOES.read_text(encoding="utf-8", errors="ignore").splitlines():
        try:
            r = json.loads(linha)
            if datetime.strptime(r["inicio"], "%Y-%m-%d %H:%M:%S").timestamp() >= corte:
                out.append(r)
        except Exception:
            continue
    return out


def _arquivos_limpaveis(cfg: Cfg) -> list[Path]:
    """Só arquivos que a própria automação cria (nunca config, cadastro, perfis do navegador ou estado principal)."""
    pads = {
        PASTAS["downloads"]: ["med_export_*.csv", "med_export_*.part", "med_conferencia_*.csv", "med_conferencia_*.part",
                              "med_tratado_*.xlsx", "notificacoes-infracao-*.csv",
                              "med_pendentes_*.csv", "med_pendentes_*.part", "excel_nao_convertido_*.xlsx",
                              "*_excel_tmp.xlsx", "*.tmp"],
        PASTAS["logs"]: ["*.log", "*.txt"],
        PASTAS["screenshots"]: ["*.png", "*.html", "*.json"],
        PASTAS["scripts_gerados"]: ["*.js"],
        PASTAS["verificacao"]: ["*.txt"],
        PASTAS["estado"]: ["vistos_relatorio_*.json", "vistos_resumo_*.json", "dash_*.json", "descoberta_api_*.json",
                            "trava_*.velha"],
        BASE_DIR: ["clientes_backup_*.csv"],
        PASTAS["backups"]: ["clientes_backup_*.csv"],
    }
    for pasta, nomes in ((cfg.rel_pasta_saida, ["Relatorio_MEDs_*.xlsx", "MEDs_acima_*.xlsx", "MED_consolidado_*.xlsx"]),
                         (cfg.cons_pasta_saida, ["MED_consolidado_*.xlsx"]),
                         (cfg.dash_pasta_saida, ["Dash_MEDs_*.xlsx"])):
        if pasta:
            pads.setdefault(Path(pasta), []).extend(nomes)
    out, vistos = [], set()
    # cópias de base que a própria automação colocou na pasta de bases (nunca as bases baixadas por você)
    reg = PASTAS["estado"] / "bases_copiadas.txt"
    if reg.exists():
        for linha in reg.read_text(encoding="utf-8", errors="ignore").splitlines():
            a = Path(linha.strip())
            if linha.strip() and a.is_file() and a not in vistos:
                vistos.add(a)
                out.append(a)
    for pasta, nomes in pads.items():
        if not pasta.exists():
            continue
        for padrao in nomes:
            for a in pasta.glob(padrao):
                if a.is_file() and a not in vistos:
                    vistos.add(a)
                    out.append(a)
    return out


def _aparar_arquivos_crescentes() -> None:
    """Arquivos de controle que só crescem: guarda só o período útil (auditoria e conferência NÃO são apagadas)."""
    def aparar_csv(arq: Path, col_data: int, fmt: str, dias: int):
        if not arq.exists():
            return
        linhas_ = arq.read_text(encoding="utf-8", errors="ignore").splitlines()
        if len(linhas_) < 2:
            return
        corte = datetime.now().timestamp() - dias * 86400
        manter = [linhas_[0]]
        for l in linhas_[1:]:
            try:
                d = datetime.strptime(l.split(";")[col_data].strip()[:16], fmt)
                if d.timestamp() < corte:
                    continue
            except (ValueError, IndexError):
                pass
            manter.append(l)
        if len(manter) < len(linhas_):
            arq.write_text("\n".join(manter) + "\n", encoding="utf-8")
    try:
        aparar_csv(ARQ_HISTORICO, 1, "%d/%m/%Y %H:%M", 60)
        aparar_csv(ARQ_ALERTA_ENVIADOS, 3, "%d/%m/%Y %H:%M", 30)
        if ARQ_EXECUCOES.exists():
            corte = datetime.now().timestamp() - 60 * 86400
            ls = ARQ_EXECUCOES.read_text(encoding="utf-8", errors="ignore").splitlines()
            manter = []
            for l in ls:
                try:
                    if datetime.strptime(json.loads(l)["inicio"], "%Y-%m-%d %H:%M:%S").timestamp() >= corte:
                        manter.append(l)
                except Exception:
                    pass
            if len(manter) < len(ls):
                ARQ_EXECUCOES.write_text("\n".join(manter) + "\n", encoding="utf-8")
        reg = PASTAS["estado"] / "bases_copiadas.txt"
        if reg.exists():
            vivas = [l for l in reg.read_text(encoding="utf-8", errors="ignore").splitlines() if l.strip() and Path(l.strip()).exists()]
            reg.write_text("\n".join(vivas) + ("\n" if vivas else ""), encoding="utf-8")
    except Exception as e:
        log.warning("Não consegui aparar os arquivos de controle: %s", e)


def podar_prints(manter: int = 30) -> None:
    """Prints de erro: fica só com os mais recentes (o último é o que serve para abrir chamado)."""
    try:
        prints = sorted(PASTAS["screenshots"].glob("*.png"), key=lambda a: a.stat().st_mtime, reverse=True)
        for a in prints[manter:]:
            a.unlink(missing_ok=True)
    except Exception:
        pass


def limpar_arquivos(cfg: Cfg, forcar: bool = False) -> dict:
    """Apaga arquivos da automação com mais de N dias (padrão 30). Se o total passar de limite_mb, reduz até dias_minimo."""
    if not forcar and ARQ_LIMPEZA_ULT.exists():
        try:
            ult = datetime.strptime(ARQ_LIMPEZA_ULT.read_text(encoding="utf-8").strip(), "%Y-%m-%d %H:%M")
            if (datetime.now() - ult).total_seconds() < 20 * 3600:
                return {}
        except ValueError:
            pass
    arqs = _arquivos_limpaveis(cfg)
    agora = time.time()
    hoje_txt = f"{datetime.now():%Y%m%d}"
    info = []
    for a in arqs:
        try:
            st = a.stat()
            info.append((a, st.st_size, (agora - st.st_mtime) / 86400))
        except OSError:
            pass
    total_mb = sum(x[1] for x in info) / 1048576
    dias = cfg.limpeza_dias
    if total_mb > cfg.limpeza_limite_mb:
        for d in range(cfg.limpeza_dias, cfg.limpeza_dias_minimo - 1, -1):
            dias = d
            if sum(sz for _, sz, idade in info if idade <= d) / 1048576 <= cfg.limpeza_limite_mb * 0.8:
                break
        log.warning("Limpeza: arquivos da automação somam %.0f MB (limite %d MB); mantendo só %d dia(s).",
                    total_mb, cfg.limpeza_limite_mb, dias)
    apagados, liberado = 0, 0
    for a, sz, idade in info:
        if idade <= dias or hoje_txt in a.name:
            continue
        try:
            a.unlink()
            apagados += 1
            liberado += sz
        except OSError:
            pass
    _aparar_arquivos_crescentes()
    podar_prints()
    ARQ_LIMPEZA_ULT.write_text(f"{datetime.now():%Y-%m-%d %H:%M}", encoding="utf-8")
    res = {"apagados": apagados, "liberado_mb": round(liberado / 1048576, 1), "total_mb": round(total_mb, 1),
           "dias_mantidos": dias}
    log.info("Limpeza: %d arquivo(s) apagados (%.1f MB) | arquivos da automação: %.0f MB | mantendo %d dias.",
             apagados, liberado / 1048576, total_mb - liberado / 1048576, dias)
    return res


def _texto_verificacao(cfg: Cfg, agora: datetime) -> tuple[list[str], int]:
    """Monta o relatório de saúde. Devolve (linhas, nº de pontos de atenção)."""
    regs = ler_execucoes(48)
    atencao: list[str] = []
    linhas_t: list[str] = []
    regs = [r for r in regs if isinstance(r, dict) and r.get("tarefa") and r.get("status") and r.get("inicio")]
    if cfg.dry_run:
        atencao.append("dry_run = true no config.ini: a recusa está em SIMULAÇÃO e não recusa nada")
    try:
        lim_ = (agora - timedelta(hours=24)).strftime("%Y-%m-%d %H:%M:%S")
        inc = [json.loads(l) for l in ARQ_INCLUIDOS_AUTO.read_text(encoding="utf-8").splitlines() if l.strip()]
        inc = [x for x in inc if x.get("quando", "") >= lim_]
        if inc:
            atencao.append(f"{len(inc)} cliente(s) novo(s) incluído(s) sozinho(s) no clientes.csv nas últimas 24h "
                           f"(grupo/Teams padrão; confira se é o destino certo): " +
                           "; ".join(x["cliente"] for x in inc[-10:]))
    except Exception:
        pass
    try:
        lim = (agora - timedelta(hours=24)).strftime("%Y-%m-%d %H:%M:%S")
        fc = [json.loads(l) for l in ARQ_FALHAS_COPIA.read_text(encoding="utf-8").splitlines() if l.strip()]
        fc = [x for x in fc if x.get("quando", "") >= lim]
        if fc:
            atencao.append(f"{len(fc)} cópia(s) para o grupo do Teams '{fc[-1]['grupo']}' falharam nas últimas 24h "
                           "(o envio principal foi feito). Veja screenshots\\teams_nao_achou_*")
    except Exception:
        pass
    susp = login_suspenso()
    if susp:
        atencao.insert(0, f"LOGIN DO BACKOFFICE SUSPENSO desde {susp.get('desde')}: {susp.get('motivo')}. "
                          "Recusa e exports parados. Atualize a senha (configurar > 1) ou libere (configurar > 27)")
    afetadas_export: list[str] = []
    for tarefa, max_h in (cfg.verif_intervalos or {}).items():
        rs = [r for r in regs if r["tarefa"] == tarefa]
        ult = rs[-1] if rs else None
        rodou = [r for r in rs if r["status"] in ("ok", "erro")]      # "ocupado" não conta como execução
        ult_ok = next((r for r in reversed(rs) if r["status"] == "ok"), None)
        rs24 = [r for r in rs if datetime.strptime(r["inicio"], "%Y-%m-%d %H:%M:%S").timestamp()
                >= agora.timestamp() - 86400]
        erros = [r for r in rs24 if r["status"] == "erro"]
        if not ult:
            linhas_t.append(f"• {tarefa}: sem execução nas últimas 48h")
            atencao.append(f"{tarefa} não rodou nas últimas 48h")
            continue
        quando = datetime.strptime(ult["inicio"], "%Y-%m-%d %H:%M:%S")
        base_gap = rodou[-1] if rodou else None
        horas = ((agora - datetime.strptime(base_gap["inicio"], "%Y-%m-%d %H:%M:%S")).total_seconds() / 3600
                 if base_gap else 999)
        situ = {"ok": "ok", "erro": "ERRO", "ocupado": "não rodou (ocupado)", "parar": "cancelada (PARAR.txt)", "pausado": "PAUSADA (falta novo login Microsoft: opções 2 e 7)"}.get(
            ult["status"], ult["status"])
        extra = ""
        m = ult.get("metricas") or {}
        if tarefa == "recusa" and m:
            extra = f" | recusados {m.get('recusados', 0)} de {m.get('a_recusar', 0)}"
            if m.get("conferencia_pendente"):
                extra += f" | {m['conferencia_pendente']} não confirmados no Backoffice"
        if ult_ok and ult_ok is not ult:
            extra += f" | última OK: {datetime.strptime(ult_ok['inicio'], '%Y-%m-%d %H:%M:%S'):%d/%m %H:%M}"
        linhas_t.append(f"• {tarefa}: última {quando:%d/%m %H:%M} ({situ}){extra} | 24h: {len(rs24)} execuções, "
                        f"{len(erros)} com erro")
        if tarefa == "recusa" and m.get("a_recusar", 0) >= cfg.max_por_execucao:
            atencao.append(f"recusa: a fila chegou ao limite de {cfg.max_por_execucao} E2E por execução "
                           "(sobrou para a próxima; avalie aumentar max_por_execucao)")
        erro_export = ult["status"] == "erro" and re.search(r"Export do Backoffice falhou|export de '.+' falhou|"
                                                             r"base montada por status recusada", ult.get("erro", ""))
        if erro_export:
            afetadas_export.append(tarefa)
        elif ult["status"] == "erro":
            sem_ok = ""
            if ult_ok:
                h_ok = (agora - datetime.strptime(ult_ok["inicio"], "%Y-%m-%d %H:%M:%S")).total_seconds() / 3600
                sem_ok = f" (sem sucesso há {h_ok:.0f}h)" if h_ok >= 1 else ""
            atencao.append(f"{tarefa}: última execução com erro{sem_ok}: {ult.get('erro', '')[:150]}")
        elif horas > max_h:
            atencao.append(f"{tarefa} não roda há {horas:.0f}h (esperado até {max_h:.0f}h)" if horas < 999
                           else f"{tarefa}: só tentativas sem rodar (ocupado) nas últimas 48h")
        elif len(erros) >= 2:
            atencao.append(f"{tarefa}: {len(erros)} execuções com erro nas últimas 24h")
        if tarefa == "recusa" and m.get("conferencia_pendente"):
            atencao.append(f"recusa: {m['conferencia_pendente']} E2E marcados como recusados continuam pendentes")

    if afetadas_export or contingencia_desde():
        desde_ = contingencia_desde()
        atencao.insert(0, "EXPORT COMPLETO DO BACKOFFICE COM ERRO" + (f" desde {desde_}" if desde_ else "") +
                       " (Internal Error no CSV e no Excel). Contingência: export por status."
                       + (f" Afetou a última execução de: {', '.join(afetadas_export)}" if afetadas_export else
                          " Todas as tarefas rodaram pela contingência."))

    # fila atual
    fila_txt = []
    arq = ultimo_export(24 * 60) or ultimo_pendentes(24 * 60)
    if arq and arq.name.startswith("med_pendentes"):
        fila_txt.append("• (fila lida do export por status: só Recebida e Em análise)")
    if arq:
        try:
            df = ler_df_csv(arq)
            cols = list(df.columns)
            c_st, c_req = achar_coluna(cols, "Status", "Estado"), achar_coluna(cols, "Requerido")
            c_cli, c_ab = achar_coluna(cols, "Cliente"), achar_coluna(cols, "Abertura")
            norm_st = lambda x: normalizar(corrigir_mojibake(str(x)).replace("_", " "))
            validos = {norm_st(x) for x in cfg.status_validos}
            pend = df[df[c_st].map(norm_st).isin(validos)]
            cads = carregar_clientes()
            dentro = 0
            mais_antigo = None
            for _, r in pend.iterrows():
                cad = cadastro_do_cliente(r[c_cli], cads) if c_cli else None
                lim = cad.limite if (cad and cad.limite is not None) else cfg.valor_maximo
                recusa_ok = (cad is None or cad.recusa) and cliente_escolhido(
                    r[c_cli] if c_cli else "", cfg.rec_clientes_incluir or [], cfg.rec_clientes_excluir or [])
                v = valor_br(r[c_req]) or Decimal(0)
                if recusa_ok and v <= lim:
                    dentro += 1
                    try:
                        d = datetime.strptime(str(r[c_ab]).strip(), "%d/%m/%Y")
                        mais_antigo = d if mais_antigo is None or d < mais_antigo else mais_antigo
                    except ValueError:
                        pass
            idade = os.path.getmtime(arq)
            fila_txt.append(f"• Pendentes no Backoffice (export de {datetime.fromtimestamp(idade):%d/%m %H:%M}): "
                            f"{br_int(len(pend))}")
            fila_txt.append(f"• Pendentes que a recusa automática deveria tratar: {br_int(dentro)}"
                            + (f" (mais antigo aberto em {mais_antigo:%d/%m})" if mais_antigo else ""))
            fila_txt.append(f"• Pendentes para análise manual (acima do limite ou cliente fora da recusa): "
                            f"{br_int(len(pend) - dentro)}")
            if mais_antigo and (agora - mais_antigo).total_seconds() / 3600 > cfg.verif_horas_fila + 24:
                atencao.append(f"há MEDs dentro do limite da recusa abertos desde {mais_antigo:%d/%m} ainda pendentes")
            if c_cli:
                sem_cad = sorted({str(c).strip() for c in pend[c_cli] if str(c).strip() not in ("", "-", "'-")
                                  and cadastro_do_cliente(c, cads) is None})
                if sem_cad:
                    atencao.append(f"{len(sem_cad)} cliente(s) com MED pendente sem cadastro no clientes.csv: "
                                   f"{', '.join(sem_cad[:5])}{'...' if len(sem_cad) > 5 else ''}")
        except Exception as e:
            fila_txt.append(f"• Não consegui ler o último export: {e}")
    else:
        atencao.append("nenhum export do Backoffice nas últimas 24h")

    # E2E que falham várias vezes
    travados = []
    try:
        tent = json.loads(ARQ_TENTATIVAS.read_text(encoding="utf-8")) if ARQ_TENTATIVAS.exists() else {}
        def _recente(v):
            try:
                return (agora - datetime.strptime(v.get("ultima", "")[:16], "%d/%m/%Y %H:%M")).total_seconds() < 48 * 3600
            except ValueError:
                return True
        travados = sorted(((k, v) for k, v in tent.items() if v.get("falhas", 0) >= 3
                           and str(v.get("ultimo", "")).upper() != "SEM_PENDENTE" and _recente(v)),
                          key=lambda x: -x[1]["falhas"])
    except Exception:
        pass
    if travados:
        atencao.append(f"{len(travados)} E2E falharam 3 vezes ou mais na recusa (tratar na mão)")

    # espaço
    try:
        total = sum(a.stat().st_size for a in _arquivos_limpaveis(cfg)) / 1048576
        esp = f"• Arquivos da automação: {total:.0f} MB (limite {cfg.limpeza_limite_mb} MB)"
        if total > cfg.limpeza_limite_mb:
            atencao.append(f"arquivos da automação em {total:.0f} MB, acima do limite")
    except Exception:
        esp = ""

    try:
        ap_ = json.loads(SEG.arq_ass.read_text(encoding="utf-8"))
        seg_txt = f"• Segurança: máquina autorizada | arquivos conferidos | última aprovação {ap_.get('assinado_em', '?')}"
    except Exception:
        seg_txt = "• Segurança: não consegui ler a assinatura"
    cab = "VERIFICAÇÃO DA AUTOMAÇÃO DE MED"
    status = "TUDO CERTO" if not atencao else f"{len(atencao)} PONTO(S) DE ATENÇÃO"
    modo_ = (f"CONTINGÊNCIA (export por status desde {contingencia_desde()})" if contingencia_desde()
             else "normal (export completo)")
    L_ = [f"*{cab}* - {agora:%d/%m/%Y %H:%M}", f"*Situação:* {status}", f"*Export do Backoffice:* {modo_}", ""]
    if atencao:
        L_ += ["*Atenção*"] + [f"{i}) {a}" for i, a in enumerate(atencao, 1)] + [""]
    L_ += ["*Execuções*"] + linhas_t + ["", "*Fila*"] + fila_txt
    if travados:
        L_ += ["", "*E2E com falhas repetidas na recusa*"]
        L_ += [f"• {k}: {v['falhas']}x, último resultado {v.get('ultimo', '')} em {v.get('ultima', '')}"
               for k, v in travados[:15]]
    if esp:
        L_ += ["", esp]
    L_.append(seg_txt)
    return L_, len(atencao)


async def tarefa_verificacao(cfg: Cfg, inicio: datetime) -> None:
    limpar_arquivos(cfg, forcar=False)
    L_, n_at = _texto_verificacao(cfg, inicio)
    txt = "\n".join(L_)
    arq = PASTAS["verificacao"] / f"verificacao_{inicio:%Y%m%d_%H%M}.txt"
    arq.write_text(txt.replace("*", ""), encoding="utf-8")
    print("\n" + txt.replace("*", "") + "\n")
    log.info("Verificação: %s pontos de atenção | %s", n_at, arq)
    METRICAS.update(pontos_atencao=n_at)
    if SEM_ENVIO_CLI:
        return
    pessoas = cfg.verif_teams or [cfg.teams_email_teste or cfg.teams_email]
    grupos = cfg.verif_grupos or []
    if not (pessoas or grupos):
        return
    falhas = []
    async with Trava("mensagens", espera_min=25):
        async with navegador_mensagens(cfg) as ctx:
            if grupos:
                res = await whatsapp_enviar_varios(ctx, {g: [txt] for g in grupos})
                falhas += [f"WhatsApp '{g}'" for g, ok in res.items() if not ok]
            for pss in [x for x in pessoas if x]:
                try:
                    await teams_enviar(ctx, pss if "@" in pss else "", "" if "@" in pss else pss, None,
                                       txt.replace("*", ""), relatorio="verificacao")
                except Exception as e:
                    falhas.append(f"Teams {pss}: {e}")
    if falhas:
        raise RuntimeError("Verificação gerada, mas houve falha no envio: " + " | ".join(falhas))


TAREFAS = {"recusa": tarefa_recusa, "coleta": tarefa_coleta, "alerta": tarefa_alerta, "dash": tarefa_dash,
           "relatorio-d1": lambda c, i: tarefa_relatorio(c, i, "d1"),
           "relatorio-parcial": lambda c, i: tarefa_relatorio(c, i, "parcial"),
           "resumo": lambda c, i: tarefa_resumo(c, i),
           "consolidado": lambda c, i: tarefa_consolidado(c, i, PERIODO_CLI),
           "verificacao": tarefa_verificacao,
           "limpeza": lambda c, i: _tarefa_limpeza(c)}
PERIODO_CLI: str | None = None
SEM_ENVIO_CLI: bool = False


async def _tarefa_limpeza(cfg: Cfg) -> None:
    METRICAS.update(limpar_arquivos(cfg, forcar=True))
CLIENTES_CLI: list | None = None


ARQ_AVISO_LOGIN = BASE_DIR / "estado" / "aviso_login_suspenso.txt"


async def _avisar_login_suspenso(cfg: Cfg) -> None:
    """Login suspenso para tudo (recusa, exports, relatórios): avisa NA HORA pela verificação (Teams/WhatsApp),
    no máximo a cada 3 horas, em vez de esperar o próximo horário da verificação."""
    try:
        if ARQ_AVISO_LOGIN.exists() and time.time() - ARQ_AVISO_LOGIN.stat().st_mtime < 3 * 3600:
            return
        ARQ_AVISO_LOGIN.write_text(datetime.now().isoformat(), encoding="utf-8")
        log.warning("Avisando agora que o login automático está suspenso (verificação).")
        await TAREFAS["verificacao"](cfg, datetime.now())
    except Exception as e:
        log.warning("Não consegui avisar a suspensão do login: %s", e)


# ---------- monitor (a cada 5 min): avisa no WhatsApp quando cai, tenta reiniciar, avisa quando volta ----------
ARQ_MONITOR = PASTAS["estado"] / "monitor.json"
TAREFAS_MONITORADAS = ("recusa", "alerta", "coleta", "consolidado", "resumo", "dash", "relatorio-d1",
                       "relatorio-parcial")
TAREFAS_REINICIAVEIS = ("recusa", "alerta", "coleta")     # relatórios não: sairiam fora de hora
SEG_BLOQUEADO = False


def _cfg_monitor() -> dict:
    try:
        cp = ler_config_ini()
    except Exception:
        cp = None
    def g(k, d):
        try:
            return cp.get("monitor", k, fallback=d).strip() if cp is not None else d
        except Exception:
            return d
    return {"ligado": g("ligado", "true").lower() not in ("false", "0", "nao", "não", "n"),
            "whatsapp": g("whatsapp", "Meu Contato"),
            "aviso_min": max(15, int(float(g("avisar_parada_a_cada_min", "60") or 60))),
            "reiniciar_min": max(5, int(float(g("reiniciar_a_cada_min", "5") or 5))),
            "ok_horas": max(1.0, float(g("tudo_ok_a_cada_horas", "4") or 4)),
            "recusa_max_h": float(g("recusa_sem_sucesso_max_horas", "2.25") or 2.25)}


def avaliar_saude(agora: datetime, mc: dict) -> tuple[list[str], bool]:
    """Devolve (problemas, pode_reiniciar). Lista vazia = tudo funcionando."""
    prob, reinicia = [], True
    if SEG_BLOQUEADO or SEG.verificar():
        prob.append("trava de segurança bloqueou a automação (arquivo alterado sem aprovação: rode a opção 31 "
                    "se foi você)")
        reinicia = False
    if ARQ_PARAR.exists():
        prob.append("PARAR.txt na pasta: automação parada de propósito")
        reinicia = False
    susp = login_suspenso()
    if susp:
        prob.append(f"login do Backoffice suspenso desde {susp.get('desde')} ({susp.get('motivo')}). "
                    "Atualize a senha (opção 1) ou libere (opção 27)")
        reinicia = False
    pend = relogin_pendente()
    if pend:
        prob.append("aguardando novo login Microsoft: " + ", ".join(pend) + " (opções 2 e 7)")
        reinicia = False
    regs = [r for r in ler_execucoes(30) if isinstance(r, dict) and r.get("status") in ("ok", "erro")]
    for t in TAREFAS_MONITORADAS:
        rs = [r for r in regs if r.get("tarefa") == t]
        if len(rs) >= 2 and rs[-1]["status"] == "erro" and rs[-2]["status"] == "erro":
            prob.append(f"{t}: falhou {_seguidas(rs)}x seguidas - {rs[-1].get('erro', '')[:160]}")
    rec = [r for r in regs if r.get("tarefa") == "recusa"]
    ok_rec = [r for r in rec if r["status"] == "ok"]
    if ok_rec:
        h = (agora - datetime.strptime(ok_rec[-1]["inicio"], "%Y-%m-%d %H:%M:%S")).total_seconds() / 3600
        if h > mc["recusa_max_h"] and not any(x.startswith("recusa:") for x in prob):
            prob.append(f"recusa sem execução com sucesso há {h:.1f}h")
    elif not rec:
        prob.append("recusa não rodou nas últimas 30h (agendador parado ou computador desligado?)")
    return prob, reinicia


def _seguidas(rs: list) -> int:
    n = 0
    for r in reversed(rs):
        if r["status"] != "erro":
            break
        n += 1
    return n


def _resumo_ok(agora: datetime) -> str:
    regs = [r for r in ler_execucoes(24) if isinstance(r, dict)]
    rec = [r for r in regs if r.get("tarefa") == "recusa" and r.get("status") == "ok"]
    recusados = sum(int((r.get("metricas") or {}).get("recusados", 0) or 0) for r in rec)
    ult = rec[-1]["inicio"][11:16] if rec else "-"
    erros = sorted({r["tarefa"] for r in regs if r.get("status") == "erro"})
    modo = (f"CONTINGÊNCIA (export por status desde {contingencia_desde()})" if contingencia_desde()
            else "normal")
    L = [f"*Automação MED OK* - {agora:%d/%m %H:%M}",
         f"Recusa: última com sucesso às {ult} | {recusados} MED(s) recusados nas últimas 24h",
         f"Export do Backoffice: {modo}"]
    if erros:
        L.append("Tiveram algum erro nas últimas 24h (já recuperado): " + ", ".join(erros))
    return "\n".join(L)


async def _whats_monitor(cfg: Cfg, destino: str, texto: str) -> bool:
    try:
        async with Trava("mensagens", espera_min=8):
            async with navegador_mensagens(cfg) as ctx:
                await whatsapp_enviar(ctx, destino, [texto])
        log.info("Monitor: mensagem enviada para '%s'.", destino)
        return True
    except Exception as e:
        log.warning("Monitor: não consegui mandar no WhatsApp '%s': %s", destino, str(e)[:200])
        return False


def _matar_navegadores_orfaos() -> int:
    """Fecha navegadores do robô que ficaram abertos depois de uma queda (só os que usam as pastas de perfil
    da automação; o navegador do usuário não é tocado). Só no Windows."""
    if os.name != "nt":
        return 0
    perfis = [str(PERFIL_NAVEGADOR), str(PERFIL_MENSAGENS)]
    filtro = " -or ".join(f"$_.CommandLine -like '*{p_}*'" for p_ in perfis)
    cmd = ("Get-CimInstance Win32_Process | Where-Object { ($_.Name -match 'msedge|chrome') -and (" + filtro +
           ") } | ForEach-Object { Stop-Process -Id $_.ProcessId -Force -ErrorAction SilentlyContinue; 1 }")
    try:
        r = subprocess.run(["powershell", "-NoProfile", "-Command", cmd], capture_output=True, text=True, timeout=60,
                           creationflags=getattr(subprocess, "CREATE_NO_WINDOW", 0))
        return r.stdout.count("1")
    except Exception:
        return 0


async def _tentar_reiniciar(cfg: Cfg, problemas: list[str]) -> list[str]:
    feitos = []
    # só mexe se nada estiver rodando agora (as travas livres)
    try:
        async with Trava("backoffice", espera_min=0):
            async with Trava("mensagens", espera_min=0):
                n = _matar_navegadores_orfaos()
                if n:
                    feitos.append(f"{n} navegador(es) do robô presos foram fechados")
    except Ocupado:
        return ["tarefa em andamento; reinício fica para a próxima checagem"]
    for t in TAREFAS_REINICIAVEIS:
        if any(x.startswith(f"{t}:") for x in problemas) or (t == "recusa" and any("recusa sem" in x for x in problemas)):
            try:
                await rodar_tarefa(t, cfg)
            except Exception:
                pass
            ult = [r for r in ler_execucoes(1) if isinstance(r, dict) and r.get("tarefa") == t]
            st_ = ult[-1].get("status", "?") if ult else "?"
            feitos.append(f"{t} rodou de novo: " + ("OK" if st_ == "ok" else
                          f"{st_.upper()} ({(ult[-1].get('erro') or '')[:100]})" if ult else "não rodou"))
    return feitos


async def tarefa_monitor(cfg: Cfg) -> None:
    mc = _cfg_monitor()
    if not mc["ligado"] or not mc["whatsapp"]:
        return
    agora = datetime.now()
    try:
        st = json.loads(ARQ_MONITOR.read_text(encoding="utf-8"))
    except Exception:
        st = {"estado": "ok", "ultimo_ok_msg": agora.isoformat()}
    async with Trava("tarefa_monitor", espera_min=0, validade_min=60):
        prob, pode = avaliar_saude(agora, mc)
        tentativa = []
        if prob and pode:
            ult_t = st.get("ultima_tentativa")
            if not ult_t or (agora - datetime.fromisoformat(ult_t)).total_seconds() >= mc["reiniciar_min"] * 60 - 30:
                log.warning("Monitor: problema detectado; tentando reiniciar: %s", " | ".join(prob))
                tentativa = await _tentar_reiniciar(cfg, prob)
                st["ultima_tentativa"] = agora.isoformat()
                prob, pode = avaliar_saude(datetime.now(), mc)
        agora = datetime.now()
        if prob:
            primeira = st.get("estado") != "caiu"
            if primeira:
                st.update(estado="caiu", desde=agora.isoformat(), ultimo_aviso="")
            ult_av = st.get("ultimo_aviso")
            devido = primeira or not ult_av or (agora - datetime.fromisoformat(ult_av)).total_seconds() >= mc["aviso_min"] * 60
            if devido:
                desde = datetime.fromisoformat(st["desde"])
                dur = agora - desde
                cab = ("*AUTOMAÇÃO MED PAROU*" if primeira else
                       f"*AUTOMAÇÃO MED CONTINUA PARADA* (há {int(dur.total_seconds() // 3600)}h"
                       f"{int(dur.total_seconds() % 3600 // 60):02d})")
                L = [f"{cab} - {agora:%d/%m %H:%M}", f"Desde: {desde:%d/%m %H:%M}", "Problemas:"]
                L += [f"- {x}" for x in prob[:8]]
                if tentativa:
                    L += ["Tentativa automática:"] + [f"- {x}" for x in tentativa]
                L.append(f"Tento reiniciar a cada {mc['reiniciar_min']} min e aviso de novo em "
                         f"{mc['aviso_min']} min se continuar." if pode else
                         "Precisa de ação manual (não reinicio sozinho neste caso).")
                if await _whats_monitor(cfg, mc["whatsapp"], "\n".join(L)):
                    st["ultimo_aviso"] = agora.isoformat()
            st["problemas"] = prob
        else:
            if st.get("estado") == "caiu":
                desde = datetime.fromisoformat(st.get("desde") or agora.isoformat())
                dur = agora - desde
                txt = (f"*AUTOMAÇÃO MED VOLTOU A FUNCIONAR* - {agora:%d/%m %H:%M}\n"
                       f"Ficou com problema de {desde:%d/%m %H:%M} até agora "
                       f"({int(dur.total_seconds() // 3600)}h{int(dur.total_seconds() % 3600 // 60):02d}).")
                if tentativa:
                    txt += "\n" + "\n".join(f"- {x}" for x in tentativa)
                if await _whats_monitor(cfg, mc["whatsapp"], txt):
                    st = {"estado": "ok", "ultimo_ok_msg": agora.isoformat()}
            else:
                ult_ok = st.get("ultimo_ok_msg")
                if not ult_ok or (agora - datetime.fromisoformat(ult_ok)).total_seconds() >= mc["ok_horas"] * 3600:
                    if await _whats_monitor(cfg, mc["whatsapp"], _resumo_ok(agora)):
                        st["ultimo_ok_msg"] = agora.isoformat()
                st["estado"] = "ok"
        ARQ_MONITOR.write_text(json.dumps(st, ensure_ascii=False), encoding="utf-8")


async def rodar_tarefa(nome: str, cfg: Cfg) -> None:
    inicio = datetime.now()
    METRICAS.clear()
    log.info("=" * 70)
    log.info("Tarefa '%s' iniciada", nome)
    status, erro = "ok", ""
    pend_ms = relogin_pendente() if nome != "limpeza" else []
    if pend_ms:
        log.warning("Tarefa '%s' não rodou: aguardando o novo login Microsoft (%s). Use configurar.bat > %s.",
                    nome, ", ".join(pend_ms), " e ".join({"outlook": "2", "teams": "7"}[x] for x in pend_ms))
        registrar_execucao(nome, inicio, "pausado", "aguardando novo login Microsoft: " + ", ".join(pend_ms))
        return
    try:
        # a mesma tarefa não roda duas vezes ao mesmo tempo (a nova sai na hora)
        async with Trava(f"tarefa_{nome}", espera_min=0, validade_min=120):
            if not PERFIL_MENSAGENS.exists() and nome in ("alerta", "dash", "relatorio-d1", "relatorio-parcial",
                                                          "resumo", "consolidado", "verificacao"):
                async with Trava("backoffice", espera_min=30):
                    preparar_perfil_mensagens()
            await TAREFAS[nome](cfg, inicio)
    except Ocupado as e:
        status, erro = "ocupado", str(e)
        log.warning("Tarefa '%s' não rodou: %s.", nome, e)
    except BaseException as e:
        status, erro = "erro", f"{type(e).__name__}: {e}"
        if nome != "verificacao" and login_suspenso():
            await _avisar_login_suspenso(cfg)
        raise
    finally:
        registrar_execucao(nome, inicio, status, erro)
        log.info("Tarefa '%s' terminou | %s | duração %s", nome, status.upper(), str(datetime.now() - inicio).split(".")[0])
        if nome not in ("limpeza", "verificacao"):
            try:
                limpar_arquivos(cfg)        # 1x por dia, rápido
            except Exception as e:
                log.warning("Limpeza não rodou: %s", e)


def agendar_monitor() -> int:
    bat = BASE_DIR / "executar_monitor.bat"
    vbs = BASE_DIR / "oculto.vbs"
    acao = f'wscript.exe "{vbs}" "{bat}"' if vbs.exists() else f'"{bat}"'
    r = subprocess.run(["schtasks", "/Create", "/TN", "Empresa_MED 10 Monitor 5min", "/TR", acao, "/SC", "MINUTE",
                        "/MO", "5", "/F"], capture_output=True, text=True)
    print((r.stdout or r.stderr).strip())
    if r.returncode == 0:
        print("Monitor agendado: roda a cada 5 minutos e avisa no WhatsApp configurado em [monitor] whatsapp "
              f"(agora: {_cfg_monitor()['whatsapp']}).")
    return r.returncode


def main() -> int:
    ap = argparse.ArgumentParser()
    ap.add_argument("--tarefa", choices=list(TAREFAS) + ["monitor"], help="o que rodar (padrão: recusa)")
    ap.add_argument("--agendar-monitor", action="store_true", help="cria a tarefa do monitor (a cada 5 min)")
    ap.add_argument("--dry-run", action="store_true")
    ap.add_argument("--configurar", action="store_true")
    ap.add_argument("--login-outlook", action="store_true")
    ap.add_argument("--teste-outlook", action="store_true")
    ap.add_argument("--teste-login", action="store_true")
    ap.add_argument("--login-whatsapp", action="store_true")
    ap.add_argument("--login-teams", action="store_true")
    ap.add_argument("--teste-whatsapp", action="store_true")
    ap.add_argument("--teste-teams", action="store_true")
    ap.add_argument("--liberar-login", action="store_true", help="libera o login automático suspenso")
    ap.add_argument("--status-login", action="store_true")
    ap.add_argument("--deslogar-microsoft", action="store_true", help="sai do Outlook e do Teams nos navegadores do robô")
    ap.add_argument("--visivel", action="store_true", help="abre o navegador na tela (testes)")
    ap.add_argument("--pausar", action="store_true", help="segura o navegador aberto até ENTER (testes)")
    ap.add_argument("--teste-contas", action="store_true", help="mostra em qual conta o Outlook/Teams/Backoffice estão")
    ap.add_argument("--teste-dash", action="store_true", help="gera o dash e manda só para o 'teste' do config")
    ap.add_argument("--aceitar-base", action="store_true",
                    help="aceita o export mais recente como nova base de referência (use só se o Backoffice realmente encolheu a base)")
    ap.add_argument("--gerar-grupos", action="store_true", help="cria/atualiza o clientes.csv (cadastro único)")
    ap.add_argument("--teste-detalhes", type=int, metavar="N", help="abre N MEDs de ontem e mostra o que leu")
    ap.add_argument("--descobrir-api", action="store_true", help="grava as chamadas de API da tela de MED")
    ap.add_argument("--cliente", help='MED consolidado: só estes clientes (parte do nome; vários separados por ;). Ex.: --cliente "ALFA"')
    ap.add_argument("--sem-envio", action="store_true", help="verificação: só mostra/grava, não manda mensagem")
    ap.add_argument("--mapa", action="store_true", help="gera MAPA_DE_ENVIOS.txt com todos os destinos configurados")
    ap.add_argument("--periodo", help="MED consolidado: d1 | hoje | semana | mes | mes_anterior | dias:N | tudo")
    ap.add_argument("--seg", choices=["autorizar", "aprovar", "status", "revogar"],
                    help="segurança: autorizar esta máquina, aprovar alterações, ver status, revogar")
    # compatibilidade com o menu antigo
    ap.add_argument("--forcar-alerta", action="store_true")
    ap.add_argument("--forcar-dash", action="store_true")
    ap.add_argument("--forcar-relatorio", choices=["d1", "parcial"])
    ap.add_argument("--sem-recusa", action="store_true")
    a = ap.parse_args()
    global PERIODO_CLI, CLIENTES_CLI, SEM_ENVIO_CLI
    PERIODO_CLI = a.periodo
    SEM_ENVIO_CLI = a.sem_envio
    CLIENTES_CLI = [x.strip() for x in (a.cliente or "").split(";") if x.strip()] or None

    tarefa = a.tarefa or ("alerta" if a.forcar_alerta else "dash" if a.forcar_dash else
                          f"relatorio-{a.forcar_relatorio}" if a.forcar_relatorio else "recusa")
    teste = ("contas" if a.teste_contas else "dash" if a.teste_dash else
             "outlook" if a.teste_outlook else "login" if a.teste_login else "whatsapp" if a.teste_whatsapp else
             "teams" if a.teste_teams else f"detalhes:{a.teste_detalhes}" if a.teste_detalhes else
             "api" if a.descobrir_api else None)
    if a.seg:
        return seguranca.comando(SEG, a.seg)
    preparar_pastas_e_log(f"teste_{teste.split(':')[0]}" if teste else tarefa)
    try:                                 # só roda em máquina autorizada e com os arquivos aprovados
        SEG.exigir(log)
    except seguranca.SegurancaErro:
        if tarefa == "monitor":          # o monitor ainda roda, mas só para AVISAR (não reinicia nada)
            global SEG_BLOQUEADO
            SEG_BLOQUEADO = True
        else:
            try:
                registrar_execucao(tarefa, datetime.now(), "erro", "bloqueado pela trava de segurança")
            except Exception:
                pass
            return 3
    if a.configurar:
        configurar_credenciais()
        return 0
    cfg = carregar_config()
    if a.dry_run:
        cfg.dry_run = True
    if a.visivel:
        cfg.modo_janela = "visivel"
    if a.pausar:
        global PAUSAR_PARA_CONFERIR
        PAUSAR_PARA_CONFERIR = True
    if a.status_login:
        susp = login_suspenso()
        try:
            import keyring
            em = keyring.get_password(SERVICO_CRED, "__email__")
        except Exception:
            em = None
        print(f"Conta do Backoffice: {em or '(não configurada)'}")
        print(f"Pasta do código no Outlook: {cfg.pasta_codigo}")
        print("Login automático: " + (f"SUSPENSO desde {susp['desde']} — {susp['motivo']}" if susp else "liberado"))
        pend_ms = relogin_pendente()
        if pend_ms:
            print("Automação PAUSADA: falta fazer o login de " + ", ".join(x.capitalize() for x in pend_ms) +
                  " (opção 2 = Outlook, 7 = Teams).")
        return 0
    if a.liberar_login:
        susp = login_suspenso()
        if not susp:
            print("O login automático não está suspenso.")
            return 0
        print(f"Suspenso desde {susp.get('desde')}: {susp.get('motivo')}")
        print("Só libere se você já conferiu que a senha salva está correta e a conta não está bloqueada.")
        if input("Liberar o login automático? (S/N) ").strip().upper() == "S":
            liberar_login("liberado manualmente pela opção 27")
            print("Liberado.")
        return 0
    if a.aceitar_base:
        arqs = sorted(PASTAS["downloads"].glob("med_export_*.csv"), key=lambda x: x.stat().st_mtime)
        if not arqs:
            print("Nenhum export na pasta downloads.")
            return 1
        ref, novo = base_referencia(), perfil_base(arqs[-1])
        print(f"Referência atual: {ref}\nExport mais recente ({arqs[-1].name}): {novo}")
        if novo["faltam"] or not novo["linhas"]:
            print("Esse export está sem colunas obrigatórias ou vazio; não pode virar referência.")
            return 1
        if input("Confirma que este export está COMPLETO (sem busca nem filtro) e deve virar a referência? (S/N) ").strip().upper() == "S":
            gravar_referencia(novo)
            print("Referência atualizada.")
        return 0
    if a.gerar_grupos:
        gerar_lista_grupos()
        return 0
    if a.mapa:
        gerar_mapa_envios(cfg)
        return 0
    if a.deslogar_microsoft:
        print("Isto SAI do Outlook e do Teams nos navegadores do robô (para entrar com outra conta, ex.: a conta de serviço).")
        print("WhatsApp, Backoffice, senha salva e configurações NÃO são alterados.")
        print("A automação fica PAUSADA até você fazer o login de novo no Outlook (opção 2) e no Teams (opção 7).")
        if input("Deslogar agora? (S/N) ").strip().upper() != "S":
            print("Nada foi alterado.")
            return 0
        try:
            ok = asyncio.run(deslogar_microsoft(cfg))
        except Ocupado as e:
            print(f"Não deu para deslogar agora: {e}. Tente de novo em alguns minutos (ou pause pela opção 21).")
            return 1
        if not ok:
            print("Houve erro em algum perfil (veja acima). A automação continua pausada; rode a 29 de novo.")
            return 1
        print("\nPronto: Outlook e Teams deslogados. A automação está pausada até o novo login.")
        print("Se for trocar também a conta do Backoffice, rode a opção 1 antes (e-mail e senha da conta nova).")
        if input("Fazer o login no Outlook e no Teams agora? (S/N) ").strip().upper() == "S":
            a.login_outlook = True
            a.login_teams = True
        else:
            print("Depois rode: 2 (Outlook) e 7 (Teams). Em seguida 4 (testa o Backoffice) e 9 (testa o Teams).")
            return 0
    if a.login_outlook:
        asyncio.run(login_manual(cfg, cfg.url_outlook,
                                 "Faça login no Outlook Web com a CONTA DE SERVIÇO (marque 'Manter conectado' e "
                                 "conclua o 2FA no celular).\nSe abrir a caixa de outra pessoa: clique na foto no canto "
                                 "superior direito > Sair, e entre com a conta de serviço.\nConfira se a pasta do "
                                 f"código ('{cfg.pasta_codigo}') aparece na lista de pastas."))
        if relogin_pendente() and input("Entrou no Outlook com a conta certa? (S/N) ").strip().upper() == "S":
            concluir_relogin("outlook")
        if not a.login_teams:
            return 0
    if a.login_whatsapp or a.login_teams:
        preparar_perfil_mensagens()
        if a.login_whatsapp:
            asyncio.run(login_manual(cfg, "https://web.whatsapp.com/", "No celular: WhatsApp > Dispositivos "
                                     "conectados > Conectar dispositivo, e leia o QR Code.", PERFIL_MENSAGENS))
        else:
            asyncio.run(login_manual(cfg, "https://teams.microsoft.com/v2/", "Faça login no Teams Web com a "
                                     "CONTA DE SERVIÇO (marque 'Manter conectado' e conclua o 2FA).\nSe abrir o Teams "
                                     "de outra pessoa: foto > Sair, e entre com a conta de serviço. O WhatsApp não é "
                                     "afetado.\nA conta de serviço precisa estar no chat/canal EQUIPE.", PERFIL_MENSAGENS))
            if relogin_pendente() and input("Entrou no Teams com a conta certa? (S/N) ").strip().upper() == "S":
                concluir_relogin("teams")
        return 0
    if a.agendar_monitor:
        return agendar_monitor()
    if tarefa == "monitor" and not teste:
        try:
            asyncio.run(tarefa_monitor(cfg))
        except Ocupado:
            pass
        except Exception as e:
            log.error("Monitor: %s", e)
            return 1
        return 0
    if ARQ_PARAR.exists():
        log.warning("PARAR.txt existe na pasta: execução cancelada. Apague o arquivo para voltar a rodar.")
        registrar_execucao(tarefa, datetime.now(), "parar", "PARAR.txt")
        return 0
    try:
        if teste:
            if teste in ("whatsapp", "teams"):
                preparar_perfil_mensagens()
            asyncio.run(executar_teste(cfg, teste, datetime.now()))
        else:
            asyncio.run(rodar_tarefa(tarefa, cfg))
        return 0
    except KeyboardInterrupt:
        log.warning("Interrompido com CTRL+C.")
        return 1
    except RuntimeError as e:                # erro conhecido (mensagem explica): sem traceback de 30 linhas
        log.error("Erro na execução: %s", e)
        return 1
    except Exception as e:
        log.exception("Erro na execução: %s", e)
        return 1


if __name__ == "__main__":
    sys.exit(main())
