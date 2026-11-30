"""
seguranca.py - trava de segurança reaproveitável para as automações Empresa.

1) Licença da máquina: a automação só roda no computador + usuário do Windows que foram autorizados.
   A licença é protegida pela criptografia do próprio Windows (DPAPI): copiada para outra máquina ou outro
   usuário, ela não abre.
2) Assinatura dos arquivos: a "impressão digital" (SHA-256) de cada arquivo de código e de configuração fica
   numa lista assinada (HMAC) com uma chave que só existe dentro da licença. Arquivo alterado sem aprovação
   = a automação não roda.
3) Aprovação com senha: só quem sabe a senha de aprovação consegue autorizar a máquina ou aprovar alterações.
   Ao aprovar, mostra o que mudou nos arquivos de configuração (ex.: destino novo de WhatsApp/Teams).

Limite: um programa malicioso rodando no mesmo usuário do Windows tem os mesmos poderes que você.
Isto protege contra cópia da automação, alteração silenciosa e desvio de dados por mudança de configuração.

Uso no main.py de cada automação:
    import seguranca
    SEG = seguranca.Seguranca(BASE_DIR, "MED", padroes=[...])
    SEG.exigir()            # antes de qualquer tarefa
Comandos (pelo configurar.bat):
    python main.py --seg-autorizar | --seg-aprovar | --seg-status | --seg-revogar
"""
from __future__ import annotations

import base64
import difflib
import fnmatch
import getpass
import hashlib
import hmac
import json
import os
import platform
import sys
import time
from datetime import datetime
from pathlib import Path

ARQ_LICENCA = "licenca_maquina.dat"
ARQ_ASSINATURA = "assinatura_seguranca.json"
ITERACOES_SENHA = 200_000


class SegurancaErro(RuntimeError):
    pass


# ---------------------------------------------------------------- DPAPI (Windows)
def _dpapi(dados: bytes, proteger: bool) -> bytes:
    if os.name != "nt":
        # fora do Windows (só para testes): sem proteção real
        return base64.b64encode(dados) if proteger else base64.b64decode(dados)
    import ctypes
    from ctypes import wintypes

    class BLOB(ctypes.Structure):
        _fields_ = [("cbData", wintypes.DWORD), ("pbData", ctypes.POINTER(ctypes.c_char))]

    def _blob(b: bytes) -> BLOB:
        buf = ctypes.create_string_buffer(b, len(b))
        return BLOB(len(b), ctypes.cast(buf, ctypes.POINTER(ctypes.c_char)))

    entrada, saida = _blob(dados), BLOB()
    entropia = _blob(b"Empresa-automacoes-v1")
    crypt32, kernel32 = ctypes.windll.crypt32, ctypes.windll.kernel32
    CRYPTPROTECT_UI_FORBIDDEN = 0x1
    if proteger:
        ok = crypt32.CryptProtectData(ctypes.byref(entrada), "licenca", ctypes.byref(entropia), None, None,
                                      CRYPTPROTECT_UI_FORBIDDEN, ctypes.byref(saida))
    else:
        ok = crypt32.CryptUnprotectData(ctypes.byref(entrada), None, ctypes.byref(entropia), None, None,
                                        CRYPTPROTECT_UI_FORBIDDEN, ctypes.byref(saida))
    if not ok:
        raise SegurancaErro("a licença não abre neste computador/usuário (criptografia do Windows recusou)")
    try:
        return ctypes.string_at(saida.pbData, saida.cbData)
    finally:
        kernel32.LocalFree(saida.pbData)


def identidade_maquina() -> dict:
    guid = ""
    if os.name == "nt":
        try:
            import winreg
            with winreg.OpenKey(winreg.HKEY_LOCAL_MACHINE, r"SOFTWARE\Microsoft\Cryptography", 0,
                                winreg.KEY_READ | winreg.KEY_WOW64_64KEY) as k:
                guid = winreg.QueryValueEx(k, "MachineGuid")[0]
        except OSError:
            guid = ""
    else:
        for p in ("/etc/machine-id", "/var/lib/dbus/machine-id"):
            try:
                guid = Path(p).read_text().strip()
                break
            except OSError:
                pass
    return {"maquina_id": guid, "computador": platform.node(),
            "usuario": os.environ.get("USERNAME") or getpass.getuser(),
            "dominio": os.environ.get("USERDOMAIN", "")}


def _hash_senha(senha: str, sal: bytes) -> str:
    return hashlib.pbkdf2_hmac("sha256", senha.encode("utf-8"), sal, ITERACOES_SENHA).hex()


def _sha256(arq: Path) -> str:
    h = hashlib.sha256()
    with arq.open("rb") as f:
        for bloco in iter(lambda: f.read(1 << 20), b""):
            h.update(bloco)
    return h.hexdigest()


# ---------------------------------------------------------------- classe principal
class Seguranca:
    def __init__(self, base: Path, projeto: str, padroes: list[str], configs: list[str] | None = None,
                 ignorar: list[str] | None = None):
        """padroes: arquivos protegidos (glob relativo à pasta). configs: os que o usuário edita (mostra o que
        mudou ao aprovar). ignorar: nunca entram (logs, perfis, estado...)."""
        self.base = Path(base)
        self.projeto = projeto
        self.padroes = padroes
        self.configs = configs or []
        self.ignorar = ignorar or []
        self.arq_lic = self.base / ARQ_LICENCA
        self.arq_ass = self.base / ARQ_ASSINATURA
        self.arq_alerta = self.base / "estado" / "seguranca_alerta.txt"

    # ---------- arquivos protegidos
    def arquivos(self) -> list[Path]:
        out = set()
        for pad in self.padroes:
            for a in self.base.glob(pad):
                rel = a.relative_to(self.base).as_posix()
                if a.is_file() and not any(fnmatch.fnmatch(rel, i) for i in self.ignorar):
                    out.add(a)
        return sorted(out)

    # ---------- licença
    def _ler_licenca(self) -> dict:
        if not self.arq_lic.exists():
            raise SegurancaErro("esta máquina não está autorizada (falta a licença). Use o configurar.bat, "
                                "opção 'Autorizar esta máquina'.")
        lic = json.loads(_dpapi(self.arq_lic.read_bytes(), proteger=False).decode("utf-8"))
        idt = identidade_maquina()
        if lic.get("maquina_id") != idt["maquina_id"] or lic.get("usuario", "").lower() != idt["usuario"].lower():
            raise SegurancaErro(f"licença emitida para {lic.get('computador')}/{lic.get('usuario')}, mas esta é "
                                f"{idt['computador']}/{idt['usuario']}")
        if lic.get("projeto") != self.projeto:
            raise SegurancaErro("a licença é de outra automação")
        return lic

    def _conferir_senha(self, lic: dict, senha: str) -> bool:
        return hmac.compare_digest(_hash_senha(senha, bytes.fromhex(lic["sal"])), lic["senha_hash"])

    def autorizar(self, senha: str | None = None) -> None:
        """Cria a licença desta máquina e assina os arquivos atuais."""
        idt = identidade_maquina()
        if not idt["maquina_id"]:
            raise SegurancaErro("não consegui ler o identificador da máquina")
        if self.arq_lic.exists():
            try:
                lic = self._ler_licenca()
                s = senha if senha is not None else getpass.getpass("Senha de aprovação atual: ")
                if not self._conferir_senha(lic, s):
                    raise SegurancaErro("senha de aprovação incorreta")
            except SegurancaErro as e:
                if "senha" in str(e):
                    raise
                # licença de outra máquina/usuário: pode recriar (a outra continua sem funcionar aqui)
        if senha is None:
            senha = getpass.getpass("Crie uma senha de aprovação (mín. 8 caracteres, não aparece ao digitar): ")
            if getpass.getpass("Repita a senha: ") != senha:
                raise SegurancaErro("as senhas não conferem")
        if len(senha) < 8:
            raise SegurancaErro("a senha precisa ter pelo menos 8 caracteres")
        sal = os.urandom(16)
        lic = dict(idt, projeto=self.projeto, criada=f"{datetime.now():%d/%m/%Y %H:%M}",
                   chave=os.urandom(32).hex(), sal=sal.hex(), senha_hash=_hash_senha(senha, sal))
        self.arq_lic.write_bytes(_dpapi(json.dumps(lic).encode("utf-8"), proteger=True))
        self._assinar(lic, motivo="autorização da máquina")
        print(f"Máquina autorizada: {idt['computador']} / usuário {idt['usuario']}.")

    def revogar(self, senha: str | None = None) -> None:
        lic = self._ler_licenca()
        s = senha if senha is not None else getpass.getpass("Senha de aprovação: ")
        if not self._conferir_senha(lic, s):
            raise SegurancaErro("senha de aprovação incorreta")
        self.arq_lic.unlink()
        print("Autorização removida: a automação não roda mais nesta máquina até autorizar de novo.")

    # ---------- assinatura
    def _manifesto(self) -> dict:
        arqs = {}
        textos = {}
        for a in self.arquivos():
            rel = a.relative_to(self.base).as_posix()
            arqs[rel] = _sha256(a)
            if any(fnmatch.fnmatch(rel, c) for c in self.configs) and a.stat().st_size < 400_000:
                textos[rel] = base64.b64encode(a.read_bytes()).decode("ascii")
        return {"arquivos": arqs, "textos": textos}

    @staticmethod
    def _assinatura(chave_hex: str, corpo: dict) -> str:
        dados = json.dumps(corpo, sort_keys=True, ensure_ascii=False).encode("utf-8")
        return hmac.new(bytes.fromhex(chave_hex), dados, hashlib.sha256).hexdigest()

    def _assinar(self, lic: dict, motivo: str) -> None:
        corpo = dict(self._manifesto(), projeto=self.projeto, assinado_em=f"{datetime.now():%d/%m/%Y %H:%M:%S}",
                     maquina=lic["computador"], usuario=lic["usuario"], motivo=motivo)
        corpo["assinatura"] = self._assinatura(lic["chave"], {k: v for k, v in corpo.items()})
        tmp = self.arq_ass.with_suffix(".tmp")
        tmp.write_text(json.dumps(corpo, ensure_ascii=False, indent=1), encoding="utf-8")
        os.replace(tmp, self.arq_ass)
        self._registrar(f"assinado ({motivo}): {len(corpo['arquivos'])} arquivo(s)")

    def _ler_assinatura(self, lic: dict) -> dict:
        if not self.arq_ass.exists():
            raise SegurancaErro("falta a assinatura dos arquivos. Use 'Aprovar alterações' no configurar.bat.")
        corpo = json.loads(self.arq_ass.read_text(encoding="utf-8"))
        ass = corpo.pop("assinatura", "")
        if not hmac.compare_digest(self._assinatura(lic["chave"], corpo), ass):
            raise SegurancaErro("a lista de arquivos aprovados foi alterada por fora (assinatura inválida)")
        return corpo

    def diferencas(self) -> tuple[list[str], dict]:
        """Lista do que mudou desde a última aprovação (sem exigir senha)."""
        lic = self._ler_licenca()
        ap = self._ler_assinatura(lic)
        atual = self._manifesto()
        mud = []
        for rel in sorted(set(ap["arquivos"]) | set(atual["arquivos"])):
            a, b = ap["arquivos"].get(rel), atual["arquivos"].get(rel)
            if a == b:
                continue
            mud.append(f"{'NOVO' if a is None else 'APAGADO' if b is None else 'ALTERADO'}: {rel}")
        return mud, {"aprovado": ap, "atual": atual}

    def detalhe_config(self, info: dict) -> list[str]:
        """Linhas alteradas nos arquivos de configuração (para conferir antes de aprovar)."""
        out = []
        for rel, b64 in info["atual"]["textos"].items():
            antes = base64.b64decode(info["aprovado"]["textos"].get(rel, "")).decode("utf-8", "replace")
            depois = base64.b64decode(b64).decode("utf-8", "replace")
            if antes == depois:
                continue
            out.append(f"--- {rel}")
            for l in difflib.unified_diff(antes.splitlines(), depois.splitlines(), lineterm="", n=0):
                if l.startswith(("+++", "---", "@@")):
                    continue
                out.append(("  + " if l.startswith("+") else "  - ") + l[1:])
        return out

    def aprovar(self, senha: str | None = None, confirmar: bool = True) -> None:
        lic = self._ler_licenca()
        try:
            mud, info = self.diferencas()
            detalhe = self.detalhe_config(info)
        except SegurancaErro as e:
            mud, detalhe = [f"(assinatura anterior inválida ou ausente: {e})"], []
        if not mud:
            print("Nada mudou desde a última aprovação.")
            return
        print("\nAlterações desde a última aprovação:")
        for m in mud:
            print("  " + m)
        if detalhe:
            print("\nO que mudou nos arquivos de configuração (confira destinos de WhatsApp/Teams e limites):")
            for l in detalhe[:300]:
                print(l)
        if confirmar and input("\nAprovar estas alterações? Digite SIM: ").strip().upper() != "SIM":
            print("Nada aprovado.")
            return
        s = senha if senha is not None else getpass.getpass("Senha de aprovação: ")
        if not self._conferir_senha(lic, s):
            self._registrar("tentativa de aprovação com senha incorreta")
            raise SegurancaErro("senha de aprovação incorreta")
        self._assinar(lic, motivo="aprovação de alterações: " + "; ".join(mud)[:400])
        print("Alterações aprovadas e assinadas.")

    def aprovar_acrescimo(self, rel: str, antes: bytes, motivo: str) -> None:
        """Aprova sozinha (sem senha) UMA mudança bem restrita: linhas ACRESCENTADAS no fim do arquivo `rel` pela
        própria automação. Só aceita se:
          - todos os outros arquivos continuam exatamente como aprovados;
          - o conteúdo anterior de `rel` (antes) era o aprovado;
          - o arquivo atual começa exatamente com o conteúdo anterior (nada foi alterado ou apagado, só acrescentado).
        Qualquer outra situação levanta SegurancaErro e nada é aprovado."""
        lic = self._ler_licenca()
        ap = self._ler_assinatura(lic)
        atual = self._manifesto()
        for r, h in ap["arquivos"].items():
            if r != rel and atual["arquivos"].get(r) != h:
                raise SegurancaErro(f"acréscimo automático recusado: {r} tem alteração não aprovada")
        for r in atual["arquivos"]:
            if r not in ap["arquivos"]:
                raise SegurancaErro(f"acréscimo automático recusado: arquivo novo sem aprovação ({r})")
        if ap["arquivos"].get(rel) != hashlib.sha256(antes).hexdigest():
            raise SegurancaErro(f"acréscimo automático recusado: {rel} já estava diferente do aprovado")
        agora_b = (self.base / rel).read_bytes()
        if not agora_b.startswith(antes) or len(agora_b) == len(antes):
            raise SegurancaErro(f"acréscimo automático recusado: {rel} não foi só acrescentado")
        corpo = {k: v for k, v in ap.items()}
        corpo["arquivos"] = dict(ap["arquivos"], **{rel: atual["arquivos"][rel]})
        corpo["textos"] = dict(ap.get("textos", {}))
        if rel in atual["textos"]:
            corpo["textos"][rel] = atual["textos"][rel]
        corpo["assinado_em"] = f"{datetime.now():%d/%m/%Y %H:%M:%S}"
        corpo["motivo"] = ("acréscimo automático: " + motivo)[:400]
        corpo["assinatura"] = self._assinatura(lic["chave"], {k: v for k, v in corpo.items()})
        tmp = self.arq_ass.with_suffix(".tmp")
        tmp.write_text(json.dumps(corpo, ensure_ascii=False, indent=1), encoding="utf-8")
        os.replace(tmp, self.arq_ass)
        self._registrar(f"acréscimo automático aprovado em {rel}: {motivo[:300]}")

    # ---------- verificação
    def verificar(self) -> list[str]:
        """Devolve a lista de problemas (vazia = tudo certo)."""
        try:
            lic = self._ler_licenca()
        except SegurancaErro as e:
            return [str(e)]
        except Exception as e:
            return [f"licença ilegível: {e}"]
        try:
            ap = self._ler_assinatura(lic)
        except SegurancaErro as e:
            return [str(e)]
        atual = self._manifesto()
        probs = []
        for rel, h in ap["arquivos"].items():
            if rel not in atual["arquivos"]:
                probs.append(f"arquivo aprovado sumiu: {rel}")
            elif atual["arquivos"][rel] != h:
                probs.append(f"arquivo alterado sem aprovação: {rel}")
        for rel in atual["arquivos"]:
            if rel not in ap["arquivos"]:
                probs.append(f"arquivo novo sem aprovação: {rel}")
        return probs

    def exigir(self, log=None, avisar_tela: bool = True) -> None:
        """Chame antes de qualquer tarefa. Se houver problema: registra, avisa e interrompe."""
        probs = self.verificar()
        if not probs:
            return
        msg = "Automação BLOQUEADA pela trava de segurança:\n- " + "\n- ".join(probs[:15]) + \
              "\n\nSe foi você que alterou, use o configurar.bat > 'Aprovar alterações'. Se não foi, NÃO aprove: " \
              "avise a TI e o gestor."
        self._registrar("BLOQUEIO: " + " | ".join(probs[:15]))
        if log:
            log.error(msg)
        else:
            print(msg, file=sys.stderr)
        if avisar_tela:
            self._popup(msg)
        raise SegurancaErro("; ".join(probs[:5]))

    def status(self) -> str:
        idt = identidade_maquina()
        linhas = [f"Automação: {self.projeto}", f"Esta máquina: {idt['computador']} / usuário {idt['usuario']}"]
        try:
            lic = self._ler_licenca()
            linhas.append(f"Licença: OK (autorizada em {lic['criada']})")
            ap = self._ler_assinatura(lic)
            linhas.append(f"Última aprovação: {ap['assinado_em']} ({len(ap['arquivos'])} arquivos protegidos)")
        except SegurancaErro as e:
            linhas.append(f"Licença/assinatura: PROBLEMA - {e}")
        probs = self.verificar()
        linhas.append("Situação: TUDO CERTO" if not probs else "Situação: BLOQUEADA")
        linhas += [f"  - {p}" for p in probs]
        return "\n".join(linhas)

    # ---------- registro e aviso
    def _registrar(self, texto: str) -> None:
        try:
            self.arq_alerta.parent.mkdir(exist_ok=True)
            with (self.base / "estado" / "seguranca_eventos.log").open("a", encoding="utf-8") as f:
                f.write(f"{datetime.now():%d/%m/%Y %H:%M:%S} | {identidade_maquina()['usuario']} | {texto}\n")
        except OSError:
            pass

    def _popup(self, msg: str) -> None:
        """Janela de aviso no Windows (no máximo 1 por hora, para não acumular)."""
        if os.name != "nt":
            return
        try:
            if self.arq_alerta.exists() and time.time() - self.arq_alerta.stat().st_mtime < 3600:
                return
            self.arq_alerta.parent.mkdir(exist_ok=True)
            self.arq_alerta.write_text(msg, encoding="utf-8")
            import ctypes
            ctypes.windll.user32.MessageBoxW(0, msg, f"Automação {self.projeto} - segurança", 0x30 | 0x40000)
        except Exception:
            pass


# ---------------------------------------------------------------- linha de comando
def comando(seg: Seguranca, acao: str) -> int:
    try:
        if acao == "autorizar":
            seg.autorizar()
        elif acao == "aprovar":
            seg.aprovar()
        elif acao == "revogar":
            seg.revogar()
        else:
            print(seg.status())
        return 0
    except SegurancaErro as e:
        print(f"ERRO: {e}")
        return 2
