"""Arquivo da planilha no disco: configuracao, trava, backup, fotos e gravacao segura."""
from __future__ import annotations

import configparser
import datetime as dt
import getpass
import glob
import os
import shutil
import sys
import tempfile
import zipfile
from dataclasses import replace

from .dados import BaseManutencao, Equipamento, Ocorrencia
from .xlsx import Pasta

MAX_BACKUPS = 30
PASTA_PADRAO = r"C:\Users\MitraSk financ\Desktop\TREINAMENTO ESTELA"


class PlanilhaAberta(Exception):
    """A planilha esta aberta no Excel/WPS e nao pode ser gravada."""


class PlanilhaInvalida(Exception):
    pass


def pasta_do_programa() -> str:
    if getattr(sys, "frozen", False):
        return os.path.dirname(sys.executable)
    return os.path.dirname(os.path.dirname(os.path.abspath(__file__)))


def recurso(nome: str) -> str:
    """Caminho de um arquivo empacotado (logo, icone)."""
    base = getattr(sys, "_MEIPASS", pasta_do_programa())
    return os.path.join(base, "assets", nome)


def usuario_windows() -> str:
    try:
        return getpass.getuser()
    except Exception:
        return "desconhecido"


# ---------------------------------------------------------------------------
# Configuracao
# ---------------------------------------------------------------------------
class Config:
    def __init__(self, caminho: str | None = None):
        self.caminho = caminho or os.path.join(pasta_do_programa(), "config.ini")
        self.cp = configparser.ConfigParser()
        if os.path.exists(self.caminho):
            self.cp.read(self.caminho, encoding="utf-8")
        if "geral" not in self.cp:
            self.cp["geral"] = {}

    @property
    def planilha(self) -> str:
        return self.cp["geral"].get("planilha", "")

    @planilha.setter
    def planilha(self, valor: str):
        self.cp["geral"]["planilha"] = valor
        self.salvar()

    def salvar(self):
        try:
            with open(self.caminho, "w", encoding="utf-8") as f:
                self.cp.write(f)
        except OSError:
            pass


def parece_planilha_de_manutencao(caminho: str) -> bool:
    try:
        with zipfile.ZipFile(caminho) as z:
            wb = z.read("xl/workbook.xml").decode("utf-8", "ignore")
        return "Descritivo" in wb
    except Exception:
        return False


def procurar_planilha(pastas: list[str]) -> str | None:
    for p in pastas:
        if not p or not os.path.isdir(p):
            continue
        candidatos = sorted(glob.glob(os.path.join(p, "*.xlsx")), key=os.path.getmtime, reverse=True)
        for c in candidatos:
            nome = os.path.basename(c)
            if nome.startswith("~$"):
                continue
            if parece_planilha_de_manutencao(c):
                return c
    return None


# ---------------------------------------------------------------------------
# Trava e gravacao
# ---------------------------------------------------------------------------
def arquivo_de_trava(caminho: str) -> str:
    pasta, nome = os.path.split(caminho)
    return os.path.join(pasta, "~$" + nome)


def esta_aberta(caminho: str) -> bool:
    """True se o Excel/WPS esta com a planilha aberta."""
    if os.path.exists(arquivo_de_trava(caminho)):
        return True
    pasta, nome = os.path.split(caminho)
    # WPS usa .~nome# ; LibreOffice usa .~lock.nome#
    for padrao in (f".~{nome}#", f".~lock.{nome}#"):
        if os.path.exists(os.path.join(pasta, padrao)):
            return True
    if os.name == "nt":
        try:
            fd = os.open(caminho, os.O_RDWR)
            os.close(fd)
        except PermissionError:
            return True
        except OSError:
            pass
    return False


def fazer_backup(caminho: str, agora: dt.datetime | None = None) -> str:
    agora = agora or dt.datetime.now()
    pasta = os.path.join(os.path.dirname(caminho), "backup")
    os.makedirs(pasta, exist_ok=True)
    base = os.path.splitext(os.path.basename(caminho))[0]
    destino = os.path.join(pasta, f"{base}_{agora:%Y-%m-%d_%H%M%S}.xlsx")
    shutil.copy2(caminho, destino)
    antigos = sorted(glob.glob(os.path.join(pasta, f"{glob.escape(base)}_*.xlsx")))
    for velho in antigos[:-MAX_BACKUPS]:
        try:
            os.remove(velho)
        except OSError:
            pass
    return destino


def _conferir(dados: bytes, original: Pasta):
    """Confere que o arquivo novo abre e manteve todas as partes originais."""
    nova = Pasta(dados)
    faltando = set(original.partes()) - set(nova.partes())
    if faltando:
        raise PlanilhaInvalida(f"Partes perdidas: {', '.join(sorted(faltando))}")
    for parte in original.partes():
        if parte.startswith("xl/media/") and nova.bytes_da_parte(parte) != original.bytes_da_parte(parte):
            raise PlanilhaInvalida(f"Imagem alterada: {parte}")
    BaseManutencao(nova).ocorrencias()


def gravar_seguro(caminho: str, pasta: Pasta, original_bytes: bytes):
    dados = pasta.to_bytes()
    _conferir(dados, Pasta(original_bytes))
    diretorio = os.path.dirname(caminho) or "."
    fd, tmp = tempfile.mkstemp(prefix=".salvando_", suffix=".xlsx", dir=diretorio)
    try:
        with os.fdopen(fd, "wb") as f:
            f.write(dados)
            f.flush()
            os.fsync(f.fileno())
        try:
            os.replace(tmp, caminho)
        except PermissionError as e:
            raise PlanilhaAberta(str(e)) from e
    finally:
        if os.path.exists(tmp):
            try:
                os.remove(tmp)
            except OSError:
                pass


# ---------------------------------------------------------------------------
# Sistema: o que as telas usam
# ---------------------------------------------------------------------------
class Sistema:
    def __init__(self, caminho: str, usuario: str | None = None):
        self.caminho = caminho
        self.usuario = usuario or usuario_windows()
        self.base: BaseManutencao | None = None
        self.ultimo_backup = ""
        self.carregar()

    @property
    def pasta_fotos(self) -> str:
        return os.path.join(os.path.dirname(self.caminho), "fotos")

    @property
    def pasta_relatorios(self) -> str:
        return os.path.join(os.path.dirname(self.caminho), "relatorios")

    def carregar(self):
        with open(self.caminho, "rb") as f:
            self._bytes = f.read()
        self.base = BaseManutencao(Pasta(self._bytes))

    def precisa_preparar(self) -> bool:
        return not self.base.preparada()

    def _alterar(self, funcao):
        """Recarrega do disco, aplica a alteracao, faz backup e grava."""
        if esta_aberta(self.caminho):
            raise PlanilhaAberta("A planilha está aberta no Excel.")
        with open(self.caminho, "rb") as f:
            atuais = f.read()
        base = BaseManutencao(Pasta(atuais))
        resultado = funcao(base)
        self.ultimo_backup = fazer_backup(self.caminho)
        gravar_seguro(self.caminho, base.pasta, atuais)
        self.carregar()
        return resultado

    def preparar(self) -> list[str]:
        return self._alterar(lambda b: b.preparar(self.usuario))

    def salvar(self, oc: Ocorrencia, foto_origem: str | None = None,
               equipamento: Equipamento | None = None,
               novo_responsavel: str | None = None) -> Ocorrencia:
        oc = replace(oc)

        def aplicar(base: BaseManutencao):
            if equipamento is not None:
                base.salvar_equipamento(equipamento, self.usuario)
            if novo_responsavel:
                base.adicionar_responsavel(novo_responsavel)
            if foto_origem:
                if not oc.codigo:
                    oc.codigo = base.proximo_codigo()
                oc.foto = self._copiar_foto(foto_origem, oc.codigo)
            return base.salvar_ocorrencia(oc, self.usuario)

        return self._alterar(aplicar)

    def salvar_equipamento(self, eq: Equipamento):
        return self._alterar(lambda b: b.salvar_equipamento(eq, self.usuario))

    def _copiar_foto(self, origem: str, codigo: str) -> str:
        os.makedirs(self.pasta_fotos, exist_ok=True)
        ext = os.path.splitext(origem)[1].lower() or ".jpg"
        nome = f"{codigo}{ext}"
        n = 2
        while os.path.exists(os.path.join(self.pasta_fotos, nome)):
            nome = f"{codigo}_{n}{ext}"
            n += 1
        shutil.copy2(origem, os.path.join(self.pasta_fotos, nome))
        return f"fotos/{nome}"

    def caminho_foto(self, oc: Ocorrencia) -> str | None:
        if not oc.foto:
            return None
        p = os.path.join(os.path.dirname(self.caminho), oc.foto.replace("\\", "/"))
        return p if os.path.exists(p) else None
