"""Regras de negocio: como as ocorrencias ficam na planilha da Mitra."""
from __future__ import annotations

import datetime as dt
import re
import unicodedata
from dataclasses import dataclass, field, fields, replace

from .xlsx import Formula, Pasta, Planilha, col_to_idx, idx_to_col, serial_to_date

# ---------------------------------------------------------------------------
# Listas fixas
# ---------------------------------------------------------------------------
STATUS = ["Aberto", "Aguardando cotação", "Aguardando peça", "Aguardando condição",
          "Agendado", "Em andamento", "Resolvido", "Cancelado"]
STATUS_FECHADOS = {"Resolvido", "Cancelado"}
PRIORIDADES = ["Alta", "Média", "Baixa"]
TIPOS = ["Corretiva", "Preventiva"]
CATEGORIAS = ["Ar-condicionado", "Elétrica", "Hidráulica", "Predial", "Exaustão",
              "Laboratório", "Mobiliário", "Outros"]
PRAZO_A_DEFINIR = "A definir"

AMARELO = "FFFFFF00"

# ---------------------------------------------------------------------------
# Layout da aba principal
# ---------------------------------------------------------------------------
LINHA_TITULO = 8
LINHA_TITULO_2 = 9
PRIMEIRA_LINHA = 10

COLUNAS_ORIGINAIS = {
    "data": "A", "local": "C", "equipamento": "F", "descricao": "G",
    "prazo": "J", "obs": "M",
}
MESCLAGENS_LINHA = [("A", "B"), ("C", "E"), ("G", "I"), ("J", "L"), ("M", "O")]

# (campo, coluna, titulo, largura, tipo)
COLUNAS_NOVAS = [
    ("codigo", "R", "CÓDIGO", 10, "texto"),
    ("status", "S", "STATUS", 17, "texto"),
    ("prioridade", "T", "PRIORIDADE", 12, "texto"),
    ("tipo", "U", "TIPO", 11, "texto"),
    ("categoria", "V", "CATEGORIA", 15, "texto"),
    ("responsavel", "W", "RESPONSÁVEL", 15, "texto"),
    ("ultima_visita", "X", "ÚLTIMA VISITA (TÉCNICO)", 12, "data"),
    ("conclusao", "Y", "DATA DE CONCLUSÃO", 12, "data"),
    ("custo", "Z", "CUSTO (R$)", 12, "moeda"),
    ("proxima_preventiva", "AA", "PRÓXIMA PREVENTIVA", 12, "data"),
    ("foto", "AB", "FOTO", 11, "texto"),
]
COL = dict(COLUNAS_ORIGINAIS)
COL.update({c[0]: c[1] for c in COLUNAS_NOVAS})
ULTIMA_COLUNA = COLUNAS_NOVAS[-1][1]
TODAS_COLUNAS_LINHA = [idx_to_col(i) for i in range(1, col_to_idx("Q") + 1)] + \
    [c[1] for c in COLUNAS_NOVAS]
CAMPOS_DATA = {"data", "ultima_visita", "conclusao", "proxima_preventiva"}

NOMES_CAMPOS = {
    "data": "Data", "local": "Local", "equipamento": "Equipamento",
    "descricao": "Descrição da ocorrência", "prazo": "Prazo", "obs": "Obs: ação tomada",
    "codigo": "Código", "status": "Status", "prioridade": "Prioridade", "tipo": "Tipo",
    "categoria": "Categoria", "responsavel": "Responsável",
    "ultima_visita": "Última visita (técnico)", "conclusao": "Data de conclusão",
    "custo": "Custo (R$)", "proxima_preventiva": "Próxima preventiva", "foto": "Foto",
}

ABA_CADASTROS = "Cadastros"
ABA_HISTORICO = "Histórico"
CAD_COLS = {"equipamento": "A", "local": "B", "categoria": "C", "patrimonio": "D",
            "proxima_preventiva": "E", "locais": "G", "responsaveis": "I"}
HIST_COLUNAS = [("A", "DATA/HORA", 17), ("B", "USUÁRIO", 14), ("C", "CÓDIGO", 10),
                ("D", "EQUIPAMENTO", 28), ("E", "LOCAL", 22), ("F", "CAMPO", 22),
                ("G", "ANTES", 40), ("H", "DEPOIS", 40)]


# ---------------------------------------------------------------------------
# Modelos
# ---------------------------------------------------------------------------
@dataclass
class Ocorrencia:
    linha: int = 0
    data: dt.date | None = None
    local: str = ""
    equipamento: str = ""
    descricao: str = ""
    prazo: dt.date | str | None = None
    obs: str = ""
    codigo: str = ""
    status: str = "Aberto"
    prioridade: str = ""
    tipo: str = ""
    categoria: str = ""
    responsavel: str = ""
    ultima_visita: dt.date | None = None
    conclusao: dt.date | None = None
    custo: float | None = None
    proxima_preventiva: dt.date | None = None
    foto: str = ""

    @property
    def aberta(self) -> bool:
        return self.status not in STATUS_FECHADOS

    def prazo_vencido(self, hoje: dt.date | None = None) -> bool:
        hoje = hoje or dt.date.today()
        return self.aberta and isinstance(self.prazo, dt.date) and self.prazo < hoje


CAMPOS_GRAVAVEIS = [f.name for f in fields(Ocorrencia) if f.name != "linha"]


@dataclass
class Equipamento:
    nome: str
    local: str
    categoria: str = ""
    patrimonio: str = ""
    proxima_preventiva: dt.date | None = None
    linha: int = 0

    @property
    def chave(self) -> tuple[str, str]:
        return (chave_texto(self.nome), chave_texto(self.local))


@dataclass
class Cadastros:
    equipamentos: list[Equipamento] = field(default_factory=list)
    locais: list[str] = field(default_factory=list)
    responsaveis: list[str] = field(default_factory=list)

    def equipamento(self, nome: str, local: str) -> Equipamento | None:
        k = (chave_texto(nome), chave_texto(local))
        for e in self.equipamentos:
            if e.chave == k:
                return e
        return None


@dataclass
class RegistroHistorico:
    quando: str
    usuario: str
    codigo: str
    equipamento: str
    local: str
    campo: str
    antes: str
    depois: str


# ---------------------------------------------------------------------------
# Normalizacao de textos
# ---------------------------------------------------------------------------
def limpar(texto) -> str:
    if texto is None:
        return ""
    return re.sub(r"\s+", " ", str(texto)).strip()


def sem_acento(texto: str) -> str:
    return "".join(c for c in unicodedata.normalize("NFD", texto)
                   if unicodedata.category(c) != "Mn")


def chave_texto(texto: str) -> str:
    return sem_acento(limpar(texto)).lower()


_LOCAIS = {
    "sala administracao ( diretoria )": "Sala Administração (Diretoria)",
    "sala administracao (diretoria)": "Sala Administração (Diretoria)",
    "sala laboratorio ( diretoria)": "Laboratório (Diretoria)",
    "sala laboratorio (diretoria)": "Laboratório (Diretoria)",
    "laboratorio via umida": "Laboratório Via Úmida",
    "laboratorial via umida": "Laboratório Via Úmida",
    "sala quente": "Sala Quente",
    "sala instrumental": "Sala Instrumental",
    "sala operacao": "Sala Operação",
    "sala reunia": "Sala de Reunião",
    "sala reuniao": "Sala de Reunião",
    "vestiario geral": "Vestiário Geral",
    "areas internas ( banheiros )": "Áreas internas (Banheiros)",
    "areas internas (banheiros)": "Áreas internas (Banheiros)",
    "areas internas": "Áreas internas",
}

_EQUIP = {
    "lampadas": "Lâmpadas", "luzes": "Lâmpadas", "teto": "Teto", "porta": "Porta",
    "mesa": "Mesa", "vaso sanitario": "Vaso sanitário",
    "fechadura banheiro": "Fechadura do banheiro",
    "chapa de aquecimento": "Chapa de aquecimento",
    "cep ela motor da capela/exaustao no 07": "Motor da capela/exaustão nº 07",
    "cep ela motor da capela/exaustao nº 07": "Motor da capela/exaustão nº 07",
}


def normalizar_local(texto: str) -> str:
    t = limpar(texto)
    return _LOCAIS.get(chave_texto(t), t)


def normalizar_equipamento(texto: str) -> str:
    t = limpar(texto)
    k = chave_texto(t)
    if k in _EQUIP:
        return _EQUIP[k]
    m = re.match(r"^ar[\s-]*condicionado\s*(.*)$", t, re.IGNORECASE)
    if m:
        cod = m.group(1).strip().upper()
        cod = re.sub(r"^([A-Z]+)\s*-?\s*(\d+)$", r"\1-\2", cod)
        cod = re.sub(r"-(\d)$", r"-0\1", cod)
        return f"Ar-condicionado {cod}".strip()
    return t


# ---------------------------------------------------------------------------
# Inferencias para a carga inicial
# ---------------------------------------------------------------------------
def inferir_status(obs: str) -> str:
    k = chave_texto(obs)
    if not k:
        return "Aberto"
    if "resolvid" in k:
        return "Resolvido"
    if "agenda" in k:
        return "Agendado"
    if "falta compra" in k or "peca" in k:
        return "Aguardando peça"
    if "secar" in k or "tempo" in k:
        return "Aguardando condição"
    if "cotacao" in k or "dps" in k or "cotac" in k:
        return "Aguardando cotação"
    return "Em andamento"


def inferir_tipo(descricao: str) -> str:
    return "Preventiva" if "preventiva" in chave_texto(descricao) and \
        "quebrad" not in chave_texto(descricao) and "liga" not in chave_texto(descricao) \
        else "Corretiva"


def inferir_categoria(equipamento: str, descricao: str = "") -> str:
    k = chave_texto(equipamento)
    if "ar-condicionado" in k or "ar condicionado" in k:
        return "Ar-condicionado"
    if "capela" in k or "exaust" in k:
        return "Exaustão"
    if "lampad" in k or "luz" in k or "luzes" in k:
        return "Elétrica"
    if "mesa" in k and "energia" in chave_texto(descricao):
        return "Elétrica"
    if "vaso" in k or "descarga" in k or "pia" in k or "torneira" in k:
        return "Hidráulica"
    if "teto" in k or "porta" in k or "fechadura" in k or "parede" in k or "piso" in k:
        return "Predial"
    if "chapa" in k or "estufa" in k or "balanca" in k:
        return "Laboratório"
    if "mesa" in k or "cadeira" in k or "armario" in k:
        return "Mobiliário"
    return "Outros"


def inferir_responsavel(obs: str) -> str:
    k = chave_texto(obs)
    if "valtercir" in k:
        return "Valtercir"
    if "fabricante" in k:
        return "Fabricante"
    if "ajudante" in k:
        return "Ajudante"
    return ""


def inferir_custo(obs: str) -> float | None:
    m = re.search(r"R\$\s*([\d.]+,\d{2}|[\d.]+)", obs or "")
    if not m:
        return None
    return float(m.group(1).replace(".", "").replace(",", "."))


def inferir_prioridade(o: Ocorrencia) -> str:
    k = chave_texto(o.descricao + " " + o.equipamento)
    if any(p in k for p in ("acido", "odor", "nao liga", "compressor")):
        return "Alta"
    if o.tipo == "Preventiva" or any(p in k for p in ("lampad", "luz", "mesa", "macaneta")):
        return "Baixa"
    return "Média"


# ---------------------------------------------------------------------------
# Leitura de valores
# ---------------------------------------------------------------------------
def _ler_data(v) -> dt.date | None:
    if isinstance(v, float):
        return serial_to_date(v)
    if isinstance(v, str):
        t = v.strip()
        for fmt in ("%d/%m/%Y", "%d/%m/%y", "%Y-%m-%d"):
            try:
                return dt.datetime.strptime(t, fmt).date()
            except ValueError:
                pass
    return None


def _ler_prazo(v):
    d = _ler_data(v)
    if d:
        return d
    t = limpar(v)
    return t or None


def _ler_custo(v) -> float | None:
    if isinstance(v, float):
        return v
    if isinstance(v, str) and v.strip():
        try:
            return float(v.replace("R$", "").replace(".", "").replace(",", ".").strip())
        except ValueError:
            return None
    return None


_FOTO_RE = re.compile(r'HYPERLINK\("([^"]+)"', re.IGNORECASE)


def formatar(valor) -> str:
    """Texto amigavel para historico e telas."""
    if valor is None or valor == "":
        return ""
    if isinstance(valor, dt.date):
        return valor.strftime("%d/%m/%Y")
    if isinstance(valor, float):
        return ("R$ " + f"{valor:,.2f}").replace(",", "X").replace(".", ",").replace("X", ".")
    return str(valor)


# ---------------------------------------------------------------------------
# Acesso a planilha
# ---------------------------------------------------------------------------
class BaseManutencao:
    """Le e grava ocorrencias, cadastros e historico numa Pasta."""

    def __init__(self, pasta: Pasta):
        self.pasta = pasta
        nomes = pasta.nomes_das_abas()
        principal = next((n for n in nomes if n.lower().startswith("descritivo")), nomes[0])
        self.indice_principal = nomes.index(principal)
        self.aba: Planilha = pasta.aba(principal)

    # ---- estado ----------------------------------------------------------
    def preparada(self) -> bool:
        return limpar(self.aba.get(f"{COL['codigo']}{LINHA_TITULO}")).upper() == "CÓDIGO" and \
            self.pasta.tem_aba(ABA_CADASTROS) and self.pasta.tem_aba(ABA_HISTORICO)

    def _linha_tem_dados(self, r: int) -> bool:
        for campo in ("data", "local", "equipamento", "descricao", "obs", "codigo"):
            v = self.aba.get(f"{COL[campo]}{r}")
            if v not in (None, "") and limpar(v) != "":
                return True
        return False

    def linhas_de_dados(self) -> list[int]:
        return [r for r in self.aba.rows() if r >= PRIMEIRA_LINHA and self._linha_tem_dados(r)]

    def ultima_linha(self) -> int:
        linhas = self.linhas_de_dados()
        return linhas[-1] if linhas else PRIMEIRA_LINHA - 1

    # ---- ocorrencias -----------------------------------------------------
    def ler(self, r: int) -> Ocorrencia:
        a = self.aba
        g = lambda campo: a.get(f"{COL[campo]}{r}")
        foto = ""
        f = a.get_formula(f"{COL['foto']}{r}")
        if f:
            m = _FOTO_RE.search(f)
            foto = m.group(1) if m else ""
        elif g("foto"):
            foto = limpar(g("foto"))
        return Ocorrencia(
            linha=r,
            data=_ler_data(g("data")),
            local=limpar(g("local")),
            equipamento=limpar(g("equipamento")),
            descricao=limpar(g("descricao")),
            prazo=_ler_prazo(g("prazo")),
            obs=limpar(g("obs")),
            codigo=limpar(g("codigo")),
            status=limpar(g("status")) or "",
            prioridade=limpar(g("prioridade")),
            tipo=limpar(g("tipo")),
            categoria=limpar(g("categoria")),
            responsavel=limpar(g("responsavel")),
            ultima_visita=_ler_data(g("ultima_visita")),
            conclusao=_ler_data(g("conclusao")),
            custo=_ler_custo(g("custo")),
            proxima_preventiva=_ler_data(g("proxima_preventiva")),
            foto=foto,
        )

    def ocorrencias(self) -> list[Ocorrencia]:
        return [self.ler(r) for r in self.linhas_de_dados()]

    def por_codigo(self, codigo: str) -> Ocorrencia | None:
        for o in self.ocorrencias():
            if o.codigo == codigo:
                return o
        return None

    def proximo_codigo(self) -> str:
        nums = [int(m.group(1)) for o in self.ocorrencias()
                if (m := re.match(r"OC-(\d+)$", o.codigo))]
        return f"OC-{(max(nums) + 1 if nums else 1):04d}"

    # ---- estilos ---------------------------------------------------------
    def _estilos_base(self) -> dict[str, int]:
        """Estilos tirados das proprias celulas da planilha."""
        a, est = self.aba, self.pasta.estilos
        r = PRIMEIRA_LINHA
        texto = a.get_style(f"K{r}") or a.get_style(f"M{r}")
        data = a.get_style(f"J{r}") or texto
        if est.fill_rgb(texto) and est.fill_rgb(texto).upper() == AMARELO:
            texto = est.with_fill(texto, None, base_fill=est.fill_id_of(data))
        return {
            "titulo": a.get_style(f"M{LINHA_TITULO}"),
            "titulo2": a.get_style(f"M{LINHA_TITULO_2}"),
            "texto": texto,
            "data": data,
            "moeda": est.with_numfmt(texto, '"R$" #,##0.00'),
        }

    def _estilo_coluna_nova(self, tipo: str, base: dict[str, int]) -> int:
        return {"texto": base["texto"], "data": base["data"], "moeda": base["moeda"]}[tipo]

    def _pintar_resolvido(self, r: int, resolvido: bool):
        est = self.pasta.estilos
        for col in ("M", "N", "O"):
            ref = f"{col}{r}"
            s = self.aba.get_style(ref)
            atual = (est.fill_rgb(s) or "").upper()
            if resolvido and atual != AMARELO:
                self.aba.set_style(ref, est.with_fill(s, AMARELO))
            elif not resolvido and atual == AMARELO:
                base_fill = est.fill_id_of(self.aba.get_style(f"K{r}"))
                self.aba.set_style(ref, est.with_fill(s, None, base_fill=base_fill))

    # ---- gravacao de celulas ---------------------------------------------
    def _valor_para_celula(self, campo: str, valor):
        if campo == "foto":
            if not valor:
                return None
            caminho = valor.replace("/", "\\")
            return Formula(f'HYPERLINK("{caminho}","ver foto")', "ver foto")
        if campo == "prazo" and isinstance(valor, str) and not valor:
            return None
        return valor

    def _gravar_campo(self, r: int, campo: str, valor):
        ref = f"{COL[campo]}{r}"
        est = self.pasta.estilos
        estilo = self.aba.get_style(ref)
        if isinstance(valor, dt.date) and not est.is_date(estilo):
            self.aba.set_style(ref, est.with_numfmt(estilo, "dd/mm/yyyy"))
        elif isinstance(valor, str) and campo in CAMPOS_DATA | {"prazo"} and est.is_date(estilo):
            self.aba.set_style(ref, est.with_numfmt(estilo, None))
        elif campo == "custo" and valor is not None and "#,##0" not in est.numfmt_code(estilo):
            self.aba.set_style(ref, est.with_numfmt(estilo, '"R$" #,##0.00'))
        self.aba.set(ref, self._valor_para_celula(campo, valor))

    def _nova_linha(self) -> int:
        ultima = self.ultima_linha()
        nova = ultima + 1
        modelo = ultima if ultima >= PRIMEIRA_LINHA else PRIMEIRA_LINHA
        self.aba.copy_row_format(modelo, nova, TODAS_COLUNAS_LINHA)
        for a, b in MESCLAGENS_LINHA:
            self.aba.merge(f"{a}{nova}:{b}{nova}")
        self._pintar_resolvido(nova, False)
        self._atualizar_impressao()
        return nova

    def _atualizar_impressao(self):
        ultima = max(self.ultima_linha(), PRIMEIRA_LINHA)
        self.pasta.definir_area_impressao(self.indice_principal, f"A1:{ULTIMA_COLUNA}{ultima}")
        self.aba.update_dimension(ULTIMA_COLUNA)

    # ---- historico -------------------------------------------------------
    def _registrar(self, registros: list[RegistroHistorico]):
        if not registros:
            return
        h = self.pasta.aba(ABA_HISTORICO)
        r = max([2] + [x + 1 for x in h.rows() if x >= 2 and h.get(f"A{x}")])
        for reg in registros:
            for col, valor in zip("ABCDEFGH", (reg.quando, reg.usuario, reg.codigo,
                                              reg.equipamento, reg.local, reg.campo,
                                              reg.antes, reg.depois)):
                h.set(f"{col}{r}", valor)
            r += 1

    def historico(self, codigo: str | None = None) -> list[RegistroHistorico]:
        if not self.pasta.tem_aba(ABA_HISTORICO):
            return []
        h = self.pasta.aba(ABA_HISTORICO)
        out = []
        for r in h.rows():
            if r < 2 or not h.get(f"A{r}"):
                continue
            vals = [limpar(h.get(f"{c}{r}")) for c in "ABCDEFGH"]
            reg = RegistroHistorico(*vals)
            if codigo is None or reg.codigo == codigo:
                out.append(reg)
        return out

    # ---- operacao principal ----------------------------------------------
    def salvar_ocorrencia(self, nova: Ocorrencia, usuario: str,
                          agora: dt.datetime | None = None) -> Ocorrencia:
        """Grava uma ocorrencia nova (sem codigo) ou atualiza pelo codigo."""
        agora = agora or dt.datetime.now()
        quando = agora.strftime("%d/%m/%Y %H:%M")
        nova = replace(nova)
        nova.local = normalizar_local(nova.local)
        nova.equipamento = limpar(nova.equipamento)
        antiga = self.por_codigo(nova.codigo) if nova.codigo else None
        registros = []
        if antiga is None:
            r = self._nova_linha()
            nova.codigo = nova.codigo or self.proximo_codigo()
            nova.linha = r
            for campo in CAMPOS_GRAVAVEIS:
                valor = getattr(nova, campo)
                if valor not in (None, ""):
                    self._gravar_campo(r, campo, valor)
            registros.append(RegistroHistorico(quando, usuario, nova.codigo, nova.equipamento,
                                               nova.local, "Ocorrência criada", "",
                                               nova.descricao))
        else:
            r = antiga.linha
            nova.linha = r
            for campo in CAMPOS_GRAVAVEIS:
                antes, depois = getattr(antiga, campo), getattr(nova, campo)
                if formatar(antes) != formatar(depois):
                    self._gravar_campo(r, campo, depois)
                    registros.append(RegistroHistorico(
                        quando, usuario, nova.codigo, nova.equipamento, nova.local,
                        NOMES_CAMPOS[campo], formatar(antes), formatar(depois)))
        self._pintar_resolvido(r, nova.status == "Resolvido")
        self._registrar(registros)
        self._atualizar_impressao()
        return nova

    # ---- cadastros -------------------------------------------------------
    def cadastros(self) -> Cadastros:
        cad = Cadastros()
        if not self.pasta.tem_aba(ABA_CADASTROS):
            return cad
        c = self.pasta.aba(ABA_CADASTROS)
        for r in c.rows():
            if r < 2:
                continue
            nome = limpar(c.get(f"A{r}"))
            if nome:
                cad.equipamentos.append(Equipamento(
                    nome=nome, local=limpar(c.get(f"B{r}")), categoria=limpar(c.get(f"C{r}")),
                    patrimonio=limpar(c.get(f"D{r}")),
                    proxima_preventiva=_ler_data(c.get(f"E{r}")), linha=r))
            loc = limpar(c.get(f"G{r}"))
            if loc:
                cad.locais.append(loc)
            resp = limpar(c.get(f"I{r}"))
            if resp:
                cad.responsaveis.append(resp)
        return cad

    def salvar_equipamento(self, eq: Equipamento, usuario: str,
                           agora: dt.datetime | None = None) -> Equipamento:
        agora = agora or dt.datetime.now()
        c = self.pasta.aba(ABA_CADASTROS)
        cad = self.cadastros()
        existente = cad.equipamento(eq.nome, eq.local)
        estilo_data = self._estilos_base()["data"]
        if existente:
            r = existente.linha
            mudou = formatar(existente.proxima_preventiva) != formatar(eq.proxima_preventiva) or \
                existente.categoria != eq.categoria or existente.patrimonio != eq.patrimonio
        else:
            usadas = [x for x in c.rows() if x >= 2 and c.get(f"A{x}")]
            r = (max(usadas) + 1) if usadas else 2
            mudou = True
        c.set(f"A{r}", eq.nome)
        c.set(f"B{r}", eq.local)
        c.set(f"C{r}", eq.categoria)
        c.set(f"D{r}", eq.patrimonio)
        c.set(f"E{r}", eq.proxima_preventiva, style=estilo_data if eq.proxima_preventiva else None)
        if eq.local and chave_texto(eq.local) not in {chave_texto(x) for x in cad.locais}:
            self._adicionar_lista(c, "G", eq.local)
        eq.linha = r
        if mudou:
            self._registrar([RegistroHistorico(
                agora.strftime("%d/%m/%Y %H:%M"), usuario, "", eq.nome, eq.local,
                "Equipamento " + ("atualizado" if existente else "cadastrado"), "",
                f"Categoria: {eq.categoria}; Próxima preventiva: {formatar(eq.proxima_preventiva)}")])
        return eq

    def adicionar_responsavel(self, nome: str):
        nome = limpar(nome)
        if not nome:
            return
        cad = self.cadastros()
        if chave_texto(nome) in {chave_texto(x) for x in cad.responsaveis}:
            return
        self._adicionar_lista(self.pasta.aba(ABA_CADASTROS), "I", nome)

    def adicionar_local(self, nome: str):
        nome = normalizar_local(nome)
        if not nome:
            return
        if chave_texto(nome) in {chave_texto(x) for x in self.cadastros().locais}:
            return
        self._adicionar_lista(self.pasta.aba(ABA_CADASTROS), "G", nome)

    @staticmethod
    def _adicionar_lista(c: Planilha, col: str, valor: str):
        usadas = [x for x in c.rows() if x >= 2 and c.get(f"{col}{x}")]
        r = (max(usadas) + 1) if usadas else 2
        c.set(f"{col}{r}", valor)

    # ---- preparacao (carga inicial) --------------------------------------
    def preparar(self, usuario: str = "sistema", agora: dt.datetime | None = None) -> list[str]:
        """Deixa a planilha pronta para o programa. Pode rodar varias vezes.

        Retorna uma lista de mensagens do que foi feito.
        """
        agora = agora or dt.datetime.now()
        feito = []
        a = self.aba
        base = self._estilos_base()

        # 1. cabecalhos e larguras das colunas novas
        if limpar(a.get(f"{COL['codigo']}{LINHA_TITULO}")).upper() != "CÓDIGO":
            for campo, col, titulo, largura, _ in COLUNAS_NOVAS:
                a.set(f"{col}{LINHA_TITULO}", titulo, style=base["titulo"])
                a.set(f"{col}{LINHA_TITULO_2}", None, style=base["titulo2"])
                a.merge(f"{col}{LINHA_TITULO}:{col}{LINHA_TITULO_2}")
                a.set_col_width(col, largura)
            a.set_fit_to_width()
            feito.append(f"{len(COLUNAS_NOVAS)} colunas novas criadas (R a {ULTIMA_COLUNA}).")

        # 2. listas suspensas no Excel para manter o padrao
        fim = 2000
        a.set_list_validation(f"{COL['status']}{PRIMEIRA_LINHA}:{COL['status']}{fim}", STATUS)
        a.set_list_validation(f"{COL['prioridade']}{PRIMEIRA_LINHA}:{COL['prioridade']}{fim}", PRIORIDADES)
        a.set_list_validation(f"{COL['tipo']}{PRIMEIRA_LINHA}:{COL['tipo']}{fim}", TIPOS)
        a.set_list_validation(f"{COL['categoria']}{PRIMEIRA_LINHA}:{COL['categoria']}{fim}", CATEGORIAS)

        # 3. abas auxiliares
        criou_cad = not self.pasta.tem_aba(ABA_CADASTROS)
        if criou_cad:
            c = self.pasta.adicionar_aba(ABA_CADASTROS)
            for col, titulo, larg in (("A", "EQUIPAMENTO", 32), ("B", "LOCAL", 28),
                                      ("C", "CATEGORIA", 16), ("D", "PATRIMÔNIO", 14),
                                      ("E", "PRÓXIMA PREVENTIVA", 14), ("G", "LOCAIS", 28),
                                      ("I", "RESPONSÁVEIS", 20)):
                c.set(f"{col}1", titulo, style=base["titulo"])
                c.set_col_width(col, larg)
            c.set_col_width("F", 3)
            c.set_col_width("H", 3)
            feito.append("Aba Cadastros criada.")
        if not self.pasta.tem_aba(ABA_HISTORICO):
            h = self.pasta.adicionar_aba(ABA_HISTORICO)
            for col, titulo, larg in HIST_COLUNAS:
                h.set(f"{col}1", titulo, style=base["titulo"])
                h.set_col_width(col, larg)
            feito.append("Aba Histórico criada.")

        # 4. linhas existentes: limpar nomes, preencher colunas novas
        quando = agora.strftime("%d/%m/%Y %H:%M")
        registros = []
        cad = self.cadastros()
        proximo = None
        preenchidas = 0
        for r in self.linhas_de_dados():
            o = self.ler(r)
            if o.codigo:
                continue
            if proximo is None:
                proximo = int(self.proximo_codigo()[3:])
            preenchidas += 1
            # estilos das colunas novas nesta linha
            for campo, col, _, _, tipo in COLUNAS_NOVAS:
                a.set_style(f"{col}{r}", self._estilo_coluna_nova(tipo, base))
            local_n = normalizar_local(o.local)
            equip_n = normalizar_equipamento(o.equipamento)
            if local_n != a.get(f"{COL['local']}{r}"):
                a.set(f"{COL['local']}{r}", local_n)
            if equip_n != a.get(f"{COL['equipamento']}{r}"):
                a.set(f"{COL['equipamento']}{r}", equip_n)
            for campo in ("descricao", "obs"):
                bruto = a.get(f"{COL[campo]}{r}")
                if isinstance(bruto, str) and bruto != limpar(bruto):
                    a.set(f"{COL[campo]}{r}", limpar(bruto))
            o.local, o.equipamento = local_n, equip_n
            o.codigo = f"OC-{proximo:04d}"
            proximo += 1
            o.status = o.status if o.status in STATUS else inferir_status(o.obs)
            o.tipo = o.tipo or inferir_tipo(o.descricao)
            o.categoria = o.categoria or inferir_categoria(o.equipamento, o.descricao)
            o.responsavel = o.responsavel or inferir_responsavel(o.obs)
            o.custo = o.custo if o.custo is not None else inferir_custo(o.obs)
            o.prioridade = o.prioridade or inferir_prioridade(o)
            if o.status == "Resolvido" and not o.conclusao and isinstance(o.prazo, dt.date):
                o.conclusao = o.prazo
            if o.tipo == "Preventiva" and o.aberta and isinstance(o.prazo, dt.date):
                o.proxima_preventiva = o.proxima_preventiva or o.prazo
            for campo in ("codigo", "status", "prioridade", "tipo", "categoria",
                          "responsavel", "conclusao", "custo", "proxima_preventiva"):
                valor = getattr(o, campo)
                if valor not in (None, ""):
                    self._gravar_campo(r, campo, valor)
            self._pintar_resolvido(r, o.status == "Resolvido")
            registros.append(RegistroHistorico(quando, usuario, o.codigo, o.equipamento, o.local,
                                               "Carga inicial", "", f"Status: {o.status}"))
            # cadastros
            if o.equipamento and not cad.equipamento(o.equipamento, o.local):
                eq = Equipamento(o.equipamento, o.local, o.categoria,
                                 proxima_preventiva=o.proxima_preventiva)
                self._salvar_equipamento_silencioso(eq, base)
                cad.equipamentos.append(eq)
            elif o.proxima_preventiva:
                eq = cad.equipamento(o.equipamento, o.local)
                if eq and not eq.proxima_preventiva:
                    eq.proxima_preventiva = o.proxima_preventiva
                    self._salvar_equipamento_silencioso(eq, base)
            if o.local and chave_texto(o.local) not in {chave_texto(x) for x in cad.locais}:
                self._adicionar_lista(self.pasta.aba(ABA_CADASTROS), "G", o.local)
                cad.locais.append(o.local)
            if o.responsavel and chave_texto(o.responsavel) not in {chave_texto(x) for x in cad.responsaveis}:
                self._adicionar_lista(self.pasta.aba(ABA_CADASTROS), "I", o.responsavel)
                cad.responsaveis.append(o.responsavel)
        if preenchidas:
            feito.append(f"{preenchidas} ocorrências receberam código, status e demais colunas.")
        self._registrar(registros)
        self._atualizar_impressao()
        return feito

    def _salvar_equipamento_silencioso(self, eq: Equipamento, base: dict[str, int]):
        c = self.pasta.aba(ABA_CADASTROS)
        if eq.linha:
            r = eq.linha
        else:
            usadas = [x for x in c.rows() if x >= 2 and c.get(f"A{x}")]
            r = (max(usadas) + 1) if usadas else 2
            eq.linha = r
        c.set(f"A{r}", eq.nome)
        c.set(f"B{r}", eq.local)
        c.set(f"C{r}", eq.categoria)
        c.set(f"D{r}", eq.patrimonio)
        c.set(f"E{r}", eq.proxima_preventiva, style=base["data"] if eq.proxima_preventiva else None)
