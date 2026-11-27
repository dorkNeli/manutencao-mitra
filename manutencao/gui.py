"""Telas do Controle de Manutencao (Tkinter)."""
from __future__ import annotations

import datetime as dt
import os
import subprocess
import sys
import tkinter as tk
import traceback
from dataclasses import replace
from tkinter import filedialog, messagebox, ttk

from . import arquivo
from .arquivo import PlanilhaAberta, Sistema
from .dados import (CATEGORIAS, NOMES_CAMPOS, PRIORIDADES, STATUS, TIPOS, Equipamento,
                    Ocorrencia, chave_texto, formatar, inferir_categoria, limpar,
                    normalizar_equipamento, normalizar_local)
from .relatorio import MESES, gerar_pdf, resumo_do_mes

VERSAO = "1.0"

# Cores Mitra / MSK
VERMELHO = "#9E1C1E"
VERMELHO_ESCURO = "#7D1517"
VERMELHO_CLARO = "#F9E3E3"
ROSA = "#FDF5F5"
TEXTO = "#333333"
MUDO = "#6B6B6B"
LINHA = "#DCDCDC"
ALT = "#F4F4F4"
BRANCO = "#FFFFFF"
VERDE = "#2E7D32"
AMBAR = "#D08A00"
AZUL = "#1F6FB2"

FONTE = "Segoe UI" if sys.platform == "win32" else "DejaVu Sans"


def abrir_arquivo(caminho: str):
    if sys.platform == "win32":
        os.startfile(caminho)  # noqa: S606
    elif sys.platform == "darwin":
        subprocess.Popen(["open", caminho])
    else:
        subprocess.Popen(["xdg-open", caminho])


def registrar_erro():
    try:
        with open(os.path.join(arquivo.pasta_do_programa(), "erros.log"), "a", encoding="utf-8") as f:
            f.write(f"\n--- {dt.datetime.now():%d/%m/%Y %H:%M:%S} ---\n")
            f.write(traceback.format_exc())
    except OSError:
        pass


def ler_data(texto: str) -> dt.date | None:
    t = (texto or "").strip()
    if not t:
        return None
    for fmt in ("%d/%m/%Y", "%d/%m/%y", "%d%m%Y"):
        try:
            return dt.datetime.strptime(t, fmt).date()
        except ValueError:
            pass
    raise ValueError(t)


def ler_valor(texto: str) -> float | None:
    t = (texto or "").replace("R$", "").strip()
    if not t:
        return None
    if "," in t:
        t = t.replace(".", "").replace(",", ".")
    return float(t)


def valor_br(v: float | None) -> str:
    if v is None:
        return ""
    return f"{v:,.2f}".replace(",", "X").replace(".", ",").replace("X", ".")


# ---------------------------------------------------------------------------
# Estilo
# ---------------------------------------------------------------------------
def configurar_estilo(root: tk.Tk):
    st = ttk.Style(root)
    st.theme_use("clam")
    root.option_add("*Font", (FONTE, 10))
    root.option_add("*TCombobox*Listbox.font", (FONTE, 10))
    root.option_add("*TCombobox*Listbox.selectBackground", VERMELHO)
    st.configure(".", background=BRANCO, foreground=TEXTO, font=(FONTE, 10))
    st.configure("TFrame", background=BRANCO)
    st.configure("TLabel", background=BRANCO, foreground=TEXTO)
    st.configure("Mudo.TLabel", foreground=MUDO, font=(FONTE, 9))
    st.configure("Campo.TLabel", foreground="#555555", font=(FONTE, 9, "bold"))
    st.configure("Titulo.TLabel", font=(FONTE, 12, "bold"))
    st.configure("Erro.TLabel", foreground=VERMELHO, font=(FONTE, 9))
    st.configure("TEntry", fieldbackground=BRANCO, bordercolor="#B9B9B9", lightcolor="#B9B9B9",
                 padding=5)
    st.map("TEntry", bordercolor=[("focus", VERMELHO)], lightcolor=[("focus", VERMELHO)])
    st.configure("TCombobox", fieldbackground=BRANCO, background=BRANCO, bordercolor="#B9B9B9",
                 arrowcolor="#555555", padding=4)
    st.map("TCombobox", fieldbackground=[("readonly", BRANCO)],
           bordercolor=[("focus", VERMELHO)], selectbackground=[("readonly", BRANCO)],
           selectforeground=[("readonly", TEXTO)])
    # botoes
    st.configure("Primario.TButton", background=VERMELHO, foreground=BRANCO, bordercolor=VERMELHO,
                 focuscolor=VERMELHO, font=(FONTE, 10, "bold"), padding=(14, 7))
    st.map("Primario.TButton", background=[("active", VERMELHO_ESCURO), ("disabled", "#C9A2A3")])
    st.configure("Secundario.TButton", background=BRANCO, foreground=VERMELHO, bordercolor=VERMELHO,
                 focuscolor=BRANCO, font=(FONTE, 10, "bold"), padding=(12, 6))
    st.map("Secundario.TButton", background=[("active", ROSA)])
    st.configure("Neutro.TButton", background=BRANCO, foreground="#444444", bordercolor="#B9B9B9",
                 focuscolor=BRANCO, font=(FONTE, 10, "bold"), padding=(12, 6))
    st.map("Neutro.TButton", background=[("active", ALT)])
    st.configure("Pequeno.TButton", background=BRANCO, foreground=VERMELHO, bordercolor="#B9B9B9",
                 focuscolor=BRANCO, font=(FONTE, 9), padding=(6, 3))
    # tabela
    st.configure("Treeview", background=BRANCO, fieldbackground=BRANCO, foreground=TEXTO,
                 rowheight=30, bordercolor=LINHA, font=(FONTE, 10))
    st.configure("Treeview.Heading", background="#F0F0F0", foreground="#444444",
                 font=(FONTE, 10, "bold"), relief="flat", padding=(6, 6))
    st.map("Treeview", background=[("selected", VERMELHO_CLARO)], foreground=[("selected", TEXTO)])
    st.map("Treeview.Heading", background=[("active", "#E6E6E6")])
    st.configure("Vertical.TScrollbar", background="#E0E0E0", troughcolor=BRANCO, bordercolor=BRANCO,
                 arrowcolor="#777777")


class Placeholder(ttk.Entry):
    """Campo de texto com dica em cinza quando vazio."""

    def __init__(self, master, dica: str, **kw):
        self.var = kw.pop("textvariable", None) or tk.StringVar()
        super().__init__(master, textvariable=self.var, **kw)
        self.dica = dica
        self._mostrando = False
        self.bind("<FocusIn>", self._entrar)
        self.bind("<FocusOut>", self._sair)
        self._sair()

    def _entrar(self, _=None):
        if self._mostrando:
            self._mostrando = False
            self.var.set("")
            self.configure(foreground=TEXTO)

    def _sair(self, _=None):
        if not self.var.get():
            self._mostrando = True
            self.var.set(self.dica)
            self.configure(foreground="#9A9A9A")

    def valor(self) -> str:
        return "" if self._mostrando else self.var.get()


class CampoData(ttk.Frame):
    """Entrada de data dd/mm/aaaa com botao Hoje."""

    def __init__(self, master, valor=None, permite_texto: str | None = None):
        super().__init__(master)
        self.var = tk.StringVar(value=formatar(valor) if valor else "")
        self.permite_texto = permite_texto
        self.entry = ttk.Entry(self, textvariable=self.var, width=14)
        self.entry.pack(side="left", fill="x", expand=True)
        ttk.Button(self, text="Hoje", style="Pequeno.TButton", width=6,
                   command=lambda: self.var.set(dt.date.today().strftime("%d/%m/%Y"))
                   ).pack(side="left", padx=(6, 0))

    def valor(self):
        t = self.var.get().strip()
        if self.permite_texto and t == self.permite_texto:
            return t
        return ler_data(t)


# ---------------------------------------------------------------------------
# Janela principal
# ---------------------------------------------------------------------------
class App(tk.Tk):
    def __init__(self):
        super().__init__()
        self.withdraw()
        self.title("Controle de Manutenção — Mitra Itaguaí")
        configurar_estilo(self)
        self.configure(background=BRANCO)
        self._icone()
        self.report_callback_exception = self._erro_callback
        self.sistema: Sistema | None = None
        if not self._iniciar_sistema():
            self.destroy()
            return
        self._montar()
        self.atualizar()
        self.geometry("1280x760")
        self.minsize(1100, 620)
        self.deiconify()
        self.after(100, self._centralizar)

    # ---- inicio ----------------------------------------------------------
    def _icone(self):
        try:
            if sys.platform == "win32":
                self.iconbitmap(default=arquivo.recurso("icone.ico"))
            else:
                self._img_icone = tk.PhotoImage(file=arquivo.recurso("icone.png"))
                self.iconphoto(True, self._img_icone)
        except Exception:
            pass

    def _centralizar(self):
        self.update_idletasks()
        w, h = self.winfo_width(), self.winfo_height()
        x = max(0, (self.winfo_screenwidth() - w) // 2)
        y = max(0, (self.winfo_screenheight() - h) // 3)
        self.geometry(f"+{x}+{y}")

    def _erro_callback(self, exc, val, tb):
        registrar_erro()
        traceback.print_exception(exc, val, tb)
        messagebox.showerror("Erro", f"Algo deu errado:\n\n{val}\n\nOs detalhes foram salvos em erros.log.",
                             parent=self)

    def _iniciar_sistema(self) -> bool:
        cfg = arquivo.Config()
        caminho = cfg.planilha
        if not caminho or not os.path.exists(caminho):
            caminho = arquivo.procurar_planilha([arquivo.pasta_do_programa(), arquivo.PASTA_PADRAO,
                                                 os.path.dirname(arquivo.pasta_do_programa())])
        if not caminho:
            messagebox.showinfo("Controle de Manutenção",
                                "Escolha a planilha de manutenção (arquivo .xlsx).")
            caminho = filedialog.askopenfilename(
                title="Escolha a planilha de manutenção",
                initialdir=arquivo.PASTA_PADRAO if os.path.isdir(arquivo.PASTA_PADRAO) else None,
                filetypes=[("Planilha Excel", "*.xlsx")])
            if not caminho:
                return False
        if cfg.planilha != caminho:
            cfg.planilha = caminho
        try:
            self.sistema = Sistema(caminho)
        except Exception as e:  # noqa: BLE001
            registrar_erro()
            messagebox.showerror("Controle de Manutenção", f"Não consegui abrir a planilha:\n{caminho}\n\n{e}")
            cfg.planilha = ""
            return False
        if self.sistema.precisa_preparar():
            ok = messagebox.askyesno(
                "Preparar planilha",
                "Esta planilha ainda não está preparada para o programa.\n\n"
                "Vou acrescentar as colunas novas (Código, Status, Última visita etc.), "
                "as abas Cadastros e Histórico e preencher as ocorrências que já existem.\n\n"
                "Antes disso faço um backup na pasta 'backup'. Posso continuar?")
            if not ok:
                return False
            while True:
                try:
                    feito = self.sistema.preparar()
                    messagebox.showinfo("Planilha preparada", "\n".join(feito) or "Nada a fazer.")
                    break
                except PlanilhaAberta:
                    if not messagebox.askretrycancel(
                            "Planilha aberta", "Feche a planilha no Excel e clique em Repetir."):
                        return False
        return True

    # ---- layout ----------------------------------------------------------
    def _montar(self):
        # topo vermelho
        topo = tk.Frame(self, bg=VERMELHO, height=78)
        topo.pack(fill="x")
        caixa_logo = tk.Frame(topo, bg=BRANCO, padx=8, pady=4)
        caixa_logo.pack(side="left", padx=(18, 14), pady=10)
        try:
            self._img_logo = tk.PhotoImage(file=arquivo.recurso("logo.png")).subsample(2, 2)
            tk.Label(caixa_logo, image=self._img_logo, bg=BRANCO).pack()
        except Exception:
            tk.Label(caixa_logo, text="MSK", fg=VERMELHO, bg=BRANCO, font=(FONTE, 18, "bold")).pack()
        txt = tk.Frame(topo, bg=VERMELHO)
        txt.pack(side="left")
        tk.Label(txt, text="Controle de Manutenção", fg=BRANCO, bg=VERMELHO,
                 font=(FONTE, 17, "bold")).pack(anchor="w")
        tk.Label(txt, text="Unidade Mitra Itaguaí · Galpão Geral", fg="#F3DADA", bg=VERMELHO,
                 font=(FONTE, 10)).pack(anchor="w")
        direita = tk.Frame(topo, bg=VERMELHO)
        direita.pack(side="right", padx=18)
        self.lbl_arquivo = tk.Label(direita, text="", fg="#F3DADA", bg=VERMELHO, font=(FONTE, 9),
                                    justify="right")
        self.lbl_arquivo.pack(anchor="e")
        links = tk.Frame(direita, bg=VERMELHO)
        links.pack(anchor="e", pady=(6, 0))
        for texto, cmd in (("Abrir planilha", self.abrir_planilha), ("Histórico", self.historico)):
            b = tk.Label(links, text=texto, fg=VERMELHO, bg=BRANCO, font=(FONTE, 9, "bold"),
                         padx=10, pady=3, cursor="hand2")
            b.pack(side="right", padx=(6, 0))
            b.bind("<Button-1>", lambda e, c=cmd: c())

        corpo = ttk.Frame(self, padding=(18, 14, 18, 6))
        corpo.pack(fill="both", expand=True)

        # cartoes de resumo
        cards = ttk.Frame(corpo)
        cards.pack(fill="x", pady=(0, 12))
        self.cards = {}
        for i, (chave, titulo, cor) in enumerate((
                ("abertas", "Ocorrências abertas", LINHA),
                ("vencidas", "Prazo vencido", VERMELHO),
                ("preventivas", "Preventivas em 15 dias", AZUL),
                ("resolvidas", "Resolvidas no mês", VERDE),
                ("gasto", "Gasto no mês", AMBAR))):
            cards.columnconfigure(i, weight=1, uniform="c")
            borda = tk.Frame(cards, bg=LINHA, padx=1, pady=1)
            borda.grid(row=0, column=i, sticky="nsew", padx=(0 if i == 0 else 6, 0))
            tk.Frame(borda, bg=cor, height=4).pack(fill="x")
            interno = tk.Frame(borda, bg=BRANCO, padx=12, pady=8)
            interno.pack(fill="both", expand=True)
            tk.Label(interno, text=titulo, bg=BRANCO, fg=MUDO, font=(FONTE, 9)).pack(anchor="w")
            lbl = tk.Label(interno, text="0", bg=BRANCO, fg=VERMELHO if chave == "vencidas" else TEXTO,
                           font=(FONTE, 20, "bold"))
            lbl.pack(anchor="w")
            self.cards[chave] = lbl

        # barra de filtros
        barra = ttk.Frame(corpo)
        barra.pack(fill="x", pady=(0, 10))
        self.busca = Placeholder(barra, "Buscar equipamento, sala ou código…")
        self.busca.pack(side="left", fill="x", expand=True)
        self.busca.var.trace_add("write", lambda *_: self.preencher_tabela())
        self.filtro_sala = ttk.Combobox(barra, state="readonly", width=22)
        self.filtro_sala.pack(side="left", padx=(8, 0))
        self.filtro_sala.bind("<<ComboboxSelected>>", lambda e: self.preencher_tabela())
        self.filtro_status = ttk.Combobox(barra, state="readonly",
                                          values=["Pendentes", "Prazo vencido", "Resolvidas", "Todas"], width=14)
        self.filtro_status.set("Pendentes")
        self.filtro_status.pack(side="left", padx=(8, 0))
        self.filtro_status.bind("<<ComboboxSelected>>", lambda e: self.preencher_tabela())
        ttk.Button(barra, text="＋ Atualizar / Nova ocorrência", style="Primario.TButton",
                   command=self.abrir_popup).pack(side="left", padx=(10, 0))
        ttk.Button(barra, text="Relatório do mês (PDF)", style="Secundario.TButton",
                   command=self.relatorio).pack(side="left", padx=(8, 0))

        # tabela
        quadro = ttk.Frame(corpo)
        quadro.pack(fill="both", expand=True)
        colunas = [("codigo", "Código", 80), ("prioridade", "Prioridade", 95),
                   ("local", "Local", 190), ("equipamento", "Equipamento", 220),
                   ("descricao", "Ocorrência", 230), ("status", "Status", 150),
                   ("prazo", "Prazo", 95), ("ultima_visita", "Última visita", 112),
                   ("responsavel", "Responsável", 120)]
        self.tabela = ttk.Treeview(quadro, columns=[c[0] for c in colunas], show="headings",
                                   selectmode="browse")
        for chave, titulo, larg in colunas:
            self.tabela.heading(chave, text=titulo, anchor="w",
                                command=lambda c=chave: self._ordenar(c))
            self.tabela.column(chave, width=larg, anchor="w", stretch=chave in ("descricao", "equipamento", "local"))
        sb = ttk.Scrollbar(quadro, orient="vertical", command=self.tabela.yview)
        self.tabela.configure(yscrollcommand=sb.set)
        self.tabela.pack(side="left", fill="both", expand=True)
        sb.pack(side="right", fill="y")
        self.tabela.tag_configure("par", background=ALT)
        self.tabela.tag_configure("vencido", foreground=VERMELHO)
        self.tabela.tag_configure("resolvido", foreground=VERDE)
        self.tabela.tag_configure("cancelado", foreground="#8A8A8A")
        self.tabela.bind("<Double-1>", lambda e: self.abrir_popup(selecionada=True))
        self.tabela.bind("<Return>", lambda e: self.abrir_popup(selecionada=True))
        self._ordem = ("prazo", False)

        rodape = tk.Frame(self, bg="#FAFAFA", highlightthickness=1, highlightbackground=LINHA)
        rodape.pack(fill="x", side="bottom")
        self.lbl_rodape = tk.Label(rodape, text="", bg="#FAFAFA", fg=MUDO, font=(FONTE, 9))
        self.lbl_rodape.pack(side="left", padx=18, pady=6)
        tk.Label(rodape, text=f"Usuário: {self.sistema.usuario} · v{VERSAO}", bg="#FAFAFA", fg=MUDO,
                 font=(FONTE, 9)).pack(side="right", padx=18)

        self.bind_all("<Control-n>", lambda e: self.abrir_popup())

    # ---- dados -----------------------------------------------------------
    def atualizar(self):
        s = self.sistema
        self.ocorrencias = s.base.ocorrencias()
        self.cadastros = s.base.cadastros()
        hoje = dt.date.today()
        locais = sorted({o.local for o in self.ocorrencias if o.local} | set(self.cadastros.locais),
                        key=chave_texto)
        self.filtro_sala["values"] = ["Todas as salas"] + locais
        if not self.filtro_sala.get():
            self.filtro_sala.set("Todas as salas")
        r = resumo_do_mes(self.ocorrencias, hoje.year, hoje.month, hoje)
        self.cards["abertas"]["text"] = str(sum(1 for o in self.ocorrencias if o.aberta))
        self.cards["vencidas"]["text"] = str(sum(1 for o in self.ocorrencias if o.prazo_vencido(hoje)))
        self.cards["preventivas"]["text"] = str(len(self._preventivas_proximas(hoje)))
        self.cards["resolvidas"]["text"] = str(r["resolvidas"])
        self.cards["gasto"]["text"] = formatar(float(r["gasto"]))
        mod = dt.datetime.fromtimestamp(os.path.getmtime(s.caminho))
        self.lbl_arquivo["text"] = (f"Planilha: {os.path.basename(s.caminho)}\n"
                                    f"Último salvamento: {mod:%d/%m/%Y %H:%M}")
        self.preencher_tabela()

    def _preventivas_proximas(self, hoje):
        limite = hoje + dt.timedelta(days=15)
        vistos = set()
        out = []
        for e in self.cadastros.equipamentos:
            if e.proxima_preventiva and e.proxima_preventiva <= limite:
                vistos.add(e.chave)
                out.append(e)
        for o in self.ocorrencias:
            k = (chave_texto(o.equipamento), chave_texto(o.local))
            if o.aberta and o.proxima_preventiva and o.proxima_preventiva <= limite and k not in vistos:
                vistos.add(k)
                out.append(o)
        return out

    def _filtradas(self):
        hoje = dt.date.today()
        termo = chave_texto(self.busca.valor())
        sala = self.filtro_sala.get()
        filtro = self.filtro_status.get()
        out = []
        for o in self.ocorrencias:
            if sala and sala != "Todas as salas" and chave_texto(o.local) != chave_texto(sala):
                continue
            if filtro == "Pendentes" and not o.aberta:
                continue
            if filtro == "Prazo vencido" and not o.prazo_vencido(hoje):
                continue
            if filtro == "Resolvidas" and o.aberta:
                continue
            if termo and termo not in chave_texto(" ".join([o.codigo, o.local, o.equipamento,
                                                             o.descricao, o.status, o.responsavel])):
                continue
            out.append(o)
        chave, inv = self._ordem
        prio = {"Alta": 0, "Média": 1, "Baixa": 2}

        def k(o):
            if chave == "prazo":
                p = o.prazo if isinstance(o.prazo, dt.date) else dt.date(9999, 1, 1)
                return (not o.aberta, p, prio.get(o.prioridade, 3))
            if chave == "prioridade":
                return (prio.get(o.prioridade, 3), o.codigo)
            if chave == "ultima_visita":
                return o.ultima_visita or dt.date(1900, 1, 1)
            return chave_texto(str(getattr(o, chave) or ""))
        out.sort(key=k, reverse=inv)
        return out

    def _ordenar(self, chave):
        atual, inv = self._ordem
        self._ordem = (chave, not inv if atual == chave else False)
        self.preencher_tabela()

    def preencher_tabela(self):
        hoje = dt.date.today()
        selecionado = self.tabela.selection()
        self.tabela.delete(*self.tabela.get_children())
        lista = self._filtradas()
        for i, o in enumerate(lista):
            tags = ["par"] if i % 2 else []
            if o.prazo_vencido(hoje):
                tags.append("vencido")
            elif o.status == "Resolvido":
                tags.append("resolvido")
            elif o.status == "Cancelado":
                tags.append("cancelado")
            prio = o.prioridade
            self.tabela.insert("", "end", iid=o.codigo or f"linha{o.linha}", tags=tags, values=(
                o.codigo, prio, o.local, o.equipamento, o.descricao, o.status,
                formatar(o.prazo) or "—", formatar(o.ultima_visita) or "—", o.responsavel or "—"))
        if selecionado and self.tabela.exists(selecionado[0]):
            self.tabela.selection_set(selecionado[0])
        total_pend = sum(1 for o in self.ocorrencias if o.aberta)
        self.lbl_rodape["text"] = (f"Mostrando {len(lista)} de {len(self.ocorrencias)} ocorrências "
                                   f"({total_pend} pendentes) · prazos em vermelho estão vencidos · "
                                   "clique duas vezes numa linha para atualizar")

    def _selecionada(self) -> Ocorrencia | None:
        sel = self.tabela.selection()
        if not sel:
            return None
        for o in self.ocorrencias:
            if (o.codigo or f"linha{o.linha}") == sel[0]:
                return o
        return None

    # ---- acoes -----------------------------------------------------------
    def abrir_popup(self, selecionada: bool = False):
        oc = self._selecionada() if selecionada else None
        if selecionada and oc is None:
            return
        PopUp(self, oc)

    def abrir_planilha(self):
        abrir_arquivo(self.sistema.caminho)

    def relatorio(self):
        DialogoRelatorio(self)

    def historico(self):
        JanelaHistorico(self, self._selecionada())

    def recarregar(self):
        self.sistema.carregar()
        self.atualizar()


# ---------------------------------------------------------------------------
# Pop-up de atualizacao
# ---------------------------------------------------------------------------
ACOES = [
    ("nova", "Nova ocorrência", "Defeito novo neste equipamento"),
    ("visita", "Registrar visita do técnico", "Data, quem veio, o que fez"),
    ("status", "Mudar status", "Ex.: Aguardando cotação → Agendado"),
    ("resolver", "Marcar como resolvido", "Fecha a ocorrência e pinta de amarelo"),
    ("prazo", "Mudar prazo", "Escolher nova data"),
    ("custo", "Registrar custo", "Valor total em R$"),
]

# campo: (rotulo, tipo, obrigatorio)
FORMULARIOS = {
    "nova": [("data", "Data da ocorrência", "data", True),
             ("descricao", "Descrição da ocorrência", "texto_longo", True),
             ("status", "Status", "status", True), ("prioridade", "Prioridade", "prioridade", True),
             ("tipo", "Tipo", "tipo", True), ("prazo", "Prazo", "prazo", False),
             ("responsavel", "Responsável / técnico", "responsavel", False),
             ("custo", "Custo (R$)", "valor", False),
             ("obs", "Observação / ação tomada", "texto_longo", False),
             ("foto", "Foto da ocorrência", "foto", False)],
    "visita": [("ultima_visita", "Data da visita", "data", True),
               ("responsavel", "Responsável / técnico", "responsavel", True),
               ("obs", "O que foi feito", "texto_longo", True),
               ("status", "Novo status", "status", True), ("prazo", "Novo prazo", "prazo", False),
               ("tipo", "Tipo", "tipo", True), ("prioridade", "Prioridade", "prioridade", True),
               ("custo", "Custo total (R$)", "valor", False),
               ("proxima_preventiva", "Próxima preventiva", "data", False),
               ("foto", "Foto da ocorrência", "foto", False)],
    "status": [("status", "Novo status", "status", True), ("prazo", "Prazo", "prazo", False),
               ("obs", "Observação (opcional)", "texto_longo", False)],
    "resolver": [("conclusao", "Data de conclusão", "data", True),
                 ("responsavel", "Responsável / técnico", "responsavel", False),
                 ("obs", "O que foi feito", "texto_longo", False),
                 ("custo", "Custo total (R$)", "valor", False),
                 ("proxima_preventiva", "Próxima preventiva", "data", False),
                 ("foto", "Foto da ocorrência", "foto", False)],
    "prazo": [("prazo", "Novo prazo", "prazo", True),
              ("obs", "Motivo / observação (opcional)", "texto_longo", False)],
    "custo": [("custo", "Custo total (R$)", "valor", True),
              ("obs", "Observação (opcional)", "texto_longo", False)],
}


class PopUp(tk.Toplevel):
    def __init__(self, app: App, oc: Ocorrencia | None = None):
        super().__init__(app)
        self.app = app
        self.title("Atualizar equipamento")
        self.configure(background=BRANCO)
        self.transient(app)
        self.resizable(True, True)
        self.minsize(780, 700)
        self.equip_sel: tuple[str, str] | None = None
        self.oc_sel: Ocorrencia | None = None
        self.acao = tk.StringVar(value="")
        self.foto_origem: str | None = None

        # passos
        self.passos = tk.Frame(self, bg=BRANCO)
        self.passos.pack(fill="x", padx=18, pady=(14, 8))
        self.lbl_passos = []
        for i, t in enumerate(("1 · Equipamento", "2 · O que aconteceu?", "3 · Detalhes e confirmar")):
            self.passos.columnconfigure(i, weight=1, uniform="p")
            f = tk.Frame(self.passos, bg=BRANCO)
            f.grid(row=0, column=i, sticky="ew")
            lbl = tk.Label(f, text=t, bg=BRANCO, font=(FONTE, 10))
            lbl.pack(pady=(0, 4))
            barra = tk.Frame(f, height=3, bg=LINHA)
            barra.pack(fill="x")
            self.lbl_passos.append((lbl, barra))

        self.rodape = tk.Frame(self, bg="#FAFAFA", highlightthickness=1, highlightbackground=LINHA)
        self.rodape.pack(fill="x", side="bottom")
        self.conteudo = ttk.Frame(self, padding=(18, 4, 18, 8))
        self.conteudo.pack(fill="both", expand=True)

        self.geometry("820x780")
        self.update_idletasks()
        x = app.winfo_rootx() + max(0, (app.winfo_width() - 820) // 2)
        y = app.winfo_rooty() + 20
        self.geometry(f"+{x}+{y}")
        self.grab_set()
        self.tela_escolha()
        if oc is not None:
            self._selecionar_equipamento((oc.equipamento, oc.local), oc.codigo)

    # ---- passos ----------------------------------------------------------
    def _marcar_passo(self, ativos: set[int], feitos: set[int] = frozenset()):
        for i, (lbl, barra) in enumerate(self.lbl_passos):
            if i in ativos:
                lbl.configure(fg=VERMELHO, font=(FONTE, 10, "bold"))
                barra.configure(bg=VERMELHO)
            elif i in feitos:
                lbl.configure(fg="#444444", font=(FONTE, 10))
                barra.configure(bg="#C98B8C")
            else:
                lbl.configure(fg=MUDO, font=(FONTE, 10))
                barra.configure(bg=LINHA)

    def _limpar(self):
        for w in self.conteudo.winfo_children():
            w.destroy()
        for w in self.rodape.winfo_children():
            w.destroy()

    # ---- passo 1 e 2 -----------------------------------------------------
    def _lista_equipamentos(self):
        cad = self.app.cadastros
        abertas: dict[tuple, int] = {}
        nomes: dict[tuple, tuple[str, str]] = {}
        for e in cad.equipamentos:
            nomes[e.chave] = (e.nome, e.local)
        for o in self.app.ocorrencias:
            k = (chave_texto(o.equipamento), chave_texto(o.local))
            nomes.setdefault(k, (o.equipamento, o.local))
            if o.aberta:
                abertas[k] = abertas.get(k, 0) + 1
        itens = [(nomes[k][0], nomes[k][1], abertas.get(k, 0)) for k in nomes]
        itens.sort(key=lambda t: (chave_texto(t[0]), chave_texto(t[1])))
        return itens

    def tela_escolha(self):
        self._limpar()
        self._marcar_passo({0, 1})
        c = self.conteudo

        barra = ttk.Frame(c)
        barra.pack(fill="x")
        self.busca = Placeholder(barra, "Buscar equipamento (ex.: ACD, capela, lâmpadas)…")
        self.busca.pack(side="left", fill="x", expand=True)
        self.busca.var.trace_add("write", lambda *_: self._preencher_equipamentos())
        self.sala = ttk.Combobox(barra, state="readonly", width=22,
                                 values=self.app.filtro_sala["values"])
        self.sala.set("Todas as salas")
        self.sala.pack(side="left", padx=(8, 0))
        self.sala.bind("<<ComboboxSelected>>", lambda e: self._preencher_equipamentos())
        ttk.Button(barra, text="＋ Novo equipamento", style="Secundario.TButton",
                   command=self.novo_equipamento).pack(side="left", padx=(8, 0))

        quadro = ttk.Frame(c)
        quadro.pack(fill="both", expand=True, pady=(10, 10))
        self.lista = ttk.Treeview(quadro, columns=("equip", "local", "abertas"), show="headings",
                                  height=7, selectmode="browse")
        self.lista.heading("equip", text="Equipamento", anchor="w")
        self.lista.heading("local", text="Local", anchor="w")
        self.lista.heading("abertas", text="Ocorrências abertas", anchor="w")
        self.lista.column("equip", width=280)
        self.lista.column("local", width=230)
        self.lista.column("abertas", width=140)
        self.lista.tag_configure("par", background=ALT)
        sb = ttk.Scrollbar(quadro, orient="vertical", command=self.lista.yview)
        self.lista.configure(yscrollcommand=sb.set)
        self.lista.pack(side="left", fill="both", expand=True)
        sb.pack(side="right", fill="y")
        self.lista.bind("<<TreeviewSelect>>", self._ao_escolher)
        self._mapa_lista = {}
        self._preencher_equipamentos()

        self.info = tk.Frame(c, bg="#FAFAFA", highlightthickness=1, highlightbackground=LINHA,
                             padx=12, pady=8)
        self.info.pack(fill="x")
        self.info_txt = tk.Label(self.info, text="Escolha um equipamento na lista acima.",
                                 bg="#FAFAFA", fg=MUDO, justify="left", anchor="w", font=(FONTE, 10))
        self.info_txt.pack(fill="x")
        self.oc_frame = tk.Frame(self.info, bg="#FAFAFA")
        self.oc_frame.pack(fill="x")
        self.oc_combo = None

        self.acoes = ttk.Frame(c)
        self.acoes.pack(fill="x", pady=(10, 0))
        self.botoes_acao = {}
        for i, (chave, titulo, dica) in enumerate(ACOES):
            self.acoes.columnconfigure(i % 3, weight=1, uniform="a")
            f = tk.Frame(self.acoes, bg=BRANCO, highlightthickness=1, highlightbackground=LINHA,
                         padx=12, pady=10, cursor="hand2")
            f.grid(row=i // 3, column=i % 3, sticky="nsew", padx=(0 if i % 3 == 0 else 8, 0),
                   pady=(0 if i < 3 else 8, 0))
            t = tk.Label(f, text=titulo, bg=BRANCO, fg=VERMELHO, font=(FONTE, 10, "bold"), anchor="w")
            t.pack(fill="x")
            d = tk.Label(f, text=dica, bg=BRANCO, fg=MUDO, font=(FONTE, 9), anchor="w", justify="left",
                         wraplength=220)
            d.pack(fill="x")
            for w in (f, t, d):
                w.bind("<Button-1>", lambda e, k=chave: self._escolher_acao(k))
            self.botoes_acao[chave] = (f, t, d)
        self._atualizar_botoes()

        ttk.Button(self.rodape, text="Continuar →", style="Primario.TButton",
                   command=self.tela_detalhes).pack(side="right", padx=(8, 18), pady=10)
        ttk.Button(self.rodape, text="Cancelar", style="Neutro.TButton",
                   command=self.destroy).pack(side="right", pady=10)
        self.busca.focus_set()

    def _preencher_equipamentos(self, selecionar: tuple[str, str] | None = None):
        termo = chave_texto(self.busca.valor())
        sala = self.sala.get()
        self.lista.delete(*self.lista.get_children())
        self._mapa_lista = {}
        for i, (nome, local, n) in enumerate(self._lista_equipamentos()):
            if sala and sala != "Todas as salas" and chave_texto(local) != chave_texto(sala):
                continue
            if termo and termo not in chave_texto(f"{nome} {local}"):
                continue
            iid = self.lista.insert("", "end", values=(
                nome, local, f"{n} aberta{'s' if n != 1 else ''}" if n else "nenhuma aberta"),
                tags=("par",) if len(self._mapa_lista) % 2 else ())
            self._mapa_lista[iid] = (nome, local)
        alvo = selecionar or self.equip_sel
        if alvo:
            for iid, v in self._mapa_lista.items():
                if (chave_texto(v[0]), chave_texto(v[1])) == (chave_texto(alvo[0]), chave_texto(alvo[1])):
                    self.lista.selection_set(iid)
                    self.lista.see(iid)

    def _selecionar_equipamento(self, eq: tuple[str, str], codigo: str | None = None):
        self.equip_sel = eq
        self._preencher_equipamentos(selecionar=eq)
        self._mostrar_info(codigo)

    def _ao_escolher(self, _e=None):
        sel = self.lista.selection()
        if not sel:
            return
        novo = self._mapa_lista.get(sel[0])
        if novo != self.equip_sel:
            self.equip_sel = novo
            self._mostrar_info()

    def _ocorrencias_do_equip(self, so_abertas=True) -> list[Ocorrencia]:
        if not self.equip_sel:
            return []
        k = (chave_texto(self.equip_sel[0]), chave_texto(self.equip_sel[1]))
        out = [o for o in self.app.ocorrencias
               if (chave_texto(o.equipamento), chave_texto(o.local)) == k and (o.aberta or not so_abertas)]
        out.sort(key=lambda o: o.codigo, reverse=True)
        return out

    def _equipamento_cadastro(self) -> Equipamento | None:
        if not self.equip_sel:
            return None
        return self.app.cadastros.equipamento(*self.equip_sel)

    def _mostrar_info(self, codigo: str | None = None):
        for w in self.oc_frame.winfo_children():
            w.destroy()
        self.oc_combo = None
        nome, local = self.equip_sel
        eq = self._equipamento_cadastro()
        todas = self._ocorrencias_do_equip(so_abertas=False)
        abertas = [o for o in todas if o.aberta]
        visitas = [o.ultima_visita for o in todas if o.ultima_visita]
        prev = (eq.proxima_preventiva if eq else None) or next(
            (o.proxima_preventiva for o in abertas if o.proxima_preventiva), None)
        cat = (eq.categoria if eq else "") or inferir_categoria(nome)
        linhas = [f"{nome} · {local} · Categoria: {cat}",
                  f"Última visita do técnico: {formatar(max(visitas)) if visitas else '—'}   ·   "
                  f"Próxima preventiva: {formatar(prev) or '—'}"]
        if not abertas:
            linhas.append("Nenhuma ocorrência aberta. Use “Nova ocorrência” para registrar um defeito.")
        self.info_txt.configure(text="\n".join(linhas), fg=TEXTO)

        # ocorrencia escolhida: abertas e tambem as fechadas (para corrigir)
        candidatas = abertas + [o for o in todas if not o.aberta]
        self._candidatas = candidatas
        if candidatas:
            tk.Label(self.oc_frame, text="Ocorrência:", bg="#FAFAFA", fg="#555555",
                     font=(FONTE, 9, "bold")).pack(side="left", pady=(6, 0))
            rotulos = [self._rotulo_oc(o) for o in candidatas]
            self.oc_combo = ttk.Combobox(self.oc_frame, state="readonly", values=rotulos, width=80)
            self.oc_combo.pack(side="left", padx=(6, 0), pady=(6, 0), fill="x", expand=True)
            idx = 0
            if codigo:
                idx = next((i for i, o in enumerate(candidatas) if o.codigo == codigo), 0)
            self.oc_combo.current(idx)
            self.oc_combo.bind("<<ComboboxSelected>>", lambda e: self._atualizar_botoes())
        self._atualizar_botoes()

    @staticmethod
    def _rotulo_oc(o: Ocorrencia) -> str:
        prazo = f" · prazo {formatar(o.prazo)}" if o.prazo else ""
        return f"{o.codigo} — {o.descricao[:45]} · {o.status}{prazo}"

    def _oc_escolhida(self) -> Ocorrencia | None:
        if not self.oc_combo or self.oc_combo.current() < 0:
            return None
        return self._candidatas[self.oc_combo.current()]

    def _escolher_acao(self, chave):
        if not self._acao_disponivel(chave):
            return
        self.acao.set(chave)
        self._atualizar_botoes()

    def _acao_disponivel(self, chave) -> bool:
        if not self.equip_sel:
            return False
        if chave == "nova":
            return True
        return self._oc_escolhida() is not None

    def _atualizar_botoes(self):
        if not hasattr(self, "botoes_acao"):
            return
        if self.acao.get() and not self._acao_disponivel(self.acao.get()):
            self.acao.set("")
        for chave, (f, t, d) in self.botoes_acao.items():
            ativo = self._acao_disponivel(chave)
            marcado = self.acao.get() == chave
            bg = ROSA if marcado else BRANCO
            f.configure(bg=bg, highlightbackground=VERMELHO if marcado else LINHA,
                        highlightthickness=2 if marcado else 1)
            t.configure(bg=bg, fg=VERMELHO if ativo else "#BDBDBD")
            d.configure(bg=bg, fg=MUDO if ativo else "#C8C8C8")

    def novo_equipamento(self):
        d = DialogoEquipamento(self, self.app)
        self.wait_window(d)
        if d.resultado:
            self.app.recarregar()
            eq = d.resultado
            self.sala.set("Todas as salas")
            self.busca._entrar()
            self.busca.var.set("")
            self.busca._sair()
            self._selecionar_equipamento((eq.nome, eq.local))
            self.acao.set("nova")
            self._atualizar_botoes()

    # ---- passo 3 ---------------------------------------------------------
    def tela_detalhes(self):
        if not self.equip_sel:
            messagebox.showwarning("Falta escolher", "Escolha um equipamento na lista.", parent=self)
            return
        if not self.acao.get():
            messagebox.showwarning("Falta escolher", "Escolha o que aconteceu (um dos 6 botões).", parent=self)
            return
        acao = self.acao.get()
        nome, local = self.equip_sel
        eq = self._equipamento_cadastro()
        if acao == "nova":
            self.oc_sel = None
            base = Ocorrencia(data=dt.date.today(), local=local, equipamento=nome, status="Aberto",
                              prioridade="Média", tipo="Corretiva",
                              categoria=(eq.categoria if eq else "") or inferir_categoria(nome),
                              proxima_preventiva=eq.proxima_preventiva if eq else None)
        else:
            self.oc_sel = self._oc_escolhida()
            base = replace(self.oc_sel)
        self.original = replace(base) if self.oc_sel else None
        self.base = base
        self.foto_origem = None

        self._limpar()
        self._marcar_passo({2}, {0, 1})
        c = self.conteudo
        titulo = dict((a[0], a[1]) for a in ACOES)[acao]
        cab = f"{titulo} · {nome}" + (f" · {base.codigo}" if base.codigo else " · nova")
        ttk.Label(c, text=cab, style="Titulo.TLabel").pack(anchor="w", pady=(2, 8))

        form = ttk.Frame(c)
        form.pack(fill="both", expand=True)
        form.columnconfigure(0, weight=1, uniform="f")
        form.columnconfigure(1, weight=1, uniform="f")
        self.campos = {}
        hoje = dt.date.today()
        padroes = {
            "visita": {"ultima_visita": hoje, "obs": ""},
            "resolver": {"conclusao": hoje, "obs": ""},
            "status": {"obs": ""}, "prazo": {"obs": ""}, "custo": {"obs": ""},
        }.get(acao, {})
        linha, coluna = 0, 0
        responsaveis = sorted(set(self.app.cadastros.responsaveis) |
                              {o.responsavel for o in self.app.ocorrencias if o.responsavel}, key=chave_texto)
        for campo, rotulo, tipo, obrig in FORMULARIOS[acao]:
            valor = padroes.get(campo, getattr(base, campo))
            largo = tipo in ("texto_longo",)
            if largo and coluna == 1:
                linha, coluna = linha + 1, 0
            cel = ttk.Frame(form)
            cel.grid(row=linha, column=coluna, columnspan=2 if largo else 1, sticky="nsew",
                     padx=(0 if coluna == 0 else 14, 0), pady=(0, 10))
            ttk.Label(cel, text=rotulo + (" *" if obrig else ""), style="Campo.TLabel").pack(anchor="w")
            w = self._widget(cel, tipo, valor, responsaveis, campo)
            w.pack(fill="x", pady=(3, 0))
            if campo == "obs" and self.oc_sel and self.oc_sel.obs:
                ttk.Label(cel, text=f"Atual: {self.oc_sel.obs[:110]}", style="Mudo.TLabel").pack(anchor="w")
            self.campos[campo] = (w, tipo, obrig, rotulo)
            if largo:
                linha += 1
                coluna = 0
            else:
                coluna += 1
                if coluna == 2:
                    linha, coluna = linha + 1, 0

        self.resumo = tk.Frame(c, bg=ROSA, padx=12, pady=8)
        self.resumo.pack(fill="x", pady=(6, 0))
        self.lbl_resumo = tk.Label(self.resumo, text="", bg=ROSA, fg=TEXTO, justify="left", anchor="w",
                                   font=(FONTE, 10), wraplength=740)
        self.lbl_resumo.pack(fill="x")
        tk.Label(self.resumo, text="Backup da planilha é feito antes de salvar. "
                 "A alteração fica registrada na aba Histórico.", bg=ROSA, fg=MUDO,
                 font=(FONTE, 9), anchor="w").pack(fill="x")
        self.lbl_erro = ttk.Label(c, text="", style="Erro.TLabel")
        self.lbl_erro.pack(anchor="w")

        ttk.Button(self.rodape, text="Salvar na planilha", style="Primario.TButton",
                   command=self.salvar).pack(side="right", padx=(8, 18), pady=10)
        ttk.Button(self.rodape, text="← Voltar", style="Neutro.TButton",
                   command=self._voltar).pack(side="right", pady=10)
        self._atualizar_resumo()

    def _voltar(self):
        acao = self.acao.get()
        eq = self.equip_sel
        cod = self.oc_sel.codigo if self.oc_sel else None
        self.tela_escolha()
        self._selecionar_equipamento(eq, cod)
        self.acao.set(acao)
        self._atualizar_botoes()

    def _widget(self, pai, tipo, valor, responsaveis, campo):
        ao_mudar = lambda *_: self._atualizar_resumo()
        if tipo == "data":
            w = CampoData(pai, valor)
            w.var.trace_add("write", ao_mudar)
            return w
        if tipo == "prazo":
            texto = valor if isinstance(valor, str) else None
            w = CampoData(pai, valor if not isinstance(valor, str) else None, permite_texto=texto)
            if texto:
                w.var.set(texto)
            w.var.trace_add("write", ao_mudar)
            return w
        if tipo in ("status", "prioridade", "tipo"):
            opcoes = {"status": STATUS, "prioridade": PRIORIDADES, "tipo": TIPOS}[tipo]
            w = ttk.Combobox(pai, state="readonly", values=opcoes)
            if valor in opcoes:
                w.set(valor)
            w.bind("<<ComboboxSelected>>", ao_mudar)
            return w
        if tipo == "responsavel":
            w = ttk.Combobox(pai, values=responsaveis)
            w.set(valor or "")
            w.bind("<<ComboboxSelected>>", ao_mudar)
            w.bind("<KeyRelease>", ao_mudar)
            return w
        if tipo == "valor":
            var = tk.StringVar(value=valor_br(valor))
            w = ttk.Entry(pai, textvariable=var)
            w.var = var
            var.trace_add("write", ao_mudar)
            return w
        if tipo == "texto_longo":
            w = tk.Text(pai, height=3, wrap="word", font=(FONTE, 10), relief="solid", bd=1,
                        highlightthickness=1, highlightcolor=VERMELHO, highlightbackground="#B9B9B9")
            w.configure(borderwidth=0)
            if valor:
                w.insert("1.0", valor)
            w.bind("<KeyRelease>", ao_mudar)
            return w
        if tipo == "foto":
            f = ttk.Frame(pai)
            lbl = ttk.Label(f, text=os.path.basename(valor) if valor else "nenhuma", style="Mudo.TLabel")
            lbl.pack(side="left", fill="x", expand=True)

            def escolher():
                p = filedialog.askopenfilename(parent=self, title="Escolha a foto",
                                               filetypes=[("Imagens", "*.jpg *.jpeg *.png *.bmp *.heic"),
                                                          ("Todos", "*.*")])
                if p:
                    self.foto_origem = p
                    lbl.configure(text="Foto escolhida: " + os.path.basename(p), foreground=TEXTO)
                    self._atualizar_resumo()
            ttk.Button(f, text="Escolher foto…", style="Pequeno.TButton", command=escolher).pack(side="right")
            if valor and self.oc_sel:
                caminho = self.app.sistema.caminho_foto(self.oc_sel)
                if caminho:
                    ttk.Button(f, text="Ver atual", style="Pequeno.TButton",
                               command=lambda: abrir_arquivo(caminho)).pack(side="right", padx=(0, 6))
            return f
        raise ValueError(tipo)

    def _ler_campos(self, validar: bool) -> tuple[Ocorrencia, list[str]]:
        oc = replace(self.base)
        erros = []
        for campo, (w, tipo, obrig, rotulo) in self.campos.items():
            try:
                if tipo in ("data", "prazo"):
                    v = w.valor()
                elif tipo in ("status", "prioridade", "tipo", "responsavel"):
                    v = limpar(w.get())
                elif tipo == "valor":
                    v = ler_valor(w.var.get())
                elif tipo == "texto_longo":
                    v = limpar(w.get("1.0", "end"))
                elif tipo == "foto":
                    continue
                else:
                    v = None
            except ValueError:
                erros.append(f"{rotulo}: valor inválido (use dd/mm/aaaa para datas e 150,00 para valores).")
                continue
            if obrig and (v is None or v == ""):
                erros.append(f"{rotulo}: obrigatório.")
                continue
            if campo == "obs" and not v and self.oc_sel:
                v = self.oc_sel.obs  # vazio = mantem a observacao atual
            setattr(oc, campo, v if v is not None else (None if tipo != "texto_longo" else ""))
        acao = self.acao.get()
        if acao == "resolver":
            oc.status = "Resolvido"
        if oc.status == "Resolvido" and not oc.conclusao:
            oc.conclusao = dt.date.today()
        if oc.status != "Resolvido" and self.original and self.original.status == "Resolvido" \
                and "conclusao" not in self.campos:
            oc.conclusao = None
        return oc, erros

    def _diferencas(self, oc: Ocorrencia) -> list[str]:
        if self.original is None:
            partes = [f"Nova ocorrência em {oc.equipamento} ({oc.local}): {oc.descricao or '…'}",
                      f"Status {oc.status} · prioridade {oc.prioridade} · prazo {formatar(oc.prazo) or 'a definir'}"]
            if oc.responsavel:
                partes.append(f"Responsável {oc.responsavel}")
            if self.foto_origem:
                partes.append("foto anexada")
            return [" · ".join(partes)]
        out = []
        for campo in ("status", "ultima_visita", "responsavel", "prazo", "conclusao", "custo", "tipo",
                      "prioridade", "proxima_preventiva", "obs"):
            antes, depois = getattr(self.original, campo), getattr(oc, campo)
            if formatar(antes) != formatar(depois):
                a = formatar(antes) or "—"
                d = formatar(depois) or "—"
                if campo == "obs":
                    out.append(f"Obs: “{d[:80]}”")
                else:
                    out.append(f"{NOMES_CAMPOS[campo]}: {a} → {d}")
        if self.foto_origem:
            out.append("foto anexada")
        return out

    def _atualizar_resumo(self):
        oc, erros = self._ler_campos(validar=False)
        difs = self._diferencas(oc)
        cab = f"{oc.equipamento} ({oc.local})" + (f" · {oc.codigo}" if oc.codigo else "")
        if difs:
            texto = "Vai ser salvo na planilha:\n" + cab + "\n" + " · ".join(difs)
        else:
            texto = "Vai ser salvo na planilha:\n" + cab + "\nNada mudou ainda."
        self.lbl_resumo.configure(text=texto)

    def salvar(self):
        oc, erros = self._ler_campos(validar=True)
        if erros:
            self.lbl_erro.configure(text="  •  ".join(erros))
            return
        if self.original is not None and not self._diferencas(oc):
            self.lbl_erro.configure(text="Nada mudou. Altere algum campo ou clique em Voltar.")
            return
        eq = self._equipamento_cadastro()
        eq_salvar = None
        nome, local = self.equip_sel
        prev_nova = oc.proxima_preventiva
        if eq is None:
            eq_salvar = Equipamento(nome, local, oc.categoria or inferir_categoria(nome),
                                    proxima_preventiva=prev_nova)
        elif formatar(eq.proxima_preventiva) != formatar(prev_nova) and "proxima_preventiva" in self.campos:
            eq_salvar = replace(eq, proxima_preventiva=prev_nova)
        novo_resp = oc.responsavel if oc.responsavel and chave_texto(oc.responsavel) not in {
            chave_texto(r) for r in self.app.cadastros.responsaveis} else None
        while True:
            try:
                self.configure(cursor="watch")
                self.update_idletasks()
                salvo = self.app.sistema.salvar(oc, foto_origem=self.foto_origem,
                                                equipamento=eq_salvar, novo_responsavel=novo_resp)
                break
            except PlanilhaAberta:
                self.configure(cursor="")
                if not messagebox.askretrycancel(
                        "Planilha aberta",
                        "A planilha está aberta no Excel.\n\nFeche a planilha e clique em Repetir.",
                        parent=self):
                    return
            except Exception as e:  # noqa: BLE001
                self.configure(cursor="")
                registrar_erro()
                messagebox.showerror("Não foi possível salvar",
                                     f"{e}\n\nNada foi alterado na planilha. Detalhes em erros.log.",
                                     parent=self)
                return
        self.configure(cursor="")
        self.app.atualizar()
        if self.app.tabela.exists(salvo.codigo):
            self.app.tabela.selection_set(salvo.codigo)
            self.app.tabela.see(salvo.codigo)
        messagebox.showinfo("Salvo", f"{salvo.codigo} salvo na planilha.", parent=self)
        self.destroy()


# ---------------------------------------------------------------------------
# Dialogos auxiliares
# ---------------------------------------------------------------------------
class DialogoEquipamento(tk.Toplevel):
    def __init__(self, pai, app: App):
        super().__init__(pai)
        self.app = app
        self.resultado: Equipamento | None = None
        self.title("Novo equipamento")
        self.configure(background=BRANCO)
        self.transient(pai)
        self.resizable(False, False)
        c = ttk.Frame(self, padding=18)
        c.pack(fill="both", expand=True)
        ttk.Label(c, text="Novo equipamento", style="Titulo.TLabel").grid(row=0, column=0, columnspan=2,
                                                                          sticky="w", pady=(0, 10))
        locais = list(self.app.filtro_sala["values"])[1:]
        self.nome = ttk.Entry(c, width=34)
        self.local = ttk.Combobox(c, values=locais, width=32)
        self.categoria = ttk.Combobox(c, values=CATEGORIAS, state="readonly", width=32)
        self.patrimonio = ttk.Entry(c, width=34)
        self.prev = CampoData(c)
        for i, (rot, w) in enumerate((("Nome do equipamento *", self.nome), ("Local / sala *", self.local),
                                      ("Categoria", self.categoria), ("Código / patrimônio", self.patrimonio),
                                      ("Próxima preventiva", self.prev)), start=1):
            ttk.Label(c, text=rot, style="Campo.TLabel").grid(row=i * 2 - 1, column=0, sticky="w")
            w.grid(row=i * 2, column=0, sticky="ew", pady=(2, 8))
        self.nome.bind("<FocusOut>", self._sugerir_categoria)
        ttk.Label(c, text="Ex.: Ar-condicionado ACD-15, Capela/exaustão nº 08", style="Mudo.TLabel").grid(
            row=11, column=0, sticky="w")
        self.erro = ttk.Label(c, text="", style="Erro.TLabel")
        self.erro.grid(row=12, column=0, sticky="w")
        b = ttk.Frame(c)
        b.grid(row=13, column=0, sticky="e", pady=(10, 0))
        ttk.Button(b, text="Cancelar", style="Neutro.TButton", command=self.destroy).pack(side="left")
        ttk.Button(b, text="Cadastrar", style="Primario.TButton", command=self.salvar).pack(side="left", padx=(8, 0))
        self.grab_set()
        self.nome.focus_set()

    def _sugerir_categoria(self, _e=None):
        if not self.categoria.get() and self.nome.get().strip():
            self.categoria.set(inferir_categoria(normalizar_equipamento(self.nome.get())))

    def salvar(self):
        nome = normalizar_equipamento(self.nome.get())
        local = normalizar_local(self.local.get())
        if not nome or not local:
            self.erro.configure(text="Preencha o nome e o local.")
            return
        try:
            prev = self.prev.valor()
        except ValueError:
            self.erro.configure(text="Próxima preventiva: use dd/mm/aaaa.")
            return
        if self.app.cadastros.equipamento(nome, local):
            self.erro.configure(text="Esse equipamento já está cadastrado nesse local.")
            return
        eq = Equipamento(nome, local, self.categoria.get() or inferir_categoria(nome),
                         limpar(self.patrimonio.get()), prev)
        while True:
            try:
                self.app.sistema.salvar_equipamento(eq)
                break
            except PlanilhaAberta:
                if not messagebox.askretrycancel("Planilha aberta",
                                                 "Feche a planilha no Excel e clique em Repetir.", parent=self):
                    return
        self.resultado = eq
        self.destroy()


class DialogoRelatorio(tk.Toplevel):
    def __init__(self, app: App):
        super().__init__(app)
        self.app = app
        self.title("Relatório do mês")
        self.configure(background=BRANCO)
        self.transient(app)
        self.resizable(False, False)
        c = ttk.Frame(self, padding=18)
        c.pack()
        ttk.Label(c, text="Relatório do mês em PDF", style="Titulo.TLabel").grid(row=0, column=0, columnspan=2,
                                                                                 sticky="w", pady=(0, 10))
        hoje = dt.date.today()
        self.mes = ttk.Combobox(c, state="readonly", values=[m.capitalize() for m in MESES], width=14)
        self.mes.current(hoje.month - 1)
        anos = sorted({o.data.year for o in app.ocorrencias if o.data} | {hoje.year})
        self.ano = ttk.Combobox(c, state="readonly", values=[str(a) for a in anos], width=8)
        self.ano.set(str(hoje.year))
        ttk.Label(c, text="Mês", style="Campo.TLabel").grid(row=1, column=0, sticky="w")
        ttk.Label(c, text="Ano", style="Campo.TLabel").grid(row=1, column=1, sticky="w", padx=(10, 0))
        self.mes.grid(row=2, column=0, sticky="w")
        self.ano.grid(row=2, column=1, sticky="w", padx=(10, 0))
        ttk.Label(c, text="O PDF é salvo na pasta 'relatorios', ao lado da planilha.",
                  style="Mudo.TLabel").grid(row=3, column=0, columnspan=2, sticky="w", pady=(10, 0))
        b = ttk.Frame(c)
        b.grid(row=4, column=0, columnspan=2, sticky="e", pady=(12, 0))
        ttk.Button(b, text="Cancelar", style="Neutro.TButton", command=self.destroy).pack(side="left")
        ttk.Button(b, text="Gerar PDF", style="Primario.TButton", command=self.gerar).pack(side="left", padx=(8, 0))
        self.grab_set()

    def gerar(self):
        mes = self.mes.current() + 1
        ano = int(self.ano.get())
        s = self.app.sistema
        destino = os.path.join(s.pasta_relatorios, f"Relatorio_Manutencao_{ano}-{mes:02d}.pdf")
        try:
            gerar_pdf(destino, s.base.ocorrencias(), ano, mes, logo=arquivo.recurso("logo.png"))
        except PermissionError:
            messagebox.showerror("PDF aberto", "Feche o PDF anterior deste mês e tente de novo.", parent=self)
            return
        self.destroy()
        abrir_arquivo(destino)


class JanelaHistorico(tk.Toplevel):
    def __init__(self, app: App, oc: Ocorrencia | None):
        super().__init__(app)
        self.title("Histórico de alterações" + (f" · {oc.codigo}" if oc else ""))
        self.configure(background=BRANCO)
        self.transient(app)
        self.geometry("1050x520")
        c = ttk.Frame(self, padding=14)
        c.pack(fill="both", expand=True)
        regs = app.sistema.base.historico(oc.codigo if oc else None)
        texto = (f"{oc.codigo} · {oc.equipamento} · {oc.local}" if oc
                 else "Todas as alterações (selecione uma linha na tela inicial para ver só uma ocorrência)")
        ttk.Label(c, text=texto, style="Titulo.TLabel").pack(anchor="w", pady=(0, 8))
        cols = [("quando", "Data/hora", 135), ("usuario", "Usuário", 100), ("codigo", "Código", 75),
                ("equipamento", "Equipamento", 170), ("campo", "Campo", 150), ("antes", "Antes", 180),
                ("depois", "Depois", 220)]
        q = ttk.Frame(c)
        q.pack(fill="both", expand=True)
        t = ttk.Treeview(q, columns=[x[0] for x in cols], show="headings")
        for k, tit, w in cols:
            t.heading(k, text=tit, anchor="w")
            t.column(k, width=w, anchor="w")
        t.tag_configure("par", background=ALT)
        sb = ttk.Scrollbar(q, orient="vertical", command=t.yview)
        t.configure(yscrollcommand=sb.set)
        t.pack(side="left", fill="both", expand=True)
        sb.pack(side="right", fill="y")
        for i, r in enumerate(reversed(regs[-1000:])):
            t.insert("", "end", values=(r.quando, r.usuario, r.codigo, r.equipamento, r.campo, r.antes,
                                        r.depois), tags=("par",) if i % 2 else ())
        ttk.Button(c, text="Fechar", style="Neutro.TButton", command=self.destroy).pack(anchor="e", pady=(10, 0))


def main():
    app = App()
    try:
        if app.winfo_exists():
            app.mainloop()
    except tk.TclError:
        pass
