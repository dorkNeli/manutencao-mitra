"""Relatorio mensal em PDF."""
from __future__ import annotations

import datetime as dt
import os

from reportlab.lib import colors
from reportlab.lib.pagesizes import A4, landscape
from reportlab.lib.styles import ParagraphStyle
from reportlab.lib.units import mm
from reportlab.platypus import (Image, Paragraph, SimpleDocTemplate, Spacer, Table,
                                TableStyle)

from .dados import Ocorrencia, formatar

VERMELHO = colors.HexColor("#9E1C1E")
CINZA = colors.HexColor("#333333")
CINZA_CLARO = colors.HexColor("#F4F4F4")

MESES = ["janeiro", "fevereiro", "março", "abril", "maio", "junho", "julho", "agosto",
         "setembro", "outubro", "novembro", "dezembro"]


def nome_mes(ano: int, mes: int) -> str:
    return f"{MESES[mes - 1]} de {ano}"


def _fim_do_mes(ano: int, mes: int) -> dt.date:
    if mes == 12:
        return dt.date(ano, 12, 31)
    return dt.date(ano, mes + 1, 1) - dt.timedelta(days=1)


def ocorrencias_do_mes(ocorrencias: list[Ocorrencia], ano: int, mes: int) -> list[Ocorrencia]:
    """Abertas no mes, resolvidas no mes ou ainda pendentes no fim do mes."""
    inicio, fim = dt.date(ano, mes, 1), _fim_do_mes(ano, mes)
    out = []
    for o in ocorrencias:
        criada = o.data
        if criada and inicio <= criada <= fim:
            out.append(o)
        elif o.conclusao and inicio <= o.conclusao <= fim:
            out.append(o)
        elif (criada is None or criada <= fim) and (o.aberta or (o.conclusao and o.conclusao > fim)):
            out.append(o)
    return out


def resumo_do_mes(ocorrencias: list[Ocorrencia], ano: int, mes: int, hoje: dt.date | None = None) -> dict:
    inicio, fim = dt.date(ano, mes, 1), _fim_do_mes(ano, mes)
    hoje = hoje or dt.date.today()
    ref = min(hoje, fim)
    do_mes = ocorrencias_do_mes(ocorrencias, ano, mes)
    return {
        "novas": sum(1 for o in do_mes if o.data and inicio <= o.data <= fim),
        "resolvidas": sum(1 for o in do_mes if o.status == "Resolvido" and o.conclusao
                          and inicio <= o.conclusao <= fim),
        "pendentes": sum(1 for o in do_mes if o.aberta),
        "vencidas": sum(1 for o in do_mes if o.prazo_vencido(ref)),
        "gasto": sum((o.custo or 0) for o in do_mes
                     if (o.conclusao and inicio <= o.conclusao <= fim)
                     or (o.data and inicio <= o.data <= fim)),
    }


def gerar_pdf(destino: str, ocorrencias: list[Ocorrencia], ano: int, mes: int,
              logo: str | None = None, unidade: str = "Mitra Itaguaí",
              hoje: dt.date | None = None) -> str:
    hoje = hoje or dt.date.today()
    os.makedirs(os.path.dirname(destino) or ".", exist_ok=True)
    doc = SimpleDocTemplate(destino, pagesize=landscape(A4), leftMargin=12 * mm,
                            rightMargin=12 * mm, topMargin=10 * mm, bottomMargin=12 * mm,
                            title=f"Relatório de manutenção - {nome_mes(ano, mes)}",
                            author=unidade)
    st_titulo = ParagraphStyle("t", fontName="Helvetica-Bold", fontSize=16, textColor=colors.white,
                               leading=19)
    st_sub = ParagraphStyle("s", fontName="Helvetica", fontSize=9.5, textColor=colors.white)
    st_cel = ParagraphStyle("c", fontName="Helvetica", fontSize=7.5, textColor=CINZA, leading=9)
    st_sec = ParagraphStyle("h", fontName="Helvetica-Bold", fontSize=11, textColor=VERMELHO,
                            spaceBefore=4, spaceAfter=4)

    larg = landscape(A4)[0] - 24 * mm
    elementos = []

    # cabecalho vermelho com logo
    titulo = [Paragraph("Relatório de Manutenção", st_titulo),
              Paragraph(f"Unidade {unidade} · {nome_mes(ano, mes).capitalize()} · "
                        f"gerado em {hoje:%d/%m/%Y}", st_sub)]
    if logo and os.path.exists(logo):
        img = Image(logo, width=36 * mm, height=36 * mm * 126 / 249)
        logo_cel = Table([[img]], colWidths=[40 * mm])
        logo_cel.setStyle(TableStyle([("BACKGROUND", (0, 0), (-1, -1), colors.white),
                                      ("ALIGN", (0, 0), (-1, -1), "CENTER")]))
        cab = Table([[logo_cel, titulo]], colWidths=[44 * mm, larg - 44 * mm])
    else:
        cab = Table([[titulo]], colWidths=[larg])
    cab.setStyle(TableStyle([
        ("BACKGROUND", (0, 0), (-1, -1), VERMELHO),
        ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
        ("LEFTPADDING", (0, 0), (-1, -1), 8), ("TOPPADDING", (0, 0), (-1, -1), 6),
        ("BOTTOMPADDING", (0, 0), (-1, -1), 6),
    ]))
    elementos += [cab, Spacer(1, 6 * mm)]

    # resumo
    r = resumo_do_mes(ocorrencias, ano, mes, hoje)
    cards = [("Novas no mês", str(r["novas"])), ("Resolvidas no mês", str(r["resolvidas"])),
             ("Pendentes", str(r["pendentes"])), ("Prazo vencido", str(r["vencidas"])),
             ("Gasto registrado", formatar(float(r["gasto"])))]
    linha_rot = [Paragraph(f'<font color="#6b6b6b" size="8">{a}</font>', st_cel) for a, _ in cards]
    linha_val = [Paragraph(f'<font size="15"><b>{b}</b></font>', ParagraphStyle(
        "v", fontName="Helvetica-Bold", fontSize=15, leading=18,
        textColor=VERMELHO if a == "Prazo vencido" else CINZA)) for a, b in cards]
    t = Table([linha_rot, linha_val], colWidths=[larg / 5] * 5)
    t.setStyle(TableStyle([
        ("BOX", (0, 0), (0, -1), 0.5, colors.HexColor("#DCDCDC")),
        ("BOX", (1, 0), (1, -1), 0.5, colors.HexColor("#DCDCDC")),
        ("BOX", (2, 0), (2, -1), 0.5, colors.HexColor("#DCDCDC")),
        ("BOX", (3, 0), (3, -1), 0.5, colors.HexColor("#DCDCDC")),
        ("BOX", (4, 0), (4, -1), 0.5, colors.HexColor("#DCDCDC")),
        ("LINEABOVE", (0, 0), (-1, 0), 2.5, VERMELHO),
        ("LEFTPADDING", (0, 0), (-1, -1), 8),
    ]))
    elementos += [t, Spacer(1, 6 * mm)]

    # tabela de ocorrencias
    do_mes = ocorrencias_do_mes(ocorrencias, ano, mes)
    ordem = {"Alta": 0, "Média": 1, "Baixa": 2}
    do_mes.sort(key=lambda o: (not o.aberta, ordem.get(o.prioridade, 3), o.local, o.codigo))
    elementos.append(Paragraph(f"Ocorrências ({len(do_mes)})", st_sec))
    cab_tab = ["Código", "Data", "Local", "Equipamento", "Ocorrência", "Status", "Prior.",
               "Prazo", "Última visita", "Conclusão", "Custo", "Ação tomada"]
    linhas = [[Paragraph(f"<b>{c}</b>", st_cel) for c in cab_tab]]
    estilos = []
    for i, o in enumerate(do_mes, start=1):
        prazo = formatar(o.prazo)
        if o.prazo_vencido(min(hoje, _fim_do_mes(ano, mes))):
            prazo = f'<font color="#9E1C1E"><b>{prazo}</b></font>'
        linhas.append([Paragraph(x, st_cel) for x in (
            o.codigo, formatar(o.data), o.local, o.equipamento, o.descricao, o.status,
            o.prioridade, prazo, formatar(o.ultima_visita), formatar(o.conclusao),
            formatar(o.custo), o.obs)])
        if o.status == "Resolvido":
            estilos.append(("BACKGROUND", (5, i), (5, i), colors.HexColor("#E3F2E4")))
    pesos = [17, 19, 28, 32, 36, 22, 11, 19, 19, 19, 17, 44]
    total = sum(pesos)
    tab = Table(linhas, colWidths=[larg * p / total for p in pesos], repeatRows=1)
    tab.setStyle(TableStyle([
        ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor("#F0F0F0")),
        ("LINEBELOW", (0, 0), (-1, 0), 1.5, VERMELHO),
        ("ROWBACKGROUNDS", (0, 1), (-1, -1), [colors.white, CINZA_CLARO]),
        ("VALIGN", (0, 0), (-1, -1), "TOP"),
        ("LEFTPADDING", (0, 0), (-1, -1), 3), ("RIGHTPADDING", (0, 0), (-1, -1), 3),
    ] + estilos))
    elementos.append(tab)

    def rodape(canvas, doc_):
        canvas.saveState()
        canvas.setFont("Helvetica", 7.5)
        canvas.setFillColor(colors.HexColor("#6b6b6b"))
        canvas.drawString(12 * mm, 6 * mm, f"Controle de Manutenção · {unidade}")
        canvas.drawRightString(landscape(A4)[0] - 12 * mm, 6 * mm, f"Página {doc_.page}")
        canvas.restoreState()

    doc.build(elementos, onFirstPage=rodape, onLaterPages=rodape)
    return destino
