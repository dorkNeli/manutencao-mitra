"""Testes da gravacao na planilha real (copia em tests/dados/original.xlsx)."""
import datetime as dt
import os
import shutil
import zipfile

import openpyxl
import pytest

from manutencao.arquivo import PlanilhaAberta, Sistema, esta_aberta, fazer_backup
from manutencao.dados import (BaseManutencao, Equipamento, Ocorrencia, normalizar_equipamento,
                              normalizar_local, inferir_status)
from manutencao.relatorio import gerar_pdf, resumo_do_mes
from manutencao.xlsx import Pasta

ORIGINAL = os.path.join(os.path.dirname(__file__), "dados", "original.xlsx")
AGORA = dt.datetime(2026, 11, 27, 14, 0)


@pytest.fixture
def planilha(tmp_path):
    destino = tmp_path / "Manutencao Galpao Geral.xlsx"
    shutil.copy(ORIGINAL, destino)
    return str(destino)


@pytest.fixture
def sistema(planilha):
    s = Sistema(planilha, usuario="Estela")
    s.preparar()
    return s


def partes(caminho):
    with zipfile.ZipFile(caminho) as z:
        return {n: z.read(n) for n in z.namelist()}


def test_imagens_e_partes_preservadas(sistema, planilha):
    antes = partes(ORIGINAL)
    depois = partes(planilha)
    for nome, dados in antes.items():
        assert nome in depois, f"parte perdida: {nome}"
        if nome.startswith(("xl/media/", "xl/drawings/", "xl/cellimages", "xl/_rels/cellimages",
                            "xl/worksheets/sheet2", "xl/theme/", "xl/worksheets/_rels/")):
            assert depois[nome] == dados, f"parte alterada: {nome}"


def test_preparacao_preenche_21_ocorrencias(sistema):
    ocs = sistema.base.ocorrencias()
    assert len(ocs) == 21
    assert [o.codigo for o in ocs] == [f"OC-{i:04d}" for i in range(1, 22)]
    por = {o.codigo: o for o in ocs}
    assert por["OC-0008"].status == "Resolvido"      # Chapa de aquecimento
    assert por["OC-0019"].status == "Aguardando peça"
    assert por["OC-0009"].status == "Aguardando condição"
    assert por["OC-0005"].custo == 150.0
    assert por["OC-0006"].responsavel == "Valtercir"
    assert por["OC-0018"].local == "Sala de Reunião"
    assert por["OC-0011"].equipamento == "Ar-condicionado ACD-09"
    assert sistema.base.preparada()


def test_preparar_duas_vezes_nao_duplica(sistema):
    feito = sistema.preparar()
    assert not any("ocorrências receberam" in f for f in feito)
    assert len(sistema.base.ocorrencias()) == 21
    assert len(sistema.base.cadastros().equipamentos) == 21


def test_excel_abre_com_openpyxl(sistema, planilha):
    wb = openpyxl.load_workbook(planilha)
    assert wb.sheetnames == ["Descritivo  Manutencao Equipame", "Check List Apoio", "Cadastros", "Histórico"]
    ws = wb.worksheets[0]
    assert ws["R8"].value == "CÓDIGO"
    assert ws["M17"].fill.fgColor.rgb == "FFFFFF00"   # resolvido continua amarelo


def test_nova_ocorrencia_com_formatacao_e_historico(sistema, planilha, tmp_path):
    foto = tmp_path / "foto.jpg"
    foto.write_bytes(b"\xff\xd8\xff fake")
    oc = Ocorrencia(data=dt.date(2026, 11, 27), local="Sala Quente", equipamento="Ar-condicionado ACD-15",
                    descricao="Pingando água", status="Aberto", prioridade="Média", tipo="Corretiva",
                    prazo=dt.date(2026, 12, 10), categoria="Ar-condicionado")
    salvo = sistema.salvar(oc, foto_origem=str(foto),
                           equipamento=Equipamento("Ar-condicionado ACD-15", "Sala Quente", "Ar-condicionado"))
    assert salvo.codigo == "OC-0022"
    assert salvo.linha == 31
    wb = openpyxl.load_workbook(planilha)
    ws = wb.worksheets[0]
    assert ws["J31"].is_date and ws["J31"].value.date() == dt.date(2026, 12, 10)
    assert ws["A31"].is_date
    assert "A31:B31" in [str(m) for m in ws.merged_cells.ranges]
    assert ws["A31"].border.left.style == ws["A30"].border.left.style
    assert ws.print_area == "'Descritivo  Manutencao Equipame'!$A$1:$AB$31"
    assert ws["AB31"].value.startswith("=HYPERLINK(")
    assert os.path.exists(os.path.join(os.path.dirname(planilha), "fotos", "OC-0022.jpg"))
    hist = sistema.base.historico("OC-0022")
    assert hist and hist[-1].campo == "Ocorrência criada" and hist[-1].usuario == "Estela"
    assert sistema.base.cadastros().equipamento("Ar-condicionado ACD-15", "Sala Quente")


def test_atualizar_status_resolvido_pinta_amarelo(sistema, planilha):
    oc = sistema.base.por_codigo("OC-0004")
    oc.status = "Resolvido"
    oc.conclusao = dt.date(2026, 11, 27)
    oc.custo = 2350.0
    oc.ultima_visita = dt.date(2026, 11, 26)
    sistema.salvar(oc)
    wb = openpyxl.load_workbook(planilha)
    ws = wb.worksheets[0]
    assert ws["M13"].fill.fgColor.rgb == "FFFFFF00"
    assert ws["Y13"].is_date and ws["X13"].is_date
    assert ws["Z13"].value == 2350 and "R$" in ws["Z13"].number_format
    campos = {h.campo for h in sistema.base.historico("OC-0004")}
    assert {"Status", "Data de conclusão", "Custo (R$)", "Última visita (técnico)"} <= campos
    # reabrir tira o amarelo
    oc = sistema.base.por_codigo("OC-0004")
    oc.status = "Em andamento"
    oc.conclusao = None
    sistema.salvar(oc)
    ws = openpyxl.load_workbook(planilha).worksheets[0]
    assert ws["M13"].fill.fgColor.rgb != "FFFFFF00"


def test_alteracao_feita_no_excel_nao_se_perde(sistema, planilha):
    """O programa relê o arquivo antes de gravar."""
    outro = Sistema(planilha, usuario="Neli")
    oc = outro.base.por_codigo("OC-0001")
    oc.responsavel = "Valtercir"
    outro.salvar(oc)
    oc2 = sistema.base.por_codigo("OC-0002")   # sistema com dados antigos
    oc2.status = "Em andamento"
    sistema.salvar(oc2)
    assert sistema.base.por_codigo("OC-0001").responsavel == "Valtercir"
    assert sistema.base.por_codigo("OC-0002").status == "Em andamento"


def test_planilha_aberta_bloqueia_gravacao(sistema, planilha):
    trava = os.path.join(os.path.dirname(planilha), "~$" + os.path.basename(planilha))
    open(trava, "w").close()
    assert esta_aberta(planilha)
    oc = sistema.base.por_codigo("OC-0001")
    oc.status = "Resolvido"
    with pytest.raises(PlanilhaAberta):
        sistema.salvar(oc)
    os.remove(trava)


def test_backups_limitados(planilha):
    for i in range(35):
        fazer_backup(planilha, dt.datetime(2026, 11, 1, 10, 0, i))
    pasta = os.path.join(os.path.dirname(planilha), "backup")
    assert len(os.listdir(pasta)) == 30


def test_libreoffice_ou_excel_consegue_ler(sistema, planilha):
    # validacao estrutural: todos os XML parseiam e o openpyxl le valores de todas as abas
    wb = openpyxl.load_workbook(planilha, data_only=True)
    for ws in wb.worksheets:
        list(ws.iter_rows(values_only=True))


def test_relatorio_pdf(sistema, tmp_path):
    destino = tmp_path / "rel.pdf"
    gerar_pdf(str(destino), sistema.base.ocorrencias(), 2026, 10, hoje=dt.date(2026, 11, 27))
    assert destino.read_bytes()[:4] == b"%PDF"
    r = resumo_do_mes(sistema.base.ocorrencias(), 2026, 10, dt.date(2026, 11, 27))
    assert r["novas"] == 21 and r["resolvidas"] == 3


def test_normalizacoes():
    assert normalizar_local("Sala Reunia ") == "Sala de Reunião"
    assert normalizar_local("Laboratorial Via Úmida ") == "Laboratório Via Úmida"
    assert normalizar_equipamento("Ar Condicionado ACD -12") == "Ar-condicionado ACD-12"
    assert normalizar_equipamento("Ar Condicionado  ACD10") == "Ar-condicionado ACD-10"
    assert normalizar_equipamento("Luzes ") == "Lâmpadas"
    assert inferir_status("Resolvido. ") == "Resolvido"
    assert inferir_status("Aguarda Manutencao agenda ") == "Agendado"
