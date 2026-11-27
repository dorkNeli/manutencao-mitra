"""Edicao cirurgica de arquivos .xlsx.

Abre o .xlsx como zip e altera somente as partes XML necessarias
(planilha, estilos, workbook). Todas as outras partes (imagens, logo do
WPS, desenhos, tema) sao regravadas byte a byte, sem passar por nenhuma
biblioteca que possa descarta-las.
"""
from __future__ import annotations

import datetime as dt
import io
import posixpath
import re
import zipfile
from copy import deepcopy

from lxml import etree

NS = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
NS_R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
NS_PKG_REL = "http://schemas.openxmlformats.org/package/2006/relationships"
NS_CT = "http://schemas.openxmlformats.org/package/2006/content-types"
NS_EP = "http://schemas.openxmlformats.org/officeDocument/2006/extended-properties"
NS_VT = "http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes"
XML_SPACE = "{http://www.w3.org/XML/1998/namespace}space"
REL_WORKSHEET = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet"
CT_WORKSHEET = "application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"

EXCEL_EPOCH = dt.date(1899, 12, 30)


def q(tag: str) -> str:
    return "{%s}%s" % (NS, tag)


# Ordem dos filhos de <worksheet> definida pelo padrao OOXML.
WORKSHEET_ORDER = [
    "sheetPr", "dimension", "sheetViews", "sheetFormatPr", "cols", "sheetData",
    "sheetCalcPr", "sheetProtection", "protectedRanges", "scenarios", "autoFilter",
    "sortState", "dataConsolidate", "customSheetViews", "mergeCells", "phoneticPr",
    "conditionalFormatting", "dataValidations", "hyperlinks", "printOptions",
    "pageMargins", "pageSetup", "headerFooter", "rowBreaks", "colBreaks",
    "customProperties", "cellWatches", "ignoredErrors", "smartTags", "drawing",
    "legacyDrawing", "legacyDrawingHF", "drawingHF", "picture", "oleObjects",
    "controls", "webPublishItems", "tableParts", "extLst",
]


# --------------------------------------------------------------------------
# Referencias de celula
# --------------------------------------------------------------------------
def col_to_idx(col: str) -> int:
    n = 0
    for ch in col.upper():
        n = n * 26 + (ord(ch) - 64)
    return n


def idx_to_col(idx: int) -> str:
    s = ""
    while idx:
        idx, rem = divmod(idx - 1, 26)
        s = chr(65 + rem) + s
    return s


_REF = re.compile(r"^([A-Z]+)(\d+)$")


def split_ref(ref: str) -> tuple[str, int]:
    m = _REF.match(ref.upper())
    if not m:
        raise ValueError(f"Referencia invalida: {ref}")
    return m.group(1), int(m.group(2))


def date_to_serial(d: dt.date) -> int:
    if isinstance(d, dt.datetime):
        d = d.date()
    return (d - EXCEL_EPOCH).days


def serial_to_date(v: float) -> dt.date:
    return EXCEL_EPOCH + dt.timedelta(days=int(float(v)))


class Formula:
    """Valor de celula que e uma formula, com o texto exibido em cache."""

    def __init__(self, formula: str, cached: str = ""):
        self.formula = formula.lstrip("=")
        self.cached = cached

    def __repr__(self) -> str:
        return f"Formula({self.formula!r})"


def _insert_ordered(parent, child, order: list[str]):
    """Insere child em parent respeitando a ordem de elementos do schema."""
    name = etree.QName(child).localname
    pos = order.index(name)
    for i, existing in enumerate(parent):
        if not isinstance(existing.tag, str):
            continue
        ename = etree.QName(existing).localname
        if ename in order and order.index(ename) > pos:
            parent.insert(i, child)
            return child
    parent.append(child)
    return child


# --------------------------------------------------------------------------
# Planilha (uma aba)
# --------------------------------------------------------------------------
class Planilha:
    def __init__(self, pasta: "Pasta", nome: str, parte: str, root):
        self.pasta = pasta
        self.nome = nome
        self.parte = parte
        self.root = root
        self.sheet_data = root.find(q("sheetData"))
        self._rows: dict[int, etree._Element] = {}
        for row in self.sheet_data.findall(q("row")):
            self._rows[int(row.get("r"))] = row

    # ---- linhas e celulas ------------------------------------------------
    def _touch(self):
        self.pasta._dirty.add(self.parte)

    def row(self, r: int, create: bool = False):
        row = self._rows.get(r)
        if row is None and create:
            row = etree.Element(q("row"))
            row.set("r", str(r))
            # insere em ordem
            after = None
            for existing in sorted(self._rows):
                if existing < r:
                    after = self._rows[existing]
                else:
                    break
            if after is None:
                self.sheet_data.insert(0, row)
            else:
                after.addnext(row)
            self._rows[r] = row
            self._touch()
        return row

    def rows(self) -> list[int]:
        return sorted(self._rows)

    def cell(self, ref: str, create: bool = False):
        col, r = split_ref(ref)
        row = self.row(r, create=create)
        if row is None:
            return None
        cidx = col_to_idx(col)
        prev = None
        for c in row.findall(q("c")):
            ccol, _ = split_ref(c.get("r"))
            ci = col_to_idx(ccol)
            if ci == cidx:
                return c
            if ci < cidx:
                prev = c
            else:
                break
        if not create:
            return None
        c = etree.Element(q("c"))
        c.set("r", f"{col}{r}")
        if prev is None:
            row.insert(0, c)
        else:
            prev.addnext(c)
        if "spans" in row.attrib:
            del row.attrib["spans"]
        self._touch()
        return c

    def get(self, ref: str):
        """Valor da celula: str, float ou None."""
        c = self.cell(ref)
        if c is None:
            return None
        t = c.get("t")
        if t == "inlineStr":
            is_ = c.find(q("is"))
            return "".join(is_.itertext()) if is_ is not None else ""
        v = c.find(q("v"))
        if v is None or v.text is None:
            return None
        if t == "s":
            return self.pasta.shared_strings[int(v.text)]
        if t in ("str", "e"):
            return v.text
        if t == "b":
            return v.text == "1"
        try:
            return float(v.text)
        except ValueError:
            return v.text

    def get_formula(self, ref: str) -> str | None:
        c = self.cell(ref)
        if c is None:
            return None
        f = c.find(q("f"))
        return f.text if f is not None else None

    def get_style(self, ref: str) -> int:
        c = self.cell(ref)
        if c is None:
            return 0
        return int(c.get("s", "0"))

    def set_style(self, ref: str, style: int):
        c = self.cell(ref, create=True)
        if style:
            c.set("s", str(style))
        elif "s" in c.attrib:
            del c.attrib["s"]
        self._touch()

    def set(self, ref: str, value, style: int | None = None):
        """Grava valor. Datas viram numero serial; None limpa o valor."""
        c = self.cell(ref, create=True)
        for child in list(c):
            c.remove(child)
        if "t" in c.attrib:
            del c.attrib["t"]
        if style is not None:
            self.set_style(ref, style)
        if value is None or value == "":
            pass
        elif isinstance(value, Formula):
            c.set("t", "str")
            f = etree.SubElement(c, q("f"))
            f.text = value.formula
            v = etree.SubElement(c, q("v"))
            v.text = value.cached
        elif isinstance(value, bool):
            c.set("t", "b")
            etree.SubElement(c, q("v")).text = "1" if value else "0"
        elif isinstance(value, (dt.date, dt.datetime)):
            etree.SubElement(c, q("v")).text = str(date_to_serial(value))
        elif isinstance(value, (int, float)):
            num = repr(float(value)) if isinstance(value, float) else str(value)
            if num.endswith(".0"):
                num = num[:-2]
            etree.SubElement(c, q("v")).text = num
        else:
            text = str(value)
            c.set("t", "inlineStr")
            is_ = etree.SubElement(c, q("is"))
            t = etree.SubElement(is_, q("t"))
            t.text = text
            if text != text.strip() or "\n" in text:
                t.set(XML_SPACE, "preserve")
        self._touch()

    def set_row_height(self, r: int, height: float | None):
        row = self.row(r, create=True)
        if height is None:
            for a in ("ht", "customHeight"):
                row.attrib.pop(a, None)
        else:
            row.set("ht", str(height))
            row.set("customHeight", "1")
        self._touch()

    def copy_row_format(self, src: int, dst: int, cols: list[str]):
        """Copia estilos (e atributos da linha) de src para dst, sem valores."""
        srow = self.row(src)
        drow = self.row(dst, create=True)
        for attr in ("s", "customFormat", "ht", "customHeight"):
            if srow is not None and attr in srow.attrib:
                drow.set(attr, srow.get(attr))
        drow.attrib.pop("spans", None)
        for col in cols:
            style = self.get_style(f"{col}{src}")
            c = self.cell(f"{col}{dst}", create=True)
            for child in list(c):
                c.remove(child)
            c.attrib.pop("t", None)
            if style:
                c.set("s", str(style))
            else:
                c.attrib.pop("s", None)
        self._touch()

    # ---- mesclagens ------------------------------------------------------
    def merges(self) -> list[str]:
        mc = self.root.find(q("mergeCells"))
        if mc is None:
            return []
        return [m.get("ref") for m in mc.findall(q("mergeCell"))]

    def merge(self, ref: str):
        if ref in self.merges():
            return
        mc = self.root.find(q("mergeCells"))
        if mc is None:
            mc = _insert_ordered(self.root, etree.Element(q("mergeCells")), WORKSHEET_ORDER)
        m = etree.SubElement(mc, q("mergeCell"))
        m.set("ref", ref)
        mc.set("count", str(len(mc.findall(q("mergeCell")))))
        self._touch()

    # ---- colunas ---------------------------------------------------------
    def set_col_width(self, col: str, width: float, hidden: bool = False):
        idx = col_to_idx(col)
        cols = self.root.find(q("cols"))
        if cols is None:
            cols = _insert_ordered(self.root, etree.Element(q("cols")), WORKSHEET_ORDER)
        base = None
        for c in cols.findall(q("col")):
            if int(c.get("min")) <= idx <= int(c.get("max")):
                base = c
                break
        if base is not None:
            lo, hi = int(base.get("min")), int(base.get("max"))
            pieces = []
            if lo < idx:
                left = deepcopy(base)
                left.set("max", str(idx - 1))
                pieces.append(left)
            mid = deepcopy(base)
            mid.set("min", str(idx))
            mid.set("max", str(idx))
            pieces.append(mid)
            if idx < hi:
                right = deepcopy(base)
                right.set("min", str(idx + 1))
                pieces.append(right)
            pos = list(cols).index(base)
            cols.remove(base)
            for i, p in enumerate(pieces):
                cols.insert(pos + i, p)
            target = mid
        else:
            target = etree.Element(q("col"))
            target.set("min", str(idx))
            target.set("max", str(idx))
            # posiciona em ordem
            placed = False
            for i, c in enumerate(cols.findall(q("col"))):
                if int(c.get("min")) > idx:
                    c.addprevious(target)
                    placed = True
                    break
            if not placed:
                cols.append(target)
        target.set("width", str(width))
        target.set("customWidth", "1")
        if hidden:
            target.set("hidden", "1")
        else:
            target.attrib.pop("hidden", None)
        self._touch()

    # ---- validacao, impressao, dimensao ----------------------------------
    def set_list_validation(self, sqref: str, options: list[str]):
        dvs = self.root.find(q("dataValidations"))
        if dvs is None:
            dvs = _insert_ordered(self.root, etree.Element(q("dataValidations")), WORKSHEET_ORDER)
        for dv in dvs.findall(q("dataValidation")):
            if dv.get("sqref") == sqref:
                dvs.remove(dv)
        dv = etree.SubElement(dvs, q("dataValidation"))
        dv.set("type", "list")
        dv.set("allowBlank", "1")
        dv.set("showErrorMessage", "0")
        dv.set("sqref", sqref)
        f1 = etree.SubElement(dv, q("formula1"))
        f1.text = '"' + ",".join(options) + '"'
        dvs.set("count", str(len(dvs.findall(q("dataValidation")))))
        self._touch()

    def set_fit_to_width(self):
        sheet_pr = self.root.find(q("sheetPr"))
        if sheet_pr is None:
            sheet_pr = _insert_ordered(self.root, etree.Element(q("sheetPr")), WORKSHEET_ORDER)
        psp = sheet_pr.find(q("pageSetUpPr"))
        if psp is None:
            psp = etree.SubElement(sheet_pr, q("pageSetUpPr"))
        psp.set("fitToPage", "1")
        ps = self.root.find(q("pageSetup"))
        if ps is None:
            ps = _insert_ordered(self.root, etree.Element(q("pageSetup")), WORKSHEET_ORDER)
        ps.attrib.pop("scale", None)
        ps.set("fitToWidth", "1")
        ps.set("fitToHeight", "0")
        self._touch()

    def update_dimension(self, last_col: str):
        dim = self.root.find(q("dimension"))
        if dim is None:
            return
        last_row = max(self._rows) if self._rows else 1
        dim.set("ref", f"A1:{last_col}{last_row}")
        self._touch()

    def to_bytes(self) -> bytes:
        return etree.tostring(self.root.getroottree(), xml_declaration=True,
                              encoding="UTF-8", standalone=True)


# --------------------------------------------------------------------------
# Estilos
# --------------------------------------------------------------------------
class Estilos:
    PARTE = "xl/styles.xml"

    def __init__(self, pasta: "Pasta"):
        self.pasta = pasta
        self.root = pasta._parse(self.PARTE)

    def _touch(self):
        self.pasta._dirty.add(self.PARTE)

    @property
    def xfs(self):
        return self.root.find(q("cellXfs"))

    def _find_or_add_xf(self, new_xf) -> int:
        xfs = self.xfs
        target = etree.tostring(new_xf)
        for i, xf in enumerate(xfs.findall(q("xf"))):
            if etree.tostring(xf) == target:
                return i
        xfs.append(new_xf)
        xfs.set("count", str(len(xfs.findall(q("xf")))))
        self._touch()
        return len(xfs.findall(q("xf"))) - 1

    def fill_id(self, rgb: str | None) -> int:
        fills = self.root.find(q("fills"))
        all_fills = fills.findall(q("fill"))
        if rgb is None:
            return 0
        for i, f in enumerate(all_fills):
            pf = f.find(q("patternFill"))
            if pf is not None and pf.get("patternType") == "solid":
                fg = pf.find(q("fgColor"))
                if fg is not None and (fg.get("rgb") or "").upper() == rgb.upper():
                    return i
        f = etree.SubElement(fills, q("fill"))
        pf = etree.SubElement(f, q("patternFill"), patternType="solid")
        etree.SubElement(pf, q("fgColor"), rgb=rgb.upper())
        etree.SubElement(pf, q("bgColor"), indexed="64")
        fills.set("count", str(len(fills.findall(q("fill")))))
        self._touch()
        return len(fills.findall(q("fill"))) - 1

    def fill_id_of(self, xf_idx: int) -> int:
        return int(self.xfs.findall(q("xf"))[xf_idx].get("fillId", "0"))

    def fill_rgb(self, xf_idx: int) -> str | None:
        xf = self.xfs.findall(q("xf"))[xf_idx]
        fid = int(xf.get("fillId", "0"))
        f = self.root.find(q("fills")).findall(q("fill"))[fid]
        pf = f.find(q("patternFill"))
        if pf is None or pf.get("patternType") != "solid":
            return None
        fg = pf.find(q("fgColor"))
        return fg.get("rgb") if fg is not None else None

    def with_fill(self, xf_idx: int, rgb: str | None, base_fill: int | None = None) -> int:
        """Mesmo estilo de xf_idx, trocando o preenchimento."""
        xf = deepcopy(self.xfs.findall(q("xf"))[xf_idx])
        fid = self.fill_id(rgb) if rgb else (base_fill if base_fill is not None else 0)
        xf.set("fillId", str(fid))
        xf.set("applyFill", "1")
        return self._find_or_add_xf(xf)

    def numfmt_id(self, code: str) -> int:
        nfs = self.root.find(q("numFmts"))
        if nfs is None:
            nfs = etree.Element(q("numFmts"))
            self.root.insert(0, nfs)
        ids = [176]
        for nf in nfs.findall(q("numFmt")):
            if nf.get("formatCode") == code:
                return int(nf.get("numFmtId"))
            ids.append(int(nf.get("numFmtId")))
        new_id = max(ids) + 1
        etree.SubElement(nfs, q("numFmt"), numFmtId=str(new_id), formatCode=code)
        nfs.set("count", str(len(nfs.findall(q("numFmt")))))
        self._touch()
        return new_id

    def numfmt_code(self, xf_idx: int) -> str:
        nid = int(self.xfs.findall(q("xf"))[xf_idx].get("numFmtId", "0"))
        builtin = {14: "dd/mm/yyyy", 15: "d-mmm-yy", 16: "d-mmm", 17: "mmm-yy", 22: "m/d/yy h:mm"}
        if nid in builtin:
            return builtin[nid]
        nfs = self.root.find(q("numFmts"))
        if nfs is not None:
            for nf in nfs.findall(q("numFmt")):
                if int(nf.get("numFmtId")) == nid:
                    return nf.get("formatCode")
        return "General" if nid == 0 else str(nid)

    def is_date(self, xf_idx: int) -> bool:
        code = self.numfmt_code(xf_idx).lower()
        code = re.sub(r'"[^"]*"|\[[^\]]*\]', "", code)
        return any(ch in code for ch in "dmy") and "#" not in code and "general" not in code

    def with_numfmt(self, xf_idx: int, code: str | None) -> int:
        xf = deepcopy(self.xfs.findall(q("xf"))[xf_idx])
        nid = self.numfmt_id(code) if code else 0
        xf.set("numFmtId", str(nid))
        xf.set("applyNumberFormat", "1")
        return self._find_or_add_xf(xf)

    def to_bytes(self) -> bytes:
        return etree.tostring(self.root.getroottree(), xml_declaration=True,
                              encoding="UTF-8", standalone=True)


# --------------------------------------------------------------------------
# Pasta de trabalho (arquivo .xlsx)
# --------------------------------------------------------------------------
class Pasta:
    def __init__(self, origem):
        """origem: caminho do arquivo ou bytes."""
        data = origem if isinstance(origem, bytes) else open(origem, "rb").read()
        self._infos: list[zipfile.ZipInfo] = []
        self._files: dict[str, bytes] = {}
        with zipfile.ZipFile(io.BytesIO(data)) as z:
            for info in z.infolist():
                self._infos.append(info)
                self._files[info.filename] = z.read(info)
        self._trees: dict[str, etree._Element] = {}
        self._dirty: set[str] = set()
        self._sheets: dict[str, Planilha] = {}
        self.shared_strings = self._read_shared_strings()
        self.estilos = Estilos(self)

    # ---- infraestrutura --------------------------------------------------
    def _parse(self, parte: str):
        if parte not in self._trees:
            parser = etree.XMLParser(remove_blank_text=False, huge_tree=True)
            self._trees[parte] = etree.fromstring(self._files[parte], parser)
        return self._trees[parte]

    def partes(self) -> list[str]:
        return [i.filename for i in self._infos]

    def bytes_da_parte(self, parte: str) -> bytes:
        return self._files[parte]

    def _read_shared_strings(self) -> list[str]:
        parte = "xl/sharedStrings.xml"
        if parte not in self._files:
            return []
        root = self._parse(parte)
        out = []
        for si in root.findall(q("si")):
            texts = [t.text or "" for t in si.iter(q("t"))
                     if etree.QName(t.getparent()).localname != "rPh"]
            out.append("".join(texts))
        return out

    def _workbook(self):
        return self._parse("xl/workbook.xml")

    def _workbook_rels(self):
        return self._parse("xl/_rels/workbook.xml.rels")

    def nomes_das_abas(self) -> list[str]:
        sheets = self._workbook().find(q("sheets"))
        return [s.get("name") for s in sheets.findall(q("sheet"))]

    def _parte_da_aba(self, nome: str) -> str:
        wb = self._workbook()
        rid = None
        for s in wb.find(q("sheets")).findall(q("sheet")):
            if s.get("name") == nome:
                rid = s.get("{%s}id" % NS_R)
        if rid is None:
            raise KeyError(nome)
        for rel in self._workbook_rels():
            if rel.get("Id") == rid:
                target = rel.get("Target")
                if target.startswith("/"):
                    return target.lstrip("/")
                return posixpath.normpath(posixpath.join("xl", target))
        raise KeyError(nome)

    def aba(self, nome: str) -> Planilha:
        if nome not in self._sheets:
            parte = self._parte_da_aba(nome)
            self._sheets[nome] = Planilha(self, nome, parte, self._parse(parte))
        return self._sheets[nome]

    def aba_por_indice(self, i: int) -> Planilha:
        return self.aba(self.nomes_das_abas()[i])

    def tem_aba(self, nome: str) -> bool:
        return nome in self.nomes_das_abas()

    # ---- nova aba --------------------------------------------------------
    def adicionar_aba(self, nome: str) -> Planilha:
        if self.tem_aba(nome):
            return self.aba(nome)
        n = 1
        while f"xl/worksheets/sheet{n}.xml" in self._files:
            n += 1
        parte = f"xl/worksheets/sheet{n}.xml"
        xml = (
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            f'<worksheet xmlns="{NS}" xmlns:r="{NS_R}">'
            '<sheetViews><sheetView workbookViewId="0"/></sheetViews>'
            '<sheetFormatPr defaultRowHeight="15"/>'
            '<sheetData/>'
            '<pageMargins left="0.7" right="0.7" top="0.75" bottom="0.75" header="0.3" footer="0.3"/>'
            '</worksheet>'
        ).encode("utf-8")
        self._files[parte] = xml
        self._infos.append(zipfile.ZipInfo(parte, date_time=(2026, 1, 1, 0, 0, 0)))
        self._dirty.add(parte)

        rels = self._workbook_rels()
        ids = {r.get("Id") for r in rels}
        k = 1
        while f"rId{k}" in ids:
            k += 1
        rid = f"rId{k}"
        etree.SubElement(rels, "{%s}Relationship" % NS_PKG_REL, Id=rid,
                         Type=REL_WORKSHEET, Target=f"worksheets/sheet{n}.xml")
        self._dirty.add("xl/_rels/workbook.xml.rels")

        wb = self._workbook()
        sheets = wb.find(q("sheets"))
        sheet_id = max(int(s.get("sheetId")) for s in sheets.findall(q("sheet"))) + 1
        el = etree.SubElement(sheets, q("sheet"))
        el.set("name", nome)
        el.set("sheetId", str(sheet_id))
        el.set("{%s}id" % NS_R, rid)
        self._dirty.add("xl/workbook.xml")

        ct = self._parse("[Content_Types].xml")
        etree.SubElement(ct, "{%s}Override" % NS_CT, PartName="/" + parte, ContentType=CT_WORKSHEET)
        self._dirty.add("[Content_Types].xml")

        self._atualizar_app_xml()
        return self.aba(nome)

    def _atualizar_app_xml(self):
        parte = "docProps/app.xml"
        if parte not in self._files:
            return
        root = self._parse(parte)
        nomes = self.nomes_das_abas()
        titles = root.find("{%s}TitlesOfParts" % NS_EP)
        heading = root.find("{%s}HeadingPairs" % NS_EP)
        if titles is None or heading is None:
            return
        vec = titles.find("{%s}vector" % NS_VT)
        for child in list(vec):
            vec.remove(child)
        for n in nomes:
            etree.SubElement(vec, "{%s}lpstr" % NS_VT).text = n
        vec.set("size", str(len(nomes)))
        hvec = heading.find("{%s}vector" % NS_VT)
        variants = hvec.findall("{%s}variant" % NS_VT)
        if len(variants) == 2:
            i4 = variants[1].find("{%s}i4" % NS_VT)
            if i4 is not None:
                i4.text = str(len(nomes))
        self._dirty.add(parte)

    # ---- area de impressao ----------------------------------------------
    def definir_area_impressao(self, indice_aba: int, ref: str):
        wb = self._workbook()
        nome = self.nomes_das_abas()[indice_aba]
        dns = wb.find(q("definedNames"))
        if dns is None:
            dns = etree.Element(q("definedNames"))
            wb.find(q("sheets")).addnext(dns)
        alvo = None
        for dn in dns.findall(q("definedName")):
            if dn.get("name") == "_xlnm.Print_Area" and dn.get("localSheetId") == str(indice_aba):
                alvo = dn
        if alvo is None:
            alvo = etree.SubElement(dns, q("definedName"), name="_xlnm.Print_Area",
                                    localSheetId=str(indice_aba))
        a, b = ref.split(":")
        ca, ra = split_ref(a)
        cb, rb = split_ref(b)
        alvo.text = f"'{nome}'!${ca}${ra}:${cb}${rb}"
        self._dirty.add("xl/workbook.xml")

    # ---- gravacao --------------------------------------------------------
    def to_bytes(self) -> bytes:
        for nome, aba in self._sheets.items():
            if aba.parte in self._dirty:
                self._files[aba.parte] = aba.to_bytes()
        if Estilos.PARTE in self._dirty:
            self._files[Estilos.PARTE] = self.estilos.to_bytes()
        for parte in self._dirty:
            if parte in self._trees and parte not in {a.parte for a in self._sheets.values()} \
                    and parte != Estilos.PARTE:
                self._files[parte] = etree.tostring(
                    self._trees[parte].getroottree(), xml_declaration=True,
                    encoding="UTF-8", standalone=True)
        buf = io.BytesIO()
        with zipfile.ZipFile(buf, "w", zipfile.ZIP_DEFLATED) as z:
            for info in self._infos:
                novo = zipfile.ZipInfo(info.filename, date_time=info.date_time)
                novo.compress_type = zipfile.ZIP_DEFLATED
                novo.external_attr = info.external_attr
                z.writestr(novo, self._files[info.filename])
        return buf.getvalue()
