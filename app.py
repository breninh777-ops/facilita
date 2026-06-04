from __future__ import annotations

import os
from io import BytesIO
import zipfile

import pdfplumber
from flask import Flask, render_template, request, send_file

from PIL import Image as PILImage

from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_ROW_HEIGHT_RULE
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.enum.section import WD_SECTION
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Pt, RGBColor

from reportlab.lib.pagesizes import A4
from reportlab.lib.colors import black
from reportlab.lib.styles import ParagraphStyle, getSampleStyleSheet
from reportlab.lib.enums import TA_CENTER, TA_JUSTIFY, TA_LEFT, TA_RIGHT
from reportlab.platypus import SimpleDocTemplate, Paragraph, Spacer, PageBreak, Image

app = Flask(__name__)

_SECOES_TEXTO = {"INTRODUÃ‡ÃƒO", "DESENVOLVIMENTO", "CONCLUSÃƒO"}


def _prepare_logo_bytes(logo_bytes: bytes) -> bytes:
    """
    Normaliza o logo para inserir sem cortes:
    - converte para PNG
    - nao remove fundo (mantem exatamente como o usuario enviou)

    Se falhar, retorna os bytes originais.
    """
    try:
        # Apenas padroniza o formato (alguns JPG/WEBP podem dar dor de cabeca no docx/reportlab).
        im = PILImage.open(BytesIO(logo_bytes)).convert("RGBA")
        out_buf = BytesIO()
        im.save(out_buf, format="PNG")
        return out_buf.getvalue()
    except Exception:
        return logo_bytes


def _set_margens_abnt(doc: Document) -> None:
    section = doc.sections[0]
    section.page_width = Cm(21.0)
    section.page_height = Cm(29.7)
    # ABNT NBR 14724/2011 (comum em trabalhos academicos):
    # superior/esquerda 3 cm; inferior/direita 2 cm.
    section.top_margin = Cm(3.0)
    section.bottom_margin = Cm(2.0)
    section.left_margin = Cm(3.0)
    section.right_margin = Cm(2.0)


def _set_fundo_branco(doc: Document) -> None:
    background = OxmlElement("w:background")
    background.set(qn("w:color"), "FFFFFF")
    doc._element.insert(0, background)


def _set_estilos_abnt(doc: Document) -> None:
    styles = doc.styles

    def _formatar_estilo(style, *, alinhamento, primeira_linha, antes=0, depois=0, bold=False) -> None:
        style.font.name = "Times New Roman"
        style.font.size = Pt(12)
        style.font.bold = bold
        style.font.color.rgb = RGBColor(0, 0, 0)
        rfonts = style.element.rPr.rFonts if style.element.rPr is not None else None
        if style.element.rPr is None:
            rpr = OxmlElement("w:rPr")
            style.element.append(rpr)
            rfonts = rpr.rFonts
        if rfonts is None:
            rfonts = OxmlElement("w:rFonts")
            style.element.rPr.append(rfonts)
        rfonts.set(qn("w:ascii"), "Times New Roman")
        rfonts.set(qn("w:hAnsi"), "Times New Roman")
        rfonts.set(qn("w:eastAsia"), "Times New Roman")
        rfonts.set(qn("w:cs"), "Times New Roman")
        style.paragraph_format.alignment = alinhamento
        style.paragraph_format.line_spacing = 1.5
        style.paragraph_format.first_line_indent = primeira_linha
        style.paragraph_format.space_before = Pt(antes)
        style.paragraph_format.space_after = Pt(depois)

    normal = styles["Normal"]
    _formatar_estilo(normal, alinhamento=WD_ALIGN_PARAGRAPH.JUSTIFY, primeira_linha=Cm(1.25))

    for st_name in ("Heading 1", "Heading 2", "Heading 3"):
        if st_name in styles:
            _formatar_estilo(
                styles[st_name],
                alinhamento=WD_ALIGN_PARAGRAPH.LEFT,
                primeira_linha=Cm(0),
                depois=6,
                bold=True,
            )

    for st_name in ("Title", "Subtitle"):
        if st_name in styles:
            _formatar_estilo(
                styles[st_name],
                alinhamento=WD_ALIGN_PARAGRAPH.CENTER if st_name == "Title" else WD_ALIGN_PARAGRAPH.CENTER,
                primeira_linha=Cm(0),
            )


def _forcar_fonte_paragrafo(paragraph, *, nome: str = "Times New Roman", tamanho: int = 12, negrito: bool = False) -> None:
    for run in paragraph.runs:
        run.font.name = nome
        run.font.size = Pt(tamanho)
        run.font.bold = negrito
        run.font.color.rgb = RGBColor(0, 0, 0)
        rpr = run._element.get_or_add_rPr()
        rfonts = rpr.rFonts
        if rfonts is None:
            rfonts = OxmlElement("w:rFonts")
            rpr.append(rfonts)
        rfonts.set(qn("w:ascii"), nome)
        rfonts.set(qn("w:hAnsi"), nome)
        rfonts.set(qn("w:eastAsia"), nome)
        rfonts.set(qn("w:cs"), nome)


def _forcar_fonte_documento(doc: Document, *, nome: str = "Times New Roman", tamanho: int = 12) -> None:
    def _aplicar_em_container(container) -> None:
        for paragraph in getattr(container, "paragraphs", []):
            estilo = (paragraph.style.name or "") if paragraph.style else ""
            eh_titulo = estilo.startswith("Heading") or estilo in {"Title", "Subtitle"}
            _forcar_fonte_paragrafo(paragraph, nome=nome, tamanho=tamanho, negrito=eh_titulo)
        for table in getattr(container, "tables", []):
            for row in table.rows:
                for cell in row.cells:
                    _aplicar_em_container(cell)

    _aplicar_em_container(doc)
    for section in doc.sections:
        _aplicar_em_container(section.header)
        _aplicar_em_container(section.footer)
        if getattr(section, "first_page_header", None) is not None:
            _aplicar_em_container(section.first_page_header)
        if getattr(section, "first_page_footer", None) is not None:
            _aplicar_em_container(section.first_page_footer)


def formatar_abnt(doc: Document) -> None:
    _set_margens_abnt(doc)
    _set_fundo_branco(doc)
    _set_estilos_abnt(doc)


def _texto_folha_padrao(folha_texto: str) -> str:
    return (folha_texto or "").strip()


def _quebrar_paragrafos_secao(texto: str) -> list[str]:
    paragrafos: list[str] = []
    atual: list[str] = []
    for raw in (texto or "").splitlines():
        linha = raw.strip()
        if not linha:
            if atual:
                paragrafos.append(" ".join(atual).strip())
                atual = []
            continue
        atual.append(linha)
    if atual:
        paragrafos.append(" ".join(atual).strip())
    return [p for p in paragrafos if p]


def _eh_titulo_secao(linha: str) -> bool:
    s = (linha or "").strip()
    if not s:
        return False
    if s.upper() in _SECOES_TEXTO:
        return True
    primeira, *resto = s.split(maxsplit=1)
    if "/" in primeira:
        return False
    if not any(ch.isdigit() for ch in primeira):
        return False
    if not resto:
        return False
    texto = resto[0].strip()
    if not texto:
        return False
    return texto[0].isalpha() and texto == texto.upper() and len(texto.split()) <= 8


def adicionar_capa_e_folha_rosto(
    doc: Document,
    instituicao: str,
    curso: str,
    autor: str,
    titulo: str,
    subtitulo: str,
    cidade: str,
    ano: str,
    logo_bytes: bytes | None = None,
    folha_texto: str | None = None,
    folha_posicao: str = "centro",
) -> None:
    # CAPA (ABNT): instituicao (topo), autor, titulo/subtitulo, local/ano no rodape.
    # Para garantir que cidade/ano nunca "pulem" para outra pagina, colocamos no rodape
    # da primeira pagina (different_first_page_header_footer).
    def _center(p):
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p.paragraph_format.first_line_indent = Cm(0)
        p.paragraph_format.left_indent = Cm(0)
        p.paragraph_format.right_indent = Cm(0)
        return p

    def _aplicar_capas_vazios(paragraph) -> None:
        paragraph.paragraph_format.space_before = Pt(0)
        paragraph.paragraph_format.space_after = Pt(0)

    def _remove_table_borders(tbl) -> None:
        tbl_pr = tbl._tbl.tblPr
        borders = OxmlElement("w:tblBorders")
        for edge in ("top", "left", "bottom", "right", "insideH", "insideV"):
            el = OxmlElement(f"w:{edge}")
            el.set(qn("w:val"), "nil")
            borders.append(el)
        tbl_pr.append(borders)

    # Configura rodape exclusivo da primeira pagina (capa).
    sec = doc.sections[0]
    sec.different_first_page_header_footer = True
    sec.top_margin = Cm(3.0)
    sec.footer_distance = Cm(2.0)
    fp_footer = sec.first_page_footer
    fp_footer.is_linked_to_previous = False
    # Limpa conteudo default do rodape
    for p in list(fp_footer.paragraphs):
        p._p.getparent().remove(p._p)
    p_city = fp_footer.add_paragraph(cidade)
    _center(p_city)
    p_year = fp_footer.add_paragraph(ano)
    _center(p_year)

    # Conteudo da capa (sem forcar rodape com espacos).
    if logo_bytes:
        p_logo = doc.add_paragraph()
        _center(p_logo)
        _aplicar_capas_vazios(p_logo)
        p_logo.paragraph_format.space_after = Pt(0)
        try:
            p_logo.add_run().add_picture(BytesIO(logo_bytes), width=Cm(6.0))
        except Exception:
            pass

    p_inst = doc.add_paragraph(instituicao.upper())
    _center(p_inst)
    _forcar_fonte_paragrafo(p_inst, tamanho=12)
    _aplicar_capas_vazios(p_inst)
    p_inst.paragraph_format.space_before = Pt(0)
    p_inst.paragraph_format.space_after = Pt(0)

    # Curso (o usuario pediu para aparecer na capa)
    p_course = doc.add_paragraph(curso.upper())
    _center(p_course)
    _forcar_fonte_paragrafo(p_course, tamanho=12, negrito=True)
    _aplicar_capas_vazios(p_course)
    p_course.paragraph_format.space_before = Pt(0)
    p_course.paragraph_format.space_after = Pt(0)

    # Respiro para empurrar o autor um pouco mais para baixo, sem mexer no rodape.
    spacer = doc.add_paragraph("")
    _center(spacer)
    _aplicar_capas_vazios(spacer)
    spacer.paragraph_format.space_after = Pt(84)

    p_aut = doc.add_paragraph(autor.upper())
    _center(p_aut)
    _forcar_fonte_paragrafo(p_aut, tamanho=12)
    # Mais espaco antes do titulo para deixar o bloco titulo/subtitulo mais "centralizado".
    _aplicar_capas_vazios(p_aut)
    p_aut.paragraph_format.space_after = Pt(120)

    p_tit = doc.add_paragraph(titulo.upper())
    _center(p_tit)
    _forcar_fonte_paragrafo(p_tit, tamanho=12)
    _aplicar_capas_vazios(p_tit)
    p_tit.paragraph_format.space_after = Pt(18)

    if (subtitulo or "").strip():
        p_sub = doc.add_paragraph(subtitulo.strip())
        _center(p_sub)
        _forcar_fonte_paragrafo(p_sub, tamanho=12)
        _aplicar_capas_vazios(p_sub)
        p_sub.paragraph_format.space_after = Pt(10)

    sec_folha = doc.add_section(WD_SECTION.NEW_PAGE)
    sec_folha.top_margin = Cm(3.0)
    sec_folha.bottom_margin = Cm(2.0)
    sec_folha.left_margin = Cm(3.0)
    sec_folha.right_margin = Cm(2.0)
    sec_folha.footer_distance = Cm(2.0)
    sec_folha.different_first_page_header_footer = True
    sec_folha.first_page_header.is_linked_to_previous = False
    sec_folha.first_page_footer.is_linked_to_previous = False
    sec_folha.footer.is_linked_to_previous = False
    for p in list(sec_folha.first_page_footer.paragraphs):
        p._p.getparent().remove(p._p)
    p_city2 = sec_folha.first_page_footer.add_paragraph(cidade)
    _center(p_city2)
    _forcar_fonte_paragrafo(p_city2, tamanho=12)
    p_year2 = sec_folha.first_page_footer.add_paragraph(ano)
    _center(p_year2)
    _forcar_fonte_paragrafo(p_year2, tamanho=12)

    # Folha de rosto: so adiciona se o usuario preencher no site.
    texto_folha = _texto_folha_padrao(folha_texto)
    if texto_folha:
        p_autor2 = _center(doc.add_paragraph(autor.upper()))
        _forcar_fonte_paragrafo(p_autor2, tamanho=12)
        _aplicar_capas_vazios(p_autor2)
        p_autor2.paragraph_format.space_after = Pt(72)

        p_tit2 = _center(doc.add_paragraph(titulo.upper()))
        _forcar_fonte_paragrafo(p_tit2, tamanho=12)
        _aplicar_capas_vazios(p_tit2)
        p_tit2.paragraph_format.space_after = Pt(24)

        if (subtitulo or "").strip():
            p_sub2 = _center(doc.add_paragraph(subtitulo.strip()))
            _forcar_fonte_paragrafo(p_sub2, tamanho=12)
            _aplicar_capas_vazios(p_sub2)
            p_sub2.paragraph_format.space_after = Pt(36)
        else:
            vazio = doc.add_paragraph("")
            vazio.paragraph_format.space_after = Pt(36)

        folha = doc.add_paragraph(texto_folha)
        if (folha_posicao or "centro").lower() == "direita":
            folha.alignment = WD_ALIGN_PARAGRAPH.RIGHT
            folha.paragraph_format.left_indent = Cm(8.0)
            folha.paragraph_format.right_indent = Cm(0)
        else:
            folha.alignment = WD_ALIGN_PARAGRAPH.CENTER
        _forcar_fonte_paragrafo(folha, tamanho=12)
        _aplicar_capas_vazios(folha)
        folha.paragraph_format.first_line_indent = Cm(0)
        if (folha_posicao or "centro").lower() != "direita":
            folha.paragraph_format.left_indent = Cm(0)
            folha.paragraph_format.right_indent = Cm(0)
        folha.paragraph_format.line_spacing = 1.5
        folha.paragraph_format.space_after = Pt(0)

    sec_corpo = doc.add_section(WD_SECTION.NEW_PAGE)
    sec_corpo.top_margin = Cm(3.0)
    sec_corpo.bottom_margin = Cm(2.0)
    sec_corpo.left_margin = Cm(3.0)
    sec_corpo.right_margin = Cm(2.0)
    sec_corpo.different_first_page_header_footer = False
    sec_corpo.first_page_header.is_linked_to_previous = False
    sec_corpo.first_page_footer.is_linked_to_previous = False
    sec_corpo.footer.is_linked_to_previous = False
    sec_corpo.header.is_linked_to_previous = False
    for container in (sec_corpo.first_page_header, sec_corpo.first_page_footer, sec_corpo.header, sec_corpo.footer):
        for p in list(container.paragraphs):
            p._p.getparent().remove(p._p)


def _add_toc_field(doc: Document) -> None:
    # Campo TOC: o Word/LibreOffice precisa atualizar campos para preencher.
    p = doc.add_paragraph()
    run = p.add_run()

    fld = OxmlElement("w:fldSimple")
    fld.set(qn("w:instr"), 'TOC \\o "1-3" \\h \\z \\u')

    r = OxmlElement("w:r")
    t = OxmlElement("w:t")
    t.text = "SumÃ¡rio (atualize os campos no editor)"
    r.append(t)
    fld.append(r)
    run._r.append(fld)


def _format_paragraph_abnt(paragraph, *, align=WD_ALIGN_PARAGRAPH.JUSTIFY, first_line=Cm(1.25), left=Cm(0), right=Cm(0), before=0, after=0, line_spacing=1.5, bold=False) -> None:
    paragraph.alignment = align
    paragraph.paragraph_format.first_line_indent = first_line
    paragraph.paragraph_format.left_indent = left
    paragraph.paragraph_format.right_indent = right
    paragraph.paragraph_format.space_before = Pt(before)
    paragraph.paragraph_format.space_after = Pt(after)
    paragraph.paragraph_format.line_spacing = line_spacing
    _forcar_fonte_paragrafo(paragraph, tamanho=12, negrito=bold)


def adicionar_sumario_abnt(doc: Document) -> None:
    p = doc.add_paragraph("SUMÃRIO", style="Heading 1")
    _format_paragraph_abnt(p, align=WD_ALIGN_PARAGRAPH.CENTER, first_line=Cm(0), left=Cm(0), right=Cm(0), before=0, after=6, line_spacing=1.5, bold=True)
    _add_toc_field(doc)
    doc.add_page_break()


def adicionar_referencias_abnt(doc: Document, referencias: list[str]) -> None:
    doc.add_page_break()
    p_titulo = doc.add_paragraph("REFERÊNCIA BIBLIOGRÁFICA", style="Heading 1")
    _format_paragraph_abnt(p_titulo, align=WD_ALIGN_PARAGRAPH.LEFT, first_line=Cm(0), left=Cm(0), right=Cm(0), before=0, after=6, line_spacing=1.5, bold=True)
    for ref in referencias:
        ref = (ref or "").strip()
        if not ref:
            continue
        p = doc.add_paragraph(ref, style="Normal")
        _format_paragraph_abnt(p, align=WD_ALIGN_PARAGRAPH.LEFT, first_line=Cm(0), left=Cm(1.25), right=Cm(0), before=0, after=0, line_spacing=1.0)


def _normalizar_blocos_texto(texto: str) -> list[str]:
    blocos: list[str] = []
    atual: list[str] = []

    def _eh_titulo(linha: str) -> bool:
        return _eh_titulo_secao(linha)

    def _flush() -> None:
        nonlocal atual
        if atual:
            blocos.append(" ".join(atual).strip())
            atual = []

    for raw in (texto or "").splitlines():
        linha = raw.strip()
        if not linha:
            _flush()
            continue
        if _eh_titulo(linha):
            _flush()
            blocos.append(linha)
            continue
        if not atual:
            atual.append(linha)
            continue

        anterior = atual[-1]
        if anterior.endswith(("-", " ")):
            atual[-1] = anterior.rstrip("- ") + linha.lstrip()
        elif not anterior.endswith((".", "!", "?", ";", ":")):
            atual[-1] = anterior + " " + linha.lstrip()
        else:
            _flush()
            atual.append(linha)

    _flush()
    return blocos


def _docx_from_texto_abnt(texto: str) -> Document:
    doc = Document()
    blocos = _normalizar_blocos_texto(texto)
    for idx, bloco in enumerate(blocos):
        if _eh_titulo_secao(bloco):
            p = doc.add_paragraph(bloco.upper(), style="Heading 1")
            _format_paragraph_abnt(p, align=WD_ALIGN_PARAGRAPH.LEFT, first_line=Cm(0), left=Cm(0), right=Cm(0), before=0, after=6, line_spacing=1.5, bold=False)
        else:
            p = doc.add_paragraph(bloco, style="Normal")
            next_block = blocos[idx + 1] if idx + 1 < len(blocos) else ""
            next_is_section = _eh_titulo_secao(next_block)
            after = 54 if next_is_section else 0
            _format_paragraph_abnt(p, align=WD_ALIGN_PARAGRAPH.JUSTIFY, first_line=Cm(1.25), left=Cm(0), right=Cm(0), before=0, after=after, line_spacing=1.5)
    return doc


def _copy_paragraphs_text_only_abnt(dst: Document, src: Document) -> None:
    paragraphs = list(src.paragraphs)
    for idx, p in enumerate(paragraphs):
        text = p.text or ""
        s = text.strip()
        if not s:
            dst.add_paragraph("")
            continue
        if _eh_titulo_secao(s):
            p_new = dst.add_paragraph(s.upper(), style="Heading 1")
            _format_paragraph_abnt(p_new, align=WD_ALIGN_PARAGRAPH.LEFT, first_line=Cm(0), left=Cm(0), right=Cm(0), before=0, after=6, line_spacing=1.5, bold=False)
        else:
            p_new = dst.add_paragraph(text, style="Normal")
            next_text = ""
            for nxt in paragraphs[idx + 1 :]:
                next_text = (nxt.text or "").strip()
                if next_text:
                    break
            next_is_section = _eh_titulo_secao(next_text)
            after = 54 if next_is_section else 0
            _format_paragraph_abnt(p_new, align=WD_ALIGN_PARAGRAPH.JUSTIFY, first_line=Cm(1.25), left=Cm(0), right=Cm(0), before=0, after=after, line_spacing=1.5)


def gerar_pdf_completo_abnt(
    *,
    instituicao: str,
    curso: str,
    autor: str,
    titulo: str,
    subtitulo: str,
    cidade: str,
    ano: str,
    folha_texto: str,
    folha_posicao: str,
    logo_bytes: bytes | None,
    corpo_texto: str,
    referencias: list[str],
) -> BytesIO:
    buffer = BytesIO()
    pdf = SimpleDocTemplate(
        buffer,
        pagesize=A4,
        leftMargin=85,
        rightMargin=57,
        topMargin=85,
        bottomMargin=57,
        title="Documento ABNT",
    )

    styles = getSampleStyleSheet()
    p_center = ParagraphStyle(
        "CenterABNT",
        parent=styles["Normal"],
        fontName="Times-Roman",
        fontSize=12,
        leading=18,
        alignment=TA_CENTER,
        spaceAfter=0,
        textColor=black,
    )
    p_center_b = ParagraphStyle(
        "CenterBABNT",
        parent=p_center,
        fontName="Times-Bold",
        textColor=black,
    )
    p_body = ParagraphStyle(
        "BodyABNT",
        parent=styles["Normal"],
        fontName="Times-Roman",
        fontSize=12,
        leading=18,
        alignment=TA_JUSTIFY,
        firstLineIndent=35,
        spaceAfter=0,
        textColor=black,
    )
    p_heading = ParagraphStyle(
        "HeadingABNT",
        parent=styles["Normal"],
        fontName="Times-Roman",
        fontSize=12,
        leading=18,
        alignment=TA_LEFT,
        spaceAfter=6,
        textColor=black,
    )
    p_folha = ParagraphStyle(
        "FolhaABNT",
        parent=p_body,
        firstLineIndent=0,
        leftIndent=0,
        rightIndent=0,
        leading=18,
        alignment=TA_RIGHT if (folha_posicao or "centro").lower() == "direita" else TA_CENTER,
        spaceAfter=0,
        textColor=black,
    )

    story = []

    def _desenhar_rodape_folha(canvas, _doc):
        if canvas.getPageNumber() != 2:
            return
        canvas.saveState()
        canvas.setFont("Times-Roman", 12)
        largura, _altura = A4
        canvas.drawCentredString(largura / 2, 71, cidade)
        canvas.drawCentredString(largura / 2, 57, ano)
        canvas.restoreState()

    if logo_bytes:
        try:
            story.append(Image(BytesIO(logo_bytes), width=140, kind="proportional"))
            story.append(Spacer(1, 10))
        except Exception:
            pass

    if instituicao:
        story.append(Paragraph(instituicao.upper(), p_center_b))
    story.append(Paragraph(curso.upper(), p_center_b))
    story.append(Spacer(1, 84))
    story.append(Paragraph(autor.upper(), p_center_b))
    story.append(Spacer(1, 120))
    story.append(Paragraph(titulo.upper(), p_center_b))
    if subtitulo.strip():
        story.append(Paragraph(subtitulo.strip(), p_center))
    story.append(Spacer(1, 150))
    story.append(Paragraph(cidade, p_center))
    story.append(Paragraph(ano, p_center))
    story.append(PageBreak())

    ft = _texto_folha_padrao(folha_texto)
    if ft:
        story.append(Paragraph(autor.upper(), p_center_b))
        story.append(Spacer(1, 60))
        story.append(Paragraph(titulo.upper(), p_center_b))
        if subtitulo.strip():
            story.append(Paragraph(subtitulo.strip(), p_center))
        story.append(Spacer(1, 24))
        story.append(Paragraph(ft.replace("\n", "<br/>"), p_folha))
        story.append(PageBreak())
    blocos_corpo = _normalizar_blocos_texto(corpo_texto)
    for idx, bloco in enumerate(blocos_corpo):
        line = bloco.strip()
        if not line:
            continue
        if _eh_titulo_secao(line):
            story.append(Paragraph(line.upper(), p_heading))
            continue
        story.append(Paragraph(line, p_body))
        next_line = ""
        for nxt in blocos_corpo[idx + 1 :]:
            next_line = nxt.strip()
            if next_line:
                break
        next_is_section = _eh_titulo_secao(next_line)
        if next_is_section:
            story.append(Spacer(1, 54))

    if referencias:
        story.append(PageBreak())
        story.append(Paragraph("REFERÊNCIA BIBLIOGRÁFICA", p_heading))
        ref_style = ParagraphStyle("RefABNT", parent=p_body, firstLineIndent=0, leftIndent=35, leading=12, spaceAfter=0)
        for ref in referencias:
            ref = (ref or "").strip()
            if not ref:
                continue
            story.append(Paragraph(ref, ref_style))

    pdf.build(story, onFirstPage=_desenhar_rodape_folha, onLaterPages=_desenhar_rodape_folha)
    buffer.seek(0)
    return buffer


@app.route("/")
def index():
    return render_template("index.html")


@app.route("/gerar", methods=["GET"])
def gerar_get():
    # Evita confusÃ£o quando o usuÃ¡rio acessa /gerar direto no navegador.
    return render_template("index.html")


def _extract_text_from_pdf(file) -> str:
    texto_extraido = ""
    with pdfplumber.open(file) as pdf:
        for pagina in pdf.pages:
            texto_extraido += (pagina.extract_text() or "") + "\n"
    return texto_extraido.strip()


@app.route("/gerar", methods=["POST"])
def gerar():
    instituicao = request.form.get("instituicao", "").strip()
    curso = request.form.get("curso", "").strip()
    autor = request.form.get("autor", "").strip()
    titulo = request.form.get("titulo", "").strip()
    subtitulo = request.form.get("subtitulo", "").strip()
    cidade = request.form.get("cidade", "").strip()
    ano = request.form.get("ano", "").strip()
    folha_texto = request.form.get("folha_texto", "").strip()
    folha_posicao = request.form.get("folha_posicao", "centro").strip().lower()

    if not folha_texto:
        return "Natureza do trabalho Ã© obrigatÃ³ria.", 400

    logo = request.files.get("logo")
    logo_bytes = None
    if logo and getattr(logo, "filename", ""):
        try:
            logo_bytes = _prepare_logo_bytes(logo.read())
        except Exception:
            logo_bytes = None

    entrada = (request.form.get("entrada") or "texto").strip().lower()
    saida_docx = request.form.get("saida_docx") == "1"
    saida_pdf = request.form.get("saida_pdf") == "1"

    referencias_raw = request.form.get("referencias", "")
    referencias = [ln.strip() for ln in (referencias_raw or "").splitlines() if ln.strip()]

    if not (saida_docx or saida_pdf):
        saida_docx = True

    corpo_texto = ""
    if entrada == "docx":
        file = request.files.get("arquivo")
        if not file:
            return "Arquivo DOCX nÃ£o enviado.", 400
        conteudo = Document(file)
        corpo_texto = "\n".join([p.text for p in conteudo.paragraphs])
    elif entrada == "pdf":
        file = request.files.get("arquivo")
        if not file:
            return "Arquivo PDF nÃ£o enviado.", 400
        corpo_texto = _extract_text_from_pdf(file)
        conteudo = _docx_from_texto_abnt(corpo_texto)
    else:
        introducao = request.form.get("introducao", "").strip()
        desenvolvimento = request.form.get("desenvolvimento", "").strip()
        conclusao = request.form.get("conclusao", "").strip()
        paragrafos_intro = _quebrar_paragrafos_secao(introducao)
        if len(paragrafos_intro) > 3:
            return "A introdução deve ter no máximo 3 parágrafos, separados por uma linha em branco.", 400
        partes_texto = []
        if introducao:
            partes_texto.extend(["1 INTRODUÇÃO", introducao])
        if desenvolvimento:
            partes_texto.extend(["2 DESENVOLVIMENTO", desenvolvimento])
        if conclusao:
            partes_texto.extend(["3 CONCLUSÃO", conclusao])
        corpo_texto = "\n\n".join(partes_texto)
        conteudo = _docx_from_texto_abnt(corpo_texto)

    doc = Document()
    formatar_abnt(doc)
    adicionar_capa_e_folha_rosto(
        doc,
        instituicao,
        curso,
        autor,
        titulo,
        subtitulo,
        cidade,
        ano,
        logo_bytes=logo_bytes,
        folha_texto=folha_texto,
        folha_posicao=folha_posicao,
    )
    _copy_paragraphs_text_only_abnt(doc, conteudo)
    if referencias:
        adicionar_referencias_abnt(doc, referencias)
    _forcar_fonte_documento(doc)

    docx_bytes = b""
    if saida_docx:
        buf = BytesIO()
        doc.save(buf)
        buf.seek(0)
        docx_bytes = buf.getvalue()

    if saida_pdf:
        pdf_buffer = gerar_pdf_completo_abnt(
            instituicao=instituicao,
            curso=curso,
            autor=autor,
            titulo=titulo,
            subtitulo=subtitulo,
            cidade=cidade,
            ano=ano,
            folha_texto=folha_texto,
            folha_posicao=folha_posicao,
            logo_bytes=logo_bytes,
            corpo_texto=corpo_texto,
            referencias=referencias,
        )

        if not saida_docx:
            return send_file(
                pdf_buffer,
                as_attachment=True,
                download_name="documento_abnt.pdf",
                mimetype="application/pdf",
            )

        zbuf = BytesIO()
        with zipfile.ZipFile(zbuf, "w", zipfile.ZIP_DEFLATED) as z:
            z.writestr("documento_abnt.docx", docx_bytes)
            z.writestr("documento_abnt.pdf", pdf_buffer.getvalue())
        zbuf.seek(0)
        return send_file(
            zbuf,
            as_attachment=True,
            download_name="documento_abnt.zip",
            mimetype="application/zip",
        )

    return send_file(
        BytesIO(docx_bytes),
        as_attachment=True,
        download_name="documento_abnt.docx",
        mimetype="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
    )


@app.route("/upload_docx", methods=["POST"])
@app.route("/upload_pdf", methods=["POST"])
def rotas_antigas():
    # Compatibilidade com versÃµes anteriores da UI (ou cache do navegador).
    return (
        "Rota antiga. Recarregue a pagina inicial (/) e use o formulario novo para gerar o documento.",
        400,
    )


@app.route("/favicon.ico")
def favicon():
    # Alguns navegadores requisitam isso automaticamente; retorna 204 para nao gerar pagina 404.
    return ("", 204)


if __name__ == "__main__":
    app.run(host="0.0.0.0", port=int(os.environ.get("PORT", 5000)), debug=True)


