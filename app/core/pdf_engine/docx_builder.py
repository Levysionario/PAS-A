import os
from docx import Document
from docx.shared import Pt, Cm, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT, WD_ALIGN_VERTICAL
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import nsdecls, qn
from app.schemas.prova import ProvaSchema, TabelaQuestaoSchema

# Os banners versionados ficam em storage/cabecalhos/*.jpg; o mapa antigo
# apontava para assets/*.png inexistente e o banner nunca entrava no .docx.
MAPA_BANNERS = {
    "acn": "storage/cabecalhos/acn.jpg",
    "atividade": "storage/cabecalhos/atividade.jpg",
    "bimestral": "storage/cabecalhos/bimestral.jpg",
    "diagnostica": "storage/cabecalhos/diagnostica.jpg",
    "extra": "storage/cabecalhos/extra.jpg",
    "final": "storage/cabecalhos/final.jpg",
    "recuperacao": "storage/cabecalhos/final.jpg",
    "guia": "storage/cabecalhos/guia.jpg",
    "mensal": "storage/cabecalhos/mensal.jpg",
    "ta": "storage/cabecalhos/TA.jpg",
    "td": "storage/cabecalhos/atividade.jpg",
}

TIPOS_OFICIAIS_COM_NOTA = {
    "mensal",
    "bimestral",
    "acn",
    "final",
    "recuperacao",
    "diagnostica",
}


def _aplicar_fonte_padrao(run, negrito: bool = False, tamanho: int = 12, cor_rgb: tuple = (0, 0, 0)):
    """Força Arial Narrow, tamanho e cor explícita (preto por padrão, anulando gabaritos em vermelho)."""
    run.font.name = "Arial Narrow"
    run.font.size = Pt(tamanho)
    run.bold = negrito
    run.font.color.rgb = RGBColor(*cor_rgb)

    rPr = run._r.get_or_add_rPr()
    rFonts = rPr.find(qn("w:rFonts"))
    if rFonts is None:
        rFonts = OxmlElement("w:rFonts")
        rPr.insert(0, rFonts)
    rFonts.set(qn("w:ascii"), "Arial Narrow")
    rFonts.set(qn("w:hAnsi"), "Arial Narrow")
    rFonts.set(qn("w:cs"), "Arial Narrow")


def _garantir_paragrafo_sem_marcador(paragrafo):
    """Garante estilo Normal puro sem marcadores automáticos (w:numPr) e sem recuo."""
    paragrafo.style = "Normal"
    paragrafo.paragraph_format.left_indent = Pt(0)
    paragrafo.paragraph_format.first_line_indent = Pt(0)
    pPr = paragrafo._p.get_or_add_pPr()
    numPr = pPr.find(qn("w:numPr"))
    if numPr is not None:
        pPr.remove(numPr)


def _adicionar_borda_inferior_paragrafo(paragrafo, espessura: str = "12"):
    pPr = paragrafo._p.get_or_add_pPr()
    pBdr = parse_xml(
        f'<w:pBdr {nsdecls("w")}>'
        f'<w:bottom w:val="single" w:sz="{espessura}" w:space="2" w:color="000000"/>'
        f"</w:pBdr>"
    )
    pPr.append(pBdr)


def _aplicar_fundo_vermelho_paragrafo(paragrafo, cor_hex: str = "FF3333"):
    pPr = paragrafo._p.get_or_add_pPr()
    shd = parse_xml(f'<w:shd {nsdecls("w")} w:fill="{cor_hex}"/>')
    pPr.append(shd)


def _configurar_bordas_tabela(table, borda_externa: bool = False, bordas_internas: bool = False):
    tblPr = table._tbl.tblPr
    val_ext = "single" if borda_externa else "none"
    sz_ext = "8" if borda_externa else "0"
    val_int = "single" if bordas_internas else "none"
    sz_int = "6" if bordas_internas else "0"
    borders = parse_xml(
        f'<w:tblBorders {nsdecls("w")}>'
        f'<w:top w:val="{val_ext}" w:sz="{sz_ext}" w:space="0" w:color="000000"/>'
        f'<w:left w:val="{val_ext}" w:sz="{sz_ext}" w:space="0" w:color="000000"/>'
        f'<w:bottom w:val="{val_ext}" w:sz="{sz_ext}" w:space="0" w:color="000000"/>'
        f'<w:right w:val="{val_ext}" w:sz="{sz_ext}" w:space="0" w:color="000000"/>'
        f'<w:insideH w:val="{val_int}" w:sz="{sz_int}" w:space="0" w:color="000000"/>'
        f'<w:insideV w:val="{val_int}" w:sz="{sz_int}" w:space="0" w:color="000000"/>'
        f"</w:tblBorders>"
    )
    tblPr.append(borders)


def _configurar_borda_celula_nota(cell):
    tcPr = cell._tc.get_or_add_tcPr()
    borders = parse_xml(
        f'<w:tcBorders {nsdecls("w")}>'
        f'<w:top w:val="single" w:sz="12" w:space="0" w:color="000000"/>'
        f'<w:left w:val="single" w:sz="12" w:space="0" w:color="000000"/>'
        f'<w:bottom w:val="single" w:sz="12" w:space="0" w:color="000000"/>'
        f'<w:right w:val="single" w:sz="12" w:space="0" w:color="000000"/>'
        f"</w:tcBorders>"
    )
    tcPr.append(borders)


def _itens_gabarito(prova: ProvaSchema):
    """Itens do cartão-resposta derivados das questões reais.

    Uma linha por questão de múltipla escolha, com o número real da questão
    e só as alternativas que ela tem. Se o operador informar manualmente
    uma quantidade diferente no painel, ela é respeitada como decisão
    explícita (numeração sequencial e alternativas das objetivas).
    """
    objetivas = [q for q in prova.questoes if len(q.alternativas) >= 2]
    itens = [
        (q.numero, [alt.letra.strip().upper() for alt in q.alternativas])
        for q in objetivas
    ]
    qtd_manual = prova.qtd_questoes_gabarito
    if qtd_manual and qtd_manual > 0 and qtd_manual != len(itens):
        letras = itens[0][1] if itens else ["A", "B", "C", "D"]
        itens = [(idx + 1, letras) for idx in range(qtd_manual)]
    return itens


def _inserir_cartao_resposta(doc: Document, itens, exibir_idiomas: bool = False):
    if not itens:
        return

    if exibir_idiomas:
        p_idioma = doc.add_paragraph()
        _garantir_paragrafo_sem_marcador(p_idioma)
        p_idioma.alignment = WD_ALIGN_PARAGRAPH.LEFT
        p_idioma.paragraph_format.space_before = Pt(2)
        p_idioma.paragraph_format.space_after = Pt(4)
        r_idioma = p_idioma.add_run("      Inglês  ○          Espanhol  ○")
        _aplicar_fonte_padrao(r_idioma, negrito=True, tamanho=11, cor_rgb=(0, 0, 0))

    total = len(itens)
    colunas = 1 if total <= 10 else (2 if total <= 20 else 3)
    linhas_por_col = (total + colunas - 1) // colunas

    table = doc.add_table(rows=linhas_por_col, cols=colunas)
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    _configurar_bordas_tabela(table, borda_externa=False, bordas_internas=False)

    for idx, (numero, letras) in enumerate(itens):
        col_idx = idx // linhas_por_col
        row_idx = idx % linhas_por_col
        cell = table.cell(row_idx, col_idx)
        p = cell.paragraphs[0]
        _garantir_paragrafo_sem_marcador(p)
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p.paragraph_format.space_before = Pt(1)
        p.paragraph_format.space_after = Pt(1)
        opcoes = "   ".join(f"{letra} ○" for letra in letras)
        run = p.add_run(f"{numero}- {opcoes}")
        _aplicar_fonte_padrao(run, negrito=True, tamanho=11, cor_rgb=(0, 0, 0))


def _inserir_tabela_questao(doc: Document, tabela_schema: TabelaQuestaoSchema):
    """Reconstrói uma tabela real do Word dentro da questão em Arial Narrow 11 preto."""
    if not tabela_schema or not tabela_schema.linhas:
        return

    num_linhas = len(tabela_schema.linhas)
    num_cols = max(len(l) for l in tabela_schema.linhas)
    if num_cols <= 0:
        return

    table = doc.add_table(rows=num_linhas, cols=num_cols)
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    _configurar_bordas_tabela(table, borda_externa=True, bordas_internas=True)

    for r_idx, linha in enumerate(tabela_schema.linhas):
        for c_idx in range(num_cols):
            texto_cel = linha[c_idx] if c_idx < len(linha) else ""
            cell = table.cell(r_idx, c_idx)
            cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
            p = cell.paragraphs[0]
            _garantir_paragrafo_sem_marcador(p)
            p.alignment = WD_ALIGN_PARAGRAPH.CENTER
            p.paragraph_format.space_before = Pt(2)
            p.paragraph_format.space_after = Pt(2)
            run = p.add_run(texto_cel)
            _aplicar_fonte_padrao(run, negrito=(r_idx == 0), tamanho=11, cor_rgb=(0, 0, 0))


def gerar_documento_oficial(prova: ProvaSchema, output_path: str, tipo_cabecalho: str | None = None) -> str:
    doc = Document()

    for section in doc.sections:
        section.page_width = Cm(21.0)
        section.page_height = Cm(29.7)
        section.top_margin = Cm(1.0)
        section.bottom_margin = Cm(1.0)
        section.left_margin = Cm(1.2)
        section.right_margin = Cm(1.2)

    tipo_bruto = prova.tipo_avaliacao or tipo_cabecalho or "mensal"
    tipo_chave = tipo_bruto.strip().lower()

    if prova.exibir_caixa_nota is not None:
        incluir_caixa_nota = prova.exibir_caixa_nota
    else:
        incluir_caixa_nota = tipo_chave in TIPOS_OFICIAIS_COM_NOTA

    # 1. Cabeçalho Institucional (Banner + Disciplina + Dados do Aluno)
    if prova.exibir_cabecalho:
        caminho_banner = None
        if prova.banner_customizado_path and os.path.exists(prova.banner_customizado_path):
            caminho_banner = prova.banner_customizado_path
        else:
            caminho_banner = MAPA_BANNERS.get(tipo_chave, "storage/cabecalhos/mensal.jpg")

        p_banner = doc.add_paragraph()
        _garantir_paragrafo_sem_marcador(p_banner)
        p_banner.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p_banner.paragraph_format.space_before = Pt(0)
        p_banner.paragraph_format.space_after = Pt(2)
        if caminho_banner and os.path.exists(caminho_banner):
            run_img = p_banner.add_run()
            run_img.add_picture(caminho_banner, width=Cm(18.6))
        else:
            run_fallback = p_banner.add_run("COLÉGIO SANTO ANTÔNIO")
            _aplicar_fonte_padrao(run_fallback, negrito=True, tamanho=14, cor_rgb=(0, 0, 0))

        _adicionar_borda_inferior_paragrafo(p_banner)

        # Disciplina + Destaque Vermelho (#FF3333) exclusivo para Prova Adaptada
        p_disc = doc.add_paragraph()
        _garantir_paragrafo_sem_marcador(p_disc)
        p_disc.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p_disc.paragraph_format.space_before = Pt(3)
        p_disc.paragraph_format.space_after = Pt(4)

        texto_disc = (prova.disciplina or "").strip().upper() or "____________________"
        if prova.is_adaptada:
            _aplicar_fundo_vermelho_paragrafo(p_disc, "FF3333")
            run_disc = p_disc.add_run(f"  {texto_disc} (ADAPTADA)  ")
            _aplicar_fonte_padrao(run_disc, negrito=True, tamanho=13, cor_rgb=(255, 255, 255))
        else:
            run_disc = p_disc.add_run(texto_disc)
            _aplicar_fonte_padrao(run_disc, negrito=True, tamanho=13, cor_rgb=(0, 0, 0))

        # Cabeçalho de Identificação + Caixa de Nota Ampliada
        cols_cabecalho = 2 if incluir_caixa_nota else 1
        tabela_cab = doc.add_table(rows=1, cols=cols_cabecalho)
        tabela_cab.alignment = WD_TABLE_ALIGNMENT.CENTER
        _configurar_bordas_tabela(tabela_cab, borda_externa=False, bordas_internas=False)

        cell_dados = tabela_cab.cell(0, 0)
        cell_dados.width = Cm(15.8 if incluir_caixa_nota else 18.6)
        cell_dados.vertical_alignment = WD_ALIGN_VERTICAL.CENTER

        p_aluno = cell_dados.paragraphs[0]
        _garantir_paragrafo_sem_marcador(p_aluno)
        p_aluno.paragraph_format.space_before = Pt(1)
        p_aluno.paragraph_format.space_after = Pt(4)
        linha_underline = "_" * 66 if incluir_caixa_nota else "_" * 80
        r_aluno = p_aluno.add_run(f"Aluno (a): {linha_underline}   Nº _____")
        _aplicar_fonte_padrao(r_aluno, negrito=True, tamanho=12, cor_rgb=(0, 0, 0))

        p_meta = cell_dados.add_paragraph()
        _garantir_paragrafo_sem_marcador(p_meta)
        p_meta.paragraph_format.space_before = Pt(0)
        p_meta.paragraph_format.space_after = Pt(2)

        partes_meta = [(prova.turma or "").strip() or "Turma: __________"]
        if tipo_chave == "acn":
            partes_meta.append("ACN")
        elif tipo_chave in {"final", "recuperacao"}:
            partes_meta.append("Recuperação")
        else:
            if (prova.bimestre or "").strip():
                partes_meta.append(prova.bimestre.strip())

        if incluir_caixa_nota and (prova.chamada or "").strip():
            partes_meta.append(prova.chamada.strip())

        partes_meta.append(f"Prof. {(prova.professor or '').strip() or '____________________'}")
        partes_meta.append(f"DATA: {(prova.data_prova or '____/____/____').strip()}")

        r_meta = p_meta.add_run("      ".join(partes_meta))
        _aplicar_fonte_padrao(r_meta, negrito=True, tamanho=12, cor_rgb=(0, 0, 0))

        if incluir_caixa_nota:
            cell_nota = tabela_cab.cell(0, 1)
            cell_nota.width = Cm(2.8)
            cell_nota.vertical_alignment = WD_ALIGN_VERTICAL.TOP
            _configurar_borda_celula_nota(cell_nota)

            p_nota = cell_nota.paragraphs[0]
            _garantir_paragrafo_sem_marcador(p_nota)
            p_nota.alignment = WD_ALIGN_PARAGRAPH.CENTER
            p_nota.paragraph_format.space_before = Pt(2)
            p_nota.paragraph_format.space_after = Pt(18)
            r_nota = p_nota.add_run("NOTA:")
            _aplicar_fonte_padrao(r_nota, negrito=True, tamanho=11, cor_rgb=(0, 0, 0))

        p_div_bottom = doc.add_paragraph()
        _garantir_paragrafo_sem_marcador(p_div_bottom)
        p_div_bottom.paragraph_format.space_before = Pt(0)
        p_div_bottom.paragraph_format.space_after = Pt(4)
        _adicionar_borda_inferior_paragrafo(p_div_bottom)

    # 2. Cartão-Resposta derivado das questões reais de múltipla escolha
    if prova.exibir_gabarito:
        _inserir_cartao_resposta(
            doc,
            _itens_gabarito(prova),
            exibir_idiomas=prova.exibir_idiomas_gabarito,
        )

    # 2b. Instruções do cabeçalho original, separadas das questões
    if (prova.instrucoes or "").strip():
        p_inst_titulo = doc.add_paragraph()
        _garantir_paragrafo_sem_marcador(p_inst_titulo)
        p_inst_titulo.paragraph_format.space_before = Pt(6)
        p_inst_titulo.paragraph_format.space_after = Pt(0)
        _aplicar_fonte_padrao(p_inst_titulo.add_run("Instruções"), negrito=True, tamanho=12, cor_rgb=(0, 0, 0))
        for linha in [l.strip() for l in prova.instrucoes.split("\n") if l.strip()]:
            p_inst = doc.add_paragraph()
            _garantir_paragrafo_sem_marcador(p_inst)
            p_inst.paragraph_format.space_before = Pt(0)
            p_inst.paragraph_format.space_after = Pt(0)
            p_inst.paragraph_format.line_spacing = 1.15
            _aplicar_fonte_padrao(p_inst.add_run(linha), negrito=False, tamanho=12, cor_rgb=(0, 0, 0))

    # 3. Corpo das Questões (Intacto)
    for q in prova.questoes:
        p_vazio = doc.add_paragraph()
        _garantir_paragrafo_sem_marcador(p_vazio)
        p_vazio.paragraph_format.space_before = Pt(0)
        p_vazio.paragraph_format.space_after = Pt(0)
        p_vazio.paragraph_format.line_spacing = 1.15
        _aplicar_fonte_padrao(p_vazio.add_run(""), negrito=False, tamanho=12, cor_rgb=(0, 0, 0))

        p_q_titulo = doc.add_paragraph()
        _garantir_paragrafo_sem_marcador(p_q_titulo)
        p_q_titulo.paragraph_format.space_before = Pt(0)
        p_q_titulo.paragraph_format.space_after = Pt(0)
        p_q_titulo.paragraph_format.line_spacing = 1.15
        p_q_titulo.paragraph_format.keep_with_next = True
        _aplicar_fonte_padrao(p_q_titulo.add_run(f"Questão {q.numero}"), negrito=True, tamanho=12, cor_rgb=(0, 0, 0))

        linhas_enunciado = [l.strip() for l in q.enunciado.split("\n") if l.strip()]
        for linha in linhas_enunciado:
            p_enunc = doc.add_paragraph()
            _garantir_paragrafo_sem_marcador(p_enunc)
            p_enunc.paragraph_format.space_before = Pt(0)
            p_enunc.paragraph_format.space_after = Pt(0)
            p_enunc.paragraph_format.line_spacing = 1.15
            _aplicar_fonte_padrao(p_enunc.add_run(linha), negrito=False, tamanho=12, cor_rgb=(0, 0, 0))

        if q.tabela:
            _inserir_tabela_questao(doc, q.tabela)

        for caminho_imagem in (q.imagens or []):
            p_img = doc.add_paragraph()
            _garantir_paragrafo_sem_marcador(p_img)
            p_img.alignment = WD_ALIGN_PARAGRAPH.CENTER
            p_img.paragraph_format.space_before = Pt(4)
            p_img.paragraph_format.space_after = Pt(4)
            if caminho_imagem and os.path.exists(caminho_imagem):
                p_img.add_run().add_picture(caminho_imagem, width=Cm(14.0))
            else:
                # Nunca descartar em silêncio: o operador precisa ver a falta.
                _aplicar_fonte_padrao(
                    p_img.add_run(
                        f"[Imagem não encontrada: {os.path.basename(caminho_imagem or '')} "
                        "— conferir antes de imprimir]"
                    ),
                    negrito=True, tamanho=11, cor_rgb=(255, 0, 0),
                )

        for alt in q.alternativas:
            letra_min = alt.letra.strip().lower().replace(")", "").replace(".", "")
            p_alt = doc.add_paragraph()
            _garantir_paragrafo_sem_marcador(p_alt)
            p_alt.paragraph_format.space_before = Pt(0)
            p_alt.paragraph_format.space_after = Pt(0)
            p_alt.paragraph_format.line_spacing = 1.15
            _aplicar_fonte_padrao(p_alt.add_run(f"{letra_min}) {alt.texto}"), negrito=False, tamanho=12, cor_rgb=(0, 0, 0))

    pasta_saida = os.path.dirname(output_path)
    if pasta_saida:
        os.makedirs(pasta_saida, exist_ok=True)
    doc.save(output_path)
    return output_path


class ProvaDocxBuilder:
    def __init__(
        self,
        prova: ProvaSchema = None,
        output_path: str = None,
        tipo_cabecalho: str = "mensal",
    ):
        self.prova = prova
        self.output_path = output_path
        self.tipo_cabecalho = tipo_cabecalho

    def build(self, output_path: str = None, prova: ProvaSchema = None) -> str:
        alvo = prova or self.prova
        destino = output_path or self.output_path
        return gerar_documento_oficial(alvo, destino, tipo_cabecalho=self.tipo_cabecalho)

    def gerar(self, output_path: str = None, prova: ProvaSchema = None) -> str:
        return self.build(output_path=output_path, prova=prova)