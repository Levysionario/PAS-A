"""Regressões dos bloqueadores encontrados no teste de 21/12/2026.

Usa apenas um .docx sintético criado no teste — nenhum arquivo real de
aluno/professor é lido.
"""
import os
import zipfile

import pytest
from docx import Document
from PIL import Image

from app.api.v1.endpoints.uploads import (
    _extrair_conteudo_estruturado_bruto,
    _finalizar_prova,
)
from app.core.ai.rescue_engine import AIRescueEngine
from app.core.parser.docx_extractor import DocxParser
from app.core.pdf_engine.docx_builder import gerar_documento_oficial
from app.schemas.prova import AlternativaSchema, ProvaSchema, QuestaoSchema


@pytest.fixture()
def avaliacao_exemplo(tmp_path):
    imagem = tmp_path / "grafico.png"
    Image.new("RGB", (120, 80), "white").save(imagem)

    doc = Document()
    doc.add_paragraph("COLÉGIO SANTO ANTÔNIO")
    doc.add_paragraph("Avaliação de Matemática — 8º ano do Ensino Fundamental")
    doc.add_paragraph("Professor(a): ____________________    Turma: __________")
    doc.add_paragraph("Aluno(a): ________________________________    Nota: __________")
    doc.add_paragraph("Instruções")
    doc.add_paragraph("Leia cada questão com atenção.")
    doc.add_paragraph("1. Quanto é 2 + 2?")
    for letra, texto in [("a", "3"), ("b", "4"), ("c", "5"), ("d", "6")]:
        doc.add_paragraph(f"{letra}) {texto}")
    doc.add_paragraph("2. Observe o gráfico abaixo.")
    doc.add_paragraph().add_run().add_picture(str(imagem))
    doc.add_paragraph("a) Qual turma leu mais livros?")
    doc.add_paragraph("b) Quantos livros foram lidos ao todo?")

    caminho = tmp_path / "avaliacao.docx"
    doc.save(caminho)
    return str(caminho)


def _processar(caminho, monkeypatch, tmp_path):
    monkeypatch.delenv("GEMINI_API_KEY", raising=False)
    monkeypatch.chdir(tmp_path)
    texto = _extrair_conteudo_estruturado_bruto(caminho)
    prova = AIRescueEngine().estruturar_prova_com_ia(texto)
    return _finalizar_prova(prova, caminho, texto)


def test_cabecalho_nao_vira_questao_e_metadados_sem_placeholder(
    avaliacao_exemplo, monkeypatch, tmp_path
):
    prova = _processar(avaliacao_exemplo, monkeypatch, tmp_path)

    assert [q.numero for q in prova.questoes] == [1, 2]
    assert "Instruções" not in prova.questoes[0].enunciado
    assert prova.instrucoes == "Leia cada questão com atenção."
    assert prova.disciplina == "MATEMÁTICA"
    assert prova.professor == ""
    assert prova.bimestre == ""
    assert prova.chamada == ""
    assert any("Professor" in aviso for aviso in prova.avisos)


def test_imagem_ancorada_a_questao_e_subitens_nao_sao_alternativas(
    avaliacao_exemplo, monkeypatch, tmp_path
):
    prova = _processar(avaliacao_exemplo, monkeypatch, tmp_path)

    questao_grafico = prova.questoes[1]
    assert len(questao_grafico.imagens) == 1
    assert os.path.exists(questao_grafico.imagens[0])
    # a)/b) com "?" são subitens discursivos, não múltipla escolha.
    assert questao_grafico.alternativas == []
    assert "a) Qual turma" in questao_grafico.enunciado
    # Gabarito derivado: só a Q1, com A–D.
    assert prova.qtd_questoes_gabarito == 1


def test_docx_gerado_preserva_imagem_e_gabarito_real(
    avaliacao_exemplo, monkeypatch, tmp_path
):
    prova = _processar(avaliacao_exemplo, monkeypatch, tmp_path)
    saida = str(tmp_path / "gerado.docx")
    gerar_documento_oficial(prova, saida)

    gerado = Document(saida)
    texto = "\n".join(p.text for p in gerado.paragraphs)
    tabelas = "\n".join(
        celula.text for tabela in gerado.tables for linha in tabela.rows for celula in linha.cells
    )
    with zipfile.ZipFile(saida) as z:
        midias = [n for n in z.namelist() if n.startswith("word/media/")]

    assert midias, "imagem da questão sumiu do .docx gerado"
    assert texto.count("Questão 1") == 1
    assert "Questão 2" in texto
    assert "DISCIPLINA" not in texto and "PROFESSOR" not in texto + tabelas
    assert "1- A ○   B ○   C ○   D ○" in tabelas
    assert "E ○" not in tabelas
    assert "2- A ○" not in tabelas


def test_finalizar_remove_questao_cabecalho_vinda_da_ia(
    avaliacao_exemplo, monkeypatch, tmp_path
):
    monkeypatch.chdir(tmp_path)
    prova = ProvaSchema(
        disciplina="DISCIPLINA",
        professor="PROFESSOR",
        bimestre="4º Bimestre",
        chamada="1ª Chamada",
        questoes=[
            QuestaoSchema(
                numero=1,
                enunciado="Avaliação de Matemática\nInstruções\nLeia com atenção.",
            ),
            QuestaoSchema(
                numero=1,
                enunciado="Quanto é 2 + 2?",
                alternativas=[
                    AlternativaSchema(letra=letra, texto=texto)
                    for letra, texto in [("a", "3"), ("b", "4"), ("c", "5"), ("d", "6")]
                ],
            ),
        ],
    )
    texto = _extrair_conteudo_estruturado_bruto(avaliacao_exemplo)
    prova = _finalizar_prova(prova, avaliacao_exemplo, texto)

    assert [q.numero for q in prova.questoes] == [1]
    assert prova.disciplina == "MATEMÁTICA"
    assert prova.professor == ""
    assert prova.bimestre == ""
    assert prova.chamada == ""
    assert prova.qtd_questoes_gabarito == 1


def test_parser_deterministico_separa_cabecalho_e_preserva_imagem(
    avaliacao_exemplo, tmp_path
):
    prova = DocxParser(
        avaliacao_exemplo, media_output_folder=str(tmp_path / "media")
    ).processar()

    assert [q.numero for q in prova.questoes] == [1, 2]
    assert prova.disciplina == "MATEMÁTICA"
    assert prova.instrucoes == "Leia cada questão com atenção."
    assert len(prova.questoes[1].imagens) == 1


def test_imagem_ausente_gera_aviso_no_documento(tmp_path):
    prova = ProvaSchema(
        disciplina="MATEMÁTICA",
        questoes=[
            QuestaoSchema(
                numero=1,
                enunciado="Observe a imagem.",
                imagens=["storage/media/nao-existe.png"],
            )
        ],
    )
    saida = str(tmp_path / "sem-imagem.docx")
    gerar_documento_oficial(prova, saida)
    texto = "\n".join(p.text for p in Document(saida).paragraphs)
    assert "Imagem não encontrada" in texto


def test_formato_questao_n_hifen_na_contingencia_local(monkeypatch, tmp_path):
    """'Questão 1 - ...' é formato comum de professor e não pode fundir questões."""
    monkeypatch.delenv("GEMINI_API_KEY", raising=False)
    texto = "\n".join([
        "Avaliação Bimestral de Ciências — 3º Bimestre",
        "Disciplina: Ciências",
        "Professor(a): Marina Duarte",
        "Turma: 7º ano B",
        "Instruções:",
        "Leia cada questão com atenção.",
        "Questão 1 - Qual é a fonte de energia da Terra?",
        "a) A Lua", "b) O Sol", "c) O vento", "d) As marés", "e) O calor interno",
        "Questão 2 - Explique a importância da água.",
        "a) Cite duas funções da água?",
        "b) O que acontece se faltar água?",
        "Questão 3 - Qual material conduz eletricidade?",
        "a) Borracha", "b) Madeira", "c) Cobre", "d) Plástico",
    ])
    prova = AIRescueEngine().estruturar_prova_com_ia(texto)
    assert [q.numero for q in prova.questoes] == [1, 2, 3]
    assert [len(q.alternativas) for q in prova.questoes] == [5, 0, 4]
    assert "Leia cada questão" in prova.instrucoes


def test_formatos_q1_e_alternativas_com_hifen(monkeypatch):
    monkeypatch.delenv("GEMINI_API_KEY", raising=False)
    texto = "\n".join([
        "Avaliação de Ciências",
        "Instruções:",
        "Leia com atenção.",
        "Q1. Qual é a fonte de energia da Terra?",
        "a - A Lua", "b - O Sol", "c - O vento", "d - As marés",
        "Q2. Explique a importância da água.",
        "a - Cite duas funções da água?",
        "b - O que acontece se faltar água?",
    ])
    prova = AIRescueEngine().estruturar_prova_com_ia(texto)
    assert [q.numero for q in prova.questoes] == [1, 2]
    assert [len(q.alternativas) for q in prova.questoes] == [4, 0]
