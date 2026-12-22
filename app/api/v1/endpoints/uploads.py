import os
import shutil
from docx import Document
from docx.text.paragraph import Paragraph
from docx.table import Table
from fastapi import APIRouter, UploadFile, File, HTTPException, Form
from app.core.ai.rescue_engine import AIRescueEngine
from app.core.parser.media_handler import extrair_imagens_ancoradas, metadados_do_texto
from app.schemas.prova import ProvaSchema

router = APIRouter()

UPLOAD_DIR = "storage/uploads"
MEDIA_DIR = "storage/media"
os.makedirs(UPLOAD_DIR, exist_ok=True)
os.makedirs(MEDIA_DIR, exist_ok=True)

_PLACEHOLDERS = {"DISCIPLINA", "PROFESSOR", "PROFESSOR(A)"}
_SINAIS_CABECALHO = (
    "instruções", "instrucoes", "colégio santo antônio", "colegio santo antonio",
    "aluno(a)", "aluno (a)", "professor(a)", "boa avaliação",
)


def _iterar_blocos_documento(doc: Document):
    """Itera sobre parágrafos e tabelas na ordem exata em que aparecem no corpo do Word."""
    body = doc.element.body
    for child in body.iterchildren():
        if child.tag.endswith("p"):
            yield Paragraph(child, doc)
        elif child.tag.endswith("tbl"):
            yield Table(child, doc)


def _extrair_conteudo_estruturado_bruto(caminho_arquivo: str) -> str:
    """
    Extrai texto e tabelas na posição exata do documento.
    Ignora tabelas de cabeçalho/gabarito antigo e marca tabelas de questões com [TABELA]...[/TABELA].
    Imagens viram marcadores [IMAGEM: nome] na posição em que aparecem, para
    não serem descartadas em silêncio pelo extrator de texto.
    """
    doc = Document(caminho_arquivo)
    blocos = []

    for bloco in _iterar_blocos_documento(doc):
        if isinstance(bloco, Paragraph):
            texto = bloco.text.strip()
            if texto:
                blocos.append(texto)
            for r_id in bloco._element.xpath(".//@r:embed"):
                rel = doc.part.rels.get(r_id)
                nome = os.path.basename(rel.target_ref) if rel else "imagem"
                blocos.append(f"[IMAGEM: {nome}]")

        elif isinstance(bloco, Table):
            linhas_tabela = []
            for row in bloco.rows:
                celulas_unicas = []
                for cell in row.cells:
                    txt_cel = " ".join(p.text.strip() for p in cell.paragraphs if p.text and p.text.strip())
                    if txt_cel and txt_cel not in celulas_unicas:
                        celulas_unicas.append(txt_cel)
                if celulas_unicas:
                    linhas_tabela.append(" | ".join(celulas_unicas))

            if not linhas_tabela:
                continue

            texto_tabela_completo = "\n".join(linhas_tabela)
            upper_tab = texto_tabela_completo.upper()

            if "ALUNO (A):" in upper_tab or "PROF." in upper_tab:
                blocos.append(texto_tabela_completo)
            elif "A | B | C | D | E" in upper_tab or "NÚMERO DE REGISTRO" in upper_tab:
                continue
            else:
                blocos.append("[TABELA]\n" + texto_tabela_completo + "\n[/TABELA]")

    return "\n".join(blocos)


def _eh_questao_cabecalho(questao, proxima) -> bool:
    """Detecta o bloco de título/instruções classificado como questão."""
    if questao.alternativas:
        return False
    enunciado = questao.enunciado.strip().lower()
    sinais = sum(1 for sinal in _SINAIS_CABECALHO if sinal in enunciado)
    duplicada = proxima is not None and proxima.numero == questao.numero
    return duplicada or sinais >= 2


def _finalizar_prova(prova: ProvaSchema, caminho_arquivo: str, texto_completo: str) -> ProvaSchema:
    """Pós-processamento determinístico, igual para IA e contingência local.

    Corrige os bloqueadores observados em produção sem depender do modelo:
    cabeçalho virando questão, subitens discursivos como alternativas,
    placeholders/padrões assumidos, imagens perdidas e gabarito errado.
    """
    avisos = list(prova.avisos or [])

    # 1. Cabeçalho/instruções não são questão.
    while len(prova.questoes) > 1 and _eh_questao_cabecalho(
        prova.questoes[0], prova.questoes[1]
    ):
        cabecalho = prova.questoes.pop(0)
        if not prova.instrucoes:
            linhas = [
                l.strip() for l in cabecalho.enunciado.splitlines()
                if l.strip() and l.strip().lower() not in {"instruções", "instrucoes"}
            ]
            # Mantém só o bloco de instruções, não título/campos de identificação.
            idx = next(
                (i for i, l in enumerate(linhas) if l.lower().startswith("leia ")),
                None,
            )
            prova.instrucoes = "\n".join(linhas[idx:] if idx is not None else linhas[-1:])
        avisos.append("O bloco de cabeçalho/instruções foi separado das questões.")

    # 2. Subitens discursivos ("a) ...?") voltam para o enunciado.
    for questao in prova.questoes:
        if questao.alternativas and all(
            alt.texto.strip().endswith("?") for alt in questao.alternativas
        ):
            subitens = "\n".join(
                f"{alt.letra}) {alt.texto}" for alt in questao.alternativas
            )
            questao.enunciado = f"{questao.enunciado.strip()}\n{subitens}".strip()
            questao.alternativas = []

    # 3. Numeração sequencial, sem duplicados nem saltos.
    numeros = [q.numero for q in prova.questoes]
    if numeros != list(range(1, len(numeros) + 1)):
        for idx, questao in enumerate(prova.questoes, start=1):
            questao.numero = idx
        avisos.append(f"Numeração das questões ajustada para 1–{len(numeros)} (extraída: {numeros}).")

    # 4. Metadados: preencher do documento, limpar placeholders e padrões
    #    que não estejam no texto original.
    meta = metadados_do_texto(texto_completo)
    texto_upper = texto_completo.upper()
    for campo in ("disciplina", "professor", "turma", "bimestre", "chamada"):
        valor = (getattr(prova, campo) or "").strip()
        if valor.upper() in _PLACEHOLDERS:
            valor = ""
        if not valor and meta[campo]:
            valor = meta[campo]
        # Bimestre/chamada/turma assumidos sem constar no documento são
        # removidos; o operador preenche no painel se precisar.
        if campo in {"bimestre", "chamada"} and valor and valor.upper() not in texto_upper:
            valor = meta[campo]
        setattr(prova, campo, valor)
    if prova.turma == "1º Ano" and "1º ANO" not in texto_upper:
        prova.turma = meta["turma"]
    for campo in ("disciplina", "professor", "turma"):
        if not getattr(prova, campo):
            aviso = f"{campo.capitalize()} não encontrado(a) no documento — preencher no painel."
            if aviso not in avisos:
                avisos.append(aviso)

    # 5. Imagens ancoradas à questão correspondente.
    try:
        imagens_por_questao, avisos_imagens = extrair_imagens_ancoradas(
            caminho_arquivo, MEDIA_DIR
        )
    except Exception as exc:  # nunca descartar em silêncio
        imagens_por_questao = {}
        avisos_imagens = [
            f"Não foi possível extrair as imagens do documento original ({exc}). "
            "Confira o comparador antes de gerar."
        ]
    avisos.extend(avisos_imagens)
    for questao in prova.questoes:
        for caminho in imagens_por_questao.get(questao.numero, []):
            if caminho not in questao.imagens:
                questao.imagens.append(caminho)
    ancoradas = {n for n, imgs in imagens_por_questao.items() if imgs}
    sem_questao = ancoradas - {q.numero for q in prova.questoes}
    if sem_questao:
        avisos.append(
            "Há imagem(ns) ancorada(s) a número(s) de questão não encontrado(s) "
            f"({sorted(sem_questao)}). Confira o documento original."
        )

    # 6. Gabarito derivado das questões reais de múltipla escolha.
    objetivas = [q for q in prova.questoes if len(q.alternativas) >= 2]
    prova.qtd_questoes_gabarito = len(objetivas) or None
    if not objetivas:
        prova.exibir_gabarito = False
        avisos.append("Nenhuma questão de múltipla escolha identificada; gabarito desativado.")

    prova.avisos = avisos
    return prova


@router.post("/processar-docx", response_model=ProvaSchema)
def processar_documento(file: UploadFile = File(...)):
    if not file.filename or not file.filename.lower().endswith(".docx"):
        raise HTTPException(status_code=400, detail="Formato inválido. Envie um arquivo .docx")

    caminho_arquivo = os.path.join(UPLOAD_DIR, os.path.basename(file.filename))

    with open(caminho_arquivo, "wb") as buffer:
        shutil.copyfileobj(file.file, buffer)

    texto_completo = _extrair_conteudo_estruturado_bruto(caminho_arquivo)
    if not texto_completo.strip():
        raise HTTPException(
            status_code=422,
            detail="O arquivo .docx enviado não possui texto legível (pode conter apenas imagens ou caixas de texto).",
        )

    print(f"[PAS/A Engine] Processando arquivo: {file.filename}")
    ai_engine = AIRescueEngine()
    prova_estruturada = ai_engine.estruturar_prova_com_ia(texto_completo)

    if len(prova_estruturada.questoes) == 0:
        motivo = ai_engine.ultimo_erro or "Não foi possível identificar questões neste arquivo."
        raise HTTPException(status_code=422, detail=f"Falha na extração: {motivo}")

    prova_estruturada = _finalizar_prova(prova_estruturada, caminho_arquivo, texto_completo)
    prova_estruturada.nome_arquivo_original = file.filename
    return prova_estruturada


@router.post("/refazer-com-ia", response_model=ProvaSchema)
def refazer_com_ia(filename: str = Form(...)):
    caminho_arquivo = os.path.join(UPLOAD_DIR, os.path.basename(filename))
    if not os.path.exists(caminho_arquivo):
        raise HTTPException(
            status_code=404,
            detail="Arquivo original não encontrado no servidor. Envie o .docx novamente.",
        )

    texto_completo = _extrair_conteudo_estruturado_bruto(caminho_arquivo)

    print(f"[PAS/A Engine] Reestruturação manual por IA solicitada para: {filename}")
    ai_engine = AIRescueEngine()
    prova_resgatada = ai_engine.estruturar_prova_com_ia(texto_completo)

    if len(prova_resgatada.questoes) == 0:
        motivo = ai_engine.ultimo_erro or "A IA não conseguiu estruturar as questões deste arquivo."
        raise HTTPException(status_code=422, detail=f"Falha na extração: {motivo}")

    prova_resgatada = _finalizar_prova(prova_resgatada, caminho_arquivo, texto_completo)
    prova_resgatada.nome_arquivo_original = filename
    return prova_resgatada
