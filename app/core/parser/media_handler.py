"""Extração determinística de imagens e metadados do .docx original.

O fluxo principal (IA/contingência local) trabalha só com texto, então as
imagens precisam ser recuperadas à parte e ancoradas à questão em que
aparecem no documento. Sem isso, gráficos somem do editor e do .docx final
sem nenhum aviso.
"""
import hashlib
import os
import re
import zipfile
import xml.etree.ElementTree as ET

NS = {
    "w": "http://schemas.openxmlformats.org/wordprocessingml/2006/main",
    "a": "http://schemas.openxmlformats.org/drawingml/2006/main",
    "r": "http://schemas.openxmlformats.org/officeDocument/2006/relationships",
    "rel": "http://schemas.openxmlformats.org/package/2006/relationships",
}

RE_QUESTAO = re.compile(r"^\s*quest[aã]o\s+0*(\d+)\b\s*[-–—:.)]?\s*", re.I)
RE_QUESTAO_NUMERADA = re.compile(r"^\s*0*(\d+)\s*[.)]\s+\S")


def _texto_do_elemento(el) -> str:
    partes = []
    for no in el.iter():
        if no.tag == f"{{{NS['w']}}}t" and no.text:
            partes.append(no.text)
        elif no.tag == f"{{{NS['w']}}}tab":
            partes.append("\t")
    return "".join(partes).strip()


def _numero_questao(texto: str, proximo_esperado: int):
    m = RE_QUESTAO.match(texto)
    if m:
        return int(m.group(1))
    m = RE_QUESTAO_NUMERADA.match(texto)
    if m and int(m.group(1)) == proximo_esperado:
        return int(m.group(1))
    return None


def extrair_imagens_ancoradas(docx_path: str, media_output_folder: str = "storage/media"):
    """Salva as imagens do .docx e diz a qual questão cada uma pertence.

    Retorna (imagens_por_questao, avisos):
    - imagens_por_questao: {numero_da_questao: [caminhos salvos]}
    - avisos: imagens antes da primeira questão ou que não puderam ser lidas.
      Elas nunca são descartadas em silêncio.
    """
    os.makedirs(media_output_folder, exist_ok=True)
    imagens_por_questao: dict[int, list[str]] = {}
    avisos: list[str] = []

    with open(docx_path, "rb") as f:
        prefixo = hashlib.sha256(f.read()).hexdigest()[:10]

    with zipfile.ZipFile(docx_path) as z:
        nomes = set(z.namelist())
        documento = ET.fromstring(z.read("word/document.xml"))
        rels = {}
        try:
            rel_xml = ET.fromstring(z.read("word/_rels/document.xml.rels"))
            for rel in rel_xml.findall("rel:Relationship", NS):
                rels[rel.get("Id")] = rel.get("Target") or ""
        except KeyError:
            pass

        corpo = documento.find("w:body", NS)
        questao_atual = None
        proximo_esperado = 1
        total_midias = len([n for n in nomes if n.startswith("word/media/")])
        ancoradas = 0

        for filho in corpo:
            if filho.tag not in (f"{{{NS['w']}}}p", f"{{{NS['w']}}}tbl"):
                continue
            texto = _texto_do_elemento(filho)
            if texto:
                numero = _numero_questao(texto, proximo_esperado)
                if numero is not None:
                    questao_atual = numero
                    proximo_esperado = numero + 1

            for blip in filho.iter(f"{{{NS['a']}}}blip"):
                rid = blip.get(f"{{{NS['r']}}}embed")
                alvo = rels.get(rid, "")
                zip_path = alvo if alvo.startswith("word/") else f"word/{alvo.lstrip('/')}"
                zip_path = zip_path.replace("word/word/", "word/")
                if not alvo or zip_path not in nomes:
                    avisos.append(
                        "Uma imagem do documento original não pôde ser lida "
                        "e não entrará no documento formatado. Confira o arquivo original."
                    )
                    continue
                nome_saida = f"{prefixo}_{os.path.basename(zip_path)}"
                caminho_saida = os.path.join(media_output_folder, nome_saida)
                if not os.path.exists(caminho_saida):
                    with open(caminho_saida, "wb") as out:
                        out.write(z.read(zip_path))
                if questao_atual is None:
                    avisos.append(
                        f"A imagem {os.path.basename(zip_path)} aparece antes da "
                        "primeira questão (cabeçalho) e não foi ancorada a nenhuma questão."
                    )
                    continue
                lista = imagens_por_questao.setdefault(questao_atual, [])
                if caminho_saida not in lista:
                    lista.append(caminho_saida)
                    ancoradas += 1

    if total_midias and ancoradas == 0 and not avisos:
        avisos.append(
            f"O documento original tem {total_midias} imagem(ns), mas nenhuma "
            "pôde ser ancorada a uma questão. Confira o comparador antes de gerar."
        )
    return imagens_por_questao, avisos


def metadados_do_texto(texto_bruto: str) -> dict:
    """Extrai disciplina/professor/turma/bimestre/chamada do cabeçalho.

    O que não for encontrado volta vazio ("") para o operador preencher —
    nunca um placeholder que pareça dado real.
    """
    linhas = [l.strip() for l in texto_bruto.splitlines() if l.strip()]
    cabecalho = "\n".join(linhas[:15])
    meta = {"disciplina": "", "professor": "", "turma": "", "bimestre": "", "chamada": ""}

    m = re.search(r"(?im)^\s*(?:disciplina|mat[ée]ria)\s*:\s*(.+)$", cabecalho)
    if not m:
        m = re.search(r"(?im)avalia[çc][aã]o\s+de\s+([^\n—–-]+?)\s*(?:[—–-]|\n|$)", cabecalho)
    if m:
        meta["disciplina"] = m.group(1).strip(" .").upper()

    def valor(rotulo):
        m = re.search(rf"(?im){rotulo}\s*:\s*([^\n]+)", cabecalho)
        if not m:
            return ""
        v = re.split(r"\s{2,}|\t|\|", m.group(1).strip())[0].strip(" .")
        # Campo em branco no original (só underscores) não é dado.
        return v if re.search(r"[A-Za-zÀ-ÿ0-9]", v) else ""

    meta["professor"] = valor(r"professor(?:\(a\))?") or valor(r"prof\.")
    meta["turma"] = valor(r"turma")
    if not meta["turma"]:
        m = re.search(r"([1-9]º\s*ano(?:\s*[–-]\s*[A-ZÀ-Ú]+)?)", cabecalho, re.I)
        if m:
            meta["turma"] = m.group(1).strip()

    m = re.search(r"([1-4]º\s*bimestre)", cabecalho, re.I)
    if m:
        meta["bimestre"] = m.group(1).strip()
    m = re.search(r"([12]ª\s*chamada)", cabecalho, re.I)
    if m:
        meta["chamada"] = m.group(1).strip()
    return meta
