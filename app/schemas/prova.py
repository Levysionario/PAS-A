from typing import List, Optional
from pydantic import BaseModel, Field


class AlternativaSchema(BaseModel):
    letra: str
    texto: str


class TabelaQuestaoSchema(BaseModel):
    linhas: List[List[str]] = Field(default_factory=list)


class QuestaoSchema(BaseModel):
    numero: int
    enunciado: str
    tabela: Optional[TabelaQuestaoSchema] = None
    # Caminhos (relativos ao servidor) das imagens ancoradas a esta questão.
    # Sem este campo as imagens eram descartadas silenciosamente na extração.
    imagens: List[str] = Field(default_factory=list)
    alternativas: List[AlternativaSchema] = Field(default_factory=list)


class ProvaSchema(BaseModel):
    titulo: str = "Avaliação do Colégio Santo Antônio"
    tipo_avaliacao: str = "mensal"
    # Metadados ausentes ficam vazios para o operador preencher no painel.
    # Nunca usar placeholders como "DISCIPLINA"/"PROFESSOR" nem padrões
    # assumidos (bimestre/chamada) que pareçam dados reais no documento final.
    disciplina: str = ""
    professor: str = ""
    turma: str = ""
    bimestre: str = ""
    chamada: str = ""
    data_prova: str = "____/____/____"
    # Bloco de instruções do cabeçalho original, separado das questões.
    instrucoes: str = ""
    # Avisos de extração para exibir no comparador (ex.: imagem não ancorada,
    # metadado não encontrado). Nada deve ser descartado em silêncio.
    avisos: List[str] = Field(default_factory=list)
    is_adaptada: bool = False
    exibir_cabecalho: bool = True
    exibir_caixa_nota: Optional[bool] = None
    exibir_gabarito: bool = True
    qtd_questoes_gabarito: Optional[int] = None
    exibir_idiomas_gabarito: bool = False
    banner_customizado_path: Optional[str] = None
    nome_arquivo_original: Optional[str] = None
    questoes: List[QuestaoSchema] = Field(default_factory=list)
