import io
import json
import os
import re
from datetime import date
from pathlib import Path

import pymupdf as fitz
import streamlit as st
from docx import Document
from docxtpl import DocxTemplate
from dotenv import load_dotenv
from google import genai
from google.genai import types

load_dotenv()

st.set_page_config(page_title="Assistente Médico HU-UFMA", page_icon="🏥", layout="wide")

MODELOS_DIR = Path("modelos")
MODELOS_DIR.mkdir(exist_ok=True)
COORDS_FILE = MODELOS_DIR / "coordenadas.json"
MODELO_IA = "gemini-3.5-flash-lite"

MIME_MAP = {
    ".pdf": "application/pdf",
    ".png": "image/png",
    ".jpg": "image/jpeg",
    ".jpeg": "image/jpeg",
    ".webp": "image/webp",
}

MODELO_PADRAO_CM = """PRONT:  - L:  - NOME: 
CARTAO SUS: 
# ENFERMARIA CLINICA MEDICA - DD/MM/AAAA # Nº DIH
ADMISSAO EM 

# ID: 

# MOTIVO DA INTERNACAO: 

# DIAGNOSTICOS ATUAIS (LISTA DE PROBLEMAS):
1. 

# COMORBIDADES E ANTECEDENTES:
- 
- NEGA: 
- CIRURGIAS E INTERNACOES PREVIAS: 
- HSHV: 

# ALERGIAS: 

# MEDICACOES DE USO CONTINUO (DOMICILIARES):
- 
- HISTORICO MEDICAMENTOSO RECENTE / AJUSTES HOSPITALARES: 

# ANTIMICROBIANOS EM USO:
- 

# HDA: 

# EVOLUCAO: 

# CONTROLES 24H:
- PA:  | FC:  | FR:  | TAX:  | SPO2: 
- GLICEMIAS (HGT): 
- DIURESE:  | EVACUACOES:  | BALANCO HIDRICO: 

# ANTROPOMETRIA:
- PESO:  | ALTURA:  | IMC: 

# EXAME FISICO:
- GERAL: 
- AR: 
- ACV: 
- ABD: 
- EXT: 
- NEURO: 

# DISPOSITIVOS:
- 

# EXAMES COMPLEMENTARES:
>>> LABORATORIAIS:
- 

>>> SOROLOGIAS E MICROBIOLOGIA:
- 

>>> IMAGEM E EXAMES ESPECIALIZADOS:
- 

# PARECERES:
- 

# PENDENCIAS:
- 

# CONDUTA SOB ORIENTACAO DE STAFFS:
1. """

MODELO_PADRAO_CC = """PRONT:  - L:  - NOME: 
CARTAO SUS: 
# ENFERMARIA CIRURGICA - DD/MM/AAAA # Nº DIH # Nº DPO
ADMISSAO EM 

# ID: 

# MOTIVO DA INTERNACAO: 

# STATUS CIRURGICO E PROCEDIMENTOS:
- CIRURGIA PROPOSTA / REALIZADA: 
- DATA DA CIRURGIA: 
- CIRURGIAO RESPONSAVEL: 
- INTERCORRENCIAS INTRAOPERATORIAS: 

# DIAGNOSTICOS ATUAIS E PREVIOS:
1. 
- CIRURGIAS PREVIAS: 
- HSHV: 

# ALERGIAS: 

# MEDICACOES DE USO CONTINUO E MANEJO PERIOPERATORIO:
- 
- MANEJO PERIOPERATORIO: 

# ANTIMICROBIANOS EM USO (PROFILAXIA / TERAPEUTICA):
- 

# HDA: 

# EVOLUCAO: 

# CONTROLES 24H:
- PA:  | FC:  | FR:  | TAX:  | SPO2: 
- DIURESE:  | FLATOS/EVACUACOES:  | BALANCO HIDRICO: 

# ANTROPOMETRIA:
- PESO:  | ALTURA:  | IMC: 

# EXAME FISICO:
- GERAL: 
- AR: 
- ACV: 
- ABD: 
- FERIDA OPERATORIA (FO): 
- EXT: 
- NEURO: 

# DISPOSITIVOS E DRENOS:
- ACESSOS / SONDAS: 
- DRENOS: 

# EXAMES COMPLEMENTARES:
>>> LABORATORIAIS:
- 

>>> SOROLOGIAS E CULTURAS:
- 

>>> IMAGEM E EXAMES PRE/POS-OPERATORIOS:
- 

# PARECERES E RISCO CIRURGICO:
- 

# CHECK-LIST PRE-OPERATORIO:
- [ ] AVALIACAO DA ANESTESIOLOGIA
- [ ] RISCO CIRURGICO / PARECERES ESPECIALIZADOS
- [ ] EXAMES LABORATORIAIS E COAGULOGRAMA
- [ ] TIPAGEM SANGUINEA E RESERVA DE HEMOCOMPONENTES
- [ ] RESERVA DE LEITO DE UTI
- [ ] EXAMES DE IMAGEM / ESTADIAMENTO
- [ ] TERMO DE CONSENTIMENTO ASSINADO
- STATUS: 

# PENDENCIAS:
- 

# CONDUTA SOB ORIENTACAO DE STAFFS:
1. """

MODELO_CONSULTA_CM = """# AMBULATORIO DE [ESPECIALIDADE CLINICA] - DD/MM/AAAA
EQUIPE / PRECEPTORIA: 

# ID: 

# QP / MOTIVO DA CONSULTA: 

# DIAGNOSTICOS ATUAIS (LISTA DE PROBLEMAS):
1. 

# COMORBIDADES E ANTECEDENTES:
- 
- NEGA: 
- CIRURGIAS E INTERNACOES PREVIAS: 
- HSHV: 
- HF: 

# ALERGIAS: 

# MEDICACOES DE USO CONTINUO:
- 

# HDA: 

# EXAME FISICO:
- SINAIS VITAIS / ANTROPOMETRIA: 
- GERAL: 
- AR: 
- ACV: 
- ABD: 
- EXT: 
- NEURO / ESPECIFICO: 

# EXAMES COMPLEMENTARES:
>>> LABORATORIAIS:
- 

>>> SOROLOGIAS E MICROBIOLOGIA:
- 

>>> IMAGEM E EXAMES ESPECIALIZADOS:
- 

# AVALIACAO DE RISCO CIRURGICO:
- CIRURGIA PROPOSTA: 
- ESCORES E CLASSIFICACAO: 

# PENDENCIAS:
- 

# CONDUTA SOB ORIENTACAO DE STAFFS:
1. """

MODELO_CONSULTA_CC = """# AMBULATORIO DE [ESPECIALIDADE CIRURGICA] - DD/MM/AAAA
EQUIPE / PRECEPTORIA: 

# ID: 

# QP / MOTIVO DA CONSULTA: 

# STATUS CIRURGICO E PROGRAMACAO:
- PROCEDIMENTO / CIRURGIA PROPOSTA OU REALIZADA: 
- PROCEDIMENTOS PREVIOS RELACIONADOS: 
- STATUS / PROGRAMACAO: 

# DIAGNOSTICOS E COMORBIDADES:
1. 

# ANTECEDENTES E HSHV:
- CIRURGIAS E INTERNACOES PREVIAS: 
- COMORBIDADES NEGADAS: 
- HSHV: 

# ALERGIAS: 

# MEDICACOES DE USO CONTINUO E MANEJO PERIOPERATORIO:
- 
- MANEJO PERIOPERATORIO: 

# HDA: 

# EXAME FISICO:
- EXAME FISICO ESPECIFICO: 
- SINAIS VITAIS / ANTROPOMETRIA: 
- GERAL: 
- AR / ACV / ABD / EXT: 

# EXAMES COMPLEMENTARES:
>>> LABORATORIAIS:
- 

>>> IMAGEM E EXAMES ESPECIALIZADOS:
- 

# RISCO CIRURGICO E CHECK-LIST PRE-OPERATORIO:
- 

# PENDENCIAS:
- 

# CONDUTA SOB ORIENTACAO DE STAFFS:
1. """

ESPECIFICACOES_HUUFMA = {
    "APAC (FOR.GAS.243)": (
        "Formulário oficial FOR.GAS.243 (Versão 07) - APAC / Laudo de Solicitação/Autorização. "
        "Estabelecimento Solicitante: HOSPITAL UNIVERSITÁRIO - HU-UFMA | CNES: 2726653.\n"
        "Campos do formulário (deixe em branco se não houver no texto):\n"
        "- NOME DO PACIENTE:\n"
        "- Nº DO PRONTUÁRIO:\n"
        "- CARTÃO NACIONAL DE SAÚDE (CNS):\n"
        "- DATA DE NASCIMENTO:\n"
        "- SEXO:\n"
        "- RAÇA/COR:\n"
        "- NOME DA MÃE:\n"
        "- NOME DO RESPONSÁVEL:\n"
        "- TELEFONE / CELULAR:\n"
        "- ENDEREÇO (RUA, Nº, BAIRRO):\n"
        "- MUNICÍPIO DE RESIDÊNCIA / CÓD. IBGE / CEP:\n"
        "- CÓD. PROCEDIMENTO PRINCIPAL:\n"
        "- NOME DO PROCEDIMENTO PRINCIPAL:\n"
        "- QTDE:\n"
        "- PROCEDIMENTO(S) SECUNDÁRIO(S):\n"
        "- JUSTIFICATIVA DO(S) PROCEDIMENTO(S) SOLICITADO(S):\n"
        "- DESCRIÇÃO DO DIAGNÓSTICO:\n"
        "- CID 10 PRINCIPAL:\n"
        "- CID 10 SECUNDÁRIO:\n"
        "- CID 10 CAUSAS ASSOCIADAS:\n"
        "- OBSERVAÇÕES:\n"
        "- NOME DO PROFISSIONAL SOLICITANTE:\n"
        "- DATA DE SOLICITAÇÃO:"
    ),
    "Requisição de Exames de Imagem (FOR.GAS.059)": (
        "Formulário oficial FOR.GAS.059 (Versão 03) - Requisição de Exames de Imagem do HU-UFMA.\n"
        "Campos exatos do formulário (deixe em branco se não houver no texto):\n"
        "- NOME:\n"
        "- DATA DE NASCIMENTO:\n"
        "- PRONTUÁRIO:\n"
        "- CLÍNICA:\n"
        "- CARTÃO SUS:\n"
        "- LEITO:\n"
        "- DADOS CLÍNICOS:\n"
        "- EXAMES SOLICITADOS:\n"
        "- Nº DA SOLICITAÇÃO:\n"
        "- DATA:"
    ),
    "Relatório Médico (INSS / Perícia)": (
        "Gere o relatório médico em TEXTO CORRIDO seguindo EXATAMENTE a estrutura abaixo "
        "(não use formato 'CAMPO: valor', use exatamente os parágrafos e linhas de assinatura deste modelo):\n\n"
        "RELATÓRIO MÉDICO\n\n"
        "Atesto, para os devidos fins, que o(a) paciente [nome completo], nascido(a) em [dd/mm/aaaa], CPF [número], "
        "está em acompanhamento médico desde [data] por [descrição da condição].\n\n"
        "O(A) paciente apresentou [principais sintomas, início e evolução], realizou [exames e resultados relevantes] "
        "e segue em tratamento com [medicamentos, terapias ou procedimentos].\n\n"
        "Atualmente, encontra-se [estável / em melhora / com piora], apresentando [sintomas e limitações atuais]. "
        "Recomendo [continuidade do tratamento, afastamento por X dias, restrições e retorno].\n\n"
        "CID: [código CID-10 adequado]\n\n"
        "Declaro que estou ciente e autorizo a indicação do CID neste relatório.\n\n"
        "______________________________________\n"
        "Paciente ou responsável legal\n\n"
        "[Cidade - UF, padrão São Luís - MA], [dd/mm/aaaa].\n\n"
        "______________________________________\n"
        "Dr(a). [nome completo]\n"
        "CRM [número/UF] - RQE [número, se houver]\n"
        "Assinatura e carimbo\n\n"
        "Obs.: Se algum dado cadastral (como data de nascimento, CPF, nome do médico ou RQE) não constar nos dados enviados, "
        "deixe o espaço em branco limpo sem escrever colchetes ou 'NÃO INFORMADO'."
    ),
    "Atestado Médico / Declaração de Internação": (
        "Gere o atestado médico em TEXTO CORRIDO seguindo EXATAMENTE a estrutura abaixo "
        "(não use formato 'CAMPO: valor', use exatamente os parágrafos e linhas de assinatura deste modelo):\n\n"
        "ATESTADO MÉDICO\n\n"
        "Atesto, para os devidos fins, que o(a) paciente [nome completo], nascido(a) em [dd/mm/aaaa], CPF [número], "
        "[esteve internado(a) neste serviço hospitalar (HU-UFMA) no período de dd/mm/aaaa a dd/mm/aaaa / foi atendido(a) nesta data] "
        "em decorrência de [descrição objetiva da condição clínica / procedimento], necessitando de [afastamento de suas atividades laborais/escolares por X dias a contar de dd/mm/aaaa / repouso médico].\n\n"
        "CID: [código CID-10 adequado]\n\n"
        "Declaro que estou ciente e autorizo a indicação do CID neste atestado.\n\n"
        "______________________________________\n"
        "Paciente ou responsável legal\n\n"
        "[Cidade - UF, padrão São Luís - MA], [dd/mm/aaaa].\n\n"
        "______________________________________\n"
        "Dr(a). [nome completo]\n"
        "CRM [número/UF] - RQE [número, se houver]\n"
        "Assinatura e carimbo\n\n"
        "Obs.: Se algum dado cadastral (como data de nascimento, CPF, nome do médico ou RQE) não constar nos dados enviados, "
        "deixe o espaço em branco limpo sem escrever colchetes ou 'NÃO INFORMADO'."
    ),
    "Receituário Simples (FOR.GAS.055)": (
        "Formulário oficial FOR.GAS.055 - Receituário Simples do HU-UFMA (2 vias).\n"
        "Regras obrigatórias de formatação da prescrição:\n"
        "1. NOME: em MAIÚSCULAS (ou vazio se não informado).\n"
        "2. Agrupar os medicamentos por via de administração em MAIÚSCULAS (ex.: USO ORAL, USO TÓPICO, USO SUBCUTÂNEO, USO NASAL, USO INALATÓRIO, USO OFTÁLMICO). "
        "Se houver uso contínuo e temporário/sintomático na mesma via, sinalizar claramente.\n"
        "3. Numeração sequencial contínua (1., 2., 3....) sem reiniciar ao mudar de via.\n"
        "4. Linha do medicamento: NOME GENÉRICO E CONCENTRAÇÃO em MAIÚSCULAS, seguido de ' | ' e a QUANTIDADE/REGIME (ex.: 1. DIOSMIN 1000 MG | CONTÍNUO ou 2. UREIA 10% CREME | 01 TUBO).\n"
        "5. QUANTIDADE PADRÃO OBRIGATÓRIA: NUNCA escreva '[CONFIRMAR]', '[A CONFIRMAR]' ou colchetes! "
        "Se o usuário não informar a quantidade exata, defina automaticamente a quantidade comercial padrão adequada ao medicamento e à posologia: "
        "ex.: '01 TUBO' ou '01 BISNAGA' para cremes/pomadas; '01 FRASCO' para gotas, colírios, sprays ou soluções; '01 CAIXA' ou '30 COMPRIMIDOS' (ou 'CONTÍNUO') para medicamentos orais de uso diário; "
        "ou o número exato de comprimidos/ampolas compatível com a duração do tratamento.\n"
        "6. Linha da posologia (logo abaixo do medicamento, sem linha em branco): iniciar com verbo simples no infinitivo (Tomar, Passar, Aplicar, Pingar, Usar), "
        "curta, clara, sem jargões médicos e sem repetir a via (ex.: 'Tomar 01 comprimido ao dia.' ou 'Passar na pele afetada 1 a 2 vezes ao dia.').\n"
        "Saída exata no formato:\n"
        "NOME: \n"
        "DATA DE NASCIMENTO: \n"
        "PRESCRIÇÃO:\n"
        "USO ...\n"
        "1. MEDICAMENTO CONCENTRAÇÃO | QUANTIDADE\n"
        "Posologia simples.\n"
        "DATA: "
    ),
    "Receituário Controle Especial (FOR.GAS.795)": (
        "Formulário oficial FOR.GAS.795 - Receituário Controle Especial do HU-UFMA (2 vias).\n"
        "Regras obrigatórias:\n"
        "1. PACIENTE em MAIÚSCULAS.\n"
        "2. Agrupar por via de administração em MAIÚSCULAS (ex.: USO ORAL) e numerar sequencialmente (1., 2....).\n"
        "3. Linha do medicamento: NOME GENÉRICO, FORMA FARMACÊUTICA E CONCENTRAÇÃO em MAIÚSCULAS | QUANTIDADE EXATA por extenso entre parênteses (ex.: 1. ESCITALOPRAM 10 MG COMPRIMIDO | 30 (TRINTA) COMPRIMIDOS). "
        "Se o usuário não informar a quantidade, preencha automaticamente uma quantidade padrão adequada (ex.: 30 (TRINTA) COMPRIMIDOS ou 01 (UM) FRASCO) — NUNCA use '[CONFIRMAR]' ou '[A CONFIRMAR]'.\n"
        "4. Posologia logo abaixo (sem linha em branco) iniciando com verbo simples no infinitivo (Tomar, Aplicar, Usar), curta e objetiva, sem repetir 'por via oral' quando já estiver sob USO ORAL.\n"
        "Saída exata no formato:\n"
        "PRESCRITOR: \n"
        "PACIENTE: \n"
        "DT NASC.: \n"
        "ENDEREÇO: \n"
        "PRESCRIÇÃO:\n"
        "USO ...\n"
        "1. MEDICAMENTO CONCENTRAÇÃO | QUANTIDADE\n"
        "Posologia simples.\n"
        "DATA: "
    ),
}

TERMOS_BUSCA_MODELO = {
    "APAC (FOR.GAS.243)": ["apac", "243"],
    "Requisição de Exames de Imagem (FOR.GAS.059)": [
        "solicitação de exames de imagem",
        "solicitacao de exames de imagem",
        "exames de imagem",
        "imagem",
        "059",
    ],
    "Atestado Médico / Declaração de Internação": ["atestado", "internacao", "internação", "declaracao"],
    "Relatório Médico (INSS / Perícia)": ["relatorio", "relatório", "inss", "pericia"],
    "Receituário Simples (FOR.GAS.055)": ["receituário comum", "receituario comum", "comum", "055", "simples"],
    "Receituário Controle Especial (FOR.GAS.795)": ["controle especial", "especial", "795"],
}


def _parse_data_br(texto_data: str) -> date | None:
    partes = texto_data.strip().split("/")
    if len(partes) != 3:
        return None
    d, m, a = int(partes[0]), int(partes[1]), int(partes[2])
    if a < 100:
        a += 2000
    try:
        return date(a, m, d)
    except ValueError:
        return None


def calcular_dih_e_dpo(texto: str, data_ref: date, incluir_dia_admissao: bool = False) -> str:
    linhas_info = [f"DATA DE REFERÊNCIA DA EVOLUÇÃO: {data_ref.strftime('%d/%m/%Y')}"]
    m_adm = re.search(
        r"(?:ADMISS[ÃA]O|INTERNA[ÇC][ÃA]O|DIH\s*DESDE)\s*(?:EM|:)?\s*(\d{1,2}/\d{1,2}/\d{2,4})",
        texto,
        re.IGNORECASE,
    )
    if m_adm:
        dt_adm = _parse_data_br(m_adm.group(1))
        if dt_adm and data_ref >= dt_adm:
            dih = (data_ref - dt_adm).days + (1 if incluir_dia_admissao else 0)
            linhas_info.append(
                f"DATA DE ADMISSÃO DETECTADA: {dt_adm.strftime('%d/%m/%Y')} -> CALCULO EXATO: {dih}º DIH (PREENCHA {dih}º DIH NO CABEÇALHO)."
            )
    else:
        linhas_info.append(
            "DATA DE ADMISSÃO NÃO DETECTADA AUTOMATICAMENTE: se houver data de admissão no texto, calcule os dias corridos até a data da evolução e preencha o Nº DIH."
        )

    m_cir = re.search(
        r"(?:CIRURGIA|CRVM|PROCEDIMENTO|OPERAD[OA]|POI\s*DE)\s*(?:EM|:)?\s*\(?(\d{1,2}/\d{1,2}/\d{2,4})\)?",
        texto,
        re.IGNORECASE,
    )
    if m_cir:
        dt_cir = _parse_data_br(m_cir.group(1))
        if dt_cir and data_ref >= dt_cir:
            dpo = (data_ref - dt_cir).days
            linhas_info.append(
                f"DATA DA CIRURGIA DETECTADA: {dt_cir.strftime('%d/%m/%Y')} -> CALCULO EXATO: {dpo}º DPO."
            )
    return "\n".join(linhas_info)


def extrair_texto_docx(file_bytes: bytes) -> str:
    doc = Document(io.BytesIO(file_bytes))
    partes = [p.text for p in doc.paragraphs if p.text.strip()]
    for tabela in doc.tables:
        for linha in tabela.rows:
            celulas = [c.text.strip() for c in linha.cells if c.text.strip()]
            if celulas:
                partes.append(" | ".join(celulas))
    return "\n".join(partes)


def chamar_ia(api_key: str, prompt: str, anexos=None, json_mode: bool = False, temperature: float = 0.2) -> str:
    if not api_key:
        raise ValueError("Informe sua GEMINI_API_KEY na barra lateral ou no arquivo .env.")
    client = genai.Client(api_key=api_key)
    conteudos = [prompt]
    for nome, dados in anexos or []:
        ext = Path(nome).suffix.lower()
        if ext in MIME_MAP:
            conteudos.append(types.Part.from_bytes(data=dados, mime_type=MIME_MAP[ext]))
        elif ext == ".docx":
            conteudos.append(f"\n[MODELO DOCX '{nome}']:\n{extrair_texto_docx(dados)}")
        elif ext == ".txt":
            conteudos.append(f"\n[ARQUIVO '{nome}']:\n{dados.decode('utf-8', errors='ignore')}")
    config = types.GenerateContentConfig(temperature=temperature)
    if json_mode:
        config.response_mime_type = "application/json"
    resposta = client.models.generate_content(model=MODELO_IA, contents=conteudos, config=config)
    return (resposta.text or "").strip()


def criar_docx_limpo(titulo: str, conteudo: str) -> bytes:
    doc = Document()
    if titulo:
        doc.add_heading(titulo, level=2)
    for linha in conteudo.splitlines():
        doc.add_paragraph(linha)
    buffer = io.BytesIO()
    doc.save(buffer)
    return buffer.getvalue()


def preencher_docx_modelo(modelo_bytes: bytes, conteudo_gerado: str, dados_id: dict, api_key: str):
    try:
        tpl = DocxTemplate(io.BytesIO(modelo_bytes))
        tags = sorted(tpl.get_undeclared_template_variables())
    except Exception:
        tags = []
    if tags:
        prompt_json = (
            f"Preencha os campos JSON: {tags}\n"
            f"IDENTIFICAÇÃO: {json.dumps(dados_id, ensure_ascii=False)}\n"
            f"CONTEÚDO:\n{conteudo_gerado}\n"
            "Retorne APENAS JSON válido sem Markdown. Se não houver informação para um campo, deixe string vazia \"\"."
        )
        contexto = json.loads(chamar_ia(api_key, prompt_json, json_mode=True))
        tpl.render(contexto)
        out = io.BytesIO()
        tpl.save(out)
        return out.getvalue()
    doc = Document(io.BytesIO(modelo_bytes))
    doc.add_paragraph("")
    for linha in conteudo_gerado.splitlines():
        doc.add_paragraph(linha)
    out = io.BytesIO()
    doc.save(out)
    return out.getvalue()


def _parse_campos_chave_valor(texto: str) -> dict[str, str]:
    dados: dict[str, str] = {}
    chave_atual = None
    for linha in texto.splitlines():
        s = linha.strip()
        if not s:
            continue
        s_limpa = re.sub(r"^[-*•]\s*", "", s)
        m = re.match(r"^([A-ZÀ-Ú0-9\s/().º°\-]{2,55}):\s*(.*)$", s_limpa)
        if m:
            chave = m.group(1).strip().upper()
            valor = m.group(2).strip()
            dados[chave] = valor
            chave_atual = chave
        elif chave_atual:
            dados[chave_atual] = (dados[chave_atual] + "\n" + s).strip()
    return dados


def _encontrar_rect_rotulo(pagina: fitz.Page, termos: list[str], y_max_ratio: float = 1.0, ocorrencia: int = 0) -> fitz.Rect | None:
    limite_y = pagina.rect.height * y_max_ratio
    for termo in termos:
        hits = pagina.search_for(termo)
        validos = [r for r in hits if r.y0 <= limite_y]
        if len(validos) > ocorrencia:
            return validos[ocorrencia]
    return None


def _detectar_limites_horizontais_via(
    pagina: fitz.Page,
    via: int,
    meio_x: float,
    w_pag: float,
    rn: fitz.Rect | None,
) -> tuple[float, float]:
    x_min_busca = 5.0 if via == 0 else (meio_x + 2.0)
    x_max_busca = (meio_x - 2.0) if via == 0 else (w_pag - 5.0)

    bordas_x0: list[float] = []
    bordas_x1: list[float] = []
    for d in pagina.get_drawings():
        r = d.get("rect")
        if not r:
            continue
        if r.width >= 180.0 and r.x0 >= x_min_busca and r.x1 <= x_max_busca:
            bordas_x0.append(float(r.x0))
            bordas_x1.append(float(r.x1))

    if bordas_x0 and bordas_x1:
        box_x0 = min(bordas_x0)
        box_x1 = max(bordas_x1)
        x_esq = max(box_x0 + 6.0, (rn.x0 + 2.0) if rn else (box_x0 + 6.0))
        x_dir = box_x1 - 8.0
        if x_dir - x_esq >= 140.0:
            return x_esq, x_dir

    if via == 0:
        x_esq = (rn.x0 + 2.0) if rn else 34.0
        x_dir = meio_x - 34.0
    else:
        x_esq = (rn.x0 + 2.0) if rn else (meio_x + 34.0)
        x_dir = w_pag - 34.0
    return x_esq, x_dir


def _renderizar_prescricao_na_via(
    pagina: fitz.Page,
    x_esq: float,
    x_dir: float,
    y_topo: float,
    y_base: float,
    presc_txt: str,
    data_str: str,
    cor_tinta: tuple[float, float, float],
    fs_base: float = 8.5,
):
    largura_util = max(80.0, x_dir - x_esq)
    espaco_rodape = 54.0 if data_str else 38.0
    y_limite_corpo = max(y_topo + 30.0, y_base - espaco_rodape)

    presc_limpo = re.sub(r"\[\s*A?\s*CONFIRMAR\s*\]", "01 UNIDADE", presc_txt or "", flags=re.IGNORECASE)
    linhas_raw = [l.strip() for l in presc_limpo.splitlines() if l.strip()]

    def medir_e_simular(fs: float) -> tuple[bool, list[tuple[str, str]]]:
        itens: list[tuple[str, str]] = []
        y = y_topo + fs + 2.0
        for linha in linhas_raw:
            if re.match(r"^(USO\s+[A-ZÀ-Ú\s/()-]+|VIA\s+DE\s+ADMINISTRA[ÇC][ÃA]O.*)$", linha, re.IGNORECASE):
                titulo_via = re.sub(r"^VIA\s+DE\s+ADMINISTRA[ÇC][ÃA]O\s*:?\s*", "USO ", linha, flags=re.IGNORECASE).upper()
                if len(itens) > 0:
                    y += fs * 0.45
                itens.append(("via", titulo_via))
                y += fs * 1.35
                continue

            m_med = re.match(r"^(\d+\.\s*.+?)(?:\s*\|\s*(.+))?$", linha)
            if m_med:
                esq = m_med.group(1).strip().upper()
                qtd = (m_med.group(2) or "").strip().upper()
                if len(itens) > 0:
                    y += fs * 0.35
                if qtd:
                    w_esq = fitz.get_text_length(esq + " ", fontname="hebo", fontsize=fs)
                    w_qtd = fitz.get_text_length(" " + qtd, fontname="hebo", fontsize=fs)
                    w_und = fitz.get_text_length("_", fontname="hebo", fontsize=fs)
                    espaco_restante = largura_util - w_esq - w_qtd
                    if espaco_restante >= w_und * 3:
                        n_und = max(3, int(espaco_restante // w_und) - 1)
                        linha_med = f"{esq} {'_' * n_und} {qtd}"
                        itens.append(("med", linha_med))
                        y += fs * 1.25
                    else:
                        itens.append(("med", esq))
                        y += fs * 1.2
                        itens.append(("med", f"Qtd.: {qtd}"))
                        y += fs * 1.2
                else:
                    itens.append(("med", esq))
                    y += fs * 1.25
                continue

            palavras = linha.split()
            atual = ""
            for p in palavras:
                candidato = f"{atual} {p}".strip()
                if fitz.get_text_length(candidato, fontname="helv", fontsize=fs) <= (largura_util - 10.0):
                    atual = candidato
                else:
                    if atual:
                        itens.append(("pos", atual))
                        y += fs * 1.18
                    atual = p
            if atual:
                itens.append(("pos", atual))
                y += fs * 1.18

        return (y <= y_limite_corpo), itens

    fs_escolhido = fs_base
    itens_finais: list[tuple[str, str]] = []
    for fs_tentativa in [fs_base, 8.0, 7.5, 7.0, 6.5, 6.0]:
        cabe, itens_finais = medir_e_simular(fs_tentativa)
        fs_escolhido = fs_tentativa
        if cabe:
            break

    y_cursor = y_topo + fs_escolhido + 2.0
    for idx, (tipo, texto_linha) in enumerate(itens_finais):
        if y_cursor > y_limite_corpo:
            break
        if tipo == "via":
            if idx > 0:
                y_cursor += fs_escolhido * 0.45
            pagina.insert_text(
                fitz.Point(x_esq, y_cursor),
                texto_linha,
                fontsize=fs_escolhido,
                fontname="hebo",
                color=cor_tinta,
            )
            y_cursor += fs_escolhido * 1.35
        elif tipo == "med":
            if idx > 0 and itens_finais[idx - 1][0] != "via":
                y_cursor += fs_escolhido * 0.35
            pagina.insert_text(
                fitz.Point(x_esq, y_cursor),
                texto_linha,
                fontsize=fs_escolhido,
                fontname="hebo",
                color=cor_tinta,
            )
            y_cursor += fs_escolhido * 1.22
        else:
            pagina.insert_text(
                fitz.Point(x_esq + 8.0, y_cursor),
                texto_linha,
                fontsize=fs_escolhido,
                fontname="helv",
                color=cor_tinta,
            )
            y_cursor += fs_escolhido * 1.18

    if data_str:
        y_data = y_base - 6.0
        y_ass = y_data - 14.0
        x_centro = (x_esq + x_dir) / 2.0
        linha_ass = "_______________________________"
        w_ass = fitz.get_text_length(linha_ass, fontname="helv", fontsize=8.0)
        pagina.insert_text(
            fitz.Point(max(x_esq, x_centro - w_ass / 2.0), y_ass),
            linha_ass,
            fontsize=8.0,
            fontname="helv",
            color=cor_tinta,
        )
        txt_data = f"SÃO LUÍS/MA – {data_str}"
        w_data = fitz.get_text_length(txt_data, fontname="hebo", fontsize=8.0)
        pagina.insert_text(
            fitz.Point(max(x_esq, x_centro - w_data / 2.0), y_data),
            txt_data,
            fontsize=8.0,
            fontname="hebo",
            color=cor_tinta,
        )


def _detectar_linhas_pautadas_ce(
    pagina: fitz.Page,
    x_esq: float,
    x_dir: float,
    y_topo: float,
    y_base: float,
) -> list[float]:
    ys: list[float] = []
    for d in pagina.get_drawings():
        r = d.get("rect")
        if not r:
            continue
        if (
            r.height <= 3.0
            and r.width >= (x_dir - x_esq) * 0.45
            and r.x0 >= x_esq - 10.0
            and r.x1 <= x_dir + 15.0
            and y_topo <= r.y0 <= y_base
        ):
            ys.append(float(r.y0))

    if len(ys) < 4:
        for b in pagina.get_text("blocks"):
            bx0, by0, bx1, by1, btxt = b[0], b[1], b[2], b[3], b[4]
            if "___" in btxt and bx0 >= x_esq - 15.0 and bx1 <= x_dir + 20.0 and y_topo <= by1 <= y_base:
                ys.append(float(by1) - 2.0)

    ys_unicos: list[float] = []
    for y in sorted(ys):
        if not ys_unicos or abs(y - ys_unicos[-1]) >= 6.0:
            ys_unicos.append(y)

    if len(ys_unicos) < 4:
        n_linhas = 9
        passo = (y_base - y_topo) / (n_linhas + 0.5)
        ys_unicos = [y_topo + passo * (i + 1) for i in range(n_linhas)]

    return ys_unicos


def _parse_medicamentos_estruturados_ce(presc_txt: str) -> list[dict]:
    """
    Extrai cada medicamento com sua via, nome/concentração, quantidade e posologia
    para permitir renumerar a partir de 1. em cada folha de Controle Especial.
    """
    presc_limpo = re.sub(r"\[\s*A?\s*CONFIRMAR\s*\]", "30 (TRINTA) COMPRIMIDOS", presc_txt or "", flags=re.IGNORECASE)
    linhas_raw = [l.strip() for l in presc_limpo.splitlines() if l.strip()]
    meds: list[dict] = []
    via_atual = ""

    for linha in linhas_raw:
        if re.match(r"^(USO\s+[A-ZÀ-Ú\s/()-]+|VIA\s+DE\s+ADMINISTRA[ÇC][ÃA]O.*)$", linha, re.IGNORECASE):
            via_atual = re.sub(r"^VIA\s+DE\s+ADMINISTRA[ÇC][ÃA]O\s*:?\s*", "USO ", linha, flags=re.IGNORECASE).upper()
            continue

        m_med = re.match(r"^\d+\.\s*(.+?)(?:\s*\|\s*(.+))?$", linha)
        if m_med:
            meds.append({
                "via": via_atual,
                "nome": m_med.group(1).strip().upper(),
                "qtd": (m_med.group(2) or "").strip().upper(),
                "posologia": [],
            })
            continue

        if meds:
            meds[-1]["posologia"].append(linha)

    return meds


def _montar_linhas_bloco_ce(
    med: dict,
    numero_na_folha: int,
    mostrar_via: bool,
    largura_util: float,
    fs: float = 8.0,
) -> list[tuple[str, str]]:
    """Formata um medicamento com a numeração reiniciada para a folha atual."""
    linhas_bloco: list[tuple[str, str]] = []

    def quebrar_texto(texto: str, fonte: str, max_w: float) -> list[str]:
        palavras = texto.split()
        out_l: list[str] = []
        atual = ""
        for p in palavras:
            cand = f"{atual} {p}".strip()
            if fitz.get_text_length(cand, fontname=fonte, fontsize=fs) <= max_w:
                atual = cand
            else:
                if atual:
                    out_l.append(atual)
                atual = p
        if atual:
            out_l.append(atual)
        return out_l

    if mostrar_via and med.get("via"):
        linhas_bloco.append(("hebo", med["via"]))

    esq = f"{numero_na_folha}. {med['nome']}"
    qtd = med.get("qtd", "")
    if qtd:
        w_esq = fitz.get_text_length(esq + " ", fontname="hebo", fontsize=fs)
        w_qtd = fitz.get_text_length(" " + qtd, fontname="hebo", fontsize=fs)
        w_und = fitz.get_text_length("_", fontname="hebo", fontsize=fs)
        espaco = largura_util - w_esq - w_qtd
        if espaco >= w_und * 3:
            n_und = max(3, int(espaco // w_und) - 1)
            linhas_bloco.append(("hebo", f"{esq} {'_' * n_und} {qtd}"))
        else:
            for seg in quebrar_texto(f"{esq} — {qtd}", "hebo", largura_util):
                linhas_bloco.append(("hebo", seg))
    else:
        for seg in quebrar_texto(esq, "hebo", largura_util):
            linhas_bloco.append(("hebo", seg))

    for pos_l in med.get("posologia", []):
        for seg in quebrar_texto(pos_l, "helv", largura_util - 6.0):
            linhas_bloco.append(("helv", seg))

    return linhas_bloco


def _paginar_medicamentos_ce(
    meds: list[dict],
    largura_util: float,
    linhas_uteis_por_folha: int,
    fs: float = 8.0,
) -> list[list[tuple[str, str]]]:
    """
    Distribui os medicamentos em 1 ou mais receituários de Controle Especial,
    sempre reiniciando a numeração (1., 2., 3...) em cada folha.
    """
    if not meds:
        return [[]]

    paginas: list[list[tuple[str, str]]] = []
    linhas_folha_atual: list[tuple[str, str]] = []
    num_na_folha = 1
    ultima_via_na_folha = ""

    for med in meds:
        mostrar_via = bool(med.get("via") and med["via"] != ultima_via_na_folha)
        bloco = _montar_linhas_bloco_ce(med, num_na_folha, mostrar_via, largura_util, fs)

        # Se não couber nesta folha e já houver itens nela, fecha esta folha e inicia a próxima do nº 1
        if len(linhas_folha_atual) + len(bloco) > linhas_uteis_por_folha and linhas_folha_atual:
            paginas.append(linhas_folha_atual)
            linhas_folha_atual = []
            num_na_folha = 1
            ultima_via_na_folha = ""
            mostrar_via = bool(med.get("via"))
            bloco = _montar_linhas_bloco_ce(med, num_na_folha, mostrar_via, largura_util, fs)

        if len(bloco) > linhas_uteis_por_folha:
            for i in range(0, len(bloco), linhas_uteis_por_folha):
                paginas.append(bloco[i : i + linhas_uteis_por_folha])
            linhas_folha_atual = []
            num_na_folha = 1
            ultima_via_na_folha = ""
            continue

        linhas_folha_atual.extend(bloco)
        num_na_folha += 1
        if med.get("via"):
            ultima_via_na_folha = med["via"]

    if linhas_folha_atual:
        paginas.append(linhas_folha_atual)

    return paginas


def _renderizar_controle_especial_multipagina(
    modelo_bytes: bytes,
    kv: dict[str, str],
    cor_tinta: tuple[float, float, float],
) -> tuple[bytes, list[bytes]]:
    doc_base = fitz.open(stream=modelo_bytes, filetype="pdf")
    pag0 = doc_base[0]
    w_pag = float(pag0.rect.width)
    h_pag = float(pag0.rect.height)
    meio_x = w_pag / 2.0

    def medir_via(pag: fitz.Page, via: int) -> dict:
        x_busca_min = 8.0 if via == 0 else (meio_x + 4.0)
        x_busca_max = (meio_x - 4.0) if via == 0 else (w_pag - 8.0)

        def achar(termos):
            for t in termos:
                for r in pag.search_for(t):
                    if x_busca_min <= r.x0 <= x_busca_max:
                        return r
            return None

        r_emit = achar(["Nome completo e CRM do prescritor"])
        r_pac = achar(["Paciente:"])
        r_dn = achar(["DT NASC.", "DT NASC"])
        r_end = achar(["Endereço:", "Endereco:"])
        r_presc = achar(["Prescrição:", "Prescricao:"])
        r_comp = achar(["IDENTIFICAÇÃO DO COMPRADOR", "IDENTIFICACAO DO COMPRADOR"])

        x_esq, x_dir = _detectar_limites_horizontais_via(pag, via, meio_x, w_pag, r_pac)

        y_topo_presc = (r_presc.y1 + 2.0) if r_presc else (h_pag * 0.34)
        y_base_presc = (r_comp.y0 - 6.0) if (r_comp and r_comp.y0 > y_topo_presc + 30.0) else (h_pag * 0.68)
        linhas_y = _detectar_linhas_pautadas_ce(pag, x_esq, x_dir, y_topo_presc, y_base_presc)

        return {
            "r_emit": r_emit,
            "r_pac": r_pac,
            "r_dn": r_dn,
            "r_end": r_end,
            "r_presc": r_presc,
            "x_esq": x_esq,
            "x_dir": x_dir,
            "linhas_y": linhas_y,
        }

    geo0 = medir_via(pag0, 0)
    largura_util = max(120.0, geo0["x_dir"] - geo0["x_esq"])
    total_linhas_pautadas = len(geo0["linhas_y"])
    linhas_uteis_meds = max(3, total_linhas_pautadas - 1)

    presc_txt = kv.get("PRESCRIÇÃO", kv.get("PRESCRICAO", ""))
    meds_estruturados = _parse_medicamentos_estruturados_ce(presc_txt)
    paginas_meds = _paginar_medicamentos_ce(meds_estruturados, largura_util, linhas_uteis_meds, fs=8.0)
    doc_base.close()

    doc_final = fitz.open()
    pdfs_individuais: list[bytes] = []
    data_str = (kv.get("DATA") or "").strip()

    for linhas_desta_folha in paginas_meds:
        doc_folha = fitz.open(stream=modelo_bytes, filetype="pdf")
        pag = doc_folha[0]

        for via in (0, 1):
            g = medir_via(pag, via)
            x_esq = g["x_esq"]
            x_dir = g["x_dir"]
            linhas_y = g["linhas_y"]

            if g["r_emit"] and kv.get("PRESCRITOR"):
                re_rect = g["r_emit"]
                pag.insert_text(
                    fitz.Point(x_esq + 4.0, re_rect.y0 - 4.0),
                    kv["PRESCRITOR"].upper(),
                    fontsize=7.5,
                    fontname="hebo",
                    color=cor_tinta,
                )

            if g["r_pac"] and (kv.get("PACIENTE") or kv.get("NOME")):
                rp = g["r_pac"]
                nome_val = (kv.get("PACIENTE") or kv.get("NOME") or "").upper()
                pag.insert_text(
                    fitz.Point(rp.x1 + 4.0, rp.y1 - 2.0),
                    nome_val,
                    fontsize=8.0,
                    fontname="hebo",
                    color=cor_tinta,
                )

            if g["r_dn"] and (kv.get("DT NASC.") or kv.get("DATA DE NASCIMENTO")):
                rd = g["r_dn"]
                dn_val = kv.get("DT NASC.") or kv.get("DATA DE NASCIMENTO") or ""
                pag.insert_text(
                    fitz.Point(rd.x0 + 2.0, rd.y1 + 11.0),
                    dn_val,
                    fontsize=8.0,
                    fontname="helv",
                    color=cor_tinta,
                )

            if g["r_end"] and (kv.get("ENDEREÇO") or kv.get("ENDERECO")):
                rend = g["r_end"]
                end_val = kv.get("ENDEREÇO") or kv.get("ENDERECO") or ""
                pag.insert_text(
                    fitz.Point(rend.x1 + 4.0, rend.y1 - 2.0),
                    end_val,
                    fontsize=7.8,
                    fontname="helv",
                    color=cor_tinta,
                )

            for i_linha, (fonte_l, texto_l) in enumerate(linhas_desta_folha):
                if i_linha >= len(linhas_y) - 1:
                    break
                y_base_linha = linhas_y[i_linha] - 2.0
                x_inicio = x_esq if fonte_l == "hebo" else (x_esq + 6.0)
                pag.insert_text(
                    fitz.Point(x_inicio, y_base_linha),
                    texto_l,
                    fontsize=8.0,
                    fontname=fonte_l,
                    color=cor_tinta,
                )

            # Data fixa no final da última linha pautada (sem indicador 1/6, 2/6)
            if data_str and linhas_y:
                y_ultima_linha = linhas_y[-1] - 2.0
                txt_data_rodape = f"SÃO LUÍS/MA – {data_str}"
                w_data = fitz.get_text_length(txt_data_rodape, fontname="hebo", fontsize=8.0)
                pag.insert_text(
                    fitz.Point(max(x_esq, x_dir - w_data), y_ultima_linha),
                    txt_data_rodape,
                    fontsize=8.0,
                    fontname="hebo",
                    color=cor_tinta,
                )

        pdfs_individuais.append(doc_folha.tobytes())
        doc_final.insert_pdf(doc_folha)
        doc_folha.close()

    out_completo = doc_final.tobytes()
    doc_final.close()
    return out_completo, pdfs_individuais


def preencher_pdf_original(
    modelo_nome: str,
    modelo_bytes: bytes,
    conteudo_gerado: str,
    dados_id: dict,
    api_key: str,
) -> tuple[bytes, list[bytes]]:
    doc = fitz.open(stream=modelo_bytes, filetype="pdf")
    pagina = doc[0]
    w_pag = float(pagina.rect.width)
    h_pag = float(pagina.rect.height)

    widgets = [w for p in doc for w in (p.widgets() or []) if w.field_name]
    if widgets:
        campos = {w.field_name: (w.field_label or w.field_name) for w in widgets}
        prompt_json = (
            f"Mapeie os dados para os campos do PDF: {json.dumps(campos, ensure_ascii=False)}\n"
            f"IDENTIFICAÇÃO: {json.dumps(dados_id, ensure_ascii=False)}\n"
            f"CONTEÚDO:\n{conteudo_gerado}\n"
            "Retorne APENAS JSON válido. Deixe string vazia \"\" quando não houver informação."
        )
        valores = json.loads(
            chamar_ia(api_key, prompt_json, anexos=[(modelo_nome, modelo_bytes)], json_mode=True)
        )
        for p in doc:
            for w in p.widgets() or []:
                if w.field_name in valores and valores[w.field_name]:
                    w.field_value = str(valores[w.field_name])
                    w.update()
        out = doc.tobytes()
        doc.close()
        return out, [out]

    kv = _parse_campos_chave_valor(conteudo_gerado)
    for k, v in dados_id.items():
        if v and k.upper() not in kv:
            kv[k.upper()] = str(v)

    texto_pagina = pagina.get_text("text").upper()
    cor_tinta = (0.05, 0.08, 0.25)

    # FORMULÁRIO FOR.GAS.795 - RECEITUÁRIO CONTROLE ESPECIAL
    if "FOR.GAS.795" in texto_pagina or "RECEITUÁRIO CONTROLE ESPECIAL" in texto_pagina:
        doc.close()
        return _renderizar_controle_especial_multipagina(modelo_bytes, kv, cor_tinta)

    def escrever_linha(x: float, y_baseline: float, texto: str, fs: float = 9.0, bold: bool = False):
        texto = " ".join((texto or "").split()).strip()
        if not texto:
            return
        pagina.insert_text(
            fitz.Point(float(x), float(y_baseline)),
            texto,
            fontsize=fs,
            fontname="hebo" if bold else "helv",
            color=cor_tinta,
        )

    def escrever_caixa(
        x0: float,
        y0: float,
        x1: float,
        y1: float,
        texto: str,
        fs: float = 9.0,
        align: int = fitz.TEXT_ALIGN_LEFT,
    ):
        texto = (texto or "").strip()
        if not texto:
            return
        x0 = max(12.0, min(float(x0), w_pag - 30.0))
        y0 = max(12.0, min(float(y0), h_pag - 20.0))
        x1 = max(x0 + 25.0, min(float(x1), w_pag - 14.0))
        y1 = max(y0 + 16.0, min(float(y1), h_pag - 12.0))
        rect = fitz.Rect(x0, y0, x1, y1)
        if rect.is_empty or not rect.is_valid or rect.width < 15 or rect.height < 12:
            return
        rc = pagina.insert_textbox(rect, texto, fontsize=fs, fontname="helv", color=cor_tinta, align=align)
        if rc < 0:
            pagina.insert_textbox(rect, texto, fontsize=max(6.0, fs - 2.0), fontname="helv", color=cor_tinta, align=align)

    # FORMULÁRIO FOR.GAS.059 - REQUISIÇÃO DE EXAMES DE IMAGEM (1ª via superior)
    if "FOR.GAS.059" in texto_pagina or "REQUISIÇÃO DE EXAMES DE IMAGEM" in texto_pagina:
        r_nome = _encontrar_rect_rotulo(pagina, ["NOME:"], y_max_ratio=0.48)
        r_dn = _encontrar_rect_rotulo(pagina, ["DATA DE NASCIMENTO:"], y_max_ratio=0.48)
        r_pront = _encontrar_rect_rotulo(pagina, ["PRONTUÁRIO:", "PRONTUARIO:"], y_max_ratio=0.48)
        r_clin = _encontrar_rect_rotulo(pagina, ["CLÍNICA:", "CLINICA:"], y_max_ratio=0.48)
        r_cns = _encontrar_rect_rotulo(pagina, ["CARTÃO SUS:", "CARTAO SUS:"], y_max_ratio=0.48)
        r_leito = _encontrar_rect_rotulo(pagina, ["LEITO:"], y_max_ratio=0.48)
        r_dados = _encontrar_rect_rotulo(pagina, ["DADOS CLÍNICOS:", "DADOS CLINICOS:"], y_max_ratio=0.48)
        r_exames = _encontrar_rect_rotulo(pagina, ["EXAMES SOLICITADOS:"], y_max_ratio=0.48)
        r_data = _encontrar_rect_rotulo(pagina, ["DATA:"], y_max_ratio=0.48)

        num_sol = (
            kv.get("Nº DA SOLICITAÇÃO")
            or kv.get("Nº DA SOLICITACAO")
            or kv.get("NÚMERO DA SOLICITAÇÃO")
            or kv.get("NUMERO DA SOLICITACAO")
            or kv.get("SOLICITAÇÃO")
            or kv.get("SOLICITACAO")
            or kv.get("Nº")
            or ""
        ).strip()
        num_sol = re.sub(r"^N[º°]\s*", "", num_sol, flags=re.IGNORECASE).strip()

        if r_nome:
            escrever_linha(r_nome.x1 + 5, r_nome.y1 - 2.0, kv.get("NOME", ""), 9.0)
        if r_dn:
            escrever_linha(r_dn.x1 + 5, r_dn.y1 - 2.0, kv.get("DATA DE NASCIMENTO", ""), 9.0)
        if r_pront:
            escrever_linha(r_pront.x1 + 5, r_pront.y1 - 2.0, kv.get("PRONTUÁRIO", kv.get("PRONTUARIO", "")), 9.0)
        if r_clin:
            escrever_linha(r_clin.x1 + 5, r_clin.y1 - 2.0, kv.get("CLÍNICA", kv.get("CLINICA", "")), 8.5)
        if r_cns:
            escrever_linha(r_cns.x1 + 5, r_cns.y1 - 2.0, kv.get("CARTÃO SUS", kv.get("CARTAO SUS", "")), 8.5)
        if r_leito:
            escrever_linha(r_leito.x1 + 5, r_leito.y1 - 2.0, kv.get("LEITO", ""), 9.0)
        if r_dados:
            y_fim_dados = (r_exames.y0 - 4) if (r_exames and r_exames.y0 > r_dados.y1 + 12) else (r_dados.y1 + 52)
            escrever_caixa(r_dados.x0, r_dados.y1 + 2, w_pag - 36, y_fim_dados, kv.get("DADOS CLÍNICOS", kv.get("DADOS CLINICOS", "")), 8.5)
        if r_exames:
            y_fim_ex = (r_data.y0 - 6) if (r_data and r_data.y0 > r_exames.y1 + 12) else (r_exames.y1 + 42)
            y_fim_texto_ex = (y_fim_ex - 16) if num_sol else y_fim_ex
            escrever_caixa(r_exames.x0, r_exames.y1 + 2, w_pag - 36, y_fim_texto_ex, kv.get("EXAMES SOLICITADOS", ""), 9.0)
            if num_sol:
                escrever_linha(r_exames.x0, y_fim_ex - 2.0, f"Nº {num_sol}", 9.5)
        if r_data:
            escrever_linha(r_data.x1 + 5, r_data.y1 - 2.0, kv.get("DATA", ""), 9.0)

    # FORMULÁRIO FOR.GAS.055 - RECEITUÁRIO SIMPLES (2 vias lado a lado, estritamente dentro das bordas)
    elif "FOR.GAS.055" in texto_pagina or ("RECEITUÁRIO" in texto_pagina and "CONTROLE ESPECIAL" not in texto_pagina):
        meio_x = w_pag / 2.0
        for via in (0, 1):
            x_busca_min = 10.0 if via == 0 else (meio_x + 5.0)
            x_busca_max = (meio_x - 5.0) if via == 0 else (w_pag - 10.0)
            hits_nome = [r for r in pagina.search_for("NOME:") if x_busca_min <= r.x0 <= x_busca_max]
            hits_dn = [r for r in pagina.search_for("DATA DE NASCIMENTO:") if x_busca_min <= r.x0 <= x_busca_max]
            hits_rodape = [r for r in pagina.search_for("Somos um hospital") if x_busca_min <= r.x0 <= x_busca_max]

            rn = hits_nome[0] if hits_nome else None
            x_esq, x_dir = _detectar_limites_horizontais_via(pagina, via, meio_x, w_pag, rn)

            if rn:
                escrever_linha(rn.x1 + 4.0, rn.y1 - 2.0, kv.get("NOME", "").upper(), 8.5, bold=True)

            if hits_dn:
                rd = hits_dn[0]
                escrever_linha(rd.x1 + 4.0, rd.y1 - 2.0, kv.get("DATA DE NASCIMENTO", ""), 8.5)
                y_ini_presc = rd.y1 + 12.0
            else:
                y_ini_presc = h_pag * 0.25

            y_fim_presc = (hits_rodape[0].y0 - 8.0) if hits_rodape else (h_pag * 0.88)
            presc_txt = kv.get("PRESCRIÇÃO", kv.get("PRESCRICAO", ""))
            _renderizar_prescricao_na_via(
                pagina,
                x_esq=x_esq,
                x_dir=x_dir,
                y_topo=y_ini_presc,
                y_base=y_fim_presc,
                presc_txt=presc_txt,
                data_str=kv.get("DATA", ""),
                cor_tinta=cor_tinta,
                fs_base=8.5,
            )

    # FORMULÁRIO FOR.GAS.243 - APAC
    elif "FOR.GAS.243" in texto_pagina or "PROCEDIMENTOS AMBULATORIAIS" in texto_pagina:
        mapa_apac = [
            (["NOME DO PACIENTE"], ["NOME DO PACIENTE", "NOME"], 0, 12, 260, 18, 8.0),
            (["Nº DO PRONTUÁRIO", "N° DO PRONTUÁRIO"], ["Nº DO PRONTUÁRIO", "PRONTUÁRIO"], 0, 12, 130, 18, 8.0),
            (["CARTÃO NACIONAL DE SAÚDE (CNS)"], ["CARTÃO NACIONAL DE SAÚDE (CNS)", "CNS", "CARTÃO SUS"], 0, 12, 180, 18, 8.0),
            (["DATA NASCIMENTO"], ["DATA NASCIMENTO", "DATA DE NASCIMENTO"], 0, 12, 95, 18, 8.0),
            (["NOME DA MÃE"], ["NOME DA MÃE"], 0, 12, 260, 18, 8.0),
            (["ENDEREÇO (RUA"], ["ENDEREÇO (RUA, Nº, BAIRRO)", "ENDEREÇO"], 0, 12, 260, 18, 7.5),
            (["MUNICÍPIO DE RESIDÊNCIA"], ["MUNICÍPIO DE RESIDÊNCIA"], 0, 12, 180, 18, 7.5),
            (["CÓD. PROCEDIMENTO PRINCIPAL"], ["CÓD. PROCEDIMENTO PRINCIPAL"], 0, 12, 130, 18, 8.0),
            (["NOME DO PROCEDIMENTO PRINCIPAL"], ["NOME DO PROCEDIMENTO PRINCIPAL"], 0, 12, 290, 18, 8.0),
            (["JUSTIFICATIVA DO(S) PROCEDIMENTO(S)"], ["JUSTIFICATIVA DO(S) PROCEDIMENTO(S) SOLICITADO(S)", "JUSTIFICATIVA"], 0, 12, 510, 52, 7.5),
            (["DESCRIÇÃO DO DIAGNÓSTICO"], ["DESCRIÇÃO DO DIAGNÓSTICO"], 0, 12, 260, 20, 7.5),
            (["CID 10 PRINCIPAL"], ["CID 10 PRINCIPAL"], 0, 12, 85, 18, 8.0),
            (["CID 10 SECUNDÁRIO"], ["CID 10 SECUNDÁRIO"], 0, 12, 85, 18, 8.0),
            (["OBSERVAÇÕES"], ["OBSERVAÇÕES"], 0, 12, 510, 28, 7.5),
            (["NOME DO PROFISSIONAL SOLICITANTE"], ["NOME DO PROFISSIONAL SOLICITANTE"], 0, 12, 240, 18, 7.5),
            (["DATA DE SOLICITAÇÃO"], ["DATA DE SOLICITAÇÃO", "DATA"], 0, 12, 95, 18, 8.0),
        ]
        for termos_pdf, chaves_kv, dx, dy, largura, altura, fs in mapa_apac:
            r = _encontrar_rect_rotulo(pagina, termos_pdf)
            if r:
                val = next((kv[c] for c in chaves_kv if kv.get(c)), "")
                if val:
                    escrever_caixa(r.x0 + dx, r.y0 + dy, r.x0 + dx + largura, r.y0 + dy + altura, val, fs)

    # GENÉRICO: qualquer outro PDF estático
    else:
        for chave, valor in kv.items():
            if not valor:
                continue
            r = _encontrar_rect_rotulo(pagina, [f"{chave}:"])
            if r:
                escrever_linha(r.x1 + 5, r.y1 - 2.0, valor, 8.5)

    out = doc.tobytes()
    doc.close()
    return out, [out]


def listar_modelos_salvos(extensoes=None):
    arquivos = []
    for f in sorted(MODELOS_DIR.iterdir()):
        if not f.is_file() or f.name == COORDS_FILE.name:
            continue
        if extensoes is None or f.suffix.lower().lstrip(".") in extensoes:
            arquivos.append(f)
    return arquivos


def buscar_modelo_automatico(tipo_chave: str, extensoes: list[str]) -> tuple[str | None, bytes | None]:
    salvos = listar_modelos_salvos(extensoes)
    if not salvos:
        return None, None
    termos = TERMOS_BUSCA_MODELO.get(tipo_chave, [])
    for termo in termos:
        for arq in salvos:
            if termo.lower() in arq.name.lower():
                return arq.name, arq.read_bytes()
    return None, None


def seletor_modelo(chave: str, rotulo: str, extensoes: list[str]):
    st.markdown(f"**📎 {rotulo}**")
    salvos = [f.name for f in listar_modelos_salvos(extensoes)]
    opcoes = ["(Nenhum selecionado - usar padrão)"] + salvos
    col1, col2 = st.columns(2)
    with col1:
        enviado = st.file_uploader("Enviar documento modelo agora", type=extensoes, key=f"up_{chave}")
    with col2:
        escolhido = st.selectbox("Ou selecionar do acervo (pasta modelos/)", opcoes, key=f"bib_{chave}")
    if enviado is not None:
        return enviado.name, enviado.getvalue()
    if escolhido != "(Nenhum selecionado - usar padrão)":
        return escolhido, (MODELOS_DIR / escolhido).read_bytes()
    return None, None


def renderizar_saida_editavel(chave_estado: str, titulo_doc: str, nome_arquivo_base: str):
    if chave_estado not in st.session_state or not st.session_state[chave_estado]:
        return
    st.divider()
    st.subheader("Resultado Editável")
    texto_editado = st.text_area("Revise antes de copiar para o AGHU ou baixar:", key=chave_estado, height=340)
    with st.expander("📋 Copiar em texto puro para o AGHU (1 clique)", expanded=True):
        st.code(texto_editado, language=None)
    c1, c2 = st.columns(2)
    with c1:
        st.download_button("⬇️ Baixar .TXT", data=texto_editado.encode("utf-8"), file_name=f"{nome_arquivo_base}.txt", mime="text/plain", use_container_width=True)
    with c2:
        st.download_button("⬇️ Baixar .DOCX", data=criar_docx_limpo(titulo_doc, texto_editado), file_name=f"{nome_arquivo_base}.docx", mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document", use_container_width=True)

api_key = os.getenv("GEMINI_API_KEY", "")
if not api_key:
    try:
        api_key = st.secrets["GEMINI_API_KEY"]
    except Exception:
        api_key = ""
with st.sidebar:
    st.title("🏥 Assistente HU-UFMA")
    st.divider()
    pagina = st.radio("Módulos", [
        "1. Evoluções (CM / CC)",
        "2. Extrator de Exames",
        "3. Documentos Administrativos",
        "4. Receituários",
        "5. Consultas Ambulatoriais (AGHU)",
        "6. Modelos Baixáveis",
    ])
    st.divider()
    st.caption(f"Modelos no acervo: {len(listar_modelos_salvos())}")


if pagina == "1. Evoluções (CM / CC)":
    st.header("1. Evoluções de Enfermaria (Clínica Médica e Cirúrgica)")
    col_e1, col_e2, col_e3 = st.columns([2, 1.2, 1.3])
    with col_e1:
        enfermaria = st.radio("Enfermaria:", ["Clínica Médica", "Clínica Cirúrgica"], horizontal=True)
    with col_e2:
        data_evolucao = st.date_input("Data da evolução:", value=date.today())
    with col_e3:
        contar_dia_adm = st.checkbox("Contar dia da admissão como 1º DIH", value=False)

    modelo_nome, modelo_bytes = seletor_modelo("evolucao", "Modelo de evolução (se nenhum for enviado, usa o modelo padrão da enfermaria)", ["docx", "pdf", "txt"])

    modelo_padrao_ativo = MODELO_PADRAO_CM if enfermaria == "Clínica Médica" else MODELO_PADRAO_CC
    if not modelo_nome:
        with st.expander(f"👁️ Visualizar modelo padrão ativo ({enfermaria})", expanded=False):
            st.code(modelo_padrao_ativo, language=None)

    dados_clinicos = st.text_area("Cole evolução anterior, controles de 24h, exame físico e exames:", height=200)
    anexos_extra = st.file_uploader("Anexar exames ou prescrições (opcional)", type=["pdf", "png", "jpg", "jpeg", "txt"], accept_multiple_files=True)
    if st.button("Gerar Evolução", type="primary"):
        if not dados_clinicos.strip() and not anexos_extra:
            st.warning("Informe os dados clínicos ou anexe algum arquivo.")
        else:
            info_dias = calcular_dih_e_dpo(dados_clinicos, data_evolucao, contar_dia_adm)
            if modelo_nome and modelo_bytes:
                instrucao_estrutura = "Siga EXATAMENTE a estrutura, cabeçalhos e seções do arquivo de modelo anexado."
            else:
                instrucao_estrutura = (
                    f"Siga EXATAMENTE a estrutura, símbolos (#, >>>), ordem das seções e formatação do modelo abaixo:\n\n"
                    f"{modelo_padrao_ativo}"
                )

            prompt = (
                f"Você é um assistente médico do HU-UFMA elaborando uma evolução de {enfermaria} pronta para colar no AGHU.\n"
                f"{instrucao_estrutura}\n\n"
                f"CÁLCULO DE DIAS DE INTERNAÇÃO (OBRIGATÓRIO PREENCHER NO CABEÇALHO):\n{info_dias}\n\n"
                "Regras obrigatórias:\n"
                "- NUNCA coloque códigos CID-10 (como I10, E03.9, A04.7, I21.1, etc.) em nenhuma linha da evolução. Escreva apenas o nome clínico dos diagnósticos.\n"
                "- SEMPRE preencha quantos dias de internação (Nº DIH) no cabeçalho usando o cálculo acima.\n"
                "- Mesmo se os dados de entrada estiverem fora de ordem, reorganize cada informação exatamente na seção e ordem do modelo.\n"
                "- Ordene os exames laboratoriais e de imagem do mais antigo para o mais recente.\n"
                "- Mantenha exatamente os marcadores '#' e '>>>' do modelo (não converta para negrito ** ou tabelas, e nunca adicione linhas '--- FIM ---').\n"
                "- NUNCA escreva '[COMPLETAR]', '[SEXO]', '[CIDADE-UF]' ou qualquer texto entre colchetes para campos ausentes: quando uma informação não tiver sido fornecida, deixe apenas o espaço em branco limpo após os dois pontos (ex.: 'ALERGIAS: ') e não invente achados clínicos.\n"
                "- Se uma subseção de exames (como >>> SOROLOGIAS E MICROBIOLOGIA:) não tiver nenhum exame informado, omita essa subseção vazia.\n\n"
                f"DADOS DO PACIENTE / EVOLUÇÃO:\n{dados_clinicos}"
            )
            arquivos = ([(modelo_nome, modelo_bytes)] if modelo_nome and modelo_bytes else []) + [(f.name, f.getvalue()) for f in anexos_extra or []]
            with st.spinner("Gerando evolução..."):
                try:
                    st.session_state["out_evolucao"] = chamar_ia(api_key, prompt, arquivos, temperature=0.1)
                except Exception as e:
                    st.error(f"Erro: {e}")
    renderizar_saida_editavel("out_evolucao", f"Evolução - {enfermaria}", "evolucao_huufma")


elif pagina == "2. Extrator de Exames":
    st.header("2. Extrator de Exames para Evolução Médica")
    modelo_nome, modelo_bytes = seletor_modelo("exames", "Modelo de saída de exames (opcional)", ["txt", "docx", "pdf"])
    arquivos_exames = st.file_uploader("Envie PDFs, fotos ou prints de laudos:", type=["pdf", "png", "jpg", "jpeg", "webp"], accept_multiple_files=True)
    texto_exames = st.text_area("Ou cole o texto bruto dos exames:", height=160)
    if st.button("Extrair e Formatar Exames", type="primary"):
        prompt = f"Extraia TODOS os resultados dos exames em formato compacto pronto para colar no AGHU, ordenados do mais antigo para o mais recente.\nAgrupe por data: - DD/MM/AAAA: HB | HT | VCM | HCM | RDW | LEUCO (NEUTR % / LINF %) | PLAQ | CR | UREIA | TFG | NA | K | MG | CAI | P | TP (INR) | TTPA (REL) | PCR | TGO | TGP | BT (BD / BI)...\nTexto puro apenas (sem Markdown).\n\nTEXTO:\n{texto_exames}"
        arquivos = ([(modelo_nome, modelo_bytes)] if modelo_nome and modelo_bytes else []) + [(f.name, f.getvalue()) for f in arquivos_exames or []]
        with st.spinner("Extraindo resultados..."):
            try:
                st.session_state["out_exames"] = chamar_ia(api_key, prompt, arquivos)
            except Exception as e:
                st.error(f"Erro: {e}")
    renderizar_saida_editavel("out_exames", "Exames Complementares", "exames_evolucao")


elif pagina == "3. Documentos Administrativos":
    st.header("3. Documentos Administrativos")
    col_t1, col_t2 = st.columns([3, 1])
    with col_t1:
        tipo_doc = st.radio(
            "Documento:",
            [
                "Requisição de Exames de Imagem (FOR.GAS.059)",
                "APAC (FOR.GAS.243)",
                "Atestado Médico / Declaração de Internação",
                "Relatório Médico (INSS / Perícia)",
            ],
            horizontal=True,
        )
    with col_t2:
        data_doc = st.date_input("Data:", value=date.today()).strftime("%d/%m/%Y")

    modelo_nome, modelo_bytes = buscar_modelo_automatico(tipo_doc, ["pdf", "docx"])

    dados_brutos = st.text_area(
        "Cole aqui tudo de uma vez (cabeçalho do paciente, evolução, exames e o procedimento/exame solicitado):",
        height=240,
        placeholder="Ex.: PRONT: 1655493 - L: 1235B - NOME: MARIA SILVA - CNS: 700... DN: 02/06/1978. Solicitação nº 239182364: TC de crânio sem contraste...",
    )
    anexos_doc = st.file_uploader(
        "Anexar print do paciente ou exames de apoio (opcional):",
        type=["pdf", "png", "jpg", "jpeg", "txt"],
        accept_multiple_files=True,
    )

    if st.button("Extrair Dados e Preencher Documento", type="primary"):
        if not dados_brutos.strip() and not anexos_doc:
            st.warning("Cole os dados do paciente/solicitação ou anexe um arquivo.")
        else:
            regra_form = ESPECIFICACOES_HUUFMA.get(
                tipo_doc,
                "Identifique e preencha todos os campos do documento.",
            )
            eh_texto_corrido = tipo_doc in (
                "Relatório Médico (INSS / Perícia)",
                "Atestado Médico / Declaração de Internação",
            )
            if eh_texto_corrido:
                prompt = (
                    f"Você é um assistente médico do HU-UFMA redigindo: {tipo_doc}.\n"
                    f"{regra_form}\n\n"
                    "Regras obrigatórias:\n"
                    "- Extraia automaticamente nome, data de nascimento, CPF, datas de acompanhamento/internação e resumo clínico diretamente dos dados enviados.\n"
                    f"- Use a data {data_doc} na linha da cidade/data caso o texto não informe outra data de emissão.\n"
                    "- Use APENAS texto puro limpo (SEM Markdown, sem asteriscos **, hashtags # ou colchetes [COMPLETAR]), pronto para copiar e colar no Word ou prontuário.\n\n"
                    f"DADOS ENVIADOS PELO USUÁRIO:\n{dados_brutos}"
                )
            else:
                prompt = (
                    f"Você é um assistente médico do HU-UFMA preenchendo: {tipo_doc}.\n"
                    f"{regra_form}\n\n"
                    "Regras obrigatórias:\n"
                    "- Extraia automaticamente todos os dados de identificação, número da solicitação (se houver) e dados clínicos diretamente do bloco enviado.\n"
                    "- Quando alguma informação NÃO estiver presente nos dados enviados, deixe o campo totalmente EM BRANCO (vazio após os dois pontos). NUNCA escreva '[COMPLETAR]', 'NÃO INFORMADO' ou 'XXX'.\n"
                    f"- Use a data de emissão {data_doc} caso o texto não informe outra data.\n"
                    "- Use apenas texto puro limpo no formato 'CAMPO: valor' (SEM Markdown, sem asteriscos ou hashtags).\n\n"
                    f"DADOS ENVIADOS PELO USUÁRIO:\n{dados_brutos}"
                )
            anexos = (
                ([(modelo_nome, modelo_bytes)] if (modelo_nome and modelo_bytes and not eh_texto_corrido) else [])
                + [(f.name, f.getvalue()) for f in anexos_doc or []]
            )
            with st.spinner("Extraindo dados e gerando documento..."):
                try:
                    texto = chamar_ia(api_key, prompt, anexos)
                    st.session_state["out_doc_adm"] = texto
                    st.session_state["arq_doc_adm"] = None
                    if not eh_texto_corrido and modelo_nome and modelo_bytes:
                        dados_id_vazio = {"DATA": data_doc}
                        if modelo_nome.lower().endswith(".docx"):
                            st.session_state["arq_doc_adm"] = preencher_docx_modelo(modelo_bytes, texto, dados_id_vazio, api_key)
                            st.session_state["arq_doc_adm_nome"] = f"PREENCHIDO_{modelo_nome}"
                        elif modelo_nome.lower().endswith(".pdf"):
                            pdf_full, _ = preencher_pdf_original(modelo_nome, modelo_bytes, texto, dados_id_vazio, api_key)
                            st.session_state["arq_doc_adm"] = pdf_full
                            st.session_state["arq_doc_adm_nome"] = f"PREENCHIDO_{modelo_nome}"
                except Exception as e:
                    st.error(f"Erro: {e}")

    if st.session_state.get("arq_doc_adm"):
        nome_arq = st.session_state["arq_doc_adm_nome"]
        st.success(f"Arquivo original preenchido pronto para download: **{nome_arq}**")
        st.download_button(
            f"⬇️ Baixar PDF/DOCX Original Preenchido ({nome_arq})",
            data=st.session_state["arq_doc_adm"],
            file_name=nome_arq,
            mime="application/pdf" if nome_arq.lower().endswith(".pdf") else "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
            type="primary",
        )
    renderizar_saida_editavel("out_doc_adm", tipo_doc, "documento_administrativo")


elif pagina == "4. Receituários":
    st.header("4. Gerador de Receituários (FOR.GAS.055 e FOR.GAS.795)")
    tipo_rec = st.radio("Modelo:", ["Receituário Simples (FOR.GAS.055)", "Receituário Controle Especial (FOR.GAS.795)"], horizontal=True)
    modelo_nome, modelo_bytes = buscar_modelo_automatico(tipo_rec, ["pdf", "docx"])

    c1, c2, c3 = st.columns([2, 1, 1])
    with c1:
        nome_pac = st.text_input("Nome do paciente", key="rec_nome")
    with c2:
        dn_pac = st.text_input("Data de Nascimento", placeholder="DD/MM/AAAA", key="rec_dn")
    with c3:
        data_rec = st.date_input("Data", value=date.today(), key="rec_data").strftime("%d/%m/%Y")
    endereco_pac = st.text_input("Endereço do paciente (Controle Especial)") if "795" in tipo_rec else ""
    prescritor = st.text_input("Nome completo e CRM do prescritor") if "795" in tipo_rec else ""
    rascunho_meds = st.text_area(
        "Digite os medicamentos (ou cole da prescrição/evolução):",
        height=180,
        placeholder="Ex.: Escitalopram 10mg 1 cp/dia (30 comprimidos); Clonazepam 2mg 1 cp à noite (30 comprimidos)",
    )
    if st.button("Gerar Receituário", type="primary"):
        dados_id = {
            "NOME": nome_pac.upper(),
            "PACIENTE": nome_pac.upper(),
            "DATA DE NASCIMENTO": dn_pac,
            "DT NASC.": dn_pac,
            "ENDEREÇO": endereco_pac,
            "PRESCRITOR": prescritor,
            "DATA": data_rec,
        }
        prompt = (
            f"Emita {tipo_rec} do HU-UFMA seguindo rigorosamente as regras abaixo.\n"
            f"{ESPECIFICACOES_HUUFMA[tipo_rec]}\n\n"
            "Regras adicionais:\n"
            "- Se algum dado do paciente (como nome, data de nascimento ou endereço) vier dentro do texto de medicamentos, extraia-o automaticamente.\n"
            "- Deixe em branco os campos cadastrais que não foram informados.\n"
            "- NUNCA escreva '[CONFIRMAR]', '[A CONFIRMAR]' ou qualquer texto entre colchetes: sempre defina a quantidade comercial padrão adequada para cada medicação quando não informada.\n"
            "- NÃO inclua explicações clínicas ou observações fora do formato pedido.\n"
            "- Texto puro sem Markdown (sem ** ou #).\n\n"
            f"DADOS CADASTRAIS:\n{json.dumps(dados_id, ensure_ascii=False)}\n\n"
            f"MEDICAMENTOS / PRESCRIÇÃO:\n{rascunho_meds}"
        )
        anexos = [(modelo_nome, modelo_bytes)] if (modelo_nome and modelo_bytes) else []
        with st.spinner("Formatando e alinhando receituário..."):
            try:
                texto = chamar_ia(api_key, prompt, anexos, temperature=0.1)
                st.session_state["out_receita"] = texto
                st.session_state["arq_receita"] = None
                st.session_state["arq_receita_paginas"] = []
                if modelo_nome and modelo_bytes and modelo_nome.lower().endswith(".pdf"):
                    pdf_full, pdf_pags = preencher_pdf_original(modelo_nome, modelo_bytes, texto, dados_id, api_key)
                    st.session_state["arq_receita"] = pdf_full
                    st.session_state["arq_receita_paginas"] = pdf_pags
                    st.session_state["arq_receita_nome"] = f"PREENCHIDO_{modelo_nome}"
                elif modelo_nome and modelo_bytes and modelo_nome.lower().endswith(".docx"):
                    docx_out = preencher_docx_modelo(modelo_bytes, texto, dados_id, api_key)
                    st.session_state["arq_receita"] = docx_out
                    st.session_state["arq_receita_nome"] = f"PREENCHIDO_{modelo_nome}"
            except Exception as e:
                st.error(f"Erro: {e}")

    if st.session_state.get("arq_receita"):
        nome_arq = st.session_state["arq_receita_nome"]
        pags = st.session_state.get("arq_receita_paginas", [])
        if len(pags) > 1:
            st.success(f"Prescrição dividida automaticamente em **{len(pags)} receituários** (numeração reiniciando em 1 em cada folha)!")
            st.download_button(
                f"⬇️ Baixar PDF Completo ({len(pags)} Receituários em 1 arquivo)",
                data=st.session_state["arq_receita"],
                file_name=nome_arq,
                mime="application/pdf",
                type="primary",
            )
            cols_pag = st.columns(min(len(pags), 4))
            for i, p_bytes in enumerate(pags):
                with cols_pag[i % 4]:
                    st.download_button(
                        f"📄 Receituário {i + 1}",
                        data=p_bytes,
                        file_name=f"RECEITUARIO_{i + 1}_{modelo_nome}",
                        mime="application/pdf",
                        key=f"dl_rec_pag_{i}",
                        use_container_width=True,
                    )
        else:
            st.success(f"Receituário original preenchido: **{nome_arq}**")
            st.download_button(
                f"⬇️ Baixar Receituário Original Preenchido ({nome_arq})",
                data=st.session_state["arq_receita"],
                file_name=nome_arq,
                mime="application/pdf" if nome_arq.lower().endswith(".pdf") else "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
                type="primary",
            )
    renderizar_saida_editavel("out_receita", tipo_rec, "receituario_huufma")


elif pagina == "5. Consultas Ambulatoriais (AGHU)":
    st.header("5. Evolução de Consulta Ambulatorial (AGHU)")
    col_c1, col_c2, col_c3 = st.columns([2, 2, 1])
    with col_c1:
        carater_consulta = st.radio(
            "Caráter da consulta:",
            ["Automático (detectar pelo caso)", "Clínica", "Cirúrgica"],
            horizontal=True,
        )
    with col_c2:
        especialidade = st.text_input("Ambulatório / Especialidade (opcional):", placeholder="Ex.: Cardiologia, Cirurgia Vascular...")
    with col_c3:
        data_consulta = st.date_input("Data:", value=date.today(), key="cons_data").strftime("%d/%m/%Y")

    with st.expander("👁️ Visualizar modelos padrão de consulta (Clínica e Cirúrgica)", expanded=False):
        tab_cm, tab_cc = st.tabs(["Modelo Consulta Clínica", "Modelo Consulta Cirúrgica"])
        with tab_cm:
            st.code(MODELO_CONSULTA_CM, language=None)
        with tab_cc:
            st.code(MODELO_CONSULTA_CC, language=None)

    anotacoes = st.text_area(
        "Cole suas anotações da consulta (mesmo que estejam fora de ordem):",
        height=240,
    )
    anexos_cons = st.file_uploader(
        "Anexar exames ou evolução anterior (opcional):",
        type=["pdf", "png", "jpg", "jpeg", "txt"],
        accept_multiple_files=True,
        key="up_cons",
    )

    if st.button("Estruturar Consulta para o AGHU", type="primary"):
        if not anotacoes.strip() and not anexos_cons:
            st.warning("Cole as anotações da consulta ou anexe um arquivo.")
        else:
            if carater_consulta == "Clínica":
                instrucao_modelo = (
                    "Use OBRIGATORIAMENTE a estrutura e ordem exata de CONSULTA CLÍNICA abaixo:\n\n"
                    f"{MODELO_CONSULTA_CM}"
                )
            elif carater_consulta == "Cirúrgica":
                instrucao_modelo = (
                    "Use OBRIGATORIAMENTE a estrutura e ordem exata de CONSULTA CIRÚRGICA abaixo:\n\n"
                    f"{MODELO_CONSULTA_CC}"
                )
            else:
                instrucao_modelo = (
                    "Avalie primeiro se o caso/especialidade tem caráter CLÍNICO ou CIRÚRGICO "
                    "(ex.: Cirurgia Geral, Cirurgia Vascular, Neurocirurgia, Ortopedia, Urologia, pré/pós-operatório, ferida operatória, procedimentos cirúrgicos = CIRÚRGICO; "
                    "Cardiologia clínica, Clínica Médica, Nefrologia, Pneumologia, Endocrinologia, etc. = CLÍNICO) "
                    "e siga EXATAMENTE a estrutura e ordem do modelo correspondente abaixo:\n\n"
                    f"MODELO CONSULTA CLÍNICA:\n{MODELO_CONSULTA_CM}\n\n"
                    f"MODELO CONSULTA CIRÚRGICA:\n{MODELO_CONSULTA_CC}"
                )

            prompt = (
                "Você é um assistente médico do HU-UFMA. As anotações enviadas podem estar TOTALMENTE FORA DE ORDEM (ex.: exame físico antes da HDA, conduta no meio do texto, medicamentos misturados). "
                "Sua tarefa é CLASSIFICAR cada informação e RECONSTRUIR a evolução da consulta na ESTRUTURA E ORDEM EXATA do modelo abaixo.\n"
                f"Especialidade informada: {especialidade or 'identificar pelo texto'} | Data padrão se não constar no texto: {data_consulta}.\n\n"
                f"{instrucao_modelo}\n\n"
                "Regras obrigatórias de distribuição e formatação:\n"
                "1. ORDEM FIXA DAS SEÇÕES: Siga exatamente a sequência de cabeçalhos do modelo escolhido. Nunca troque a ordem das seções.\n"
                "2. SEPARE QUEIXA PRINCIPAL DE HDA: Em '# QP / MOTIVO DA CONSULTA:', coloque APENAS o motivo resumido do atendimento (1 frase curta). Em '# HDA:', redija OBRIGATORIAMENTE o relato cronológico completo da história da doença atual (início do quadro, procedimentos/tratamentos anteriores relacionados e evolução dos sintomas atuais), reunindo todas as frases de história mesmo que tenham vindo espalhadas no texto.\n"
                "3. SEPARE MEDICAÇÕES PRÉVIAS DE CONDUTA NOVA: Em '# MEDICACOES DE USO CONTINUO...', liste APENAS o que o paciente já usava antes da consulta. As prescrições novas, ajustes de dose e exames solicitados hoje vão em '# CONDUTA SOB ORIENTACAO DE STAFFS:' (numerados 1., 2., 3...).\n"
                "4. PENDÊNCIAS: Preencha '# PENDENCIAS:' com os exames ou avaliações solicitados hoje que aguardam realização/resultado.\n"
                "5. CABEÇALHO LIMPO: NÃO inclua prontuário, leito, cartão SUS ou nome no topo da consulta: comece diretamente pela linha '# AMBULATORIO DE ...' seguida de 'EQUIPE / PRECEPTORIA:' e '# ID:'.\n"
                "6. SEM CID E SEM COLCHETES: NUNCA coloque códigos CID-10. NUNCA escreva '[COMPLETAR]', '[SEXO]' ou placeholders entre colchetes: quando uma informação não tiver sido fornecida, deixe APENAS um espaço em branco limpo após os dois pontos e não invente achados clínicos.\n"
                "7. EXAMES E BLOCOS CONDICIONAIS: Ordene exames do mais antigo para o mais recente, omita subseções de exames vazias (como '>>> LABORATORIAIS:' se não houver exames laboratoriais) e omita o bloco de risco cirúrgico se não for consulta pré-operatória.\n"
                "8. TEXTO PURO: Mantenha exatamente os marcadores '#' e '>>>' (SEM Markdown ** ou tabelas) e NUNCA escreva '--- FIM ---'.\n\n"
                f"ANOTAÇÕES DA CONSULTA (REORGANIZAR NA ORDEM DO MODELO):\n{anotacoes}"
            )
            arquivos = [(f.name, f.getvalue()) for f in anexos_cons or []]
            with st.spinner("Reorganizando e estruturando consulta..."):
                try:
                    st.session_state["out_aghu"] = chamar_ia(api_key, prompt, arquivos, temperature=0.1)
                except Exception as e:
                    st.error(f"Erro: {e}")
    renderizar_saida_editavel("out_aghu", f"Consulta - {especialidade}", "consulta_aghu")


elif pagina == "6. Modelos Baixáveis":
    st.header("6. Acervo de Modelos Baixáveis do HU-UFMA")
    novos = st.file_uploader("Adicionar modelos ao acervo (PDF, DOCX ou TXT):", type=["pdf", "docx", "txt"], accept_multiple_files=True)
    if novos:
        for arq in novos:
            (MODELOS_DIR / arq.name).write_bytes(arq.getvalue())
        st.success(f"{len(novos)} arquivo(s) salvo(s) na pasta modelos/.")
    st.divider()
    for arq in listar_modelos_salvos():
        c1, c2, c3 = st.columns([5, 2, 1])
        with c1:
            st.markdown(f"📄 **{arq.name}**")
        with c2:
            st.download_button("⬇️ Baixar", data=arq.read_bytes(), file_name=arq.name, key=f"dl_{arq.name}", use_container_width=True)
        with c3:
            if st.button("🗑️", key=f"del_{arq.name}"):
                arq.unlink()
                st.rerun()