import base64
import copy
import html
import io
import json
import os
import re
import textwrap
from datetime import date, datetime, timedelta
from pathlib import Path

import pymupdf as fitz
import streamlit as st
import streamlit.components.v1 as components
from docx import Document
from docx.shared import Pt
from docxtpl import DocxTemplate
from dotenv import load_dotenv
from google import genai
from google.genai import types
import pacientes_db as pdb

load_dotenv()

st.set_page_config(
    page_title="Assistente Médico HU-UFMA",
    page_icon="🏥",
    layout="wide",
    initial_sidebar_state="expanded",
)

MODELOS_DIR = Path("modelos")
MODELOS_DIR.mkdir(exist_ok=True)
COORDS_FILE = MODELOS_DIR / "coordenadas.json"
MODELO_IA_PADRAO = "gemini-3.5-flash-lite"

MIME_MAP = {
    ".pdf": "application/pdf",
    ".png": "image/png",
    ".jpg": "image/jpeg",
    ".jpeg": "image/jpeg",
    ".webp": "image/webp",
    ".wav": "audio/wav",
    ".mp3": "audio/mpeg",
    ".m4a": "audio/mp4",
    ".ogg": "audio/ogg",
}

PALETAS = {
    "Azul Clínico HU-UFMA": {
        "primary": "#0E5A8A",
        "accent": "#0284C7",
        "dark_accent": "#38BDF8",
        "dark_bg": "#0B1120",
        "dark_card": "#131C31",
        "dark_hero": "linear-gradient(125deg, #132542 0%, #0F172A 100%)",
        "light_bg": "#F4F7FB",
        "light_card": "#FFFFFF",
        "light_hero": "linear-gradient(125deg, #EBF4FC 0%, #F8FAFC 100%)",
    },
    "Verde Cirúrgico (Esmeralda)": {
        "primary": "#0F766E",
        "accent": "#0D9488",
        "dark_accent": "#2DD4BF",
        "dark_bg": "#091514",
        "dark_card": "#102220",
        "dark_hero": "linear-gradient(125deg, #112E2B 0%, #0C1A19 100%)",
        "light_bg": "#F3FAF8",
        "light_card": "#FFFFFF",
        "light_hero": "linear-gradient(125deg, #E6F6F3 0%, #F8FCFB 100%)",
    },
    "Azul Petróleo (Teal)": {
        "primary": "#155E75",
        "accent": "#0891B2",
        "dark_accent": "#22D3EE",
        "dark_bg": "#08141A",
        "dark_card": "#0F212B",
        "dark_hero": "linear-gradient(125deg, #112B38 0%, #0B1921 100%)",
        "light_bg": "#F2F9FB",
        "light_card": "#FFFFFF",
        "light_hero": "linear-gradient(125deg, #E4F4F8 0%, #F7FBFC 100%)",
    },
    "Índigo Suave": {
        "primary": "#4338CA",
        "accent": "#4F46E5",
        "dark_accent": "#818CF8",
        "dark_bg": "#0D0F1E",
        "dark_card": "#161930",
        "dark_hero": "linear-gradient(125deg, #1D2142 0%, #111326 100%)",
        "light_bg": "#F5F6FC",
        "light_card": "#FFFFFF",
        "light_hero": "linear-gradient(125deg, #ECEEFE 0%, #F8F9FD 100%)",
    },
    "Violeta Sereno": {
        "primary": "#6D28D9",
        "accent": "#7C3AED",
        "dark_accent": "#A78BFA",
        "dark_bg": "#110D1D",
        "dark_card": "#1B152E",
        "dark_hero": "linear-gradient(125deg, #251C40 0%, #141022 100%)",
        "light_bg": "#F7F5FC",
        "light_card": "#FFFFFF",
        "light_hero": "linear-gradient(125deg, #F0EBFE 0%, #FAF8FD 100%)",
    },
    "Verde Sálvia (Conforto Visual)": {
        "primary": "#3F6212",
        "accent": "#4D7C0F",
        "dark_accent": "#A3E635",
        "dark_bg": "#0E140B",
        "dark_card": "#172113",
        "dark_hero": "linear-gradient(125deg, #1F2E19 0%, #11180E 100%)",
        "light_bg": "#F6F9F3",
        "light_card": "#FFFFFF",
        "light_hero": "linear-gradient(125deg, #ECF4E4 0%, #F9FBF7 100%)",
    },
    "Terracota / Bordô Clínico": {
        "primary": "#9F1239",
        "accent": "#BE123C",
        "dark_accent": "#FB7185",
        "dark_bg": "#170B10",
        "dark_card": "#241219",
        "dark_hero": "linear-gradient(125deg, #331722 0%, #1B0D13 100%)",
        "light_bg": "#FDF5F7",
        "light_card": "#FFFFFF",
        "light_hero": "linear-gradient(125deg, #FCE8ED 0%, #FEF9FA 100%)",
    },
    "Grafite Neutro (Papel)": {
        "primary": "#334155",
        "accent": "#475569",
        "dark_accent": "#94A3B8",
        "dark_bg": "#0F1115",
        "dark_card": "#181B20",
        "dark_hero": "linear-gradient(125deg, #22262E 0%, #13151A 100%)",
        "light_bg": "#F6F7F9",
        "light_card": "#FFFFFF",
        "light_hero": "linear-gradient(125deg, #ECEEF2 0%, #F9FAFB 100%)",
    },
}

KITS_RECEITA_PADRAO = {
    "Sintomáticos Gerais": (
        "Dipirona 1 g comprimido - tomar 1 cp de 6/6h se dor ou febre (1 caixa)\n"
        "Ondansetrona 4 mg comprimido - tomar 1 cp de 8/8h se náuseas ou vômitos (1 caixa)"
    ),
    "Dor / Pós-Operatório Leve": (
        "Dipirona 1 g comprimido - tomar 1 cp de 6/6h por 5 dias (20 comprimidos)\n"
        "Ibuprofeno 600 mg comprimido - tomar 1 cp de 8/8h após refeições por 3 dias se dor (10 comprimidos)\n"
        "Omeprazol 20 mg cápsula - tomar 1 cápsula em jejum enquanto usar anti-inflamatório (10 cápsulas)"
    ),
    "Cuidado Dermatológico / Venoso": (
        "Diosmin 1000 mg comprimido - tomar 1 comprimido ao dia (uso contínuo)\n"
        "Ureia 10% creme - passar na pele afetada 2 vezes ao dia (1 tubo)"
    ),
    "Infecção Urinária Não Complicada": (
        "Nitrofurantoína 100 mg cápsula - tomar 1 cápsula de 6/6h por 5 dias (20 cápsulas)\n"
        "Fenazopiridina 200 mg comprimido - tomar 1 comprimido de 8/8h por 2 dias se ardência para urinar (6 comprimidos)"
    ),
}

PREFS_PADRAO = {
    "tema": "Escuro",
    "paleta": "Azul Clínico HU-UFMA",
    "densidade": "Confortável",
    "mostrar_dicas": True,
    "nome_profissional": "",
    "crm_matricula": "",
    "preceptoria_padrao": "",
    "enfermaria_padrao": "Clínica Médica",
    "especialidade_padrao": "",
    "cidade_uf": "SÃO LUÍS/MA",
    "assinatura_final": "",
    "estilo_detalhe": "Equilibrado",
    "caixa_alta": False,
    "regras_extras": "",
    "modelo_ia": MODELO_IA_PADRAO,
    "kits_receita": dict(KITS_RECEITA_PADRAO),
}

MODULOS_NAV = [
    "🩺 Evoluções (CM / CC)",
    "🛏️ Meus Pacientes",
    "🧪 Extrator de Exames",
    "📋 Documentos Administrativos",
    "💊 Receituários",
    "🗓️ Consultas Ambulatoriais",
    "🧠 Copiloto Clínico IA",
    "📂 Acervo de Modelos",
    "⚙️ Personalização",
]

COPILOTO_MODOS = [
    {
        "id": "auditoria",
        "icone": "🔍",
        "titulo": "Auditoria Clínica & Segurança",
        "resumo": "Revisa evoluções e prescrições procurando red flags, interações, ajuste renal e profilaxias esquecidas.",
        "entrada": "Evolução + prescrição + exames recentes",
        "entrega": "Checklist de segurança para discutir com os staffs",
        "prompt": (
            "Faça uma auditoria clínica rigorosa e estruturada do caso enviado (para revisão interna com os staffs):\n"
            "1. SINAIS DE ALERTA / RED FLAGS: achados vitais, clínicos ou laboratoriais críticos que merecem atenção imediata.\n"
            "2. REVISÃO DE PRESCRIÇÃO E SEGURANÇA: interações relevantes, necessidade de ajuste de dose por função renal/hepática, duração de antimicrobianos.\n"
            "3. PROFILAXIAS E CHECKLIST DE ENFERMARIA: avaliar TEV, úlcera de estresse, controle glicêmico, retirada precoce de dispositivos/sondas.\n"
            "4. DIAGNÓSTICOS DIFERENCIAIS E SUGESTÕES DE CONDUTA/PENDÊNCIAS: pontos relevantes a discutir na visita.\n"
            "Seja direto, objetivo e baseado em evidências (sem inventar dados ausentes)."
        ),
    },
    {
        "id": "sbar",
        "icone": "🔄",
        "titulo": "Passagem de Plantão (SBAR)",
        "resumo": "Condensa uma evolução longa em um resumo rápido e padronizado para passar o paciente no plantão.",
        "entrada": "Evolução completa do paciente internado",
        "entrega": "Resumo compacto em 4 blocos (Situação, Background, Avaliação e Recomendações)",
        "prompt": (
            "Transforme o caso enviado em uma passagem de plantão ultra-objetiva no formato SBAR pronta para leitura rápida:\n"
            "- SITUAÇÃO (quem é, DIH/DPO, motivo da internação e status atual)\n"
            "- BACKGROUND (comorbidades-chave, alergias, antibióticos/dispositivos e eventos marcantes)\n"
            "- AVALIAÇÃO (estabilidade atual, controles relevantes e últimos exames alterados)\n"
            "- RECOMENDAÇÕES / PENDÊNCIAS DO PLANTÃO (o que vigiar, exames a checar e condutas se piorar)\n"
            "Texto puro limpo e compacto."
        ),
    },
    {
        "id": "alta",
        "icone": "🏥",
        "titulo": "Sumário de Alta Hospitalar",
        "resumo": "Monta o resumo estruturado de toda a internação pronto para colar no prontuário na hora da alta.",
        "entrada": "Evolução recente, procedimentos e plano de alta",
        "entrega": "Sumário completo com diagnósticos, exames, medicações e sinais de alarme",
        "prompt": (
            "Redija um SUMÁRIO DE ALTA HOSPITALAR completo em texto puro pronto para o AGHU contendo:\n"
            "# RESUMO DA INTERNAÇÃO (período, motivo da admissão, evolução resumida e procedimentos realizados)\n"
            "# DIAGNÓSTICOS DE ALTA\n"
            "# PRINCIPAIS EXAMES COMPLEMENTARES\n"
            "# MEDICAÇÕES DE ALTA E AJUSTES REALIZADOS\n"
            "# PENDÊNCIAS E RETORNO AMBULATORIAL\n"
            "# ORIENTAÇÕES E SINAIS DE ALARME PARA RETORNO À EMERGÊNCIA\n"
            "Não invente datas ou dados ausentes (deixe espaço em branco limpo)."
        ),
    },
    {
        "id": "escores",
        "icone": "🧮",
        "titulo": "Calculadoras & Escores",
        "resumo": "Identifica e calcula automaticamente escores aplicáveis ao caso (CHA2DS2-VASc, Wells, CURB-65, MELD, RCRI etc.).",
        "entrada": "Evolução, idade, comorbidades e exames",
        "entrega": "Pontuação critério por critério, risco estratificado e dados faltantes",
        "prompt": (
            "Analise o caso clínico abaixo, identifique TODOS os escores clínicos relevantes para o cenário "
            "(ex.: CHA2DS2-VASc, HAS-BLED, Wells TEP/TVP, CURB-65, Child-Pugh, MELD, RCRI/Lee, CKD-EPI, GRACE, TIMI, NEWS2, Glasgow, qSOFA, SOFA, Framingham etc.) "
            "e calcule cada um passo a passo usando APENAS os dados fornecidos:\n"
            "- Mostre os critérios pontuados e a pontuação total.\n"
            "- Informe a estratificação de risco e implicação prática.\n"
            "- Se faltar alguma variável para fechar um escore importante, indique claramente qual dado falta."
        ),
    },
    {
        "id": "parecer",
        "icone": "📨",
        "titulo": "Pedido de Parecer / Justificativa",
        "resumo": "Redige pedidos formais de parecer para outra especialidade, justificativa de ATB ou solicitação de vaga de UTI.",
        "entrada": "Resumo do caso + especialidade ou motivo no campo extra",
        "entrega": "Texto formal e objetivo pronto para colar no AGHU",
        "prompt": (
            "Redija um PEDIDO DE PARECER médico conciso, formal e completo pronto para colar no AGHU (ou justificativa de antimicrobiano/vaga de UTI conforme o texto enviado):\n"
            "- Saudação objetiva à especialidade solicitada.\n"
            "- Resumo do caso (idade, DIH/DPO, diagnóstico principal, comorbidades, exames essenciais e tratamentos em curso).\n"
            "- Pergunta clínica clara e motivo exato da solicitação.\n"
            "Texto puro limpo, sem Markdown."
        ),
    },
    {
        "id": "orientacoes",
        "icone": "🗣️",
        "titulo": "Orientações ao Paciente",
        "resumo": "Traduz o plano de alta para linguagem simples e acolhedora, sem termos técnicos, para o paciente e família.",
        "entrada": "Diagnósticos, remédios de alta e cuidados necessários",
        "entrega": "Folha de orientações claras sobre remédios, cuidados em casa e sinais de alarme",
        "prompt": (
            "Escreva uma folha de ORIENTAÇÕES DE ALTA em português simples, acolhedor e fácil de entender para o paciente e familiares:\n"
            "- Explicação clara do problema de saúde (sem jargões).\n"
            "- Como organizar os remédios e cuidados em casa (dieta, curativos, atividade física).\n"
            "- Sinais de alarme (quando procurar pronto-socorro imediatamente).\n"
            "- Próximos passos / retornos.\n"
            "Texto puro limpo, pronto para imprimir ou enviar."
        ),
    },
]

REGRA_NOME_OBRIGATORIA = (
    "- NOME DO PACIENTE: Sempre que o nome completo do paciente constar nos dados, evolução, admissão ou documentos enviados, "
    "PRESERVE E PREENCHA O NOME COMPLETO DO PACIENTE (nunca substitua por iniciais se o nome completo estiver disponível)."
)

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
        "Estabelecimento Solicitante já impresso no formulário: HOSPITAL UNIVERSITÁRIO - HU-UFMA | CNES: 2726653.\n"
        "Preencha EXATAMENTE os campos abaixo (deixe totalmente em branco após os dois pontos se não houver nos dados enviados):\n"
        "- NOME DO PACIENTE:\n"
        "- Nº DO PRONTUÁRIO:\n"
        "- CARTÃO NACIONAL DE SAÚDE (CNS):\n"
        "- DATA DE NASCIMENTO:\n"
        "- SEXO: (apenas M ou F)\n"
        "- RAÇA/COR:\n"
        "- ETNIA:\n"
        "- NOME DA MÃE:\n"
        "- DDD:\n"
        "- TELEFONE:\n"
        "- NOME DO RESPONSÁVEL:\n"
        "- DDD RESPONSÁVEL:\n"
        "- TELEFONE RESPONSÁVEL:\n"
        "- ENDEREÇO (RUA, Nº, BAIRRO):\n"
        "- MUNICÍPIO DE RESIDÊNCIA:\n"
        "- CÓD. IBGE:\n"
        "- UF:\n"
        "- CEP:\n"
        "- CÓD. PROCEDIMENTO PRINCIPAL:\n"
        "- SERVIÇO:\n"
        "- CLASSIFICAÇÃO:\n"
        "- NOME DO PROCEDIMENTO PRINCIPAL: (conciso, até 36 caracteres)\n"
        "- QTDE: (padrão 01 se houver procedimento)\n"
        "- Nº DA SOLICITAÇÃO: (número da solicitação no AGHU, se informado)\n"
        "- DESCRIÇÃO DO DIAGNÓSTICO: (resumo conciso do diagnóstico principal, máximo 36 caracteres)\n"
        "- CID 10 PRINCIPAL:\n"
        "- CID 10 SECUNDÁRIO:\n"
        "- CID 10 CAUSAS ASSOCIADAS:\n"
        "- OBSERVAÇÕES: (justificativa clínica ultra-sucinta em 1 a 3 frases curtas: contexto clínico principal e indicação direta do procedimento)\n"
        "- NOME DO PROFISSIONAL SOLICITANTE:\n"
        "- CNS DO PROFISSIONAL SOLICITANTE:\n"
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
        "Obs.: Se o nome real do paciente, data de nascimento, CPF, nome do médico ou RQE não constar nos dados enviados, "
        "deixe o espaço em branco limpo (ex.: '_______________________') sem escrever nomes genéricos, colchetes ou 'NÃO INFORMADO'."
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
        "Obs.: Se o nome real do paciente, data de nascimento, CPF, nome do médico ou RQE não constar nos dados enviados, "
        "deixe o espaço em branco limpo (ex.: '_______________________') sem escrever nomes genéricos, colchetes ou 'NÃO INFORMADO'."
    ),
    "Receituário Simples (FOR.GAS.055)": (
        "Formulário oficial FOR.GAS.055 - Receituário Simples do HU-UFMA (2 vias).\n"
        "Regras obrigatórias de formatação da prescrição:\n"
        "1. NOME: em MAIÚSCULAS (ou totalmente vazio se o nome real do paciente não foi informado).\n"
        "2. Agrupar os medicamentos por via de administração em MAIÚSCULAS, diferenciando claramente quando houver uso contínuo vs. uso temporário/sintomático (ex.: 'USO ORAL (USO CONTÍNUO)' e 'USO ORAL (USO TEMPORÁRIO / SINTOMÁTICOS)', ou apenas 'USO ORAL' se todos forem do mesmo regime).\n"
        "3. Numeração sequencial contínua (1., 2., 3....) sem reiniciar ao mudar de via ou grupo.\n"
        "4. Linha do medicamento: NOME GENÉRICO E CONCENTRAÇÃO em MAIÚSCULAS, seguido de ' | ' e a QUANTIDADE. Quando o medicamento for de uso contínuo, acrescente ' (USO CONTÍNUO)' logo após a quantidade (ex.: 1. SINVASTATINA 40 MG | 30 COMPRIMIDOS (USO CONTÍNUO)).\n"
        "5. QUANTIDADE PADRÃO OBRIGATÓRIA: NUNCA escreva '[CONFIRMAR]', '[A CONFIRMAR]' ou colchetes! "
        "Se o usuário não informar a quantidade exata, defina automaticamente a quantidade comercial padrão adequada ao medicamento e à posologia: "
        "ex.: '01 TUBO' ou '01 BISNAGA' para cremes/pomadas; '01 FRASCO' para gotas, colírios, sprays ou soluções; '01 CAIXA' ou '30 COMPRIMIDOS' (ou 'CONTÍNUO') para medicamentos orais de uso diário; "
        "ou o número exato de comprimidos/ampolas compatível com a duração do tratamento.\n"
        "6. Linha da posologia (logo abaixo do medicamento, sem linha em branco): escreva orientações BASTANTE DIDÁTICAS, claras e fáceis para o paciente leigo entender. "
        "Inicie com verbo simples no infinitivo (Tomar, Passar, Aplicar, Pingar, Usar), NUNCA repita 'via oral' quando já estiver sob USO ORAL, e nunca termine a frase com ', de uso contínuo.' — "
        "para medicamentos de uso contínuo, escreva a posologia de forma natural e finalize com 'Não interromper sem orientação médica.' (ex.: 'Tomar 1 comprimido pela manhã, todos os dias. Não interromper sem orientação médica.'). "
        "Traduza horários técnicos para o dia a dia do paciente (ex.: '12/12h' -> 'de 12 em 12 horas (pela manhã e à noite)'; estatinas -> 'à noite, antes de dormir'; AAS -> 'após o almoço, todos os dias').\n"
        "7. FILTRO OBRIGATÓRIO DE CONTROLE ESPECIAL (SEGURANÇA LEGAL): NUNCA inclua no Receituário Simples medicamentos sujeitos a controle especial pela Portaria SVS/MS 344/98 (ex.: antidepressivos como amitriptilina, nortriptilina, fluoxetina, sertralina, escitalopram, venlafaxina, duloxetina, trazodona, mirtazapina; anticonvulsivantes/estabilizadores como fenitoína, carbamazepina, oxcarbazepina, ácido valproico, gabapentina, pregabalina, topiramato, lamotrigina, levetiracetam; antipsicóticos como haloperidol, risperidona, quetiapina, olanzapina, clorpromazina; benzodiazepínicos e drogas Z como diazepam, clonazepam, alprazolam, lorazepam, midazolam, zolpidem; opioides e análogos como tramadol, codeína, morfina, metadona, oxicodona, buprenorfina; antiparkinsonianos/outros C1 como biperideno, levodopa, pramipexol, dissulfiram). Se houver medicamentos controlados na lista enviada pelo usuário, OMITA-OS completamente desta receita simples.\n"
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
        "1. PACIENTE em MAIÚSCULAS (ou totalmente vazio se o nome real do paciente não foi informado).\n"
        "2. Agrupar por via de administração em MAIÚSCULAS (ex.: USO ORAL) e numerar sequencialmente (1., 2....).\n"
        "3. Linha do medicamento: NOME GENÉRICO, FORMA FARMACÊUTICA E CONCENTRAÇÃO em MAIÚSCULAS | QUANTIDADE EXATA por extenso entre parênteses (ex.: 1. ESCITALOPRAM 10 MG COMPRIMIDO | 30 (TRINTA) COMPRIMIDOS). "
        "Se o usuário não informar a quantidade, preencha automaticamente uma quantidade padrão adequada (ex.: 30 (TRINTA) COMPRIMIDOS ou 01 (UM) FRASCO) — NUNCA use '[CONFIRMAR]' ou '[A CONFIRMAR]'.\n"
        "4. Posologia logo abaixo (sem linha em branco) iniciando com verbo simples no infinitivo (Tomar, Aplicar, Usar), curta e objetiva, sem repetir 'por via oral' quando já estiver sob USO ORAL.\n"
        "5. FILTRO EXCLUSIVO DE CONTROLE ESPECIAL: Inclua NESTE receituário APENAS os medicamentos sujeitos a controle especial pela Portaria SVS/MS 344/98 (Lista C1 — antidepressivos, anticonvulsivantes, antipsicóticos, antiparkinsonianos, opioides fracos como tramadol/codeína, etc.). NUNCA inclua medicamentos comuns (como sinvastatina, losartana, omeprazol, dipirona, AAS, clopidogrel, metoprolol, espironolactona, domperidona, dimeticona, lactulose, insulina ou anti-hipertensivos).\n"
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


# ---------------------------------------------------------------------------
# ESTADO, PREFERÊNCIAS, DESIGN MODERNO E COLAGEM GLOBAL DE PRINTS (CTRL + V)
# ---------------------------------------------------------------------------
def inicializar_estado():
    if "prefs" not in st.session_state:
        st.session_state["prefs"] = copy.deepcopy(PREFS_PADRAO)
    else:
        for k, v in PREFS_PADRAO.items():
            if k not in st.session_state["prefs"]:
                st.session_state["prefs"][k] = copy.deepcopy(v)
    if "historico" not in st.session_state:
        st.session_state["historico"] = []
    if "nav_modulo" not in st.session_state:
        st.session_state["nav_modulo"] = MODULOS_NAV[0]
    if "copiloto_modo_id" not in st.session_state:
        st.session_state["copiloto_modo_id"] = COPILOTO_MODOS[0]["id"]
    if "_ir_para_modulo" in st.session_state:
        destino = st.session_state.pop("_ir_para_modulo")
        if destino in MODULOS_NAV:
            st.session_state["nav_modulo"] = destino


def ativar_cola_print_global():
    script_paste = """
    <script>
    (function() {
        let doc;
        try {
            doc = window.parent.document;
        } catch (e) {
            return;
        }
        if (!doc) return;

        function mostrarToastPaste(msg, erro) {
            let toast = doc.getElementById("hu-paste-toast");
            if (!toast) {
                toast = doc.createElement("div");
                toast.id = "hu-paste-toast";
                toast.style.cssText = [
                    "position:fixed",
                    "top:18px",
                    "right:22px",
                    "z-index:999999",
                    "padding:10px 16px",
                    "border-radius:12px",
                    "font-family:Plus Jakarta Sans,sans-serif",
                    "font-size:13px",
                    "font-weight:700",
                    "color:#ffffff",
                    "box-shadow:0 8px 24px rgba(15,23,42,0.22)",
                    "transition:opacity 0.25s ease",
                    "pointer-events:none"
                ].join(";");
                doc.body.appendChild(toast);
            }
            toast.style.background = erro ? "#B91C1C" : "#0E5A8A";
            toast.textContent = msg;
            toast.style.opacity = "1";
            clearTimeout(toast._t);
            toast._t = setTimeout(function() {
                toast.style.opacity = "0";
            }, 2800);
        }

        function encontrarDropzoneAtiva() {
            const zonas = Array.from(doc.querySelectorAll('[data-testid="stFileUploaderDropzone"]'))
                .filter(el => el.offsetParent !== null && el.getBoundingClientRect().height > 0);
            if (!zonas.length) return null;

            const ativo = doc.activeElement;
            if (ativo) {
                let bloco = ativo.closest('[data-testid="stVerticalBlockBorderWrapper"]') || ativo.closest('[data-testid="stExpander"]');
                while (bloco) {
                    const zLocal = zonas.find(z => bloco.contains(z));
                    if (zLocal) return zLocal;
                    bloco = bloco.parentElement ? bloco.parentElement.closest('[data-testid="stVerticalBlockBorderWrapper"]') : null;
                }
            }

            const zPrincipal = zonas.find(z => !z.closest('[data-testid="stExpander"]'));
            return zPrincipal || zonas[0];
        }

        if (!window.parent._huPasteInstalled) {
            window.parent._huPasteInstalled = true;
            doc.addEventListener("paste", function(e) {
                const cd = e.clipboardData || (e.originalEvent && e.originalEvent.clipboardData);
                if (!cd || !cd.items) return;

                const arquivos = [];
                const agora = new Date();
                const carimbo = [
                    String(agora.getHours()).padStart(2, "0") + "h",
                    String(agora.getMinutes()).padStart(2, "0") + "m",
                    String(agora.getSeconds()).padStart(2, "0") + "s"
                ].join("");

                for (let i = 0; i < cd.items.length; i++) {
                    const item = cd.items[i];
                    if (item.kind === "file") {
                        const f = item.getAsFile();
                        if (f) {
                            const ext = (f.type && f.type.split("/")[1]) ? f.type.split("/")[1].replace("jpeg", "jpg") : "png";
                            const nomeUnico = (!f.name || f.name === "image.png" || f.name === "blob")
                                ? ("print_" + carimbo + (i > 0 ? "_" + (i + 1) : "") + "." + ext)
                                : f.name;
                            arquivos.push(new File([f], nomeUnico, { type: f.type || "image/png" }));
                        }
                    }
                }

                if (!arquivos.length) return;

                const dropzone = encontrarDropzoneAtiva();
                if (!dropzone) {
                    mostrarToastPaste("⚠️ Esta aba não possui campo para anexar prints.", true);
                    return;
                }

                const input = dropzone.querySelector('input[type="file"]');
                if (!input) return;

                e.preventDefault();
                e.stopPropagation();

                const dt = new DataTransfer();
                arquivos.forEach(arq => dt.items.add(arq));
                input.files = dt.files;
                input.dispatchEvent(new Event("change", { bubbles: true }));

                const bordaAntiga = dropzone.style.boxShadow;
                dropzone.style.boxShadow = "0 0 0 3px #0284C7";
                setTimeout(() => { dropzone.style.boxShadow = bordaAntiga; }, 900);

                mostrarToastPaste("📋 Print colado (" + arquivos.length + ")! Anexando...", false);
            }, true);
        }
    })();
    </script>
    """
    components.html(script_paste, height=0, width=0)


def legenda_cola_print():
    st.caption("📋 **Dica rápida:** tire um print da tela (`PrintScreen` ou `Win + Shift + S`) e aperte **`Ctrl + V`** em qualquer lugar para colar direto aqui.")


def aplicar_css_dinamico(prefs: dict):
    pal = PALETAS.get(prefs.get("paleta", "Azul Clínico HU-UFMA"), PALETAS["Azul Clínico HU-UFMA"])
    tema_claro = prefs.get("tema", "Escuro") == "Claro"
    compacto = prefs.get("densidade") == "Compacta"
    pad_top = "2.6rem" if compacto else "3.2rem"
    hdr_pad = "1rem 1.25rem" if compacto else "1.25rem 1.5rem"

    bg_app = pal["light_bg"] if tema_claro else pal["dark_bg"]
    bg_card = pal["light_card"] if tema_claro else pal["dark_card"]
    bg_hero = pal["light_hero"] if tema_claro else pal["dark_hero"]
    cor_accent = pal["accent"] if tema_claro else pal["dark_accent"]
    cor_texto = "#0F172A" if tema_claro else "#F1F5F9"
    cor_borda = "rgba(15, 23, 42, 0.14)" if tema_claro else "rgba(148, 163, 184, 0.22)"

    css = textwrap.dedent(
        f"""<style>
@import url('https://fonts.googleapis.com/css2?family=Plus+Jakarta+Sans:wght@400;500;600;700;800&display=swap');
:root {{
    --hu-primary: {pal['primary']};
    --hu-accent: {cor_accent};
    --hu-border: {cor_borda};
    --hu-surface-tint: rgba(128, 138, 156, 0.08);
    --hu-surface-hover: rgba(128, 138, 156, 0.14);
    --background-color: {bg_app};
    --secondary-background-color: {bg_card};
    --text-color: {cor_texto};
}}
html, body, [class*="css"] {{
    font-family: 'Plus Jakarta Sans', -apple-system, BlinkMacSystemFont, 'Segoe UI', sans-serif;
}}
[data-testid="stAppViewContainer"] {{
    background-color: {bg_app};
    color: {cor_texto};
}}
[data-testid="stHeader"] {{
    background-color: transparent;
}}
[data-testid="stSidebar"] {{
    background-color: {bg_card};
}}
[data-testid="stSidebar"] [data-testid="stSidebarUserContent"] {{
    padding-top: 1.2rem !important;
}}
[data-testid="stDecoration"] {{
    display: none !important;
}}
footer {{
    visibility: hidden;
}}
.block-container {{
    padding-top: {pad_top};
    padding-bottom: 3.5rem;
    max-width: 1220px;
}}
[data-testid="stVerticalBlockBorderWrapper"] {{
    background-color: {bg_card};
    border-radius: 14px !important;
    border: 1px solid var(--hu-border) !important;
}}
.hu-hero {{
    padding: {hdr_pad};
    border-radius: 16px;
    border: 1px solid var(--hu-border);
    background: {bg_hero};
    margin-bottom: 1.15rem;
}}
.hu-hero-row {{
    display: flex;
    align-items: center;
    justify-content: space-between;
    gap: 1rem;
    flex-wrap: wrap;
}}
.hu-hero-left {{
    display: flex;
    align-items: center;
    gap: 0.9rem;
}}
.hu-hero-icon {{
    width: 44px;
    height: 44px;
    border-radius: 12px;
    background: linear-gradient(135deg, {pal['primary']} 0%, {pal['accent']} 100%);
    color: #FFFFFF !important;
    display: flex;
    align-items: center;
    justify-content: center;
    font-size: 1.35rem;
    flex-shrink: 0;
}}
.hu-hero h2 {{
    margin: 0;
    font-size: 1.38rem;
    font-weight: 800;
    line-height: 1.25;
}}
.hu-hero p {{
    margin: 0.25rem 0 0 0;
    opacity: 0.78;
    font-size: 0.9rem;
}}
.hu-badges {{
    display: flex;
    flex-wrap: wrap;
    gap: 0.4rem;
}}
.hu-badge {{
    display: inline-flex;
    align-items: center;
    padding: 0.25rem 0.75rem;
    border-radius: 999px;
    background: var(--hu-surface-tint);
    border: 1.5px solid var(--hu-accent);
    color: var(--hu-accent) !important;
    font-size: 0.74rem;
    font-weight: 700;
}}
.hu-step-title {{
    font-size: 0.95rem;
    font-weight: 800;
    letter-spacing: 0.01em;
    padding: 0.45rem 0.8rem;
    border-left: 4px solid var(--hu-accent);
    background: var(--hu-surface-tint);
    border-radius: 0 8px 8px 0;
    margin-bottom: 0.7rem;
}}
.hu-sidebar-brand {{
    padding: 0.95rem;
    border-radius: 14px;
    background: linear-gradient(145deg, {pal['primary']} 0%, {pal['accent']} 100%);
    color: #FFFFFF !important;
    margin-bottom: 0.85rem;
    border: 1px solid rgba(255, 255, 255, 0.18);
}}
.hu-sidebar-brand h3 {{
    margin: 0;
    font-size: 1.1rem;
    font-weight: 800;
    color: #FFFFFF !important;
}}
.hu-sidebar-brand span {{
    font-size: 0.78rem;
    color: rgba(255, 255, 255, 0.92) !important;
    display: block;
    margin-top: 0.2rem;
}}
.hu-pill-row {{
    display: flex;
    flex-wrap: wrap;
    gap: 0.35rem;
    margin-top: 0.55rem;
}}
.hu-pill {{
    font-size: 0.7rem;
    font-weight: 600;
    padding: 0.15rem 0.5rem;
    border-radius: 999px;
    background: rgba(15, 23, 42, 0.28);
    color: #FFFFFF !important;
}}
/* Menu lateral limpo sem bolinhas nativas de rádio */
[data-testid="stSidebar"] [role="radiogroup"] {{
    gap: 0.38rem;
}}
[data-testid="stSidebar"] [role="radiogroup"] label {{
    padding: 0.55rem 0.8rem;
    border-radius: 10px;
    background: var(--background-color);
    border: 1px solid var(--hu-border);
    margin-bottom: 0 !important;
    width: 100%;
    transition: all 0.15s ease;
}}
[data-testid="stSidebar"] [role="radiogroup"] label:hover {{
    background: var(--hu-surface-hover);
    border-color: var(--hu-accent);
}}
[data-testid="stSidebar"] [role="radiogroup"] label:has(input:checked) {{
    background: var(--hu-surface-tint);
    border: 1.5px solid var(--hu-accent);
    border-left: 5px solid var(--hu-accent);
    font-weight: 700;
}}
[data-testid="stSidebar"] [role="radiogroup"] label > div:not(:last-child),
[data-testid="stSidebar"] [role="radiogroup"] label input[type="radio"] {{
    display: none !important;
}}
.cop-card {{
    padding: 0.85rem 1rem;
    border-radius: 12px;
    border: 1.5px solid var(--hu-border);
    background: var(--secondary-background-color);
    min-height: 112px;
    margin-bottom: 0.45rem;
}}
.cop-card-active {{
    border-color: var(--hu-accent);
    background: var(--hu-surface-tint);
}}
.cop-card-title {{
    display: flex;
    justify-content: space-between;
    align-items: center;
    gap: 0.4rem;
    font-weight: 800;
    font-size: 0.92rem;
    margin-bottom: 0.35rem;
}}
.cop-card-desc {{
    font-size: 0.8rem;
    opacity: 0.78;
    margin: 0;
    line-height: 1.38;
}}
.cop-active-banner {{
    padding: 0.7rem 0.95rem;
    border-radius: 10px;
    border-left: 4px solid var(--hu-accent);
    background: var(--hu-surface-tint);
    font-size: 0.85rem;
    margin-bottom: 0.8rem;
}}
/* Botões primários com a paleta escolhida */
div.stButton > button[kind="primary"],
div.stDownloadButton > button[kind="primary"] {{
    background: linear-gradient(135deg, {pal['primary']} 0%, {pal['accent']} 100%) !important;
    border: none !important;
    color: #FFFFFF !important;
    font-weight: 700 !important;
    padding: 0.65rem 1.1rem !important;
    box-shadow: 0 4px 12px rgba(15, 23, 42, 0.18) !important;
}}
div.stButton > button[kind="primary"] p,
div.stButton > button[kind="primary"] span,
div.stDownloadButton > button[kind="primary"] p,
div.stDownloadButton > button[kind="primary"] span {{
    color: #FFFFFF !important;
}}
div.stButton > button[kind="primary"]:hover,
div.stDownloadButton > button[kind="primary"]:hover {{
    filter: brightness(1.08);
}}
</style>"""
    )
    st.markdown(css, unsafe_allow_html=True)

def cabecalho_modulo(icone: str, titulo: str, subtitulo: str, badge: str = ""):
    prefs = st.session_state["prefs"]
    badges_html = ""
    if badge:
        badges_html += f'<span class="hu-badge">{badge}</span>'
    if prefs.get("estilo_detalhe") and prefs["estilo_detalhe"] != "Equilibrado":
        badges_html += f'<span class="hu-badge">Estilo: {prefs["estilo_detalhe"]}</span>'
    if prefs.get("caixa_alta"):
        badges_html += '<span class="hu-badge">CAIXA ALTA</span>'

    html_hero = (
        '<div class="hu-hero">'
        '<div class="hu-hero-row">'
        '<div class="hu-hero-left">'
        f'<div class="hu-hero-icon">{icone}</div>'
        f'<div><h2>{titulo}</h2><p>{subtitulo}</p></div>'
        '</div>'
        f'<div class="hu-badges">{badges_html}</div>'
        '</div>'
        '</div>'
    )
    st.markdown(html_hero, unsafe_allow_html=True)

def registrar_historico(modulo: str, titulo: str, texto: str):
    if not (texto or "").strip():
        return
    item = {
        "hora": datetime.now().strftime("%H:%M"),
        "modulo": modulo,
        "titulo": titulo,
        "texto": texto,
    }
    hist = st.session_state["historico"]
    hist.insert(0, item)
    st.session_state["historico"] = hist[:15]


def construir_preferencias_prompt(incluir_assinatura: bool = False) -> str:
    prefs = st.session_state["prefs"]
    regras = []

    estilo = prefs.get("estilo_detalhe", "Equilibrado")
    if estilo == "Ultra-conciso":
        regras.append("- ESTILO DE REDAÇÃO: Ultra-conciso e telegráfico, frases bem curtas e diretas ao ponto, sem redundâncias.")
    elif estilo == "Detalhado":
        regras.append("- ESTILO DE REDAÇÃO: Completo e bem detalhado clinicamente, preservando todas as nuances dos dados enviados.")

    if prefs.get("caixa_alta"):
        regras.append("- FORMATAÇÃO DE CAIXA: Escreva todo o texto gerado em CAIXA ALTA (padrão AGHU clássico), preservando símbolos e números.")

    if prefs.get("regras_extras", "").strip():
        regras.append(f"- PREFERÊNCIAS PERSONALIZADAS DO USUÁRIO (SEGUIR SEM QUEBRAR A ESTRUTURA): {prefs['regras_extras'].strip()}")

    if incluir_assinatura and prefs.get("assinatura_final", "").strip():
        regras.append(f"- ASSINATURA AO FINAL DO TEXTO: Acrescente uma linha em branco ao final e escreva exatamente '{prefs['assinatura_final'].strip()}'.")

    return "\n".join(regras)


def bloco_entrada_audio(chave: str, label: str = "🎙️ Ditar por áudio (opcional — a IA transcreve e já estrutura)"):
    if not hasattr(st, "audio_input"):
        return None
    with st.expander(label, expanded=False):
        st.caption("Grave direto pelo microfone do celular ou computador. Pode falar fora de ordem que a IA organiza.")
        return st.audio_input("Clique no microfone para gravar:", key=f"aud_{chave}")


def extrair_anexo_audio(audio_obj) -> list[tuple[str, bytes]]:
    if audio_obj is None:
        return []
    try:
        dados = audio_obj.getvalue()
        if dados:
            return [("ditado_clinico.wav", dados)]
    except Exception:
        pass
    return []


def navegar_com_dados(modulo_destino: str, chave_prefill: str, texto: str):
    st.session_state[chave_prefill] = texto
    st.session_state["_ir_para_modulo"] = modulo_destino
    st.rerun()


def consumir_prefill(chave_prefill: str, chave_widget: str):
    if chave_prefill in st.session_state:
        st.session_state[chave_widget] = st.session_state.pop(chave_prefill)


# ---------------------------------------------------------------------------
# FUNÇÕES CLÍNICAS, IA E PREENCHIMENTO DE DOCUMENTOS
# ---------------------------------------------------------------------------
def _sanitizar_nome_paciente(nome: str) -> str:
    if not nome:
        return ""
    return " ".join(str(nome).strip().split())


def _only_digits(val: str) -> str:
    return re.sub(r"\D", "", str(val or ""))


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
        raise ValueError("Chave da API Gemini não configurada. Configure GEMINI_API_KEY nos Secrets ou no arquivo .env.")
    modelo_ativo = (st.session_state.get("prefs", {}).get("modelo_ia") or MODELO_IA_PADRAO).strip()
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
    resposta = client.models.generate_content(model=modelo_ativo, contents=conteudos, config=config)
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


def _copiar_estilo_run(run_origem, run_destino):
    if run_origem is None:
        return
    try:
        if run_origem.font.name:
            run_destino.font.name = run_origem.font.name
        if run_origem.font.size:
            run_destino.font.size = run_origem.font.size
        if run_origem.font.color and run_origem.font.color.rgb:
            run_destino.font.color.rgb = run_origem.font.color.rgb
    except Exception:
        pass

def _montar_linhas_receita_por_via(
    presc_txt: str,
    largura_chars: int = 46,
    max_linhas_uma_via: int = 16,
) -> tuple[list[tuple[str, bool]], list[tuple[str, bool]]]:
    presc_limpo = re.sub(r"\[\s*A?\s*CONFIRMAR\s*\]", "01 UNIDADE", presc_txt or "", flags=re.IGNORECASE)
    linhas_raw = [l.strip() for l in presc_limpo.splitlines() if l.strip()]

    blocos: list[dict] = []
    via_atual = ""
    for linha in linhas_raw:
        if re.match(r"^(USO\s+[A-ZÀ-Ú\s/()-]+|VIA\s+DE\s+ADMINISTRA[ÇC][ÃA]O.*)$", linha, re.IGNORECASE):
            via_atual = re.sub(r"^VIA\s+DE\s+ADMINISTRA[ÇC][ÃA]O\s*:?\s*", "USO ", linha, flags=re.IGNORECASE).upper()
            continue

        m_med = re.match(r"^(\d+\.\s*.+?)(?:\s*\|\s*(.+))?$", linha)
        if m_med:
            esq = m_med.group(1).strip().upper()
            qtd = (m_med.group(2) or "").strip().upper()
            if qtd:
                n_und = max(3, largura_chars - len(esq) - len(qtd) - 2)
                linha_med = f"{esq}{'_' * n_und} {qtd}"
            else:
                linha_med = esq
            blocos.append({"via": via_atual, "linhas": [(linha_med, True)]})
        elif blocos:
            blocos[-1]["linhas"].append((linha, False))
        else:
            blocos.append({"via": via_atual, "linhas": [(linha, False)]})

    def render_blocos(lista_blocos: list[dict]) -> list[tuple[str, bool]]:
        out: list[tuple[str, bool]] = []
        ultima_via = ""
        for b in lista_blocos:
            if b["via"] and b["via"] != ultima_via:
                if out:
                    out.append(("", False))
                out.append((b["via"], True))
                ultima_via = b["via"]
            out.extend(b["linhas"])
        return out or [("", False)]

    todas = render_blocos(blocos)
    # Se couber em uma página (até 7 medicações / max_linhas_uma_via linhas), duplica nas 2 páginas
    if len(todas) <= max_linhas_uma_via or len(blocos) <= 1:
        return todas, todas

    # Se não couber em uma página, divide equilibradamente entre a página 1 e a página 2
    meio = (len(blocos) + 1) // 2
    return render_blocos(blocos[:meio]), render_blocos(blocos[meio:])


def _encontrar_vias_no_container(container) -> list[tuple[int, int | None]]:
    paragrafos = list(container.paragraphs)
    vias: list[tuple[int, int | None]] = []
    idx_nome_atual = None
    for i, p in enumerate(paragrafos):
        txt_up = p.text.strip().upper()
        if txt_up.startswith("NOME:"):
            if idx_nome_atual is not None:
                vias.append((idx_nome_atual, None))
            idx_nome_atual = i
        elif idx_nome_atual is not None and ("SÃO LUÍS/MA" in txt_up or "SAO LUIS/MA" in txt_up):
            vias.append((idx_nome_atual, i))
            idx_nome_atual = None
    if idx_nome_atual is not None:
        vias.append((idx_nome_atual, None))
    return vias


def _preencher_uma_via_no_container(
    container,
    idx_nome: int,
    idx_data: int | None,
    kv: dict[str, str],
    linhas_formatadas: list[tuple[str, bool]],
    cidade_uf: str = "SÃO LUÍS/MA",
):
    paragrafos = list(container.paragraphs)
    p_nome = paragrafos[idx_nome]
    run_ref = p_nome.runs[0] if p_nome.runs else None
    nome_pac = _sanitizar_nome_paciente(kv.get("NOME") or kv.get("PACIENTE") or "").upper()
    p_nome.text = ""
    r_rotulo = p_nome.add_run("NOME: ")
    _copiar_estilo_run(run_ref, r_rotulo)
    r_rotulo.bold = True
    if nome_pac:
        r_val = p_nome.add_run(nome_pac)
        _copiar_estilo_run(run_ref, r_val)
        r_val.bold = True

    data_str = (kv.get("DATA") or "").strip()
    cidade_limpa = (cidade_uf or "SÃO LUÍS/MA").strip().upper()
    if idx_data is not None and data_str:
        p_data = paragrafos[idx_data]
        run_data_ref = p_data.runs[0] if p_data.runs else run_ref
        p_data.text = ""
        r_d = p_data.add_run(f"{cidade_limpa} – {data_str}")
        _copiar_estilo_run(run_data_ref, r_d)
        r_d.bold = True

    idx_inicio_presc = idx_nome + 1
    idx_fim_presc = idx_data if idx_data is not None else len(paragrafos)
    # Detecta SOMENTE a linha de assinatura (formada apenas por underlines), nunca os medicamentos de exemplo
    for j in range(idx_inicio_presc, idx_fim_presc):
        if re.fullmatch(r"_{5,}", paragrafos[j].text.strip()):
            idx_fim_presc = j
            break

    p_modelo_item = paragrafos[idx_inicio_presc] if idx_inicio_presc < idx_fim_presc else p_nome
    run_item_ref = p_modelo_item.runs[0] if p_modelo_item.runs else run_ref
    pPr_modelo = copy.deepcopy(p_modelo_item._p.pPr) if p_modelo_item._p.pPr is not None else None

    p_ancora = paragrafos[idx_inicio_presc] if idx_inicio_presc < idx_fim_presc else None
    for k in range(idx_fim_presc - 1, idx_inicio_presc, -1):
        p_rem = paragrafos[k]._p
        p_rem.getparent().remove(p_rem)

    def aplicar_linha_no_paragrafo(p_dest, texto_l: str, negrito: bool):
        p_dest.text = ""
        if pPr_modelo is not None:
            if p_dest._p.pPr is not None:
                p_dest._p.remove(p_dest._p.pPr)
            p_dest._p.insert(0, copy.deepcopy(pPr_modelo))
        p_dest.paragraph_format.space_before = Pt(3 if (negrito and texto_l.startswith("USO ")) else 1)
        p_dest.paragraph_format.space_after = Pt(0 if negrito else 3)
        if texto_l:
            r = p_dest.add_run(texto_l)
            _copiar_estilo_run(run_item_ref, r)
            r.bold = negrito

    if p_ancora is not None:
        aplicar_linha_no_paragrafo(p_ancora, linhas_formatadas[0][0], linhas_formatadas[0][1])
        p_seguinte = container.paragraphs[idx_inicio_presc + 1] if (idx_inicio_presc + 1) < len(container.paragraphs) else None
        for texto_l, negrito in linhas_formatadas[1:]:
            if p_seguinte is not None:
                novo_p = p_seguinte.insert_paragraph_before("")
            else:
                novo_p = container.add_paragraph("")
            aplicar_linha_no_paragrafo(novo_p, texto_l, negrito)


def preencher_docx_modelo(modelo_bytes: bytes, conteudo_gerado: str, dados_id: dict, api_key: str, cidade_uf: str = "SÃO LUÍS/MA"):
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
            "Retorne APENAS JSON válido sem Markdown. Se não houver informação para um campo (ou se o nome do paciente não estiver claro), deixe string vazia \"\"."
        )
        contexto = json.loads(chamar_ia(api_key, prompt_json, json_mode=True))
        tpl.render(contexto)
        out = io.BytesIO()
        tpl.save(out)
        return out.getvalue()

    doc = Document(io.BytesIO(modelo_bytes))
    kv = _parse_campos_chave_valor(conteudo_gerado)
    for k, v in dados_id.items():
        if v and k.upper() not in kv:
            kv[k.upper()] = str(v)

    presc_txt = kv.get("PRESCRIÇÃO", kv.get("PRESCRICAO", ""))
    preenchido = False

    # Caso 1: Modelo em tabela (ex.: 2 colunas lado a lado)
    celulas_com_via = []
    celulas_visitadas = set()
    largura_tab = 44
    for tabela in doc.tables:
        largura_tab = 44 if len(tabela.columns) >= 2 else 65
        for linha in tabela.rows:
            for celula in linha.cells:
                if id(celula._tc) in celulas_visitadas:
                    continue
                celulas_visitadas.add(id(celula._tc))
                vias_c = _encontrar_vias_no_container(celula)
                if vias_c:
                    celulas_com_via.append((celula, vias_c))

    if celulas_com_via:
        linhas_v1, linhas_v2 = _montar_linhas_receita_por_via(presc_txt, largura_chars=largura_tab)
        for idx_c, (celula, vias_c) in enumerate(celulas_com_via):
            linhas_usar = linhas_v1 if idx_c == 0 else linhas_v2
            for idx_n, idx_d in reversed(vias_c):
                _preencher_uma_via_no_container(celula, idx_n, idx_d, kv, linhas_usar, cidade_uf=cidade_uf)
        preenchido = True

    # Caso 2: Modelo em páginas sequenciais no corpo do documento (como o seu RECEITUÁRIO COMUM.docx)
    if not preenchido:
        vias_doc = _encontrar_vias_no_container(doc)
        if vias_doc:
            linhas_v1, linhas_v2 = _montar_linhas_receita_por_via(presc_txt, largura_chars=65)
            # Preenche de baixo para cima para não deslocar os índices da 1ª página
            for pos in range(len(vias_doc) - 1, -1, -1):
                idx_n, idx_d = vias_doc[pos]
                linhas_usar = linhas_v1 if pos == 0 else linhas_v2
                _preencher_uma_via_no_container(doc, idx_n, idx_d, kv, linhas_usar, cidade_uf=cidade_uf)
            preenchido = True

    if preenchido:
        out = io.BytesIO()
        doc.save(out)
        return out.getvalue()

    doc.add_paragraph("")
    for linha in conteudo_gerado.splitlines():
        doc.add_paragraph(linha)
    out = io.BytesIO()
    doc.save(out)
    return out.getvalue()


def _encontrar_rect_rotulo(pagina: fitz.Page, termos: list[str], y_max_ratio: float = 1.0, ocorrencia: int = 0) -> fitz.Rect | None:
    limite_y = pagina.rect.height * y_max_ratio
    for termo in termos:
        hits = pagina.search_for(termo)
        validos = [r for r in hits if r.y0 <= limite_y]
        if len(validos) > ocorrencia:
            return validos[ocorrencia]
    return None


def _escrever_data_com_barras_pdf(
    pagina: fitz.Page,
    data_str: str,
    box_x0: float,
    box_y0: float,
    box_x1: float,
    box_y1: float,
    cor_tinta: tuple[float, float, float],
    fs: float = 8.5,
):
    m = re.search(r"(\d{1,2})\D+(\d{1,2})\D+(\d{2,4})", str(data_str or ""))
    if not m:
        return
    dd = m.group(1).zfill(2)
    mm = m.group(2).zfill(2)
    aaaa = m.group(3)
    if len(aaaa) == 2:
        aaaa = "20" + aaaa

    barras = sorted(
        [
            r
            for r in pagina.search_for("/")
            if (box_x0 - 4.0) <= r.x0 <= (box_x1 + 4.0) and (box_y0 - 4.0) <= r.y0 <= (box_y1 + 4.0)
        ],
        key=lambda r: r.x0,
    )

    def _desenhar_centrado(txt: str, x_l: float, x_r: float, y_b: float, size_init: float):
        max_w = max(8.0, x_r - x_l)
        sz = size_init
        while sz > 5.5 and fitz.get_text_length(txt, fontname="helv", fontsize=sz) > max_w:
            sz -= 0.4
        w_t = fitz.get_text_length(txt, fontname="helv", fontsize=sz)
        x_draw = x_l + (max_w - w_t) / 2.0
        pagina.insert_text(fitz.Point(x_draw, y_b), txt, fontsize=sz, fontname="helv", color=cor_tinta)

    if len(barras) >= 2:
        b1, b2 = barras[0], barras[1]
        y_base = (b1.y1 + b2.y1) / 2.0 - 1.2
        _desenhar_centrado(dd, max(box_x0 + 1.0, b1.x0 - 20.0), b1.x0 - 1.5, y_base, fs)
        _desenhar_centrado(mm, b1.x1 + 1.5, b2.x0 - 1.5, y_base, fs)
        espaco_ano = (box_x1 - 1.0) - (b2.x1 + 1.5)
        txt_ano = aaaa if espaco_ano >= 18.0 else aaaa[-2:]
        _desenhar_centrado(txt_ano, b2.x1 + 1.5, min(box_x1 - 1.0, b2.x1 + 30.0), y_base, fs)
    else:
        y_base = box_y1 - 4.0
        largura = box_x1 - box_x0
        _desenhar_centrado(dd, box_x0 + 2.0, box_x0 + largura * 0.30, y_base, fs)
        _desenhar_centrado(mm, box_x0 + largura * 0.34, box_x0 + largura * 0.62, y_base, fs)
        _desenhar_centrado(aaaa, box_x0 + largura * 0.66, box_x1 - 2.0, y_base, fs)


def _renderizar_apac_for_gas_243(
    pagina: fitz.Page,
    kv: dict[str, str],
    cor_tinta: tuple[float, float, float],
):
    for annot in list(pagina.annots() or []):
        try:
            pagina.delete_annot(annot)
        except Exception:
            pass

    w_pag = float(pagina.rect.width)
    h_pag = float(pagina.rect.height)
    sx = w_pag / 595.28
    sy = h_pag / 841.89

    def px(x_rl: float) -> float:
        return x_rl * sx

    def py(y_rl: float) -> float:
        return h_pag - (y_rl * sy)

    def draw_fit_left(text: str, x_rl: float, y_rl: float, max_w_rl: float, font: str = "helv", size: float = 9.0, min_size: float = 6.0):
        s = " ".join(str(text or "").split()).strip().upper()
        if not s:
            return
        max_w = max_w_rl * sx
        sz = size
        while sz > min_size and fitz.get_text_length(s, fontname=font, fontsize=sz) > max_w:
            sz -= 0.4
        pagina.insert_text(fitz.Point(px(x_rl), py(y_rl)), s, fontsize=sz, fontname=font, color=cor_tinta)

    def draw_fit_center(text: str, cx_rl: float, y_rl: float, max_w_rl: float, font: str = "helv", size: float = 9.0, min_size: float = 6.0):
        s = " ".join(str(text or "").split()).strip().upper()
        if not s:
            return
        max_w = max_w_rl * sx
        sz = size
        while sz > min_size and fitz.get_text_length(s, fontname=font, fontsize=sz) > max_w:
            sz -= 0.4
        w_t = fitz.get_text_length(s, fontname=font, fontsize=sz)
        pagina.insert_text(fitz.Point(px(cx_rl) - w_t / 2.0, py(y_rl)), s, fontsize=sz, fontname=font, color=cor_tinta)

    def draw_fit_right(text: str, x_right_rl: float, y_rl: float, font: str = "hebo", size: float = 8.0):
        s = " ".join(str(text or "").split()).strip().upper()
        if not s:
            return
        w_t = fitz.get_text_length(s, fontname=font, fontsize=size)
        pagina.insert_text(fitz.Point(px(x_right_rl) - w_t, py(y_rl)), s, fontsize=size, fontname=font, color=cor_tinta)

    def draw_comb(value: str, edges_rl: list[float], y_rl: float, font: str = "helv", size: float = 9.0, digits_only: bool = True):
        if not value:
            return
        txt = _only_digits(value) if digits_only else re.sub(r"\s+", "", str(value).strip().upper())
        max_cells = len(edges_rl) - 1
        for i, ch in enumerate(txt[:max_cells]):
            cx = (edges_rl[i] + edges_rl[i + 1]) / 2.0
            w_ch = fitz.get_text_length(ch, fontname=font, fontsize=size)
            pagina.insert_text(fitz.Point(px(cx) - w_ch / 2.0, py(y_rl)), ch, fontsize=size, fontname=font, color=cor_tinta)

    def get_kv(*chaves: str) -> str:
        for c in chaves:
            val = (kv.get(c) or "").strip()
            if val:
                return val
        return ""

    nome_pac = _sanitizar_nome_paciente(get_kv("NOME DO PACIENTE", "NOME"))
    pront = get_kv("Nº DO PRONTUÁRIO", "N° DO PRONTUÁRIO", "PRONTUÁRIO", "PRONTUARIO")
    cns = get_kv("CARTÃO NACIONAL DE SAÚDE (CNS)", "CNS", "CARTÃO SUS", "CARTAO SUS")
    dn = get_kv("DATA DE NASCIMENTO", "DATA NASCIMENTO", "DN")
    sexo = get_kv("SEXO").upper()
    raca = get_kv("RAÇA/COR", "RACA/COR")
    etnia = get_kv("ETNIA")
    mae = get_kv("NOME DA MÃE", "NOME DA MAE")
    ddd = get_kv("DDD")
    tel = get_kv("TELEFONE", "TELEFONE / CELULAR", "CELULAR")
    if tel and not ddd:
        m_tel = re.match(r"^\(?(\d{2})\)?\s*(.+)$", tel)
        if m_tel:
            ddd, tel = m_tel.group(1), m_tel.group(2).strip()
    resp = get_kv("NOME DO RESPONSÁVEL", "NOME DO RESPONSAVEL")
    ddd_resp = get_kv("DDD RESPONSÁVEL", "DDD RESPONSAVEL")
    tel_resp = get_kv("TELEFONE RESPONSÁVEL", "TELEFONE RESPONSAVEL")
    end = get_kv("ENDEREÇO (RUA, Nº, BAIRRO)", "ENDEREÇO", "ENDERECO")
    if "ENDERECO" in tel_resp.upper() or "ENDEREÇO" in tel_resp.upper():
        tel_resp = ""
    if "ENDERECO" in end.upper() or "ENDEREÇO" in end.upper():
        end = ""
    mun = get_kv("MUNICÍPIO DE RESIDÊNCIA", "MUNICIPIO DE RESIDENCIA", "MUNICÍPIO", "MUNICIPIO")
    ibge = get_kv("CÓD. IBGE", "COD. IBGE", "CÓD. IBGE MUNICÍPIO")
    uf = get_kv("UF")
    cep = get_kv("CEP")

    draw_fit_left(nome_pac, 33, 684.5, 428, "hebo", 9.5)
    draw_fit_center(pront, 518.4, 684.5, 90, "hebo", 9.5)

    cns_pac_edges = [
        27.0, 46.2, 65.4, 84.6, 102.3, 121.5, 140.7, 159.9,
        179.1, 198.3, 217.5, 236.7, 255.9, 275.1, 294.3, 313.5,
    ]
    draw_comb(cns, cns_pac_edges, 659.0, "hebo", 9.2)

    if dn:
        _escrever_data_com_barras_pdf(pagina, dn, px(316.0), py(675.0), px(400.0), py(654.0), cor_tinta, fs=8.5)

    if sexo.startswith("M"):
        draw_fit_center("X", 419.9, 658.0, 12, "hebo", 9.0)
    elif sexo.startswith("F"):
        draw_fit_center("X", 446.9, 658.0, 12, "hebo", 9.0)

    draw_fit_center(raca, 494.4, 659.0, 44, "helv", 8.0)
    draw_fit_center(etnia, 544.8, 659.0, 40, "helv", 8.0)

    draw_fit_left(mae, 33, 628.0, 404, "helv", 8.8)
    ddd_edges = [441.6, 456.0, 469.9]
    draw_comb(ddd, ddd_edges, 626.5, "helv", 8.8)
    draw_fit_center(tel, 519.1, 626.5, 90, "helv", 8.5)

    draw_fit_left(resp, 33, 595.5, 404, "helv", 8.8)
    draw_comb(ddd_resp, ddd_edges, 594.0, "helv", 8.8)
    draw_fit_center(tel_resp, 519.1, 594.0, 90, "helv", 8.5)

    draw_fit_left(end, 33, 570.5, 528, "helv", 8.5)
    draw_fit_left(mun, 33, 545.8, 276, "helv", 8.8)
    draw_fit_center(ibge, 370.3, 545.8, 98, "helv", 8.8)

    uf_edges = [427.2, 441.6, 451.2]
    draw_comb(uf, uf_edges, 545.8, "hebo", 8.5, digits_only=False)

    cep_edges = [456.0, 470.4, 484.8, 494.4, 508.8, 523.2, 537.6, 552.0, 566.4]
    draw_comb(cep, cep_edges, 545.8, "helv", 8.5)

    cod_proc_edges = [27.0, 41.4, 55.8, 70.2, 84.6, 99.0, 111.9, 126.3, 140.7, 155.1, 169.5]
    serv_edges = [174.3, 188.7, 203.1, 217.5]
    class_edges = [222.3, 236.7, 251.1, 265.5]

    cod_proc = get_kv("CÓD. PROCEDIMENTO PRINCIPAL", "COD. PROCEDIMENTO PRINCIPAL")
    serv = get_kv("SERVIÇO", "SERVICO")
    classif = get_kv("CLASSIFICAÇÃO", "CLASSIFICACAO", "CLASS")
    nome_proc = get_kv("NOME DO PROCEDIMENTO PRINCIPAL", "PROCEDIMENTO PRINCIPAL")
    qtde = get_kv("QTDE") or ("01" if nome_proc else "")
    num_sol = get_kv("Nº DA SOLICITAÇÃO", "Nº DA SOLICITACAO", "NÚMERO DA SOLICITAÇÃO", "SOLICITAÇÃO", "Nº")
    num_sol = re.sub(r"^N[º°]\s*:?\s*", "", num_sol, flags=re.IGNORECASE).strip()

    draw_comb(cod_proc, cod_proc_edges, 501.5, "hebo", 9.0)
    draw_comb(serv, serv_edges, 501.5, "helv", 8.8)
    draw_comb(classif, class_edges, 501.5, "helv", 8.8)

    if num_sol:
        draw_fit_left(nome_proc, 274, 501.5, 160, "hebo", 8.2, min_size=5.8)
        draw_fit_right(f"Nº: {num_sol}", 516.0, 501.5, "hebo", 7.5)
    else:
        draw_fit_left(nome_proc, 274, 501.5, 240, "hebo", 8.5, min_size=6.0)

    draw_fit_center(qtde, 544.8, 501.5, 38, "hebo", 9.0)

    desc_diag = get_kv("DESCRIÇÃO DO DIAGNÓSTICO", "DESCRICAO DO DIAGNOSTICO")
    cid1 = get_kv("CID 10 PRINCIPAL", "CID PRINCIPAL")
    cid2 = get_kv("CID 10 SECUNDÁRIO", "CID 10 SECUNDARIO", "CID SECUNDÁRIO")
    cid_assoc = get_kv("CID 10 CAUSAS ASSOCIADAS", "CID CAUSAS ASSOCIADAS")
    obs = get_kv("OBSERVAÇÕES", "OBSERVACOES", "JUSTIFICATIVA DO(S) PROCEDIMENTO(S) SOLICITADO(S)", "JUSTIFICATIVA")

    draw_fit_left(desc_diag, 33, 306.8, 252, "helv", 8.5, min_size=6.0)
    draw_fit_center(cid1, 334.3, 306.8, 74, "hebo", 9.5)
    draw_fit_center(cid2, 417.5, 306.8, 72, "helv", 9.0)
    draw_fit_center(cid_assoc, 513.6, 306.8, 100, "helv", 9.0)

    if obs:
        obs_up = " ".join(obs.split()).upper()
        linhas_obs = textwrap.wrap(obs_up, width=104)[:4]
        for i, linha_o in enumerate(linhas_obs):
            pagina.insert_text(
                fitz.Point(px(33.0), py(282.5 - i * 9.5)),
                linha_o,
                fontsize=8.2,
                fontname="helv",
                color=cor_tinta,
            )

    prof_sol = get_kv("NOME DO PROFISSIONAL SOLICITANTE")
    cns_prof = get_kv("CNS DO PROFISSIONAL SOLICITANTE")
    data_sol = get_kv("DATA DE SOLICITAÇÃO", "DATA DE SOLICITACAO", "DATA")

    draw_fit_left(prof_sol, 33, 208.5, 262, "helv", 8.8)
    if data_sol:
        _escrever_data_com_barras_pdf(pagina, data_sol, px(301.0), py(224.0), px(387.0), py(203.0), cor_tinta, fs=8.5)

    cns_prof_edges = [
        27.0, 51.0, 75.0, 99.0, 121.5, 145.5, 169.5, 193.5,
        217.5, 241.5, 265.5, 289.5, 313.5, 335.9, 359.9, 383.9,
    ]
    draw_comb(cns_prof, cns_prof_edges, 184.0, "helv", 8.8)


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
    cidade_uf: str = "SÃO LUÍS/MA",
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
        txt_data = f"{(cidade_uf or 'SÃO LUÍS/MA').strip().upper()} – {data_str}"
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
    if not meds:
        return [[]]

    paginas: list[list[tuple[str, str]]] = []
    linhas_folha_atual: list[tuple[str, str]] = []
    num_na_folha = 1
    ultima_via_na_folha = ""

    for med in meds:
        mostrar_via = bool(med.get("via") and med["via"] != ultima_via_na_folha)
        bloco = _montar_linhas_bloco_ce(med, num_na_folha, mostrar_via, largura_util, fs)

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
    cidade_uf: str = "SÃO LUÍS/MA",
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
    cidade_limpa = (cidade_uf or "SÃO LUÍS/MA").strip().upper()
    nome_pac_limpo = _sanitizar_nome_paciente(kv.get("PACIENTE") or kv.get("NOME") or "").upper()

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

            if g["r_pac"] and nome_pac_limpo:
                rp = g["r_pac"]
                pag.insert_text(
                    fitz.Point(rp.x1 + 4.0, rp.y1 - 2.0),
                    nome_pac_limpo,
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

            if data_str and linhas_y:
                y_ultima_linha = linhas_y[-1] - 2.0
                txt_data_rodape = f"{cidade_limpa} – {data_str}"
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
    cidade_uf: str = "SÃO LUÍS/MA",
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
            "Retorne APENAS JSON válido. Deixe string vazia \"\" quando não houver informação ou nome real."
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

    if "FOR.GAS.795" in texto_pagina or "RECEITUÁRIO CONTROLE ESPECIAL" in texto_pagina:
        doc.close()
        return _renderizar_controle_especial_multipagina(modelo_bytes, kv, cor_tinta, cidade_uf=cidade_uf)

    if "FOR.GAS.243" in texto_pagina or "PROCEDIMENTOS AMBULATORIAIS" in texto_pagina:
        _renderizar_apac_for_gas_243(pagina, kv, cor_tinta)
        out = doc.tobytes()
        doc.close()
        return out, [out]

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
        num_sol = re.sub(r"^N[º°]\s*:?\s*", "", num_sol, flags=re.IGNORECASE).strip()

        nome_limpo = _sanitizar_nome_paciente(kv.get("NOME", ""))
        if r_nome and nome_limpo:
            escrever_linha(r_nome.x1 + 5, r_nome.y1 - 2.0, nome_limpo, 9.0)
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

    elif "FOR.GAS.055" in texto_pagina or ("RECEITUÁRIO" in texto_pagina and "CONTROLE ESPECIAL" not in texto_pagina):
        meio_x = w_pag / 2.0
        nome_limpo = _sanitizar_nome_paciente(kv.get("NOME", "")).upper()
        for via in (0, 1):
            x_busca_min = 10.0 if via == 0 else (meio_x + 5.0)
            x_busca_max = (meio_x - 5.0) if via == 0 else (w_pag - 10.0)
            hits_nome = [r for r in pagina.search_for("NOME:") if x_busca_min <= r.x0 <= x_busca_max]
            hits_dn = [r for r in pagina.search_for("DATA DE NASCIMENTO:") if x_busca_min <= r.x0 <= x_busca_max]
            hits_rodape = [r for r in pagina.search_for("Somos um hospital") if x_busca_min <= r.x0 <= x_busca_max]

            rn = hits_nome[0] if hits_nome else None
            x_esq, x_dir = _detectar_limites_horizontais_via(pagina, via, meio_x, w_pag, rn)

            if rn and nome_limpo:
                escrever_linha(rn.x1 + 4.0, rn.y1 - 2.0, nome_limpo, 8.5, bold=True)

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
                cidade_uf=cidade_uf,
            )

    else:
        for chave, valor in kv.items():
            if not valor:
                continue
            if "NOME" in chave or "PACIENTE" in chave:
                valor = _sanitizar_nome_paciente(valor)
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


def seletor_modelo_recolhido(chave: str, rotulo: str, extensoes: list[str]):
    with st.popover("📄", help=f"Personalizar formato ({rotulo})"):
        st.markdown(f"**📄 {rotulo}**")
        st.caption("Se deixar vazio, o sistema usa o formato padrão automaticamente.")
        modelo_texto = st.text_area(
            "Colar estrutura/modelo em texto:",
            height=140,
            key=f"txt_tpl_{chave}",
            placeholder="Cole aqui o esqueleto/modelo que você quer que a IA siga...",
        )
        enviado = st.file_uploader(
            "Ou enviar arquivo de modelo:",
            type=extensoes,
            key=f"up_tpl_{chave}",
        )
    if modelo_texto and modelo_texto.strip():
        st.caption("📄 **Modelo personalizado em texto ativo**")
        return "modelo_personalizado.txt", modelo_texto.strip().encode("utf-8")
    if enviado is not None:
        st.caption(f"📄 **Arquivo de modelo ativo:** {enviado.name}")
        return enviado.name, enviado.getvalue()
    return None, None


# ---------------------------------------------------------------------------
# PRÉ-VISUALIZAÇÃO NA TELA E IMPRESSÃO DIRETA (PDF, DOCX E TEXTO)
# ---------------------------------------------------------------------------
def _docx_para_html_preview(docx_bytes: bytes) -> str:
    doc = Document(io.BytesIO(docx_bytes))

    imagens_b64: dict[str, str] = {}
    for rel_id, rel in doc.part.rels.items():
        if "image" in rel.reltype:
            try:
                blob = rel.target_part.blob
                ctype = rel.target_part.content_type or "image/png"
                imagens_b64[rel_id] = f"data:{ctype};base64,{base64.b64encode(blob).decode('ascii')}"
            except Exception:
                pass

    ns_r = "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}embed"
    ns_a_blip = "{http://schemas.openxmlformats.org/drawingml/2006/main}blip"
    ns_a_ext = "{http://schemas.openxmlformats.org/drawingml/2006/main}ext"

    def render_paragrafo(p) -> str:
        align_map = {1: "center", 2: "right", 3: "justify"}
        align_css = align_map.get(p.alignment, "left")
        partes_html: list[str] = []

        for run in p.runs:
            blips = run._r.findall(f".//{ns_a_blip}")
            if blips:
                exts = run._r.findall(f".//{ns_a_ext}")
                w_px = None
                if exts:
                    try:
                        cx = int(exts[0].get("cx", 0))
                        if cx > 0:
                            w_px = max(24, min(140, int(cx / 9525)))
                    except Exception:
                        pass
                for blip in blips:
                    rid = blip.get(ns_r)
                    if rid and rid in imagens_b64:
                        estilo_img = f"width:{w_px}px;height:auto;" if w_px else "max-height:46px;width:auto;"
                        partes_html.append(
                            f'<img src="{imagens_b64[rid]}" style="{estilo_img}vertical-align:middle;margin:0 4px 4px 0;" />'
                        )

            txt = run.text or ""
            if txt:
                esc = html.escape(txt).replace("\n", "<br>")
                if run.bold:
                    esc = f"<strong>{esc}</strong>"
                if run.italic:
                    esc = f"<em>{esc}</em>"
                if run.underline:
                    esc = f"<u>{esc}</u>"
                partes_html.append(esc)

        conteudo = "".join(partes_html) if partes_html else "&nbsp;"
        return f'<p style="margin:2px 0;text-align:{align_css};line-height:1.35;">{conteudo}</p>'

    blocos_doc: list[str] = []
    if doc.tables:
        for tabela in doc.tables:
            n_cols = max(1, len(tabela.columns))
            larg_col = f"{100.0 / n_cols:.2f}%"
            linhas_tr: list[str] = []
            for row in tabela.rows:
                celulas_td: list[str] = []
                visitadas = set()
                for idx_c, cell in enumerate(row.cells):
                    if id(cell._tc) in visitadas:
                        continue
                    visitadas.add(id(cell._tc))
                    borda_div = "border-right:1px dashed #94A3B8;" if (n_cols >= 2 and idx_c < n_cols - 1) else ""
                    p_html = "".join(render_paragrafo(p) for p in cell.paragraphs)
                    celulas_td.append(
                        f'<td style="width:{larg_col};vertical-align:top;padding:10px 14px;{borda_div}">{p_html}</td>'
                    )
                linhas_tr.append(f"<tr>{''.join(celulas_td)}</tr>")
            blocos_doc.append(
                f'<table style="width:100%;table-layout:fixed;border-collapse:collapse;">{"".join(linhas_tr)}</table>'
            )

    if not blocos_doc:
        blocos_doc.append("".join(render_paragrafo(p) for p in doc.paragraphs))

    corpo = "".join(blocos_doc)
    return (
        '<!DOCTYPE html><html><head><meta charset="utf-8"><style>'
        'body{margin:0;padding:12px;background:#E2E8F0;font-family:Arial,Helvetica,sans-serif;color:#0F172A;font-size:12px;}'
        '.toolbar{display:flex;justify-content:space-between;align-items:center;background:#0F172A;color:#FFF;padding:8px 14px;border-radius:10px;margin-bottom:10px;font-size:12.5px;}'
        '.btn-print{background:#0284C7;color:#FFF;border:none;padding:7px 14px;border-radius:8px;font-weight:700;cursor:pointer;font-size:12.5px;}'
        '.btn-print:hover{background:#0369A1;}'
        '.sheet{background:#FFF;padding:20px 22px;border-radius:8px;box-shadow:0 4px 16px rgba(15,23,42,0.14);max-width:980px;margin:0 auto;word-wrap:break-word;}'
        '@media print{body{background:#FFF;padding:0;}.toolbar{display:none!important;}.sheet{box-shadow:none;padding:0;max-width:100%;}}'
        '</style></head><body>'
        '<div class="toolbar"><span>👁️ <strong>Pré-visualização do documento editável</strong> (confira antes de imprimir)</span>'
        '<button class="btn-print" onclick="window.print()">🖨️ Imprimir Documento</button></div>'
        f'<div class="sheet">{corpo}</div></body></html>'
    )


def renderizar_visualizador_arquivo(arquivo_bytes: bytes, nome_arquivo: str, key_prefix: str):
    if not arquivo_bytes or not nome_arquivo:
        return

    with st.expander(f"👁️ Visualizar & Imprimir Documento ({nome_arquivo})", expanded=True):
        ext = Path(nome_arquivo).suffix.lower()

        if ext == ".pdf":
            b64_pdf = base64.b64encode(arquivo_bytes).decode("ascii")
            barra_pdf = (
                '<div style="display:flex;gap:10px;align-items:center;justify-content:space-between;background:#F1F5F9;border:1px solid #CBD5E1;padding:8px 12px;border-radius:10px;font-family:sans-serif;font-size:13px;color:#1E293B;">'
                f'<span>📄 <strong>{html.escape(nome_arquivo)}</strong> — confira os campos abaixo antes de imprimir</span>'
                '<div style="display:flex;gap:8px;">'
                f'<button id="btn_open_{key_prefix}" style="background:#FFFFFF;color:#0F172A;border:1px solid #94A3B8;padding:6px 12px;border-radius:8px;font-weight:600;cursor:pointer;">🗗 Abrir em Nova Aba</button>'
                f'<button id="btn_print_{key_prefix}" style="background:#0E5A8A;color:#FFFFFF;border:none;padding:6px 14px;border-radius:8px;font-weight:700;cursor:pointer;">🖨️ Imprimir PDF</button>'
                '</div></div>'
                '<script>(function(){'
                f'const b64="{b64_pdf}";'
                'function criarBlobUrl(){const bin=atob(b64);const arr=new Uint8Array(bin.length);for(let i=0;i<bin.length;i++)arr[i]=bin.charCodeAt(i);return URL.createObjectURL(new Blob([arr],{type:"application/pdf"}));}'
                f'document.getElementById("btn_open_{key_prefix}").onclick=function(){{window.open(criarBlobUrl(),"_blank");}};'
                f'document.getElementById("btn_print_{key_prefix}").onclick=function(){{const url=criarBlobUrl();const ifr=document.createElement("iframe");ifr.style.display="none";ifr.src=url;document.body.appendChild(ifr);ifr.onload=function(){{try{{ifr.contentWindow.focus();ifr.contentWindow.print();}}catch(e){{window.open(url,"_blank");}}}};}};'
                '})();</script>'
            )
            components.html(barra_pdf, height=56)

            doc_prev = fitz.open(stream=arquivo_bytes, filetype="pdf")
            total_pags = len(doc_prev)
            for idx_p, pag in enumerate(doc_prev):
                pix = pag.get_pixmap(matrix=fitz.Matrix(2.0, 2.0), alpha=False)
                st.image(
                    pix.tobytes("png"),
                    caption=f"Página {idx_p + 1} de {total_pags} — {nome_arquivo}",
                    use_container_width=True,
                )
            doc_prev.close()

        elif ext == ".docx":
            html_docx = _docx_para_html_preview(arquivo_bytes)
            components.html(html_docx, height=620, scrolling=True)

def _texto_para_leitor_bonito(texto: str, titulo: str = "") -> str:
    prefs_atual = st.session_state.get("prefs", {})
    pal = PALETAS.get(
        prefs_atual.get("paleta", "Azul Clínico HU-UFMA"),
        PALETAS["Azul Clínico HU-UFMA"],
    )
    tema_claro = prefs_atual.get("tema") == "Claro"
    acento = pal["accent"]

    bg_card = "#FFFFFF" if tema_claro else "#0F172A"
    bg_sec = "#F8FAFC" if tema_claro else "#162033"
    borda = "rgba(15, 23, 42, 0.14)" if tema_claro else "rgba(148, 163, 184, 0.22)"
    txt_cor = "#1E293B" if tema_claro else "#E2E8F0"
    txt_forte = "#0F172A" if tema_claro else "#FFFFFF"
    titulo_sec_cor = pal["primary"] if tema_claro else "#7DD3FC"

    def inline_md(s: str) -> str:
        esc = html.escape(s)
        esc = re.sub(r"\*\*(.+?)\*\*", r"<strong>\1</strong>", esc)
        esc = re.sub(r"(?<!\*)\*([^*]+?)\*(?!\*)", r"<em>\1</em>", esc)
        esc = re.sub(r"`([^`]+?)`", r"<code>\1</code>", esc)
        return esc

    secoes: list[tuple[str, list[str]]] = []
    titulo_atual = ""
    itens_atual: list[str] = []

    for raw_line in (texto or "").splitlines():
        ln = raw_line.strip()
        if not ln or re.fullmatch(r"-{3,}|\*{3,}", ln):
            continue

        if ln.startswith("### ") or ln.startswith("## ") or ln.startswith("# "):
            if titulo_atual or itens_atual:
                secoes.append((titulo_atual, itens_atual))
            titulo_atual = re.sub(r"^#{1,3}\s+", "", ln)
            itens_atual = []
        elif re.match(r"^[-*•]\s+", ln):
            item_txt = re.sub(r"^[-*•]\s+", "", ln)
            itens_atual.append(
                f'<div class="bullet-item"><span class="dot">▸</span><div>{inline_md(item_txt)}</div></div>'
            )
        elif re.match(r"^\d+\.\s+", ln):
            m_num = re.match(r"^(\d+\.)\s+(.*)$", ln)
            itens_atual.append(
                f'<div class="bullet-item"><span class="num">{m_num.group(1)}</span><div>{inline_md(m_num.group(2))}</div></div>'
            )
        else:
            itens_atual.append(f"<p>{inline_md(ln)}</p>")

    if titulo_atual or itens_atual:
        secoes.append((titulo_atual, itens_atual))

    blocos_html: list[str] = []
    for sec_tit, sec_itens in secoes:
        cab_sec = f'<div class="chapter-title">{inline_md(sec_tit)}</div>' if sec_tit else ""
        corpo_sec = "".join(sec_itens)
        blocos_html.append(f'<section class="chapter-card">{cab_sec}{corpo_sec}</section>')

    conteudo_final = "".join(blocos_html) if blocos_html else "<p><em>Nenhum conteúdo para exibir.</em></p>"
    cab_topo = (
        f'<div class="reader-top"><span>📖 <strong>{html.escape(titulo)}</strong></span>'
        '<span class="reader-tag">Leitura por Capítulos</span></div>'
        if titulo
        else ""
    )

    return (
        '<!DOCTYPE html><html><head><meta charset="utf-8"><style>'
        "*{box-sizing:border-box;}"
        "body{margin:0;padding:12px;font-family:'Plus Jakarta Sans',-apple-system,BlinkMacSystemFont,'Segoe UI',sans-serif;"
        f"background:transparent;color:{txt_cor};font-size:16px;line-height:1.72;}}"
        f".reader-box{{background:{bg_card};border:1px solid {borda};border-radius:16px;padding:22px 26px;}}"
        f".reader-top{{display:flex;justify-content:space-between;align-items:center;gap:10px;padding-bottom:14px;margin-bottom:18px;border-bottom:1px solid {borda};font-size:15px;color:{txt_forte};}}"
        f".reader-tag{{background:rgba(56,189,248,0.14);color:{titulo_sec_cor};border:1px solid {acento};padding:4px 12px;border-radius:999px;font-size:12.5px;font-weight:700;}}"
        f".chapter-card{{background:{bg_sec};border:1px solid {borda};border-left:5px solid {acento};border-radius:12px;padding:16px 20px;margin-bottom:16px;}}"
        f".chapter-title{{font-size:18px;font-weight:800;color:{titulo_sec_cor};margin-bottom:12px;padding-bottom:8px;border-bottom:1px dashed {borda};letter-spacing:0.01em;}}"
        f"p{{margin:8px 0;color:{txt_cor};word-wrap:break-word;}}"
        f".bullet-item{{display:flex;align-items:flex-start;gap:10px;margin:11px 0;color:{txt_cor};}}"
        f".bullet-item .dot,.bullet-item .num{{color:{acento};font-weight:800;line-height:1.65;flex-shrink:0;}}"
        "code{background:rgba(128,138,156,0.16);padding:2px 7px;border-radius:6px;font-size:14px;}"
        f"strong{{color:{txt_forte};font-weight:700;}}"
        "</style></head><body>"
        f'<div class="reader-box">{cab_topo}{conteudo_final}</div>'
        "</body></html>"
    )

def renderizar_saida_editavel(
    chave_estado: str,
    titulo_doc: str,
    nome_arquivo_base: str,
    api_key: str,
    habilitar_atalhos_clinicos: bool = False,
):
    pending_key = f"_pending_{chave_estado}"
    prev_key = f"_prev_{chave_estado}"
    ref_status_key = f"_ref_status_{chave_estado}"
    clear_inp_key = f"_clear_inp_{chave_estado}"

    if pending_key in st.session_state:
        st.session_state[chave_estado] = st.session_state.pop(pending_key)

    if st.session_state.pop(clear_inp_key, False):
        st.session_state[f"inp_ref_{chave_estado}"] = ""

    if chave_estado not in st.session_state or st.session_state[chave_estado] is None:
        return

    status_ref = st.session_state.pop(ref_status_key, "")
    if status_ref:
        st.toast(status_ref)

    st.markdown("")    
    with st.container(border=True):
        c_top1, c_top2 = st.columns([3, 1.4])
        with c_top1:
            st.subheader("✅ Resultado Gerado")
        with c_top2:
            txt_atual_len = len(st.session_state[chave_estado])
            st.caption(f"📏 {txt_atual_len} caracteres • {len(st.session_state[chave_estado].splitlines())} linhas")

        tab_copiar, tab_leitura, tab_editar, tab_visualizar, tab_refinar = st.tabs([
            "📋 Copiar para o AGHU (1 clique)",
            "📖 Leitura Formatada",
            "✏️ Editar manualmente",
            "👁️ Visualizar & Imprimir",
            "✨ Refinar com IA",
        ])

        with tab_editar:
            texto_editado = st.text_area(
                "Edite livremente (as alterações refletem imediatamente na cópia, leitura, visualização e download):",
                key=chave_estado,
                height=350,
            )

        with tab_copiar:
            st.code(texto_editado, language=None)

        with tab_leitura:
            html_leitor = _texto_para_leitor_bonito(texto_editado, titulo_doc)
            components.html(html_leitor, height=720, scrolling=True)

        
        with tab_visualizar:
            texto_esc = html.escape(texto_editado)
            html_texto_print = (
                '<!DOCTYPE html><html><head><meta charset="utf-8"><style>'
                'body{margin:0;padding:12px;background:#E2E8F0;font-family:Arial,sans-serif;}'
                '.bar{display:flex;justify-content:space-between;align-items:center;background:#0F172A;color:#fff;padding:8px 14px;border-radius:10px;margin-bottom:10px;font-size:12.5px;}'
                'button{background:#0284C7;color:#fff;border:none;padding:7px 14px;border-radius:8px;font-weight:700;cursor:pointer;}'
                '.folha{background:#fff;padding:28px 34px;border-radius:8px;box-shadow:0 4px 16px rgba(15,23,42,.14);white-space:pre-wrap;font-size:13px;line-height:1.55;color:#0F172A;}'
                '@media print{body{background:#fff;padding:0;}.bar{display:none!important;}.folha{box-shadow:none;padding:0;}}'
                '</style></head><body>'
                f'<div class="bar"><span>📄 <strong>{html.escape(titulo_doc)}</strong></span><button onclick="window.print()">🖨️ Imprimir Documento</button></div>'
                f'<div class="folha">{texto_esc}</div></body></html>'
            )
            components.html(html_texto_print, height=460, scrolling=True)

        with tab_refinar:
            st.caption("Ajuste o texto atual sem precisar colar os dados de novo:")
            r1, r2, r3, r4 = st.columns(4)
            acao_rapida = None
            with r1:
                if st.button("✂️ Mais conciso", key=f"ref_conc_{chave_estado}", use_container_width=True):
                    acao_rapida = "Deixe o texto mais conciso e objetivo, mantendo 100% dos dados clínicos essenciais, números e estrutura exata."
            with r2:
                if st.button("🔍 Mais detalhado", key=f"ref_det_{chave_estado}", use_container_width=True):
                    acao_rapida = "Enriqueça levemente a redação clínica (especialmente HDA/evolução/conduta) mantendo fidelidade absoluta aos dados sem inventar achados."
            with r3:
                if st.button("📝 Revisar português", key=f"ref_rev_{chave_estado}", use_container_width=True):
                    acao_rapida = "Corrija erros de português, digitação, concordância e padronize abreviações médicas preservando integralmente a estrutura."
            with r4:
                if st.button("🔠 CAIXA ALTA", key=f"ref_up_{chave_estado}", use_container_width=True):
                    st.session_state[prev_key] = texto_editado
                    st.session_state[pending_key] = texto_editado.upper()
                    st.session_state[ref_status_key] = "✅ Texto convertido para CAIXA ALTA! Confira e copie abaixo."
                    st.rerun()

            instrucao_custom = st.text_input(
                "Ou peça um ajuste específico à IA:",
                key=f"inp_ref_{chave_estado}",
                placeholder="Ex.: Ajeite a parte inicial, remova esse 2 sem sentido, adicione furosemida 40mg na conduta...",
            )

            col_btn_ref1, col_btn_ref2 = st.columns([3, 1.3])
            with col_btn_ref1:
                if st.button("✨ Aplicar ajuste personalizado", key=f"btn_ref_custom_{chave_estado}", type="primary", use_container_width=True):
                    if instrucao_custom.strip():
                        acao_rapida = instrucao_custom.strip()
                    else:
                        st.warning("Escreva qual ajuste você quer aplicar.")
            with col_btn_ref2:
                if st.session_state.get(prev_key):
                    if st.button("↩️ Desfazer último ajuste", key=f"btn_undo_{chave_estado}", use_container_width=True):
                        st.session_state[pending_key] = st.session_state.pop(prev_key)
                        st.session_state[ref_status_key] = "↩️ Versão anterior restaurada com sucesso."
                        st.rerun()

            if acao_rapida:
                prompt_ref = (
                    "Você está refinando um documento médico do HU-UFMA já estruturado.\n"
                    f"INSTRUÇÃO DE AJUSTE: {acao_rapida}\n\n"
                    "Regras obrigatórias:\n"
                    "- Preserve exatamente a estrutura, marcadores (#, >>>) e formato em texto puro (sem Markdown ** ou tabelas).\n"
                    f"{REGRA_NOME_OBRIGATORIA}\n"
                    "- Não invente dados clínicos não informados e não escreva '--- FIM ---'.\n"
                    "- Retorne APENAS o documento atualizado.\n\n"
                    f"DOCUMENTO ATUAL:\n{texto_editado}"
                )
                with st.spinner("Refinando texto com IA..."):
                    try:
                        st.session_state[prev_key] = texto_editado
                        novo_txt = chamar_ia(api_key, prompt_ref, temperature=0.1)
                        registrar_historico("Refinamento IA", f"Ajuste • {titulo_doc}", novo_txt)
                        st.session_state[pending_key] = novo_txt
                        st.session_state[ref_status_key] = "✅ Ajuste aplicado pela IA! Confira e copie o resultado abaixo."
                        st.session_state[clear_inp_key] = True
                        st.rerun()
                    except Exception as e:
                        st.error(f"Erro ao refinar: {e}")

            st.divider()
            st.markdown("**📋 Texto atual atualizado (copie em 1 clique no ícone no canto direito):**")
            st.code(texto_editado, language=None)

        c1, c2 = st.columns(2)
        with c1:
            st.download_button(
                "⬇️ Baixar .TXT",
                data=texto_editado.encode("utf-8"),
                file_name=f"{nome_arquivo_base}.txt",
                mime="text/plain",
                use_container_width=True,
                key=f"dl_txt_{chave_estado}",
            )
        with c2:
            st.download_button(
                "⬇️ Baixar .DOCX",
                data=criar_docx_limpo(titulo_doc, texto_editado),
                file_name=f"{nome_arquivo_base}.docx",
                mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
                use_container_width=True,
                key=f"dl_docx_{chave_estado}",
            )

        if chave_estado == "out_evolucao":
            col_ev_b1, col_ev_b2 = st.columns(2)
            with col_ev_b1:
                if st.button(
                    "⬆️ Mandar para Referência (continuar atualizando hoje)",
                    key="btn_mandar_para_referencia",
                    use_container_width=True,
                ):
                    st.session_state["_prefill_ev_ref"] = texto_editado
                    st.session_state["_prefill_ev_hoje"] = ""
                    pac_vinc = st.session_state.get("paciente_ativo_ev")
                    if pac_vinc:
                        pdb.atualizar_evolucao_paciente(pac_vinc["id"], texto_editado)
                        st.session_state["paciente_ativo_ev"]["ultima_evolucao"] = texto_editado
                    st.toast("🔄 Referência atualizada! Você pode seguir adicionando novidades hoje.")
                    st.rerun()

            with col_ev_b2:
                if st.button(
                    "📌 Fechar Dia & Arquivar Evolução Final",
                    key="btn_fechar_dia_evolucao",
                    type="primary",
                    use_container_width=True,
                ):
                    pac_vinc = st.session_state.get("paciente_ativo_ev")
                    m_dt = re.search(r"(\d{2}/\d{2}/\d{4})", texto_editado)
                    rotulo_dia = m_dt.group(1) if m_dt else date.today().strftime("%d/%m/%Y")

                    if pac_vinc:
                        pid_v = pac_vinc["id"]
                        pdb.atualizar_evolucao_paciente(pid_v, texto_editado)
                        st.session_state["paciente_ativo_ev"]["ultima_evolucao"] = texto_editado
                        st.session_state[f"rascunho_dia_{pid_v}"] = ""

                        lt = st.session_state.setdefault("linha_tempo_pacs", {})
                        hist_pac = lt.setdefault(pid_v, {})
                        hist_pac[rotulo_dia] = texto_editado

                    st.session_state["_prefill_ev_ref"] = texto_editado
                    st.session_state["_prefill_ev_hoje"] = ""
                    st.toast(f"✅ Evolução final de {rotulo_dia} fechada e arquivada para comparação!")
                    st.rerun()

        if habilitar_atalhos_clinicos:
            st.markdown('<div style="height:0.35rem;"></div>', unsafe_allow_html=True)
            st.caption("🔗 Continuar fluxo com este texto:")
            a1, a2, a3 = st.columns(3)
            with a1:
                if st.button("💊 Enviar p/ Receituário", key=f"send_rec_{chave_estado}", use_container_width=True):
                    navegar_com_dados("💊 Receituários", "_prefill_rec_meds", texto_editado)
            with a2:
                if st.button("📋 Enviar p/ APAC / Imagem", key=f"send_doc_{chave_estado}", use_container_width=True):
                    navegar_com_dados("📋 Documentos Administrativos", "_prefill_doc_bruto", texto_editado)
            with a3:
                if st.button("🧠 Auditar no Copiloto IA", key=f"send_cop_{chave_estado}", use_container_width=True):
                    navegar_com_dados("🧠 Copiloto Clínico IA", "_prefill_copiloto", texto_editado)


# ---------------------------------------------------------------------------
# INICIALIZAÇÃO E AUTENTICAÇÃO GLOBAL
# ---------------------------------------------------------------------------
inicializar_estado()
prefs = st.session_state["prefs"]
aplicar_css_dinamico(prefs)
ativar_cola_print_global()

if "byok_api_key" not in st.session_state:
    st.session_state["byok_api_key"] = ""

api_key = st.session_state["byok_api_key"].strip()
usando_chave_propria = bool(api_key)
if not api_key:
    api_key = os.getenv("GEMINI_API_KEY", "")
    if not api_key:
        try:
            api_key = st.secrets["GEMINI_API_KEY"]
        except Exception:
            api_key = ""

# ---------------------------------------------------------------------------
# BARRA LATERAL
# ---------------------------------------------------------------------------
with st.sidebar:
    perfil_label = prefs.get("nome_profissional") or "Documentação Clínica & Prescrições"
    crm_label = f" • {prefs['crm_matricula']}" if prefs.get("crm_matricula") else ""
    html_brand = (
        '<div class="hu-sidebar-brand">'
        '<h3>🏥 Assistente HU-UFMA</h3>'
        f'<span>{perfil_label}{crm_label}</span>'
        '<div class="hu-pill-row">'
        f'<span class="hu-pill">{prefs["paleta"]}</span>'
        f'<span class="hu-pill">{prefs["estilo_detalhe"]}</span>'
        '</div>'
        '</div>'
    )
    st.markdown(html_brand, unsafe_allow_html=True)

    pagina = st.radio(
        "Navegação",
        MODULOS_NAV,
        key="nav_modulo",
        label_visibility="collapsed",
    )

    st.divider()

    hist = st.session_state["historico"]
    with st.expander(f"🕒 Histórico da sessão ({len(hist)})", expanded=False):
        if not hist:
            st.caption("Seus últimos documentos gerados aparecerão aqui.")
        else:
            for idx_h, item in enumerate(hist[:8]):
                st.markdown(f"**{item['hora']}** • {item['titulo']}")
                if st.button("Abrir", key=f"hist_open_{idx_h}", use_container_width=True):
                    st.session_state["hist_preview"] = item
            if st.button("🗑️ Limpar histórico", key="btn_limpar_hist", use_container_width=True):
                st.session_state["historico"] = []
                st.session_state.pop("hist_preview", None)
                st.rerun()

    st.divider()
    qtd_modelos = len(listar_modelos_salvos())
    with st.expander("🔑 Usar minha chave Gemini (opcional)", expanded=False):
        nova_key = st.text_input(
            "Cole sua GEMINI_API_KEY:",
            value=st.session_state["byok_api_key"],
            type="password",
            placeholder="AIza...",
        )
        ck1, ck2 = st.columns(2)
        with ck1:
            if st.button("Salvar chave", use_container_width=True):
                st.session_state["byok_api_key"] = nova_key.strip()
                st.rerun()
        with ck2:
            if st.button("Limpar", use_container_width=True):
                st.session_state["byok_api_key"] = ""
                st.rerun()

    if usando_chave_propria:
        status_api = "🟢 Usando SUA chave Gemini"
    elif api_key:
        status_api = "🔵 Usando chave do servidor"
    else:
        status_api = "🔴 Chave API não configurada"
    st.caption(f"{status_api}  \n📁 {qtd_modelos} modelo(s) • ⚡ `{prefs['modelo_ia']}`")


if st.session_state.get("hist_preview"):
    item_h = st.session_state["hist_preview"]
    with st.container(border=True):
        ch1, ch2 = st.columns([5, 1])
        with ch1:
            st.markdown(f"### 🕒 Histórico — {item_h['titulo']} ({item_h['hora']})")
        with ch2:
            if st.button("✖ Fechar", key="fechar_hist_preview", use_container_width=True):
                st.session_state.pop("hist_preview", None)
                st.rerun()
        st.code(item_h["texto"], language=None)


# ---------------------------------------------------------------------------
# MÓDULO 1: EVOLUÇÕES DE ENFERMARIA + EXTRATOR RÁPIDO DE CONTROLES 24H
# ---------------------------------------------------------------------------
if pagina == "🛏️ Meus Pacientes":
    cabecalho_modulo(
        "🛏️",
        "Central de Pacientes & Leitos",
        "Cadastre por texto avulso, atualize a evolução intermediária ao longo do dia e dispare receitas, exames, APACs ou copiloto em 1 clique.",
        badge="Multissetor • Rascunho Dinâmico • 1-Clique",
    )

    logado = pdb.usuario_logado()
    sem_login = pdb.usando_modo_sem_login()

    if not logado and not sem_login:
        with st.container(border=True):
            st.markdown("#### Como você deseja usar a lista de leitos?")
            col_op1, col_op2 = st.columns(2)

            with col_op1:
                st.info("**⚡ Sem Login (Uso Imediato)**\nNão pede e-mail nem senha. Os pacientes ficam salvos apenas enquanto esta aba estiver aberta.")
                if st.button("Usar agora sem criar conta", type="primary", use_container_width=True):
                    pdb.ativar_modo_sem_login()
                    st.rerun()

            with col_op2:
                st.success("**☁️ Com Login (Sincronizado na Nuvem)**\nSalva seus pacientes na sua conta para acessar no celular e no computador.")
                tab_l, tab_c = st.tabs(["Entrar", "Criar conta"])
                with tab_l:
                    em_l = st.text_input("E-mail:", key="sb_em_l")
                    sn_l = st.text_input("Senha:", type="password", key="sb_sn_l")
                    if st.button("Entrar", use_container_width=True, key="btn_sb_l"):
                        ok, msg = pdb.fazer_login(em_l, sn_l)
                        (st.success if ok else st.error)(msg)
                        if ok:
                            st.rerun()
                with tab_c:
                    em_c = st.text_input("Seu e-mail:", key="sb_em_c")
                    sn_c = st.text_input("Crie uma senha (mín. 6 dígitos):", type="password", key="sb_sn_c")
                    if st.button("Criar conta", use_container_width=True, key="btn_sb_c"):
                        ok, msg = pdb.criar_conta(em_c, sn_c)
                        (st.success if ok else st.error)(msg)
                        if ok:
                            st.rerun()
    else:
        b_top1, b_top2 = st.columns([4, 1.3])
        with b_top1:
            if logado:
                st.caption(f"☁️ Conectado na nuvem como **{logado['email']}**")
            else:
                st.caption("⚡ **Modo sem login ativo** (os dados serão apagados ao fechar esta aba)")
        with b_top2:
            if st.button("🚪 Sair / Trocar modo", use_container_width=True):
                pdb.fazer_logout()
                pdb.sair_modo_sem_login()
                st.rerun()

        # ------------------------------------------------------------------
        # CADASTRO / EDIÇÃO COM EXTRAÇÃO AUTOMÁTICA DE INFORMAÇÕES AVULSAS
        # ------------------------------------------------------------------
        editando = st.session_state.get("_pac_editando")
        pre_auto = st.session_state.get("_pac_autopreenchido") or {}
        base_form = editando if editando else pre_auto

        titulo_form = (
            f"✏️ Editando Leito {editando['leito']} — {editando['identificacao']}"
            if editando
            else "➕ Adicionar Paciente / Leito (com Preenchimento Inteligente)"
        )
        with st.expander(titulo_form, expanded=bool(editando or pre_auto)):
            st.markdown("##### ✨ Preenchimento Automático por Informações Avulsas")
            st.caption(
                "Cole qualquer evolução antiga, admissão, prescrição, print (`Ctrl + V`) ou dite por áudio — "
                "a IA extrai e distribui automaticamente em todos os campos abaixo."
            )
            txt_avulso_novo = st.text_area(
                "Informações avulsas do paciente:",
                height=115,
                key="inp_pac_avulso_topo",
                placeholder="Ex.: Leito 1235B, LFB, 47 anos, prontuário 1655493, Enf. Cardiologia, admitido em 01/12/2026 após CRM...",
            )
            aud_pac_novo = bloco_entrada_audio("pac_avulso_topo", "🎙️ Ditar resumo do paciente por áudio (opcional)")
            legenda_cola_print()
            up_pac_novo = st.file_uploader(
                "Cole (`Ctrl + V`) ou anexe print/PDF do paciente (opcional):",
                type=["pdf", "png", "jpg", "jpeg", "webp", "txt", "wav", "mp3", "m4a"],
                accept_multiple_files=True,
                key="up_pac_avulso_topo",
            )
            if st.button("🪄 Extrair e Preencher Campos Automaticamente", key="btn_extrair_pac_avulso", use_container_width=True):
                anx_aud = extrair_anexo_audio(aud_pac_novo)
                if not txt_avulso_novo.strip() and not up_pac_novo and not anx_aud:
                    st.warning("Cole um texto, print ou grave um áudio primeiro.")
                else:
                    prompt_extr_pac = (
                        "Extraia os dados clínicos do paciente abaixo e retorne APENAS um JSON válido com as chaves exatas:\n"
                        '{\n'
                        '  "leito": "número/código do leito ou vazio",\n'
                        '  "identificacao": "nome completo + idade do paciente (ex: Maria de Lourdes Rodrigues, 54a)",\n'
                        '  "prontuario": "APENAS OS DÍGITOS NUMÉRICOS do prontuário, sem letras ou prefixos como P, Pront ou barras (ex: se estiver P7744820 ou Pront: 1649584/5, extraia apenas 7744820 ou 16495845) ou vazio",\n'
                        '  "enfermaria": "nome do setor/enfermaria (ex: Cardiologia, UTI Cardiológica, Clínica Médica, Clínica Cirúrgica, Neurologia, etc.)",\n'
                          f'  "data_admissao": "AAAA-MM-DD (se o texto informar a data de admissão, use-a; se informar apenas os dias de internação, como \'23º DIH\' ou \'há 15 dias\', calcule a data exata subtraindo esses dias da data de hoje {date.today().strftime("%Y-%m-%d")}; caso contrário deixe vazio)",\n'
                        '  "ultima_evolucao": "evolução clínica estruturada ou resumo organizado do caso",\n'
                        '  "prescricao_vigente": "lista vertical com UMA medicação por linha usando \\n, informando dose, via e posologia. Liste PRIMEIRO apenas as medicações EM USO ATUAL (ex: - Sinvastatina 40mg VO 1x/dia\\n- Omeprazol 40mg VO 12/12h). Se e SOMENTE SE houver medicações suspensas, pule uma linha e crie um bloco separado abaixo com o título SUSPENSAS: seguido das medicações suspensas uma abaixo da outra (ex: \\n\\nSUSPENSAS:\\n- Upadacitinibe 15mg VO 1x/dia (suspenso em DD/MM)\\n- Enoxaparina 0,5mL SC 12/12h)",\n'
                        '  "exames_recentes": "lista vertical em tópicos começando com - (hífen), TUDO EM LETRAS MAIÚSCULAS, com UM exame ou data por linha usando \\n e separando os parâmetros SEMPRE com / (barra) em vez de | (ex: - LAB (03/12/26): HB 5,4 / HT 16,6 / VCM 97,0 / LEUC 15.380 / CR 1,1\\n- ECOTT (01/12/26): FE 62% / SEM ALTERAÇÕES SEGMENTARES\\n- TC DE ABDOME (28/11/26): LESÃO EXPANSIVA EM RIM ESQUERDO) ou vazio se não houver",\n'
                        '  "pendencias": "lista vertical em tópicos com UMA pendência por linha usando \\n (ex: - Checar resultado de hemoculturas\\n- Aguardar parecer da Urologia\\n- Solicitar AngioTC de tórax) ou vazio se não houver"\n'
                        '}\n'
                        "Não invente dados ausentes.\n\n"
                        f"DADOS ENVIADOS:\n{txt_avulso_novo}"
                    )
                    arqs_p = [(f.name, f.getvalue()) for f in up_pac_novo or []] + anx_aud
                    with st.spinner("Lendo informações avulsas e preenchendo ficha..."):
                        try:
                            raw_json = chamar_ia(api_key, prompt_extr_pac, arqs_p, json_mode=True, temperature=0.1)
                            extraido = json.loads(raw_json)
                            if isinstance(extraido, dict):
                                m_dih = re.search(r"(\d{1,3})\s*[º°o]?\s*DIH", f"{txt_avulso_novo} {extraido.get('ultima_evolucao', '')}", re.IGNORECASE)
                                if m_dih:
                                    dias_int = int(m_dih.group(1))
                                    extraido["data_admissao"] = (date.today() - timedelta(days=dias_int)).isoformat()
                                if extraido.get("prontuario"):
                                    extraido["prontuario"] = _only_digits(extraido["prontuario"])
                                if extraido.get("exames_recentes"):
                                    extraido["exames_recentes"] = "\n".join(f"- {re.sub(r'\s*/\s*', ' / ', ln.strip().lstrip('-').strip().replace('|', '/').upper())}" for ln in str(extraido["exames_recentes"]).splitlines() if ln.strip())
                                if editando:
                                    for k_c in ("leito", "identificacao", "prontuario", "enfermaria", "data_admissao", "ultima_evolucao", "prescricao_vigente", "exames_recentes", "pendencias"):
                                        if extraido.get(k_c):
                                            editando[k_c] = extraido[k_c]
                                else:
                                    st.session_state["_pac_autopreenchido"] = extraido
                                st.success("Campos preenchidos! Confira abaixo e clique em Salvar.")
                                st.rerun()
                        except Exception as e:
                            st.error(f"Erro ao extrair dados: {e}")

            st.divider()
            fc1, fc2, fc3 = st.columns([1.1, 2.1, 1.3])
            with fc1:
                f_leito = st.text_input("Leito*:", value=base_form.get("leito", ""), placeholder="1235B")
            with fc2:
                f_id = st.text_input("Iniciais / Idade*:", value=base_form.get("identificacao", ""), placeholder="L.F.B., 47a")
            with fc3:
                f_pront = st.text_input("Prontuário:", value=base_form.get("prontuario", ""), placeholder="1655493")

            fs1, fs2, fs3 = st.columns([1.8, 1.8, 1.2])
            enf_atual = (base_form.get("enfermaria") or "").strip()
            opcoes_setor = pdb.SETORES_HOSPITALARES_PADRAO + ["Outro (digitar nome do setor)"]
            if enf_atual and enf_atual in pdb.SETORES_HOSPITALARES_PADRAO:
                idx_setor = pdb.SETORES_HOSPITALARES_PADRAO.index(enf_atual)
                outro_inicial = ""
            elif enf_atual:
                idx_setor = len(opcoes_setor) - 1
                outro_inicial = enf_atual
            else:
                idx_setor = 0
                outro_inicial = ""

            with fs1:
                setor_escolhido = st.selectbox("Enfermaria / Setor:", opcoes_setor, index=idx_setor)
            with fs2:
                setor_custom = st.text_input(
                    "Nome do setor personalizado:",
                    value=outro_inicial,
                    placeholder="Ex.: UCO, Enfermaria Pediátrica, Hemodinâmica...",
                    disabled=(setor_escolhido != "Outro (digitar nome do setor)"),
                )
            with fs3:
                dt_def = date.today()
                if base_form.get("data_admissao"):
                    try:
                        dt_def = date.fromisoformat(str(base_form["data_admissao"])[:10])
                    except ValueError:
                        pass
                f_adm = st.date_input(
                    "Admissão:",
                    value=dt_def,
                    format="DD/MM/YYYY",
                    key=f"adm_{editando['id'] if editando else 'novo'}_{dt_def.isoformat()}",
                )
            f_enf_final = setor_custom.strip() if setor_escolhido == "Outro (digitar nome do setor)" else setor_escolhido

            f_ev = st.text_area("Última Evolução:", value=base_form.get("ultima_evolucao", ""), height=130)
            f_presc = st.text_area("Prescrição Vigente:", value=base_form.get("prescricao_vigente", ""), height=85)
            fe1, fe2 = st.columns(2)
            with fe1:
                f_ex = st.text_area("Exames Recentes:", value=base_form.get("exames_recentes", ""), height=85)
            with fe2:
                f_pend = st.text_area("Pendências:", value=base_form.get("pendencias", ""), height=85)

            bs1, bs2 = st.columns([3, 1])
            with bs1:
                if st.button("💾 Salvar Paciente / Leito", type="primary", use_container_width=True):
                    if not f_leito.strip() or not f_id.strip():
                        st.warning("Preencha pelo menos o Leito e as Iniciais/Idade.")
                    elif not f_enf_final:
                        st.warning("Digite o nome da enfermaria/setor personalizado.")
                    else:
                        pdb.salvar_paciente(
                            {
                                "leito": f_leito,
                                "identificacao": f_id,
                                "prontuario": f_pront,
                                "enfermaria": f_enf_final,
                                "data_admissao": f_adm,
                                "status": editando["status"] if editando else "Internado",
                                "ultima_evolucao": f_ev,
                                "prescricao_vigente": f_presc,
                                "exames_recentes": f_ex,
                                "pendencias": f_pend,
                            },
                            paciente_id=editando["id"] if editando else None,
                        )
                        st.session_state.pop("_pac_editando", None)
                        st.session_state.pop("_pac_autopreenchido", None)
                        st.toast("Paciente salvo!")
                        st.rerun()
            with bs2:
                if (editando or pre_auto) and st.button("Limpar / Cancelar", use_container_width=True):
                    st.session_state.pop("_pac_editando", None)
                    st.session_state.pop("_pac_autopreenchido", None)
                    st.rerun()

        # ------------------------------------------------------------------
        # FILTROS DINÂMICOS POR STATUS E ENFERMARIA/SETOR
        # ------------------------------------------------------------------
        todos_pacs_status = pdb.listar_pacientes(status="Internado") + pdb.listar_pacientes(status="Alta")
        setores_existentes = sorted({p.get("enfermaria", "").strip() for p in todos_pacs_status if p.get("enfermaria")})

        flt1, flt2, flt3 = st.columns([1.1, 1.5, 1.8])
        with flt1:
            filtro_status = st.radio("Status:", ["Internado", "Alta"], horizontal=True)
        with flt2:
            filtro_setor = st.selectbox(
                "Filtrar por Enfermaria / Setor:",
                ["Todas"] + setores_existentes,
            )
        with flt3:
            busca_pac = st.text_input(
                "🔎 Buscar leito, nome ou prontuário:",
                placeholder="Ex.: 1235B, Maria, 1655...",
            )

        pacientes = pdb.listar_pacientes(status=filtro_status, enfermaria=filtro_setor)
        if busca_pac.strip():
            termo_b = busca_pac.strip().lower()
            pacientes = [
                p for p in pacientes
                if termo_b in (p.get("leito") or "").lower()
                or termo_b in (p.get("identificacao") or "").lower()
                or termo_b in (p.get("prontuario") or "").lower()
            ]
        if not pacientes:
            st.info("Nenhum paciente cadastrado neste filtro. Use **➕ Adicionar Paciente / Leito** acima.")
        else:
            # --- BARRA DE VISUALIZAÇÃO DOS PACIENTES ---
            cv1, cv2 = st.columns([3.2, 1.2])
            with cv1:
                modo_vis_pac = st.radio(
                    "Modo de visualização:",
                    ["📋 Lista Compacta (Minimizável)", "🗂️ Cards em 2 Colunas", "📊 Mapa de Leitos (Tabela)"],
                    horizontal=True,
                    key="modo_vis_pacientes",
                    label_visibility="collapsed",
                )
            with cv2:
                expandir_todos = st.toggle(
                    "Expandir todos",
                    value=False,
                    key="toggle_expandir_pac",
                    disabled=(modo_vis_pac != "📋 Lista Compacta (Minimizável)"),
                )

            if modo_vis_pac == "📊 Mapa de Leitos (Tabela)":
                linhas_tabela = [
                    {
                        "Leito": p.get("leito", "-"),
                        "Paciente": p.get("identificacao", "-"),
                        "Enfermaria": p.get("enfermaria", "-"),
                        "Admissão": str(p.get("data_admissao") or "-")[:10],
                        "Resumo / Última Evolução": (p.get("ultima_evolucao") or "")[:95] + ("..." if len(p.get("ultima_evolucao") or "") > 95 else ""),
                    }
                    for p in pacientes
                ]
                st.dataframe(linhas_tabela, use_container_width=True, hide_index=True)
                st.caption("💡 Para evoluir, editar ou abrir no Copiloto, mude para **Lista Compacta** ou **Cards** acima.")
            else:
                cols_grade = st.columns(2) if modo_vis_pac == "🗂️ Cards em 2 Colunas" else None
                for idx_p, pac in enumerate(pacientes):
                    pid = pac["id"]
                    rasc_key = f"rascunho_dia_{pid}"
                    if rasc_key not in st.session_state:
                        st.session_state[rasc_key] = ""

                    dih_txt = ""
                    if pac.get("data_admissao"):
                        try:
                            dt_adm = date.fromisoformat(str(pac["data_admissao"])[:10])
                            dih_n = max(0, (date.today() - dt_adm).days)
                            dih_txt = f"{dih_n}º DIH (Adm {dt_adm.strftime('%d/%m')})"
                        except ValueError:
                            pass

                    titulo_pac = f"🛏️ Leito {pac['leito']} – {pac['identificacao']} ({pac.get('enfermaria', 'Sem setor')})" + (f" • {dih_txt}" if dih_txt else "")
                    with (cols_grade[idx_p % 2] if cols_grade else st.container()), (st.expander(titulo_pac, expanded=expandir_todos) if modo_vis_pac == "📋 Lista Compacta (Minimizável)" else st.container(border=True)):
                        # Cabeçalho do Cartão do Paciente (sem 3º nível de colunas)
                        ch_info, cb_e1, cb_e2, cb_e3 = st.columns([4, 0.55, 0.55, 0.55])
                        with ch_info:
                            st.markdown(
                                f"#### 🛏️ Leito {pac['leito']} — {pac['identificacao']}"
                                + (f"  \n`Pront: {pac['prontuario']}`" if pac.get("prontuario") else "")
                                + f" • **{pac.get('enfermaria', 'Sem setor')}**"
                                + (f" • **{dih_txt}**" if dih_txt else "")
                            )
                            if pac.get("pendencias"):
                                st.caption(f"📌 **Pendências:** {pac['pendencias']}")

                        with cb_e1:
                            if st.button("✏️", key=f"ed_{pid}", help="Editar ficha completa", use_container_width=True):
                                st.session_state["_pac_editando"] = pac
                                st.rerun()
                        with cb_e2:
                            novo_st = "Alta" if filtro_status == "Internado" else "Internado"
                            if st.button("🏥" if novo_st == "Alta" else "↩️", key=f"st_{pid}", help=f"Mover para {novo_st}", use_container_width=True):
                                pdb.alterar_status_paciente(pid, novo_st)
                                st.rerun()
                        with cb_e3:
                            if st.button("🗑️", key=f"dl_{pid}", help="Excluir paciente", use_container_width=True):
                                pdb.excluir_paciente(pid)
                                st.rerun()

                        # ----------------------------------------------------------
                        # CAIXA MEIO-TERMO (evita expander dentro de expander)
                        # ----------------------------------------------------------
                        if modo_vis_pac == "📋 Lista Compacta (Minimizável)":
                            abrir_meio = st.checkbox(
                                "📝 Meio-Termo: Evolução em Construção / Atualizações Rápidas do Dia",
                                value=bool(st.session_state[rasc_key].strip()),
                                key=f"chk_meio_{pid}",
                            )
                            ctx_meio = st.container(border=True) if abrir_meio else None
                        else:
                            abrir_meio = True
                            ctx_meio = st.expander(
                                "📝 Meio-Termo: Evolução em Construção / Atualizações Rápidas do Dia",
                                expanded=bool(st.session_state[rasc_key].strip()),
                            )

                        if abrir_meio and ctx_meio is not None:
                            with ctx_meio:
                                st.caption(
                                    "Jogue anotações rápidas ao longo da visita/plantão (ex.: novos controles, exames que saíram, ajustes de droga). "
                                    "A IA incorpora tudo dinamicamente aqui antes de você gerar a evolução final."
                                )
                                nota_rapida = st.text_input(
                                    "Adicionar novidade rápida para a IA mesclar:",
                                    key=f"nota_rapida_{pid}",
                                    placeholder="Ex.: Pico febril 38.4 às 10h, iniciado Ceftriaxona 2g/dia, Hb caiu para 8.9...",
                                )
                                cm1, cm2 = st.columns([2.2, 1])
                                with cm1:
                                    if st.button("⚡ Incorporar novidade ao rascunho com IA", key=f"btn_merge_{pid}", use_container_width=True):
                                        if not nota_rapida.strip():
                                            st.warning("Escreva uma atualização rápida acima primeiro.")
                                        else:
                                            prompt_merge = (
                                                "Você está atualizando um RASCUNHO INTERMEDIÁRIO (meio-termo) de evolução hospitalar durante o dia.\n"
                                                "Incorpore a NOVA ATUALIZAÇÃO ao RASCUNHO ATUAL de forma organizada, objetiva e cronológica, "
                                                "mantendo todas as informações anteriores relevantes e sem inventar dados.\n"
                                                "Se o rascunho atual estiver vazio, organize a nova atualização em tópicos clínicos claros (Controles, Intercorrências, Exames, Condutas).\n"
                                                "Texto puro sem Markdown.\n\n"
                                                f"CONTEXTO BASE DO LEITO:\n{pac.get('ultima_evolucao', '')[:1200]}\n\n"
                                                f"RASCUNHO ATUAL DO DIA:\n{st.session_state[rasc_key]}\n\n"
                                                f"NOVA ATUALIZAÇÃO A INCORPORAR:\n{nota_rapida}"
                                            )
                                            with st.spinner("Atualizando rascunho intermediário..."):
                                                try:
                                                    rasc_atualizado = chamar_ia(api_key, prompt_merge, temperature=0.1)
                                                    st.session_state[rasc_key] = rasc_atualizado
                                                    st.rerun()
                                                except Exception as e:
                                                    st.error(f"Erro: {e}")
                                with cm2:
                                    if st.session_state[rasc_key].strip():
                                        if st.button("🧹 Limpar rascunho", key=f"btn_clr_rasc_{pid}", use_container_width=True):
                                            st.session_state[rasc_key] = ""
                                            st.rerun()

                                st.text_area(
                                    "Rascunho intermediário do dia (editável livremente — vai junto ao clicar em Evoluir Hoje):",
                                    key=rasc_key,
                                    height=115,
                                    placeholder="O resumo dinâmico das novidades de hoje aparece aqui...",
                                )
                        hist_dias_pac = st.session_state.get("linha_tempo_pacs", {}).get(pid, {})
                        if hist_dias_pac:
                            datas_disp = list(hist_dias_pac.keys())
                            st.caption(f"📅 **Evoluções fechadas nesta sessão ({len(datas_disp)}):** {', '.join(datas_disp)}")
                            if len(datas_disp) >= 2:
                                if st.button(f"📈 Analisar Evolução Comparativa ({datas_disp[0]} → {datas_disp[-1]})", key=f"cmp_dias_{pid}", use_container_width=True):
                                    dossie_dias = "\n\n".join(
                                        f"=== DIA {dt_k} ===\n{txt_k}" for dt_k, txt_k in hist_dias_pac.items()
                                    )
                                    st.session_state["paciente_ativo_geral"] = pac
                                    navegar_com_dados("🧠 Copiloto Clínico IA", "_prefill_copiloto", dossie_dias)
                        # ----------------------------------------------------------
                        # BARRA DE FERRAMENTAS DO PACIENTE (TODAS AS ABAS EM 1 CLIQUE)
                        # ----------------------------------------------------------
                        st.caption("⚡ **Ações rápidas com os dados deste paciente:**")
                        contexto_pac = pdb.montar_contexto_completo_paciente(pac, st.session_state[rasc_key])

                        ac1, ac2, ac3, ac4, ac5 = st.columns(5)
                        with ac1:
                            if st.button("🩺 Evoluir Hoje", key=f"go_ev_{pid}", type="primary", use_container_width=True):
                                st.session_state["paciente_ativo_ev"] = pac
                                st.session_state["_prefill_ev_ref"] = pac.get("ultima_evolucao", "")
                                st.session_state["_prefill_ev_hoje"] = st.session_state[rasc_key]
                                st.session_state["_ir_para_modulo"] = "🩺 Evoluções (CM / CC)"
                                st.rerun()
                        with ac2:
                            if st.button("💊 Receituário", key=f"go_rec_{pid}", use_container_width=True):
                                st.session_state["paciente_ativo_geral"] = pac
                                navegar_com_dados("💊 Receituários", "_prefill_rec_meds", contexto_pac)
                        with ac3:
                            if st.button("📋 APAC / Exame", key=f"go_doc_{pid}", use_container_width=True):
                                st.session_state["paciente_ativo_geral"] = pac
                                navegar_com_dados("📋 Documentos Administrativos", "_prefill_doc_bruto", contexto_pac)
                        with ac4:
                            if st.button("🧪 Exames", key=f"go_ex_{pid}", use_container_width=True):
                                st.session_state["paciente_ativo_geral"] = pac
                                navegar_com_dados("🧪 Extrator de Exames", "_prefill_ex_texto", pac.get("exames_recentes", ""))
                        with ac5:
                            if st.button("🧠 Copiloto IA", key=f"go_cop_{pid}", use_container_width=True):
                                st.session_state["paciente_ativo_geral"] = pac
                                navegar_com_dados("🧠 Copiloto Clínico IA", "_prefill_copiloto", contexto_pac)

elif pagina == "🩺 Evoluções (CM / CC)":
    consumir_prefill("_prefill_ev_ref", "inp_ev_referencia")
    consumir_prefill("_prefill_ev_hoje", "inp_ev_novidades")

    cabecalho_modulo(
        "🩺",
        "Evolução Diária de Enfermaria",
        "Mantenha a evolução anterior como referência à esquerda, digite apenas as novidades de hoje à direita e gere o texto final atualizado.",
        badge="Referência + Novidades = Evolução Atualizada",
    )

    pac_ev_atual = st.session_state.get("paciente_ativo_ev")
    if pac_ev_atual:
        with st.container(border=True):
            bp1, bp2 = st.columns([4.5, 1])
            with bp1:
                st.markdown(
                    f"🛏️ **Paciente em acompanhamento:** Leito **{pac_ev_atual.get('leito', '')}** — "
                    f"**{pac_ev_atual.get('identificacao', '')}** ({pac_ev_atual.get('enfermaria', '')}) "
                    "• *Ao gerar, o leito será atualizado automaticamente.*"
                )
            with bp2:
                if st.button("✖ Desvincular", key="btn_desvincular_pac_ev", use_container_width=True):
                    st.session_state.pop("paciente_ativo_ev", None)
                    st.rerun()

    # PASSO 1: CONFIGURAÇÃO RÁPIDA DO CABEÇALHO
    with st.container(border=True):
        st.markdown('<div class="hu-step-title">PASSO 1 • Setor e Data</div>', unsafe_allow_html=True)
        setor_ref = (pac_ev_atual.get("enfermaria") if pac_ev_atual else prefs.get("enfermaria_padrao")) or "Clínica Médica"
        setores_cirurgicos = {"Clínica Cirúrgica", "Ortopedia"}
        eh_cir_padrao = setor_ref in setores_cirurgicos

        col_e1, col_e2, col_e3, col_e4, col_e5 = st.columns([1.8, 1.6, 1.1, 1.2, 0.45])
        with col_e1:
            estrutura_base = st.radio(
                "Tipo de estrutura:",
                ["Clínica (CM / Especialidades)", "Cirúrgica (CC / Pós-Op)"],
                index=1 if eh_cir_padrao else 0,
            )
        with col_e2:
            enfermaria = st.text_input(
                "Enfermaria / Setor:",
                value=setor_ref,
                placeholder="Ex.: Cardiologia, UTI, Clínica Médica...",
            )
        with col_e3:
            data_evolucao = st.date_input("Data:", value=date.today(), format="DD/MM/YYYY")
        with col_e4:
            st.markdown('<div style="height: 1.65rem;"></div>', unsafe_allow_html=True)
            contar_dia_adm = st.checkbox("Admissão = 1º DIH", value=False)
        with col_e5:
            st.markdown('<div style="height: 1.65rem;"></div>', unsafe_allow_html=True)
            modelo_nome, modelo_bytes = seletor_modelo_recolhido(
                "evolucao",
                "Personalizar formato da evolução",
                ["txt", "docx", "pdf"],
            )

        modelo_padrao_ativo = MODELO_PADRAO_CM if estrutura_base.startswith("Clínica") else MODELO_PADRAO_CC
        setor_cabecalho = (enfermaria or "CLINICA MEDICA").strip().upper()

    # PASSO 2: REFERÊNCIA (ESQUERDA) vs NOVIDADES DE HOJE (DIREITA)
    col_ref, col_hoje = st.columns(2, gap="medium")

    with col_ref:
        with st.container(border=True):
            st.markdown(
                '<div class="hu-step-title">📖 REFERÊNCIA • Evolução Anterior / Admissão</div>',
                unsafe_allow_html=True,
            )
            st.caption("Base mantida intacta para a IA preservar histórico, comorbidades, medicações e exames antigos.")
            evolucao_referencia = st.text_area(
                "Evolução anterior / admissão:",
                key="inp_ev_referencia",
                height=340,
                label_visibility="collapsed",
            )
    with col_hoje:
        with st.container(border=True):
            st.markdown(
                '<div class="hu-step-title">✍️ NOVIDADES DE HOJE • Alterações e Condutas</div>',
                unsafe_allow_html=True,
            )
            st.caption("Digite apenas o que mudou hoje (controles 24h, queixas, exame físico, exames novos ou condutas). A IA mescla tudo!")
            novidades_hoje = st.text_area(
                "Novidades de hoje:",
                key="inp_ev_novidades",
                height=210,
                label_visibility="collapsed",
            )
            audio_ev = bloco_entrada_audio("evolucao", "🎙️ Ditar novidades de hoje por áudio")
            legenda_cola_print()
            anexos_extra = st.file_uploader(
                "Colar print (`Ctrl + V`) ou anexar exames/controles de hoje:",
                type=["pdf", "png", "jpg", "jpeg", "webp", "txt", "wav", "mp3", "m4a"],
                accept_multiple_files=True,
                key="up_ev_extra",
            )

    # EXTRATOR RÁPIDO OPCIONAL DE CONTROLES 24H (SEM PRECISAR MUDAR DE ABA)
    with st.expander("📊 Precisa formatar só os Controles de 24h isolados? Clique aqui", expanded=False):
        cc_ctrl1, cc_ctrl2 = st.columns([3, 1.2])
        with cc_ctrl1:
            txt_ctrl_rapido = st.text_area(
                "Cole a tabela de sinais vitais do AGHU:",
                height=90,
                key="inp_ctrl_rapido_inline",
                placeholder="Cole aqui os sinais vitais das últimas 24h...",
            )
        with cc_ctrl2:
            st.markdown('<div style="height: 1.65rem;"></div>', unsafe_allow_html=True)
            if st.button("⚡ Formatar Controles", key="btn_ctrl_inline", use_container_width=True):
                if txt_ctrl_rapido.strip():
                    prompt_c_fast = (
                        "Extraia os valores mínimos e máximos dos sinais vitais das últimas 24h em 1 linha compacta de texto puro:\n"
                        "# CONTROLES\n"
                        "TAX: [min] - [max]°C FC: [min]-[max] BPM FR: [min]-[max] IRPM PS: [min]-[max] MMHG PD: [min]-[max] MMHG SO2: [min]-[max]%\n"
                        "Omita o que não constar nos dados. Sem Markdown.\n\n"
                        f"DADOS:\n{txt_ctrl_rapido}"
                    )
                    with st.spinner("Calculando faixas..."):
                        try:
                            res_c = chamar_ia(api_key, prompt_c_fast, temperature=0.05)
                            st.session_state["out_ctrl_inline"] = res_c
                        except Exception as e:
                            st.error(f"Erro: {e}")
        if st.session_state.get("out_ctrl_inline"):
            st.code(st.session_state["out_ctrl_inline"], language=None)

    gerar_ev = st.button(
        "✨ Gerar Evolução Atualizada de Hoje (Mesclar Referência + Novidades)",
        type="primary",
        use_container_width=True,
    )

    if gerar_ev:
        anexos_audio = extrair_anexo_audio(audio_ev)
        if not evolucao_referencia.strip() and not novidades_hoje.strip() and not anexos_extra and not anexos_audio:
            st.warning("Preencha a Evolução Anterior (à esquerda) ou as Novidades de Hoje (à direita).")
        else:
            texto_combinado_datas = f"{evolucao_referencia}\n{novidades_hoje}"
            info_dias = calcular_dih_e_dpo(texto_combinado_datas, data_evolucao, contar_dia_adm)
            prefs_prompt = construir_preferencias_prompt(incluir_assinatura=True)

            contexto_leito_extra = ""
            if pac_ev_atual:
                contexto_leito_extra = (
                    f"DADOS DO LEITO CADASTRADO: Setor {pac_ev_atual.get('enfermaria', '')} | "
                    f"Leito {pac_ev_atual.get('leito', '')} | Prontuário {pac_ev_atual.get('prontuario', '')} | "
                    f"ID {pac_ev_atual.get('identificacao', '')}\n"
                    f"Prescrição vigente registrada: {pac_ev_atual.get('prescricao_vigente', '')}\n"
                    f"Exames anteriores registrados: {pac_ev_atual.get('exames_recentes', '')}\n\n"
                )

            if modelo_nome and modelo_bytes:
                instrucao_estrutura = "Siga EXATAMENTE a estrutura, cabeçalhos e seções do modelo personalizado enviado."
            elif evolucao_referencia.strip():
                instrucao_estrutura = (
                    "SIGA FIELMENTE O FORMATO E A ORDEM DAS SEÇÕES DA 'EVOLUÇÃO ANTERIOR (REFERÊNCIA)' ABAIXO.\n"
                    "Se a evolução anterior já estiver organizada em seções (como PRONT, # ENFERMARIA, # ID, # DIAGNOSTICOS, # HDA, # EVOLUCAO, # CONTROLES 24H, # EXAME FISICO, # EXAMES COMPLEMENTARES, # PENDENCIAS, # CONDUTA), "
                    "mantenha exatamente esse mesmo esqueleto e estilo.\n"
                    f"Caso a referência seja apenas um texto solto ou admissão sem estrutura, use este modelo como base:\n{modelo_padrao_ativo}"
                )
            else:
                instrucao_estrutura = (
                    f"Siga EXATAMENTE a estrutura, símbolos (#, >>>), ordem das seções e formatação do modelo abaixo:\n\n"
                    f"{modelo_padrao_ativo}"
                )

            prompt = (
                f"Você é um médico assistente do HU-UFMA redigindo a evolução diária completa e organizada do setor '{setor_cabecalho}' pronta para colar no prontuário eletrônico AGHU.\n\n"
                "OBJETIVO PRINCIPAL:\n"
                "1. MANTENHA A '# HDA:' INTACTA: A seção '# HDA:' deve preservar exclusivamente a história clínica de admissão e o motivo que trouxe o paciente à internação (exatamente como consta na EVOLUÇÃO ANTERIOR / REFERÊNCIA). NUNCA misture novidades de hoje, sintomas novos de hoje ou contagem atual de DIH/DPO dentro da '# HDA:'.\n"
                "2. COLOQUE AS NOVIDADES DE HOJE EM '# EVOLUCAO:': Tudo o que aconteceu nas últimas 24h (novas queixas, intercorrências, exame físico novo, resposta a medicações) deve ir para '# EVOLUCAO:', '# CONTROLES 24H:', '# EXAME FISICO:' e '# CONDUTA SOB ORIENTACAO DE STAFFS:'.\n"
                "3. Entregue uma evolução médica completa contendo TODOS os elementos indispensáveis de uma boa evolução de enfermaria:\n"
                "   - Cabeçalho atualizado com data de hoje e cálculo exato de dias de internação (Nº DIH) / pós-operatório (Nº DPO).\n"
                "   - Seção '# HDA:' preservada da referência (contando apenas a história da admissão/doença atual até a internação).\n"
                "   - Seção '# EVOLUCAO:' obrigatoriamente iniciada no padrão clássico de visita à beira-leito, ajustando o gênero conforme o paciente (ex.: 'Paciente avaliado(a) em leito, acompanhado(a) [ou desacompanhado(a), conforme referência/hoje]. Em bom/regular/grave estado geral, consciente, orientado(a), afebril, acianótico(a), anictérico(a), hidratado(a)...'), seguida pelo relato das últimas 24h, intercorrências detalhadas de hoje, padrão de sono, aceitação da dieta, DIURESE e EVACUAÇÕES/ELIMINAÇÕES (preservando o padrão fisiológico da referência caso não tenha sido relatada alteração hoje, sem inventar valores numéricos não informados).\n"
                "   - Seção '# CONTROLES 24H:' organizada com PA, FC, FR, TAX, SPO2, HGT (se houver), DIURESE, EVACUACOES e BALANCO HIDRICO.\n"
                "   - Seção '# EXAME FISICO:' completa por sistemas (GERAL, AR, ACV, ABD, EXT, NEURO), atualizando apenas o que mudou hoje e mantendo os achados prévios estáveis.\n"
                "   - Seção '# EXAMES COMPLEMENTARES:' ordenada cronologicamente do mais antigo para o mais recente.\n"
                "   - Seção '# PENDENCIAS:' e '# CONDUTA SOB ORIENTACAO DE STAFFS:' atualizadas de acordo com as intercorrências e decisões de hoje.\n\n"
                f"{instrucao_estrutura}\n\n"
                f"CÁLCULO DE DIAS DE INTERNAÇÃO:\n{info_dias}\n\n"
                f"{contexto_leito_extra}"
                "Regras obrigatórias:\n"
                f"{REGRA_NOME_OBRIGATORIA}\n"
                f"- CABEÇALHO DO SETOR: Na linha do setor, escreva '# ENFERMARIA {setor_cabecalho} - DD/MM/AAAA # Nº DIH'.\n"
                "- NUNCA coloque códigos CID-10 (como I10, E03.9, etc.). Use apenas os nomes clínicos dos diagnósticos.\n"
                "- Mantenha os marcadores '#' e '>>>' em texto puro (PROIBIDO usar negrito **, tabelas Markdown ou linhas '--- FIM ---').\n"
                "- NUNCA escreva '[COMPLETAR]' ou textos entre colchetes para campos ausentes: deixe apenas espaço em branco limpo após os dois pontos.\n"
                "- Omita subseções de exames que estejam completamente vazias.\n"
                f"{prefs_prompt}\n\n"
                f"=== 1. EVOLUÇÃO ANTERIOR / ADMISSÃO (REFERÊNCIA) ===\n{evolucao_referencia}\n\n"
                f"=== 2. NOVIDADES / ALTERAÇÕES DE HOJE ===\n{novidades_hoje}"
            )
            arquivos = (
                ([(modelo_nome, modelo_bytes)] if modelo_nome and modelo_bytes else [])
                + [(f.name, f.getvalue()) for f in anexos_extra or []]
                + anexos_audio
            )
            with st.spinner("Mesclando referência com as novidades de hoje..."):
                try:
                    out_txt = chamar_ia(api_key, prompt, arquivos, temperature=0.1)
                    st.session_state["out_evolucao"] = out_txt
                    registrar_historico("Evoluções", f"Evolução • {setor_cabecalho}", out_txt)
                    if pac_ev_atual:
                        pdb.atualizar_evolucao_paciente(pac_ev_atual["id"], out_txt)
                        st.session_state["paciente_ativo_ev"]["ultima_evolucao"] = out_txt
                        st.toast(f"☁️ Leito {pac_ev_atual['leito']} atualizado com a evolução de hoje!")
                except Exception as e:
                    st.error(f"Erro: {e}")
    renderizar_saida_editavel(
            "out_evolucao",
            f"Evolução - {setor_cabecalho}",
            "evolucao_huufma",
            api_key=api_key,
            habilitar_atalhos_clinicos=True,
        )
    
elif pagina == "🧪 Extrator de Exames":
    consumir_prefill("_prefill_ex_texto", "inp_texto_exames")
    cabecalho_modulo(
        "🧪",
        "Extrator Inteligente de Exames",
        "Extraia exames laboratoriais, ECOTT e laudos de imagem de PDFs, prints (`Ctrl + V`) ou texto bruto no formato compacto separado por barras (/).",
        badge="Lab • ECOTT • Imagem",
    )
    pac_ex_atual = st.session_state.get("paciente_ativo_geral")
    anexar_exames_antigos = True
    if pac_ex_atual:
        with st.container(border=True):
            be1, be2, be3 = st.columns([3.2, 1.5, 1])
            with be1:
                st.markdown(
                    f"🛏️ **Paciente vinculado:** Leito **{pac_ex_atual.get('leito', '')}** — "
                    f"**{pac_ex_atual.get('identificacao', '')}**"
                )
            with be2:
                anexar_exames_antigos = st.checkbox(
                    "Anexar aos anteriores",
                    value=True,
                    key="chk_anexar_exames_pac",
                    help="Desmarque se quiser substituir os exames antigos pelos novos.",
                )
            with be3:
                if st.button("✖ Desvincular", key="btn_desvincular_pac_ex", use_container_width=True):
                    st.session_state.pop("paciente_ativo_geral", None)
                    st.rerun()
    with st.container(border=True):
        c_ex1, c_ex2 = st.columns([4.5, 0.5])
        with c_ex1:
            destacar_alterados = st.checkbox(
                "🚨 Gerar radar de alterações críticas abaixo",
                value=False,
                help="Mantém o bloco de exames 100% limpo para o AGHU e mostra alertas clínicos em um painel separado.",
            )
        with c_ex2:
            modelo_nome, modelo_bytes = seletor_modelo_recolhido(
                "exames",
                "Personalizar formato dos exames",
                ["txt", "docx", "pdf"],
            )

        legenda_cola_print()
        arquivos_exames = st.file_uploader(
            "Cole (`Ctrl + V`) ou envie PDFs, fotos e prints de laudos:",
            type=["pdf", "png", "jpg", "jpeg", "webp"],
            accept_multiple_files=True,
            key="up_exames_laudos",
        )
        texto_exames = st.text_area(
            "Ou cole o texto bruto dos exames:",
            key="inp_texto_exames",
            height=180,
            placeholder="Cole aqui resultados copiados do sistema ou laudos em texto...",
        )
        gerar_ex = st.button("✨ Extrair e Resumir Exames", type="primary", use_container_width=True)

    if gerar_ex:
        if not texto_exames.strip() and not arquivos_exames:
            st.warning("Cole um print (`Ctrl + V`), envie um arquivo de exame ou cole o texto bruto.")
        else:
            prompt = (
                "Você é um assistente médico do HU-UFMA extraindo resultados de exames para evolução no AGHU.\n"
                "Extraia TODOS os resultados presentes nos arquivos/texto, ordenados do mais antigo para o mais recente, "
                "seguindo RIGOROSAMENTE o formato e as abreviações dos exemplos abaixo (1 linha por data/exame, separado por ' / ', sem Markdown):\n\n"
                "EXEMPLOS OBRIGATÓRIOS DE SAÍDA:\n"
                "- ECOTT (27/11/26): FE 56% / Septo 8 / PP 6 / VE 50 / AE 38 (vol 22) / Ao 28 / PSAP 29 / TAPSE 18 / Função sistólica biventricular preservada, apesar de acinesia no terço médio da parede ínferolateral e hipocontratilidade no terço médiobasal da parede ínferosseptal; disfunção diastólica do VE discreta; insuficiência mitral discreta; refluxo tricúspide mínimo.\n"
                "- Lab (28/11/26) Hb 13,4 / Ht 38,4 / VCM 85 / HCM 30 / CHCM 35 / RDW 14,10 / Plaq 439.000 / Leuco 4.630 / TAP 76,9 / INR 1,18 / TTPA 27,0 (R 1,13) / TT 13,4 / Cr 1,00 / Ur 35 / Na 137 / K 3,7 / TGO 24 / TGP 37 / GGT 142 / FA 77 / BT 0,27 / BD 0,12 / BI 0,15 / Alb 3,0 / Glic jejum 135 / HbA1c 6,22 / CT 155 / HDL 40 / LDL 60,2 / VLDL 54,8 / TG 274 / AFP 1,5\n"
                "- TC DE TORAX (25/11/26): DERRAME PLEURAL LEVE BILATERAL, PREDOMINANDO A ESQUERDA, ASSOCIADO A ATELECTASIA PASSIVA COM BRONCOGRAMA AEREO, NAO SENDO POSSIVEL EXCLUIR PROCESSO INFECCIOSO INICIAL. LEVE PNEUMOMEDIASTINO.\n\n"
                "Regras obrigatórias:\n"
                "- Use data no formato curto (DD/MM/AA).\n"
                "- Para exames laboratoriais: inicie com '- Lab (DD/MM/AA) ' (sem dois pontos após a data) e liste todos os analitos encontrados separados por ' / ' usando as siglas padrão (Hb, Ht, VCM, HCM, CHCM, RDW, Plaq, Leuco, TAP, INR, TTPA (R ...), TT, Cr, Ur, TFG, Na, K, Mg, Cai, P, TGO, TGP, GGT, FA, BT, BD, BI, Alb, Glic jejum, HbA1c, CT, HDL, LDL, VLDL, TG, PCR, VHS, Troponina, BNP/NT-proBNP, TSH, T4L, EAS, etc.). Não omita nenhum resultado presente.\n"
                "- Para ECOTT: inicie com '- ECOTT (DD/MM/AA): ', coloque as medidas (FE, Septo, PP, VE, AE (vol ...), Ao, PSAP, TAPSE) seguidas da conclusão resumida objetiva.\n"
                "- Para exames de imagem e outros exames especializados (TC, RX, USG, RM, ECG, EDA, CATE, culturas): inicie com '- NOME DO EXAME EM CAIXA ALTA (DD/MM/AA): ' seguido da conclusão/achados principais em CAIXA ALTA.\n"
                "- Entregue APENAS as linhas formatadas em texto puro (sem cabeçalhos extras, sem negrito **, sem bullet extra vazio no final).\n\n"
                f"DADOS / LAUDOS ENVIADOS:\n{texto_exames}"
            )
            arquivos = ([(modelo_nome, modelo_bytes)] if modelo_nome and modelo_bytes else []) + [(f.name, f.getvalue()) for f in arquivos_exames or []]
            with st.spinner("Extraindo e resumindo exames..."):
                try:
                    out_ex = chamar_ia(api_key, prompt, arquivos, temperature=0.1)
                    st.session_state["out_exames"] = out_ex
                    registrar_historico("Extrator de Exames", "Exames Complementares", out_ex)
                    pac_geral = st.session_state.get("paciente_ativo_geral")
                    if pac_geral:
                        ex_antigos = (pac_geral.get("exames_recentes") or "").strip()
                        if anexar_exames_antigos and ex_antigos:
                            ex_final = f"{ex_antigos}\n{out_ex}"
                        else:
                            ex_final = out_ex
                        pdb.atualizar_campos_paciente(pac_geral["id"], {"exames_recentes": ex_final})
                        st.session_state["paciente_ativo_geral"]["exames_recentes"] = ex_final
                        st.toast(f"Exames salvos automaticamente no Leito {pac_geral.get('leito', '')}!")
                    if destacar_alterados:
                        prompt_alert = (
                            "Analise os resultados de exames abaixo e liste de forma muito objetiva (em tópicos curtos): "
                            "1) Alterações críticas ou de atenção imediata; 2) Tendências evolutivas (melhora/piora se houver mais de uma data). "
                            "Seja conciso (máximo 8 linhas).\n\n"
                            f"EXAMES:\n{out_ex}"
                        )
                        st.session_state["alerta_exames"] = chamar_ia(api_key, prompt_alert, temperature=0.1)
                    else:
                        st.session_state.pop("alerta_exames", None)
                except Exception as e:
                    st.error(f"Erro: {e}")

    if st.session_state.get("alerta_exames"):
        st.warning(f"**🚨 Radar de Alterações (uso interno — não entra na cópia do AGHU):**\n\n{st.session_state['alerta_exames']}")

    renderizar_saida_editavel("out_exames", "Exames Complementares", "exames_evolucao", api_key=api_key)


# ---------------------------------------------------------------------------
# MÓDULO 3: DOCUMENTOS ADMINISTRATIVOS
# ---------------------------------------------------------------------------
elif pagina == "📋 Documentos Administrativos":
    consumir_prefill("_prefill_doc_bruto", "inp_doc_bruto")

    cabecalho_modulo(
        "📋",
        "Documentos Administrativos",
        "Preencha automaticamente formulários oficiais do HU-UFMA (Exames de Imagem e APAC) ou gere Atestados e Relatórios Médicos.",
        badge="FOR.GAS.059 • FOR.GAS.243 • INSS",
    )

    with st.container(border=True):
        col_t1, col_t2 = st.columns([3.2, 1])
        with col_t1:
            tipo_doc = st.radio(
                "Tipo de documento:",
                [
                    "Requisição de Exames de Imagem (FOR.GAS.059)",
                    "APAC (FOR.GAS.243)",
                    "Atestado Médico / Declaração de Internação",
                    "Relatório Médico (INSS / Perícia)",
                ],
                horizontal=True,
            )
        with col_t2:
            data_doc = st.date_input("Data:", value=date.today(), format="DD/MM/YYYY").strftime("%d/%m/%Y")

        eh_texto_corrido = tipo_doc in (
            "Relatório Médico (INSS / Perícia)",
            "Atestado Médico / Declaração de Internação",
        )
        modelo_nome, modelo_bytes = buscar_modelo_automatico(tipo_doc, ["pdf", "docx"])
        if not eh_texto_corrido:
            if modelo_nome:
                st.caption(f"📄 Formulário oficial vinculado: **{modelo_nome}**")
            else:
                st.caption("⚠️ Nenhum formulário correspondente encontrado na pasta `modelos/`.")
        else:
            st.caption("📝 Saída em texto corrido com visualização e impressão direta na aba **👁️ Visualizar & Imprimir**.")

    with st.container(border=True):
        dados_brutos = st.text_area(
            "Cole os dados do paciente, resumo clínico e o exame/procedimento solicitado:",
            key="inp_doc_bruto",
            height=220,
            placeholder="Ex.: PRONT: 1655493 - L: 1235B - NOME: MARIA SILVA - CNS: 700... DN: 02/06/1978. Solicitação nº 239182364: TC de crânio sem contraste...",
        )
        audio_doc = bloco_entrada_audio("doc_adm")
        legenda_cola_print()
        anexos_doc = st.file_uploader(
            "Cole (`Ctrl + V`) ou anexe print do paciente, solicitação do AGHU ou exames de apoio:",
            type=["pdf", "png", "jpg", "jpeg", "webp", "txt", "wav", "mp3", "m4a"],
            accept_multiple_files=True,
            key="up_doc_adm",
        )
        gerar_doc = st.button("✨ Extrair Dados e Preencher Documento", type="primary", use_container_width=True)

    if gerar_doc:
        anexos_audio = extrair_anexo_audio(audio_doc)
        if not dados_brutos.strip() and not anexos_doc and not anexos_audio:
            st.warning("Cole os dados, cole um print (`Ctrl + V`), grave um áudio ou anexe um arquivo.")
        else:
            regra_form = ESPECIFICACOES_HUUFMA.get(
                tipo_doc,
                "Identifique e preencha todos os campos do documento.",
            )
            prof_padrao = ""
            if prefs.get("nome_profissional"):
                crm_txt = f" - {prefs['crm_matricula']}" if prefs.get("crm_matricula") else ""
                prof_padrao = f"- Se o nome do profissional solicitante/médico não estiver nos dados enviados, use: {prefs['nome_profissional']}{crm_txt}.\n"

            cidade_padrao = prefs.get("cidade_uf", "SÃO LUÍS/MA").replace("/", " - ")
            if eh_texto_corrido:
                prompt = (
                    f"Você é um assistente médico do HU-UFMA redigindo: {tipo_doc}.\n"
                    f"{regra_form}\n\n"
                    "Regras obrigatórias:\n"
                    f"{REGRA_NOME_OBRIGATORIA}\n"
                    f"{prof_padrao}"
                    "- Extraia automaticamente nome (apenas se real e explícito), data de nascimento, CPF, datas de acompanhamento/internação e resumo clínico diretamente dos dados enviados.\n"
                    f"- Use a cidade '{cidade_padrao}' e a data {data_doc} na linha de data caso o texto não informe outra.\n"
                    "- Use APENAS texto puro limpo (SEM Markdown, sem asteriscos **, hashtags # ou colchetes [COMPLETAR]), pronto para copiar e colar no Word ou prontuário.\n\n"
                    f"DADOS ENVIADOS PELO USUÁRIO:\n{dados_brutos}"
                )
            else:
                prompt = (
                    f"Você é um assistente médico do HU-UFMA preenchendo: {tipo_doc}.\n"
                    f"{regra_form}\n\n"
                    "Regras obrigatórias:\n"
                    f"{REGRA_NOME_OBRIGATORIA}\n"
                    f"{prof_padrao}"
                    "- Extraia automaticamente todos os dados de identificação, número da solicitação (se houver) e dados clínicos diretamente do bloco enviado.\n"
                    "- Quando alguma informação NÃO estiver presente nos dados enviados, deixe o campo totalmente EM BRANCO (vazio após os dois pontos). NUNCA escreva '[COMPLETAR]', 'NÃO INFORMADO' ou 'XXX'.\n"
                    f"- Use a data de emissão {data_doc} caso o texto não informe outra data.\n"
                    "- Use apenas texto puro limpo no formato 'CAMPO: valor' (SEM Markdown, sem asteriscos ou hashtags).\n\n"
                    f"DADOS ENVIADOS PELO USUÁRIO:\n{dados_brutos}"
                )
            anexos = (
                ([(modelo_nome, modelo_bytes)] if (modelo_nome and modelo_bytes and not eh_texto_corrido) else [])
                + [(f.name, f.getvalue()) for f in anexos_doc or []]
                + anexos_audio
            )
            with st.spinner("Extraindo dados e gerando documento..."):
                try:
                    texto = chamar_ia(api_key, prompt, anexos, temperature=0.1)
                    st.session_state["out_doc_adm"] = texto
                    st.session_state["arq_doc_adm"] = None

                    kv_doc = _parse_campos_chave_valor(texto)
                    nome_pac_doc = _sanitizar_nome_paciente(kv_doc.get("NOME DO PACIENTE") or kv_doc.get("NOME") or "")
                    slug_pac = re.sub(r"[^A-Z0-9]+", "_", nome_pac_doc.upper()).strip("_")

                    if tipo_doc == "APAC (FOR.GAS.243)":
                        base_nome_saida = f"APAC_{slug_pac}" if slug_pac else "APAC_PREENCHIDA"
                        titulo_saida_doc = f"APAC - {nome_pac_doc.upper()}" if nome_pac_doc else tipo_doc
                    else:
                        base_nome_saida = f"PREENCHIDO_{Path(modelo_nome).stem}" if modelo_nome else "documento_administrativo"
                        titulo_saida_doc = tipo_doc

                    st.session_state["base_nome_doc_adm"] = base_nome_saida
                    st.session_state["titulo_doc_adm"] = titulo_saida_doc
                    registrar_historico("Documentos", titulo_saida_doc, texto)

                    if not eh_texto_corrido and modelo_nome and modelo_bytes:
                        dados_id_vazio = {"DATA": data_doc}
                        ext_mod = Path(modelo_nome).suffix.lower()
                        nome_final_arq = f"{base_nome_saida}{ext_mod}"
                        if ext_mod == ".docx":
                            st.session_state["arq_doc_adm"] = preencher_docx_modelo(
                                modelo_bytes, texto, dados_id_vazio, api_key, cidade_uf=prefs["cidade_uf"]
                            )
                            st.session_state["arq_doc_adm_nome"] = nome_final_arq
                        elif ext_mod == ".pdf":
                            pdf_full, _ = preencher_pdf_original(
                                modelo_nome, modelo_bytes, texto, dados_id_vazio, api_key, cidade_uf=prefs["cidade_uf"]
                            )
                            st.session_state["arq_doc_adm"] = pdf_full
                            st.session_state["arq_doc_adm_nome"] = nome_final_arq
                except Exception as e:
                    st.error(f"Erro: {e}")

    if st.session_state.get("arq_doc_adm"):
        nome_arq = st.session_state["arq_doc_adm_nome"]
        st.success(f"Arquivo oficial preenchido pronto: **{nome_arq}**")
        renderizar_visualizador_arquivo(st.session_state["arq_doc_adm"], nome_arq, "prev_doc_adm")
        st.download_button(
            f"⬇️ Baixar Arquivo Oficial Preenchido ({nome_arq})",
            data=st.session_state["arq_doc_adm"],
            file_name=nome_arq,
            mime="application/pdf" if nome_arq.lower().endswith(".pdf") else "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
            type="primary",
            use_container_width=True,
        )

    renderizar_saida_editavel(
        "out_doc_adm",
        st.session_state.get("titulo_doc_adm", tipo_doc),
        st.session_state.get("base_nome_doc_adm", "documento_administrativo"),
        api_key=api_key,
    )


# ---------------------------------------------------------------------------
# MÓDULO 4: RECEITUÁRIOS
# ---------------------------------------------------------------------------
elif pagina == "💊 Receituários":
    consumir_prefill("_prefill_rec_meds", "inp_rec_meds")

    cabecalho_modulo(
        "💊",
        "Gerador Inteligente de Receituários",
        "Emita receituários simples (.docx editável) ou controle especial (PDF multipágina automático), com kits rápidos, print (`Ctrl + V`) e visualização.",
        badge="FOR.GAS.055 • FOR.GAS.795",
    )

    with st.container(border=True):
        col_r1, col_r2 = st.columns([2.2, 1.4])
        with col_r1:
            tipo_rec = st.radio(
                "Tipo de receituário:",
                ["Receituário Simples (FOR.GAS.055)", "Receituário Controle Especial (FOR.GAS.795)"],
                horizontal=True,
            )
        with col_r2:
            st.markdown('<div style="height: 1.5rem;"></div>', unsafe_allow_html=True)
            checar_interacoes = st.checkbox(
                "🛡️ Auditar interações medicamentosas",
                value=True,
                help="Exibe alertas clínicos em painel separado sem alterar o documento impresso.",
            )

        modelo_nome, modelo_bytes = buscar_modelo_automatico(tipo_rec, ["docx", "pdf"])
        if modelo_nome:
            st.caption(f"📄 Modelo oficial vinculado: **{modelo_nome}**")
        else:
            st.caption("⚠️ Nenhum modelo correspondente encontrado na pasta `modelos/`.")

        c1, c2, c3 = st.columns([2.2, 1, 1])
        with c1:
            nome_pac = st.text_input("Nome do paciente (opcional):", key="rec_nome", placeholder="Ex.: Maria da Silva")
        with c2:
            dn_pac = st.text_input("Data de Nascimento:", placeholder="DD/MM/AAAA", key="rec_dn")
        with c3:
            data_rec = st.date_input("Data:", value=date.today(), format="DD/MM/YYYY", key="rec_data").strftime("%d/%m/%Y")

        if "795" in tipo_rec:
            presc_default = ""
            if prefs.get("nome_profissional"):
                presc_default = f"{prefs['nome_profissional']} - {prefs.get('crm_matricula', '')}".strip(" -")
            ce1, ce2 = st.columns(2)
            with ce1:
                endereco_pac = st.text_input("Endereço do paciente:", placeholder="Rua, nº, bairro, cidade")
            with ce2:
                prescritor = st.text_input("Nome completo e CRM do prescritor:", value=presc_default, placeholder="Dr(a). Nome - CRM/MA 0000")
        else:
            endereco_pac = ""
            prescritor = ""

    kits = prefs.get("kits_receita", {})
    if kits:
        with st.expander("⚡ Kits rápidos de prescrição (1 clique — personalize em ⚙️ Personalização)", expanded=False):
            cols_k = st.columns(min(len(kits), 4))
            for idx_k, (nome_kit, texto_kit) in enumerate(kits.items()):
                with cols_k[idx_k % 4]:
                    if st.button(f"+ {nome_kit}", key=f"kit_btn_{idx_k}", use_container_width=True):
                        atual = st.session_state.get("inp_rec_meds", "").strip()
                        novo = f"{atual}\n{texto_kit}".strip() if atual else texto_kit
                        st.session_state["_prefill_rec_meds"] = novo
                        st.rerun()

    with st.container(border=True):
        rascunho_meds = st.text_area(
            "Medicamentos (digite livremente, use um kit rápido ou cole da evolução/conduta):",
            key="inp_rec_meds",
            height=180,
            placeholder="Ex.: Diosmin 1000mg 1 cp/dia; Ureia 10% creme passar 1 a 2x/dia",
        )
        audio_rec = bloco_entrada_audio("receita")
        legenda_cola_print()
        anexos_rec = st.file_uploader(
            "Ou cole (`Ctrl + V`) / envie print da prescrição do AGHU ou receita anterior:",
            type=["pdf", "png", "jpg", "jpeg", "webp", "txt", "wav", "mp3", "m4a"],
            accept_multiple_files=True,
            key="up_rec",
        )
        gerar_rec = st.button("✨ Gerar Receituário", type="primary", use_container_width=True)

    if gerar_rec:
        anexos_audio = extrair_anexo_audio(audio_rec)
        if not rascunho_meds.strip() and not anexos_rec and not anexos_audio:
            st.warning("Informe pelo menos um medicamento, cole um print (`Ctrl + V`) ou dite por áudio.")
        else:
            nome_limpo_input = _sanitizar_nome_paciente(nome_pac).upper()
            dados_id = {
                "NOME": nome_limpo_input,
                "PACIENTE": nome_limpo_input,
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
                f"{REGRA_NOME_OBRIGATORIA}\n"
                "- Se o usuário colou uma evolução inteira, print de prescrição ou áudio ditado, extraia APENAS os medicamentos prescritos/mantidos para o paciente.\n"
                "- Se algum dado do paciente (como nome real explícito, data de nascimento ou endereço) vier dentro do texto ou print, extraia-o automaticamente.\n"
                "- Deixe em branco os campos cadastrais que não foram informados.\n"
                "- NUNCA escreva '[CONFIRMAR]', '[A CONFIRMAR]' ou qualquer texto entre colchetes: sempre defina a quantidade comercial padrão adequada para cada medicação quando não informada.\n"
                "- NÃO inclua explicações clínicas ou observações fora do formato pedido.\n"
                "- Texto puro sem Markdown (sem ** ou #).\n\n"
                f"DADOS CADASTRAIS:\n{json.dumps(dados_id, ensure_ascii=False)}\n\n"
                f"MEDICAMENTOS / PRESCRIÇÃO:\n{rascunho_meds}"
            )
            anexos = (
                ([(modelo_nome, modelo_bytes)] if (modelo_nome and modelo_bytes) else [])
                + [(f.name, f.getvalue()) for f in anexos_rec or []]
                + anexos_audio
            )
            with st.spinner("Formatando e preenchendo receituário..."):
                try:
                    texto = chamar_ia(api_key, prompt, anexos, temperature=0.1)
                    st.session_state["out_receita"] = texto
                    st.session_state["arq_receita"] = None
                    st.session_state["arq_receita_paginas"] = []
                    registrar_historico("Receituários", tipo_rec, texto)
                    if modelo_nome and modelo_bytes and modelo_nome.lower().endswith(".docx"):
                        docx_out = preencher_docx_modelo(
                            modelo_bytes, texto, dados_id, api_key, cidade_uf=prefs["cidade_uf"]
                        )
                        st.session_state["arq_receita"] = docx_out
                        st.session_state["arq_receita_nome"] = f"PREENCHIDO_{modelo_nome}"
                    elif modelo_nome and modelo_bytes and modelo_nome.lower().endswith(".pdf"):
                        pdf_full, pdf_pags = preencher_pdf_original(
                            modelo_nome, modelo_bytes, texto, dados_id, api_key, cidade_uf=prefs["cidade_uf"]
                        )
                        st.session_state["arq_receita"] = pdf_full
                        st.session_state["arq_receita_paginas"] = pdf_pags
                        st.session_state["arq_receita_nome"] = f"PREENCHIDO_{modelo_nome}"

                    if checar_interacoes:
                        prompt_seg = (
                            "Faça uma checagem rápida de segurança farmacológica para a prescrição abaixo (para uso exclusivo do prescritor):\n"
                            "- Aponte apenas interações medicamentosas clinicamente relevantes, duplicidade de classe, risco de sangramento/QT ou alertas de dose.\n"
                            "- Se não houver interações relevantes, responda em 1 linha: 'Nenhuma interação maior ou duplicidade identificada.'\n"
                            "- Seja direto (máximo 5 tópicos curtos).\n\n"
                            f"PRESCRIÇÃO:\n{texto}"
                        )
                        st.session_state["alerta_receita"] = chamar_ia(api_key, prompt_seg, temperature=0.1)
                    else:
                        st.session_state.pop("alerta_receita", None)
                except Exception as e:
                    st.error(f"Erro: {e}")

    if st.session_state.get("alerta_receita"):
        msg_seg = st.session_state["alerta_receita"]
        if "nenhuma interação" in msg_seg.lower():
            st.info(f"🛡️ **Checagem farmacológica:** {msg_seg}")
        else:
            st.warning(f"🛡️ **Alertas farmacológicos (não impressos na receita):**\n\n{msg_seg}")

    if st.session_state.get("arq_receita"):
        nome_arq = st.session_state["arq_receita_nome"]
        pags = st.session_state.get("arq_receita_paginas", [])
        if len(pags) > 1:
            st.success(f"Prescrição dividida automaticamente em **{len(pags)} receituários** (numeração reiniciada em 1 em cada folha).")
        else:
            st.success(f"Receituário oficial preenchido: **{nome_arq}**")

        renderizar_visualizador_arquivo(st.session_state["arq_receita"], nome_arq, "prev_receita")

        if len(pags) > 1:
            st.download_button(
                f"⬇️ Baixar PDF Completo ({len(pags)} Receituários em 1 arquivo)",
                data=st.session_state["arq_receita"],
                file_name=nome_arq,
                mime="application/pdf",
                type="primary",
                use_container_width=True,
            )
            cols_pag = st.columns(min(len(pags), 4))
            for i, p_bytes in enumerate(pags):
                with cols_pag[i % 4]:
                    st.download_button(
                        f"📄 Receituário {i + 1}",
                        data=p_bytes,
                        file_name=f"RECEITUARIO_{i + 1}_{modelo_nome or 'modelo.pdf'}",
                        mime="application/pdf",
                        key=f"dl_rec_pag_{i}",
                        use_container_width=True,
                    )
        else:
            st.download_button(
                f"⬇️ Baixar Receituário Preenchido ({nome_arq})",
                data=st.session_state["arq_receita"],
                file_name=nome_arq,
                mime="application/pdf" if nome_arq.lower().endswith(".pdf") else "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
                type="primary",
                use_container_width=True,
            )

    renderizar_saida_editavel("out_receita", tipo_rec, "receituario_huufma", api_key=api_key)


# ---------------------------------------------------------------------------
# MÓDULO 5: CONSULTAS AMBULATORIAIS
# ---------------------------------------------------------------------------
elif pagina == "🗓️ Consultas Ambulatoriais":
    cabecalho_modulo(
        "🗓️",
        "Evolução de Consulta Ambulatorial (AGHU)",
        "Reorganize anotações soltas, prints (`Ctrl + V`) ou áudio ditado (mesmo fora de ordem) no padrão de consulta clínica ou cirúrgica.",
        badge="Reorganização Automática",
    )

    with st.container(border=True):
        col_c1, col_c2, col_c3 = st.columns([2.1, 1.8, 1])
        with col_c1:
            carater_consulta = st.radio(
                "Caráter da consulta:",
                ["Automático (detectar pelo caso)", "Clínica", "Cirúrgica"],
                horizontal=True,
            )
        with col_c2:
            especialidade = st.text_input(
                "Ambulatório / Especialidade (opcional):",
                value=prefs.get("especialidade_padrao", ""),
                placeholder="Ex.: Cardiologia, Cirurgia Vascular...",
            )
        with col_c3:
            data_consulta = st.date_input("Data:", value=date.today(), format="DD/MM/YYYY", key="cons_data").strftime("%d/%m/%Y")

        with st.expander("👁️ Visualizar modelos padrão de consulta (Clínica e Cirúrgica)", expanded=False):
            tab_cm, tab_cc = st.tabs(["Modelo Consulta Clínica", "Modelo Consulta Cirúrgica"])
            with tab_cm:
                st.code(MODELO_CONSULTA_CM, language=None)
            with tab_cc:
                st.code(MODELO_CONSULTA_CC, language=None)

    with st.container(border=True):
        anotacoes = st.text_area(
            "Anotações da consulta (mesmo fora de ordem):",
            height=220,
            placeholder="Cole aqui queixas, HDA, exame físico, exames e condutas — o sistema coloca cada dado na seção correta...",
        )
        audio_cons = bloco_entrada_audio("consulta")
        legenda_cola_print()
        anexos_cons = st.file_uploader(
            "Cole (`Ctrl + V`) ou anexe exames, prints ou evolução anterior:",
            type=["pdf", "png", "jpg", "jpeg", "webp", "txt", "wav", "mp3", "m4a"],
            accept_multiple_files=True,
            key="up_cons",
        )
        gerar_cons = st.button("✨ Estruturar Consulta para o AGHU", type="primary", use_container_width=True)

    if gerar_cons:
        anexos_audio = extrair_anexo_audio(audio_cons)
        if not anotacoes.strip() and not anexos_cons and not anexos_audio:
            st.warning("Cole as anotações da consulta, cole um print (`Ctrl + V`), grave um áudio ou anexe um arquivo.")
        else:
            prefs_prompt = construir_preferencias_prompt(incluir_assinatura=True)
            precep_txt = (
                f"- Se a equipe/preceptoria não estiver explícita no texto, preencha 'EQUIPE / PRECEPTORIA: {prefs['preceptoria_padrao']}'.\n"
                if prefs.get("preceptoria_padrao")
                else ""
            )
            if carater_consulta == "Clínica":
                instrucao_modelo = f"Use OBRIGATORIAMENTE a estrutura e ordem exata de CONSULTA CLÍNICA abaixo:\n\n{MODELO_CONSULTA_CM}"
            elif carater_consulta == "Cirúrgica":
                instrucao_modelo = f"Use OBRIGATORIAMENTE a estrutura e ordem exata de CONSULTA CIRÚRGICA abaixo:\n\n{MODELO_CONSULTA_CC}"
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
                "Você é um assistente médico do HU-UFMA. As anotações enviadas (ou áudio ditado) podem estar TOTALMENTE FORA DE ORDEM. "
                "Sua tarefa é CLASSIFICAR cada informação e RECONSTRUIR a evolução da consulta na ESTRUTURA E ORDEM EXATA do modelo abaixo.\n"
                f"Especialidade informada: {especialidade or 'identificar pelo texto'} | Data padrão se não constar no texto: {data_consulta}.\n\n"
                f"{instrucao_modelo}\n\n"
                "Regras obrigatórias de distribuição e formatação:\n"
                f"{REGRA_NOME_OBRIGATORIA}\n"
                f"{precep_txt}"
                "1. ORDEM FIXA DAS SEÇÕES: Siga exatamente a sequência de cabeçalhos do modelo escolhido. Nunca troque a ordem das seções.\n"
                "2. SEPARE QUEIXA PRINCIPAL DE HDA: Em '# QP / MOTIVO DA CONSULTA:', coloque APENAS o motivo resumido do atendimento (1 frase curta). Em '# HDA:', redija OBRIGATORIAMENTE o relato cronológico completo da história da doença atual (início do quadro, procedimentos/tratamentos anteriores relacionados e evolução dos sintomas atuais), reunindo todas as frases de história mesmo que tenham vindo espalhadas no texto.\n"
                "3. SEPARE MEDICAÇÕES PRÉVIAS DE CONDUTA NOVA: Em '# MEDICACOES DE USO CONTINUO...', liste APENAS o que o paciente já usava antes da consulta. As prescrições novas, ajustes de dose e exames solicitados hoje vão em '# CONDUTA SOB ORIENTACAO DE STAFFS:' (numerados 1., 2., 3...).\n"
                "4. PENDÊNCIAS: Preencha '# PENDENCIAS:' com os exames ou avaliações solicitados hoje que aguardam realização/resultado.\n"
                "5. CABEÇALHO LIMPO: NÃO inclua prontuário, leito, cartão SUS ou nome no topo da consulta: comece diretamente pela linha '# AMBULATORIO DE ...' seguida de 'EQUIPE / PRECEPTORIA:' e '# ID:'.\n"
                "6. SEM CID E SEM COLCHETES: NUNCA coloque códigos CID-10. NUNCA escreva '[COMPLETAR]', '[SEXO]' ou placeholders entre colchetes: quando uma informação não tiver sido fornecida, deixe APENAS um espaço em branco limpo após os dois pontos e não invente achados clínicos.\n"
                "7. EXAMES E BLOCOS CONDICIONAIS: Ordene exames do mais antigo para o mais recente, omita subseções de exames vazias (como '>>> LABORATORIAIS:' se não houver exames laboratoriais) e omita o bloco de risco cirúrgico se não for consulta pré-operatória.\n"
                "8. TEXTO PURO: Mantenha exatamente os marcadores '#' e '>>>' (SEM Markdown ** ou tabelas) e NUNCA escreva '--- FIM ---'.\n"
                f"{prefs_prompt}\n\n"
                f"ANOTAÇÕES DA CONSULTA (REORGANIZAR NA ORDEM DO MODELO):\n{anotacoes}"
            )
            arquivos = [(f.name, f.getvalue()) for f in anexos_cons or []] + anexos_audio
            with st.spinner("Reorganizando e estruturando consulta..."):
                try:
                    out_cons = chamar_ia(api_key, prompt, arquivos, temperature=0.1)
                    st.session_state["out_aghu"] = out_cons
                    registrar_historico("Consultas", f"Consulta • {especialidade or 'Ambulatorial'}", out_cons)
                except Exception as e:
                    st.error(f"Erro: {e}")

    renderizar_saida_editavel(
        "out_aghu",
        f"Consulta - {especialidade}",
        "consulta_aghu",
        api_key=api_key,
        habilitar_atalhos_clinicos=True,
    )


# ---------------------------------------------------------------------------
# MÓDULO 6: COPILOTO CLÍNICO IA
# ---------------------------------------------------------------------------
elif pagina == "🧠 Copiloto Clínico IA":
    consumir_prefill("_prefill_copiloto", "inp_copiloto")

    cabecalho_modulo(
        "🧠",
        "Copiloto Clínico IA",
        "Escolha abaixo uma das 6 inteligências especializadas para auditar casos, passar plantão, calcular escores ou gerar documentos clínicos.",
        badge="6 Ferramentas Clínicas",
    )

    st.markdown("##### Selecione a habilidade que deseja usar:")
    modo_atual_id = st.session_state.get("copiloto_modo_id", COPILOTO_MODOS[0]["id"])

    for linha_idx in (0, 3):
        cols_cop = st.columns(3)
        for col_idx, modo in enumerate(COPILOTO_MODOS[linha_idx : linha_idx + 3]):
            ativo = modo["id"] == modo_atual_id
            classe_card = "cop-card cop-card-active" if ativo else "cop-card"
            selo_ativo = '<span class="hu-badge">Ativo</span>' if ativo else ""
            with cols_cop[col_idx]:
                html_card = (
                    f'<div class="{classe_card}">'
                    f'<div class="cop-card-title"><span>{modo["icone"]} {modo["titulo"]}</span>{selo_ativo}</div>'
                    f'<p class="cop-card-desc">{modo["resumo"]}</p>'
                    '</div>'
                )
                st.markdown(html_card, unsafe_allow_html=True)
                if st.button(
                    "✅ Selecionado" if ativo else "Usar esta função",
                    key=f"btn_cop_modo_{modo['id']}",
                    type="primary" if ativo else "secondary",
                    use_container_width=True,
                ):
                    st.session_state["copiloto_modo_id"] = modo["id"]
                    st.session_state.pop("out_copiloto", None)
                    st.session_state.pop("chat_copiloto", None)
                    st.rerun()

    modo_sel = next((m for m in COPILOTO_MODOS if m["id"] == modo_atual_id), COPILOTO_MODOS[0])

    st.markdown("")
    with st.container(border=True):
        html_banner = (
            '<div class="cop-active-banner">'
            f'<strong>{modo_sel["icone"]} Modo ativo: {modo_sel["titulo"]}</strong><br>'
            f'<span>📥 <strong>O que enviar:</strong> {modo_sel["entrada"]}</span> &nbsp;•&nbsp; '
            f'<span>📤 <strong>O que você recebe:</strong> {modo_sel["entrega"]}</span>'
            '</div>'
        )
        st.markdown(html_banner, unsafe_allow_html=True)

        dados_copiloto = st.text_area(
            "Cole a evolução, exames, prescrição ou descreva o caso:",
            key="inp_copiloto",
            height=215,
            placeholder="Cole aqui a evolução do AGHU, lista de exames, prescrição ou resumo do caso...",
        )
        pedido_extra_cop = st.text_input(
            "Direcionamento extra (opcional):",
            placeholder="Ex.: Parecer para Nefrologia sobre início de diálise / Calcular risco cirúrgico RCRI / Focar em profilaxia de TEV...",
        )
        audio_cop = bloco_entrada_audio("copiloto")
        legenda_cola_print()
        anexos_cop = st.file_uploader(
            "Cole (`Ctrl + V`) ou anexe exames, evoluções ou prints:",
            type=["pdf", "png", "jpg", "jpeg", "webp", "txt", "wav", "mp3", "m4a"],
            accept_multiple_files=True,
            key="up_cop",
        )
        rodar_cop = st.button(
            f"🚀 Executar: {modo_sel['titulo']}",
            type="primary",
            use_container_width=True,
        )

    if rodar_cop:
        anexos_audio = extrair_anexo_audio(audio_cop)
        if not dados_copiloto.strip() and not anexos_cop and not anexos_audio:
            st.warning("Cole os dados do caso, cole um print (`Ctrl + V`), grave um áudio ou anexe um arquivo.")
        else:
            extra_txt = f"\nDIRECIONAMENTO ESPECÍFICO DO USUÁRIO: {pedido_extra_cop.strip()}\n" if pedido_extra_cop.strip() else ""
            prefs_prompt = construir_preferencias_prompt(incluir_assinatura=False)
            prompt_cop = (
                f"Você é o Copiloto Clínico IA do HU-UFMA atuando no modo: {modo_sel['titulo']}.\n\n"
                f"{modo_sel['prompt']}\n"
                f"{extra_txt}\n"
                f"{REGRA_NOME_OBRIGATORIA}\n"
                f"{prefs_prompt}\n\n"
                f"DADOS DO CASO:\n{dados_copiloto}"
            )
            arquivos = [(f.name, f.getvalue()) for f in anexos_cop or []] + anexos_audio
            with st.spinner(f"Processando {modo_sel['titulo']}..."):
                try:
                    out_cop = chamar_ia(api_key, prompt_cop, arquivos, temperature=0.15)
                    st.session_state["out_copiloto"] = out_cop
                    st.session_state["chat_copiloto"] = []
                    registrar_historico("Copiloto IA", modo_sel["titulo"], out_cop)
                except Exception as e:
                    st.error(f"Erro: {e}")

    renderizar_saida_editavel("out_copiloto", modo_sel["titulo"], "copiloto_huufma", api_key=api_key)

    # ------------------------------------------------------------------
    # CHAT SEQUENCIAL SOBRE O CASO (MEMÓRIA CONTÍNUA DA DISCUSSÃO)
    # ------------------------------------------------------------------
    if modo_sel["id"] == "auditoria" and (dados_copiloto.strip() or st.session_state.get("out_copiloto")):
        if "chat_copiloto" not in st.session_state:
            st.session_state["chat_copiloto"] = []

        st.markdown("")
        with st.container(border=True):
            c_ch1, c_ch2 = st.columns([4.2, 1])
            with c_ch1:
                st.markdown("#### 💬 Discussão Sequencial sobre o Caso")
                st.caption("Faça perguntas em sequência (ex.: ajuste de dose renal, conduta na hipocalemia, descalonamento de ATB) — a IA lembra de todo o caso e das respostas anteriores.")
            with c_ch2:
                if st.session_state["chat_copiloto"]:
                    if st.button("🧹 Limpar chat", key="btn_limpar_chat_cop", use_container_width=True):
                        st.session_state["chat_copiloto"] = []
                        st.rerun()

            for msg_c in st.session_state["chat_copiloto"]:
                with st.chat_message(msg_c["role"]):
                    st.markdown(msg_c["content"])

            with st.form(key="form_chat_copiloto", clear_on_submit=True):
                pergunta_seq = st.text_input(
                    "Sua pergunta sobre o caso:",
                    placeholder="Ex.: Como repor potássio com segurança nesse contexto? / Qual antibiótico sugerir para descalonar o Meropenem?",
                    label_visibility="collapsed",
                )
                enviar_perg = st.form_submit_button("💬 Perguntar à IA", type="primary", use_container_width=True)

            if enviar_perg:
                if not pergunta_seq.strip():
                    st.warning("Digite uma pergunta antes de enviar.")
                else:
                    historico_dialogo = "\n".join(
                        f"{'MÉDICO/INTERNO' if m['role'] == 'user' else 'COPILOTO IA'}: {m['content']}"
                        for m in st.session_state["chat_copiloto"][-10:]
                    )
                    prompt_seq = (
                        "Você é o Copiloto Clínico IA do HU-UFMA discutindo um caso internado em sequência com o médico/interno.\n"
                        "Responda de forma objetiva, prática, estruturada em tópicos e baseada em evidências clínicas, "
                        "considerando rigorosamente os dados do paciente, a auditoria inicial e o histórico da conversa.\n"
                        "Não invente exames ou valores que não estejam nos dados.\n\n"
                        f"=== DADOS DO PACIENTE ===\n{dados_copiloto[:6000]}\n\n"
                        f"=== AUDITORIA CLÍNICA INICIAL ===\n{(st.session_state.get('out_copiloto') or '')[:4000]}\n\n"
                        f"=== HISTÓRICO DA CONVERSA ATÉ AQUI ===\n{historico_dialogo}\n\n"
                        f"=== NOVA PERGUNTA DO MÉDICO ===\n{pergunta_seq.strip()}"
                    )
                    with st.spinner("Analisando pergunta no contexto do caso..."):
                        try:
                            resp_seq = chamar_ia(api_key, prompt_seq, temperature=0.15)
                            st.session_state["chat_copiloto"].append({"role": "user", "content": pergunta_seq.strip()})
                            st.session_state["chat_copiloto"].append({"role": "assistant", "content": resp_seq})
                            st.rerun()
                        except Exception as e:
                            st.error(f"Erro ao responder pergunta: {e}")

# ---------------------------------------------------------------------------
# MÓDULO 7: ACERVO DE MODELOS
# ---------------------------------------------------------------------------
elif pagina == "📂 Acervo de Modelos":
    cabecalho_modulo(
        "📂",
        "Acervo de Modelos do HU-UFMA",
        "Formulários oficiais (.pdf, .docx, .txt) utilizados automaticamente pelo assistente.",
        badge="Pasta modelos/",
    )

    senha_admin_cfg = ""
    try:
        senha_admin_cfg = st.secrets.get("ADMIN_PASSWORD", "")
    except Exception:
        senha_admin_cfg = os.getenv("ADMIN_PASSWORD", "")

    eh_admin = st.session_state.get("acervo_admin_ok", False)

    with st.expander("🔒 Modo Administrador (adicionar ou remover modelos)", expanded=eh_admin):
        if not senha_admin_cfg:
            st.warning("Configure `ADMIN_PASSWORD` nos Secrets do Streamlit para habilitar a edição protegida.")
        elif not eh_admin:
            senha_dig = st.text_input("Senha de administrador:", type="password", key="inp_senha_acervo")
            if st.button("🔓 Desbloquear edição", key="btn_unlock_acervo"):
                if senha_dig == senha_admin_cfg:
                    st.session_state["acervo_admin_ok"] = True
                    st.rerun()
                else:
                    st.error("Senha incorreta.")
        else:
            st.success("🔓 Modo administrador ativo.")
            if st.button("🔒 Bloquear edição", key="btn_lock_acervo"):
                st.session_state["acervo_admin_ok"] = False
                st.rerun()

    if eh_admin:
        with st.container(border=True):
            novos = st.file_uploader(
                "Adicionar novos modelos ao acervo:",
                type=["pdf", "docx", "txt"],
                accept_multiple_files=True,
                key="up_acervo",
            )
            if novos:
                for arq in novos:
                    (MODELOS_DIR / arq.name).write_bytes(arq.getvalue())
                st.success(f"{len(novos)} arquivo(s) salvo(s) na pasta `modelos/`.")

    modelos_atuais = listar_modelos_salvos()
    if not modelos_atuais:
        st.info("Nenhum modelo encontrado na pasta `modelos/`.")
    else:
        for arq in modelos_atuais:
            ext = arq.suffix.lower()
            icone_ext = "📕" if ext == ".pdf" else ("📘" if ext == ".docx" else "📄")
            tamanho_kb = arq.stat().st_size / 1024.0
            with st.container(border=True):
                if eh_admin:
                    c1, c2, c3 = st.columns([5.2, 1.8, 0.8])
                else:
                    c1, c2 = st.columns([5.8, 1.8])
                    c3 = None

                with c1:
                    st.markdown(
                        f'{icone_ext} **{arq.name}**  \n<span style="font-size:0.8rem;opacity:0.7;">{ext.lstrip(".").upper()} • {tamanho_kb:.1f} KB</span>',
                        unsafe_allow_html=True,
                    )
                with c2:
                    st.download_button(
                        "⬇️ Baixar",
                        data=arq.read_bytes(),
                        file_name=arq.name,
                        key=f"dl_{arq.name}",
                        use_container_width=True,
                    )
                if c3 is not None:
                    with c3:
                        if st.button("🗑️", key=f"del_{arq.name}", use_container_width=True, help="Remover arquivo"):
                            arq.unlink()
                            st.rerun()



# ---------------------------------------------------------------------------
# MÓDULO 8: PERSONALIZAÇÃO DO USUÁRIO
# ---------------------------------------------------------------------------
elif pagina == "⚙️ Personalização":
    cabecalho_modulo(
        "⚙️",
        "Personalização & Perfil do Usuário",
        "Customize aparência, comportamento da IA, dados padrão de preenchimento e kits rápidos de prescrição.",
        badge="Configuração Individual",
    )

    tab_p1, tab_p2, tab_p3, tab_p4 = st.tabs([
        "🎨 Aparência & Perfil",
        "🤖 Comportamento da IA",
        "⚡ Kits de Prescrição",
        "💾 Backup do Perfil (.JSON)",
    ])

    with tab_p1:
        with st.container(border=True):
            st.markdown("#### 🎨 Visual do Sistema")
            cp0, cp1, cp2 = st.columns([1.1, 1.4, 1.1])
            with cp0:
                novo_tema = st.radio(
                    "Modo de exibição:",
                    ["Escuro", "Claro"],
                    index=0 if prefs.get("tema", "Escuro") == "Escuro" else 1,
                    horizontal=True,
                )
            with cp1:
                nova_paleta = st.selectbox(
                    "Paleta de cores:",
                    list(PALETAS.keys()),
                    index=list(PALETAS.keys()).index(prefs["paleta"]) if prefs["paleta"] in PALETAS else 0,
                )
            with cp2:
                nova_densidade = st.radio(
                    "Densidade da tela:",
                    ["Confortável", "Compacta"],
                    index=0 if prefs["densidade"] == "Confortável" else 1,
                    horizontal=True,
                )

            st.divider()
            st.markdown("#### 👨‍⚕️ Dados Padrão de Preenchimento")
            st.caption("Preenchidos automaticamente em consultas, receituários, atestados e documentos administrativos quando não informados no texto.")
            pf1, pf2 = st.columns(2)
            with pf1:
                novo_nome_prof = st.text_input("Seu nome / identificação:", value=prefs["nome_profissional"], placeholder="Ex.: Int. Rodrigo Carvalho / Dr(a). Nome")
                nova_precep = st.text_input("Equipe / Preceptoria padrão:", value=prefs["preceptoria_padrao"], placeholder="Ex.: Equipe Cardiologia - Dr(a). ...")
                nova_espec = st.text_input("Especialidade padrão (Consultas):", value=prefs["especialidade_padrao"], placeholder="Ex.: Cardiologia, Clínica Médica...")
            with pf2:
                novo_crm = st.text_input("CRM ou Matrícula:", value=prefs["crm_matricula"], placeholder="Ex.: CRM/MA 00000 ou Int. UFMA")
                nova_enf = st.selectbox(
                    "Enfermaria padrão:",
                    ["Clínica Médica", "Clínica Cirúrgica"],
                    index=0 if prefs["enfermaria_padrao"] == "Clínica Médica" else 1,
                )
                nova_cidade = st.text_input("Cidade/UF padrão (Receitas/Atestados):", value=prefs["cidade_uf"], placeholder="SÃO LUÍS/MA")

            nova_assinatura = st.text_input(
                "Assinatura automática ao final das evoluções/consultas (deixe vazio para não usar):",
                value=prefs["assinatura_final"],
                placeholder="Ex.: Int. Rodrigo Carvalho - 11º Período UFMA",
            )

            if st.button("💾 Salvar Aparência e Perfil", type="primary", use_container_width=True):
                prefs.update({
                    "tema": novo_tema,
                    "paleta": nova_paleta,
                    "densidade": nova_densidade,
                    "nome_profissional": novo_nome_prof.strip(),
                    "crm_matricula": novo_crm.strip(),
                    "preceptoria_padrao": nova_precep.strip(),
                    "enfermaria_padrao": nova_enf,
                    "especialidade_padrao": nova_espec.strip(),
                    "cidade_uf": nova_cidade.strip() or "SÃO LUÍS/MA",
                    "assinatura_final": nova_assinatura.strip(),
                })
                st.success("Perfil e aparência atualizados!")
                st.rerun()

    with tab_p2:
        with st.container(border=True):
            st.markdown("#### 🤖 Estilo e Inteligência das Respostas")
            ci1, ci2 = st.columns(2)
            with ci1:
                opcoes_estilo = ["Ultra-conciso", "Equilibrado", "Detalhado"]
                idx_estilo = opcoes_estilo.index(prefs["estilo_detalhe"]) if prefs.get("estilo_detalhe") in opcoes_estilo else 1
                novo_estilo = st.radio(
                    "Nível de detalhamento do texto:",
                    opcoes_estilo,
                    index=idx_estilo,
                    horizontal=True,
                )
            with ci2:
                nova_caixa_alta = st.checkbox(
                    "Forçar CAIXA ALTA nas evoluções e consultas (estilo AGHU clássico)",
                    value=prefs["caixa_alta"],
                )

            novas_regras = st.text_area(
                "Instruções pessoais permanentes para a IA (opcional):",
                value=prefs["regras_extras"],
                height=130,
                placeholder="Ex.: Sempre incluir profilaxia de TEV e úlcera de estresse na conduta quando pertinente; usar abreviações clássicas da Cardiologia; detalhar balanço hídrico em mL.",
            )

            with st.expander("🔧 Opções avançadas do modelo Gemini", expanded=False):
                novo_modelo = st.text_input(
                    "ID do modelo Gemini:",
                    value=prefs["modelo_ia"],
                    help="Mantenha 'gemini-3.5-flash-lite' para máxima velocidade e maior cota gratuita.",
                )

            if st.button("💾 Salvar Preferências da IA", type="primary", use_container_width=True):
                prefs.update({
                    "estilo_detalhe": novo_estilo,
                    "caixa_alta": nova_caixa_alta,
                    "regras_extras": novas_regras.strip(),
                    "modelo_ia": novo_modelo.strip() or MODELO_IA_PADRAO,
                })
                st.success("Preferências da IA salvas!")
                st.rerun()

    with tab_p3:
        with st.container(border=True):
            st.markdown("#### ⚡ Seus Kits Rápidos de Receituário")
            st.caption("Estes botões aparecem no módulo 💊 Receituários para preencher prescrições frequentes em 1 clique.")

            nome_novo_kit = st.text_input("Nome do novo kit:", placeholder="Ex.: Alta Pós-IAM, Erradicação H. pylori, Dor Neuropática...")
            texto_novo_kit = st.text_area(
                "Medicamentos do kit:",
                height=110,
                placeholder="Ex.: Amoxicilina 500mg - tomar 2 cp de 12/12h por 14 dias...",
            )
            if st.button("➕ Adicionar / Atualizar Kit", type="primary", use_container_width=True):
                if nome_novo_kit.strip() and texto_novo_kit.strip():
                    prefs["kits_receita"][nome_novo_kit.strip()] = texto_novo_kit.strip()
                    st.success(f"Kit '{nome_novo_kit.strip()}' salvo!")
                    st.rerun()
                else:
                    st.warning("Informe o nome e os medicamentos do kit.")

            st.divider()
            for k_nome, k_txt in list(prefs["kits_receita"].items()):
                with st.container(border=True):
                    ck1, ck2 = st.columns([5, 1])
                    with ck1:
                        st.markdown(f"**⚡ {k_nome}**")
                        st.caption(k_txt.replace("\n", "  \n"))
                    with ck2:
                        if st.button("🗑️", key=f"del_kit_{k_nome}", use_container_width=True):
                            del prefs["kits_receita"][k_nome]
                            st.rerun()

    with tab_p4:
        with st.container(border=True):
            st.markdown("#### 💾 Exportar ou Restaurar suas Customizações")
            st.caption("Como cada navegador abre uma nova sessão na nuvem, você pode baixar seu arquivo de perfil (`.json`) e carregar em 1 segundo no celular ou computador da enfermaria.")

            cb1, cb2 = st.columns(2)
            with cb1:
                json_perfil = json.dumps(prefs, ensure_ascii=False, indent=2).encode("utf-8")
                st.download_button(
                    "⬇️ Baixar meu perfil (perfil_huufma.json)",
                    data=json_perfil,
                    file_name="perfil_huufma.json",
                    mime="application/json",
                    type="primary",
                    use_container_width=True,
                )
            with cb2:
                if st.button("🔄 Restaurar configurações padrão", use_container_width=True):
                    st.session_state["prefs"] = copy.deepcopy(PREFS_PADRAO)
                    st.success("Configurações restauradas para o padrão.")
                    st.rerun()

            st.divider()
            up_perfil = st.file_uploader("Carregar perfil salvo (.json):", type=["json"], key="up_perfil_json")
            if up_perfil is not None:
                try:
                    carregado = json.loads(up_perfil.getvalue().decode("utf-8"))
                    if isinstance(carregado, dict):
                        for k in PREFS_PADRAO:
                            if k in carregado:
                                prefs[k] = carregado[k]
                        st.success("Perfil importado com sucesso! Todas as suas preferências e kits foram aplicados.")
                        st.rerun()
                except Exception as e:
                    st.error(f"Arquivo JSON inválido: {e}")
