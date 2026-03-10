import streamlit as st
import pandas as pd
import re
import io
import unicodedata
import google.generativeai as genai
from rapidfuzz import process, fuzz
from openpyxl import load_workbook

# ==============================================================================
# CONFIGURAÇÃO DA PÁGINA
# ==============================================================================
st.set_page_config(page_title="Match Semântico de Orçamento", layout="wide")
st.title("Sistema de Match de Orçamento Inteligente")
st.markdown("Processamento em Cascata: Pré-filtro (RapidFuzz) + Análise Semântica (Google Gemini)")

# ==============================================================================
# FUNÇÕES DE LIMPEZA E LÓGICA
# ==============================================================================
def padronizar_cabecalho(nome):
    """Remove acentos e converte para minúsculo para busca exata."""
    if pd.isna(nome): return ""
    nome = str(nome).lower().strip()
    # Remove os acentos matematicamente
    nome = ''.join(c for c in unicodedata.normalize('NFD', nome) if unicodedata.category(c) != 'Mn')
    return nome

def descobrir_coluna(df, alvo_padronizado):
    """Varre os cabeçalhos do Excel e retorna o nome original se bater com o alvo."""
    for col in df.columns:
        if padronizar_cabecalho(col) == alvo_padronizado:
            return col
    return None

def limpar_texto(texto):
    if pd.isna(texto): return ""
    texto = str(texto).lower()
    texto = re.sub(r'[^a-z0-9\s]', '', texto)
    return re.sub(r'\s+', ' ', texto).strip()

def limpar_unidade(unidade):
    if pd.isna(unidade) or str(unidade).strip() == '-': return ""
    return str(unidade).lower().strip().replace('²', '2').replace('³', '3')

def eh_titulo(desc, und):
    und_str = str(und).strip() if pd.notna(und) else ""
    return pd.notna(desc) and str(desc).strip() != "" and (und_str == "" or und_str == "-")

# ==============================================================================
# INTEGRAÇÃO COM A INTELIGÊNCIA ARTIFICIAL (GEMINI)
# ==============================================================================
def analisar_com_gemini(item_projeto, und_projeto, lista_candidatos, api_key):
    genai.configure(api_key=api_key)
    modelo = genai.GenerativeModel('gemini-1.5-flash') 
    
    prompt = f"""
    Atue como um Engenheiro de Custos sênior. 
    Eu tenho um serviço na minha planilha de projeto:
    Serviço: {item_projeto}
    Unidade: {und_projeto}

    Abaixo estão as composições candidatas extraídas do meu banco de dados (Código | Descrição | Unidade):
    {lista_candidatos}

    Sua tarefa: Identifique qual dessas composições é o MATCH EXATO (semanticamente e tecnicamente).
    Regra 1: Considere sinônimos técnicos da engenharia civil.
    Regra 2: A unidade deve ser compatível.
    Regra 3: Se NENHUM for adequado para orçamento, retorne exatamente a palavra NENHUM_MATCH.
    Regra 4: Se encontrar um match, retorne APENAS o Código, a Descrição e a Unidade separados por pipe (|). Exemplo: 12345 | Concreto 30mpa | m3
    """
    
    try:
        resposta = modelo.generate_content(prompt)
        resultado = resposta.text.strip()
        if "NENHUM_MATCH" in resultado:
            return None
        return resultado.split('|')
    except Exception as e:
        return None

# ==============================================================================
# INTERFACE DO STREAMLIT
# ==============================================================================
with st.sidebar:
    st.header("Configurações")
    chave_api = st.text_input("Cole sua Chave de API do Gemini:", type="password")
    st.info("Obtenha a chave gratuita em: aistudio.google.com")

st.write("### 1. Upload dos Arquivos")
col1, col2, col3 = st.columns(3)
with col1: file_proj = st.file_uploader("Planilha do Projeto (.xlsx)", type=['xlsx'])
with col2: file_banco_i = st.file_uploader("Banco Interno (.xlsx)", type=['xlsx'])
with col3: file_banco_p = st.file_uploader("Banco Público (.xlsx)", type=['xlsx'])

if st.button("Iniciar Processamento Inteligente"):
    if not chave_api:
        st.error("A Chave de API do Gemini é obrigatória para iniciar.")
        st.stop()
    if not all([file_proj, file_banco_i, file_banco_p]):
        st.error("Faça o upload dos três arquivos.")
        st.stop()

    with st.spinner("Analisando colunas e mapeando serviços únicos..."):
        df_proj = pd.read_excel(file_proj)
        df_banco_i = pd.read_excel(file_banco_i)
        df_banco_p = pd.read_excel(file_banco_p)

        # Identificação dinâmica das colunas (Ignora acentos e maiúsculas)
        col_desc_proj = descobrir_coluna(df_proj, 'descricao')
        col_und_proj = descobrir_coluna(df_proj, 'unidade')
        
        col_cod_bi = descobrir_coluna(df_banco_i, 'codigo')
        col_desc_bi = descobrir_coluna(df_banco_i, 'descricao')
        col_und_bi = descobrir_coluna(df_banco_i, 'unidade')
        
        col_cod_bp = descobrir_coluna(df_banco_p, 'codigo')
        col_desc_bp = descobrir_coluna(df_banco_p, 'descricao')
        col_und_bp = descobrir_coluna(df_banco_p, 'unidade')

        # Validação de segurança: trava o programa se faltar coluna essencial
        if not all([col_desc_proj, col_und_proj]):
            st.error("Erro: A Planilha do Projeto precisa ter colunas chamadas 'Descrição' e 'Unidade' (não importa o acento ou maiúscula).")
            st.stop()
        if not all([col_cod_bi, col_desc_bi, col_und_bi]):
            st.error("Erro: O Banco Interno precisa ter colunas 'Código', 'Descrição' e 'Unidade'.")
            st.stop()
        if not all([col_cod_bp, col_desc_bp, col_und_bp]):
            st.error("Erro: O Banco Público precisa ter colunas 'Código', 'Descrição' e 'Unidade'.")
            st.stop()

        df_banco_i['Desc_Limpa'] = df_banco_i[col_desc_bi].apply(limpar_texto)
        df_banco_p['Desc_Limpa'] = df_banco_p[col_desc_bp].apply(limpar_texto)

        # Matriz de serviços únicos baseada nas colunas encontradas dinamicamente
        servicos_unicos = {}
        for _, row in df_proj.iterrows():
            desc, und = row.get(col_desc_proj), row.get(col_und_proj)
            if not eh_titulo(desc, und):
                chave = (str(desc), str(und))
                servicos_unicos[chave] = None

    st.info(f"Fase 1 Concluída: {len(servicos_unicos)} serviços únicos mapeados. Iniciando IA...")

    barra_progresso = st.progress(0)
    total_servicos = len(servicos_unicos)
    
    # Processamento Semântico
    for i, chave in enumerate(servicos_unicos.keys()):
        desc_proj, und_proj = chave
        desc_limpa_proj = limpar_texto(desc_proj)
        
        top_i = process.extract(desc_limpa_proj, df_banco_i['Desc_Limpa'], scorer=fuzz.WRatio, limit=10)
        candidatos_i = "\n".join([f"{df_banco_i.loc[idx, col_cod_bi]} | {df_banco_i.loc[idx, col_desc_bi]} | {df_banco_i.loc[idx, col_und_bi]}" for _, _, idx in top_i])
        
        match = analisar_com_gemini(desc_proj, und_proj, candidatos_i, chave_api)
        origem = "Banco_I"
        
        if not match:
            top_p = process.extract(desc_limpa_proj, df_banco_p['Desc_Limpa'], scorer=fuzz.WRatio, limit=10)
            candidatos_p = "\n".join([f"{df_banco_p.loc[idx, col_cod_bp]} | {df_banco_p.loc[idx, col_desc_bp]} | {df_banco_p.loc[idx, col_und_bp]}" for _, _, idx in top_p])
            match = analisar_com_gemini(desc_proj, und_proj, candidatos_p, chave_api)
            origem = "Banco_P"
            
        if match and len(match) == 3:
            servicos_unicos[chave] = [origem, match[0].strip(), match[1].strip(), match[2].strip()]
        else:
            servicos_unicos[chave] = ['Não Encontrado', '', '', '']
            
        barra_progresso.progress((i + 1) / total_servicos)

    st.success("Análise Concluída! Reconstruindo planilha original...")

    file_proj.seek(0)
    wb = load_workbook(file_proj)
    ws = wb.active
    max_col = ws.max_column

    cabecalhos = ['Origem_Match', 'Codigo_Sugerido', 'Descricao_Banco', 'Unidade_Banco']
    for j, cabecalho in enumerate(cabecalhos, start=1):
        ws.cell(row=1, column=max_col + j, value=cabecalho)

    idx_desc = df_proj.columns.get_loc(col_desc_proj)
    idx_und = df_proj.columns.get_loc(col_und_proj)

    for row_idx in range(2, ws.max_row + 1):
        desc = df_proj.iat[row_idx - 2, idx_desc]
        und = df_proj.iat[row_idx - 2, idx_und]
        
        if eh_titulo(desc, und):
            ws.cell(row=row_idx, column=max_col + 1, value="[ TÍTULO DA EAP ]")
            continue
            
        chave = (str(desc), str(und))
        resultado = servicos_unicos.get(chave)
        
        if resultado:
            for j, valor in enumerate(resultado, start=1):
                ws.cell(row=row_idx, column=max_col + j, value=valor)

    saida = io.BytesIO()
    wb.save(saida)
    saida.seek(0)

    st.balloons()
    st.download_button(
        label="📥 Baixar Planilha Analisada",
        data=saida,
        file_name="Planilha_Projeto_Finalizada.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
    )