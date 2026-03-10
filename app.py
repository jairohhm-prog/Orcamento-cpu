import streamlit as st
import pandas as pd
import re
import io
import time
import unicodedata
import google.generativeai as genai
from rapidfuzz import process, fuzz
from openpyxl import load_workbook

# ==============================================================================
# CONFIGURAÇÃO DA PÁGINA
# ==============================================================================
st.set_page_config(page_title="Match Semântico de Orçamento", layout="wide")
st.title("Sistema de Match de Orçamento Inteligente")
st.markdown("Processamento em Cascata com **Auto-Aceite (PROCV Inteligente)** e **Análise Semântica (IA)**")

# ==============================================================================
# FUNÇÕES DE LIMPEZA E LÓGICA DE SCANNER
# ==============================================================================
def padronizar_cabecalho(nome):
    if pd.isna(nome): return ""
    nome = str(nome).lower().strip()
    return ''.join(c for c in unicodedata.normalize('NFD', nome) if unicodedata.category(c) != 'Mn')

def encontrar_coordenadas(df, alvo_padronizado):
    for row_idx in range(min(30, len(df))):
        for col_idx in range(len(df.columns)):
            val = padronizar_cabecalho(df.iat[row_idx, col_idx])
            if val == alvo_padronizado:
                return col_idx, row_idx
    return None, None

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
# MOTOR HÍBRIDO DE BUSCA (PROCV MATEMÁTICO + GEMINI API)
# ==============================================================================
def buscar_melhor_match(desc_proj, und_proj, df_banco, col_cod, col_desc, col_und, chave_api, origem_nome):
    desc_limpa_proj = limpar_texto(desc_proj)
    und_limpa_proj = limpar_unidade(und_proj)
    
    candidatos_banco = df_banco['Desc_Limpa'].dropna()
    if candidatos_banco.empty:
        return None
        
    # Extrai os top 10 candidatos usando RapidFuzz
    top_matches = process.extract(desc_limpa_proj, candidatos_banco, scorer=fuzz.WRatio, limit=10)
    
    if top_matches:
        melhor_texto, melhor_score, melhor_idx = top_matches[0]
        if pd.notna(df_banco.iat[melhor_idx, col_cod]):
            und_banco = limpar_unidade(df_banco.iat[melhor_idx, col_und])
            
            # --- SOLUÇÃO DE PROCV INTELIGENTE (AUTO-ACEITE) ---
            # Fato: Se o texto for 90% ou mais idêntico e a unidade bater, cravamos a resposta.
            # Isso ZERA o uso da cota da IA e a falha de lentidão para itens óbvios.
            if melhor_score >= 90 and und_limpa_proj == und_banco:
                return [origem_nome, str(df_banco.iat[melhor_idx, col_cod]), str(df_banco.iat[melhor_idx, col_desc]), str(df_banco.iat[melhor_idx, col_und])]
                
    # --- ANÁLISE SEMÂNTICA COM GEMINI (CASOS DIFÍCEIS) ---
    candidatos_str = ""
    for _, _, idx in top_matches:
        cod = df_banco.iat[idx, col_cod]
        if pd.notna(cod):
            candidatos_str += f"{cod} | {df_banco.iat[idx, col_desc]} | {df_banco.iat[idx, col_und]}\n"
            
    if not candidatos_str:
        return None
        
    genai.configure(api_key=chave_api)
    modelo = genai.GenerativeModel('gemini-1.5-flash') 
    
    prompt = f"""
    Atue como um Engenheiro de Custos sênior. 
    Serviço: {desc_proj}
    Unidade: {und_proj}

    Abaixo estão as composições candidatas (Código | Descrição | Unidade):
    {candidatos_str}

    Identifique qual dessas composições é o MATCH EXATO.
    Regra 1: Considere sinônimos técnicos da engenharia civil.
    Regra 2: A unidade deve ser estritamente compatível.
    Regra 3: Se NENHUM for adequado, retorne exatamente NENHUM_MATCH.
    Regra 4: Se achar o match, retorne APENAS UMA LINHA contendo os valores divididos pelo pipe (|). Ex: 1234 | Serviço | m3
    """
    
    # Sistema Anti-Bloqueio do Google (Retry Inteligente)
    tentativas = 3
    for t in range(tentativas):
        try:
            resposta = modelo.generate_content(prompt)
            texto = resposta.text.strip()
            if "NENHUM_MATCH" in texto:
                return None
            
            # Novo Parseador cego a tagarelices (Caça apenas a linha com o pipe)
            for linha in texto.split('\n'):
                if '|' in linha and 'NENHUM_MATCH' not in linha:
                    partes = linha.split('|')
                    if len(partes) >= 3:
                        return [origem_nome, partes[0].strip(), partes[1].strip(), partes[2].strip()]
            return None
            
        except Exception as e:
            err_str = str(e).lower()
            # Fato: Se bater na cota limite gratuita do Google, congela por 5s e tenta de novo.
            if '429' in err_str or 'exhausted' in err_str or 'quota' in err_str:
                time.sleep(5)
                continue
            else:
                return None
    return None

# ==============================================================================
# INTERFACE DO STREAMLIT
# ==============================================================================
with st.sidebar:
    st.header("Configurações")
    chave_api = st.text_input("Cole sua Chave de API do Gemini:", type="password")

st.write("### 1. Upload dos Arquivos")
col1, col2, col3 = st.columns(3)
with col1: file_proj = st.file_uploader("Planilha do Projeto (.xlsx)", type=['xlsx'])
with col2: file_banco_i = st.file_uploader("Banco Interno (.xlsx)", type=['xlsx'])
with col3: file_banco_p = st.file_uploader("Banco Público (.xlsx)", type=['xlsx'])

if st.button("Iniciar Processamento Inteligente"):
    if not chave_api:
        st.error("A Chave de API do Gemini é obrigatória.")
        st.stop()
    if not all([file_proj, file_banco_i, file_banco_p]):
        st.error("Faça o upload dos três arquivos.")
        st.stop()

    with st.spinner("Escaneando colunas e localizando serviços exatos (PROCV)..."):
        df_proj = pd.read_excel(file_proj, header=None)
        df_banco_i = pd.read_excel(file_banco_i, header=None)
        df_banco_p = pd.read_excel(file_banco_p, header=None)

        col_desc_proj, row_cab_proj = encontrar_coordenadas(df_proj, 'descricao')
        col_und_proj, _ = encontrar_coordenadas(df_proj, 'unidade')
        col_cod_bi, row_cab_bi = encontrar_coordenadas(df_banco_i, 'codigo')
        col_desc_bi, _ = encontrar_coordenadas(df_banco_i, 'descricao')
        col_und_bi, _ = encontrar_coordenadas(df_banco_i, 'unidade')
        col_cod_bp, row_cab_bp = encontrar_coordenadas(df_banco_p, 'codigo')
        col_desc_bp, _ = encontrar_coordenadas(df_banco_p, 'descricao')
        col_und_bp, _ = encontrar_coordenadas(df_banco_p, 'unidade')

        if col_desc_proj is None or col_und_proj is None:
            st.error("Erro: Não foi possível localizar as células 'Descrição' e 'Unidade' na Planilha de Projeto.")
            st.stop()

        df_banco_i['Desc_Limpa'] = df_banco_i[col_desc_bi].apply(limpar_texto)
        df_banco_p['Desc_Limpa'] = df_banco_p[col_desc_bp].apply(limpar_texto)

        servicos_unicos = {}
        for row_idx in range(row_cab_proj + 1, len(df_proj)):
            desc = df_proj.iat[row_idx, col_desc_proj]
            und = df_proj.iat[row_idx, col_und_proj]
            if not eh_titulo(desc, und):
                chave = (str(desc), str(und))
                servicos_unicos[chave] = None

    st.info(f"Cabeçalhos encontrados! Analisando {len(servicos_unicos)} serviços (Casos difíceis dependerão do limite de processamento da IA...)")

    barra_progresso = st.progress(0)
    total_servicos = len(servicos_unicos)
    
    for i, chave in enumerate(servicos_unicos.keys()):
        desc_proj, und_proj = chave
        
        # O Motor tenta o Banco Interno (Se não achar 90%, manda para o Gemini)
        match = buscar_melhor_match(desc_proj, und_proj, df_banco_i, col_cod_bi, col_desc_bi, col_und_bi, chave_api, "Banco_I")
        
        # Se falhou, tenta o Banco Público como Fallback
        if not match:
            match = buscar_melhor_match(desc_proj, und_proj, df_banco_p, col_cod_bp, col_desc_bp, col_und_bp, chave_api, "Banco_P")
            
        if match:
            servicos_unicos[chave] = match
        else:
            servicos_unicos[chave] = ['Não Encontrado', '', '', '']
            
        barra_progresso.progress((i + 1) / total_servicos)

    st.success("Análise Concluída com sucesso! Recriando planilha...")

    file_proj.seek(0)
    wb = load_workbook(file_proj)
    ws = wb.active
    max_col = ws.max_column

    cabecalhos = ['Origem_Match', 'Codigo_Sugerido', 'Descricao_Banco', 'Unidade_Banco']
    linha_excel_cabecalho = row_cab_proj + 1 
    
    for j, cabecalho in enumerate(cabecalhos, start=1):
        ws.cell(row=linha_excel_cabecalho, column=max_col + j, value=cabecalho)

    col_excel_desc = col_desc_proj + 1
    col_excel_und = col_und_proj + 1

    for row_idx in range(linha_excel_cabecalho + 1, ws.max_row + 1):
        desc = ws.cell(row=row_idx, column=col_excel_desc).value
        und = ws.cell(row=row_idx, column=col_excel_und).value
        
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
        label="📥 Baixar Planilha Finalizada",
        data=saida,
        file_name="Planilha_Projeto_Finalizada_V5.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
    )