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
st.markdown("Processamento em Cascata: Pré-filtro + Análise Semântica (Google Gemini)")

# ==============================================================================
# FUNÇÕES DE LIMPEZA E LÓGICA DE SCANNER
# ==============================================================================
def padronizar_cabecalho(nome):
    """Remove acentos e converte para minúsculo para busca exata."""
    if pd.isna(nome): return ""
    nome = str(nome).lower().strip()
    return ''.join(c for c in unicodedata.normalize('NFD', nome) if unicodedata.category(c) != 'Mn')

def encontrar_coordenadas(df, alvo_padronizado):
    """Escaneia as primeiras 30 linhas da planilha para achar em qual (linha, coluna) está o cabeçalho."""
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

    Abaixo estão as composições candidatas (Código | Descrição | Unidade):
    {lista_candidatos}

    Sua tarefa: Identifique qual dessas composições é o MATCH EXATO (semanticamente e tecnicamente).
    Regra 1: Considere sinônimos técnicos da engenharia civil.
    Regra 2: A unidade deve ser compatível.
    Regra 3: Se NENHUM for adequado, retorne exatamente NENHUM_MATCH.
    Regra 4: Se achar o match, retorne APENAS Código | Descrição | Unidade separados por pipe.
    """
    try:
        resposta = modelo.generate_content(prompt)
        resultado = resposta.text.strip()
        if "NENHUM_MATCH" in resultado: return None
        return resultado.split('|')
    except Exception:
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

    with st.spinner("Escaneando coordenadas das colunas..."):
        # Lê a planilha bruta, sem assumir onde estão os cabeçalhos (header=None)
        df_proj = pd.read_excel(file_proj, header=None)
        df_banco_i = pd.read_excel(file_banco_i, header=None)
        df_banco_p = pd.read_excel(file_banco_p, header=None)

        # Escaneia a posição exata de cada coluna necessária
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
        # Começa a ler apenas da linha abaixo do cabeçalho encontrado
        for row_idx in range(row_cab_proj + 1, len(df_proj)):
            desc = df_proj.iat[row_idx, col_desc_proj]
            und = df_proj.iat[row_idx, col_und_proj]
            if not eh_titulo(desc, und):
                chave = (str(desc), str(und))
                servicos_unicos[chave] = None

    st.info(f"Escaneamento concluído. Cabeçalhos achados na linha {row_cab_proj + 1}. {len(servicos_unicos)} serviços únicos mapeados. Acionando IA...")

    barra_progresso = st.progress(0)
    total_servicos = len(servicos_unicos)
    
    for i, chave in enumerate(servicos_unicos.keys()):
        desc_proj, und_proj = chave
        desc_limpa_proj = limpar_texto(desc_proj)
        
        # Filtra opções validando se o código existe (ignora linhas de cabeçalho perdidas na busca)
        top_i = process.extract(desc_limpa_proj, df_banco_i['Desc_Limpa'].dropna(), scorer=fuzz.WRatio, limit=10)
        candidatos_i = "\n".join([f"{df_banco_i.iat[idx, col_cod_bi]} | {df_banco_i.iat[idx, col_desc_bi]} | {df_banco_i.iat[idx, col_und_bi]}" for _, _, idx in top_i if pd.notna(df_banco_i.iat[idx, col_cod_bi])])
        
        match = analisar_com_gemini(desc_proj, und_proj, candidatos_i, chave_api)
        origem = "Banco_I"
        
        if not match:
            top_p = process.extract(desc_limpa_proj, df_banco_p['Desc_Limpa'].dropna(), scorer=fuzz.WRatio, limit=10)
            candidatos_p = "\n".join([f"{df_banco_p.iat[idx, col_cod_bp]} | {df_banco_p.iat[idx, col_desc_bp]} | {df_banco_p.iat[idx, col_und_bp]}" for _, _, idx in top_p if pd.notna(df_banco_p.iat[idx, col_cod_bp])])
            match = analisar_com_gemini(desc_proj, und_proj, candidatos_p, chave_api)
            origem = "Banco_P"
            
        if match and len(match) == 3:
            servicos_unicos[chave] = [origem, match[0].strip(), match[1].strip(), match[2].strip()]
        else:
            servicos_unicos[chave] = ['Não Encontrado', '', '', '']
            
        barra_progresso.progress((i + 1) / total_servicos)

    st.success("Análise Concluída! Inserindo os dados de volta na sua planilha...")

    file_proj.seek(0)
    wb = load_workbook(file_proj)
    ws = wb.active
    max_col = ws.max_column

    cabecalhos = ['Origem_Match', 'Codigo_Sugerido', 'Descricao_Banco', 'Unidade_Banco']
    linha_excel_cabecalho = row_cab_proj + 1 # openpyxl usa base 1 (linha 1, não 0)
    
    # Escreve os novos cabeçalhos exatamente na mesma linha onde estão os antigos
    for j, cabecalho in enumerate(cabecalhos, start=1):
        ws.cell(row=linha_excel_cabecalho, column=max_col + j, value=cabecalho)

    col_excel_desc = col_desc_proj + 1
    col_excel_und = col_und_proj + 1

    # Percorre o arquivo original preenchendo as colunas vazias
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
        file_name="Planilha_Projeto_Finalizada.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
    )