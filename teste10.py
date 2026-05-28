import streamlit as st
import pandas as pd
import numpy as np
import plotly.express as px
from datetime import datetime
import warnings
import unicodedata
import io
import zipfile
from fpdf import FPDF
import os

warnings.filterwarnings('ignore')

st.set_page_config(page_title="Dashboard RH e Faturamento", layout="wide")

# 0. INJEÇÃO DE CSS DINÂMICO
st.sidebar.header("Tema do App")
tema_app = st.sidebar.radio("Escolha o visual", ["Escuro (Dark)", "Claro (Light)"], horizontal=True)

if tema_app == "Escuro (Dark)":
    st.markdown("""
    <style>
        .stApp { background-color: #0e1117 !important; }
        [data-testid="stHeader"] { background-color: rgba(0,0,0,0) !important; }
        [data-testid="stSidebar"] > div:first-child { background-color: #161b22 !important; }
        .stApp p, .stApp h1, .stApp h2, .stApp h3, .stApp h4, .stApp h5, .stApp h6, .stApp label, .stApp span {
            color: #fafafa !important;
        }
        div[data-baseweb="select"] > div { background-color: #21262d !important; border: 1px solid #30363d !important; color: white !important; }
        div[data-baseweb="popover"] > div, ul[data-baseweb="menu"] { background-color: #21262d !important; color: white !important; border: 1px solid #30363d !important; }
        li[data-baseweb="menu-item"] { color: white !important; background-color: transparent !important; }
        li[data-baseweb="menu-item"]:hover { background-color: #30363d !important; }
        
        div[data-baseweb="input"] { background-color: #21262d !important; border: 1px solid #30363d !important; }
        div[data-baseweb="input"] > div { background-color: transparent !important; }
        div[data-baseweb="input"] input { color: #ffffff !important; background-color: transparent !important; -webkit-text-fill-color: #ffffff !important; }
        div[data-baseweb="input"] button { color: #ffffff !important; }
        
        [data-testid="stFileUploadDropzone"] { background-color: #21262d !important; border: 1px dashed #3498db !important; }
        [data-testid="stFileUploadDropzone"] * { color: #fafafa !important; }
        [data-testid="stFileUploadDropzone"] button { background-color: #161b22 !important; color: #ffffff !important; border: 1px solid #3498db !important; }
        
        [data-testid="stUploadedFile"] { background-color: #21262d !important; border: 1px solid #30363d !important; border-radius: 5px; }
        [data-testid="stUploadedFile"] * { color: #ffffff !important; }
        [data-testid="stUploadedFile"] button svg { fill: #ffffff !important; }

        span[data-baseweb="tag"] { background-color: #3498db !important; color: white !important; border: none !important;}
        [data-testid="stDataFrame"] { filter: invert(0.9) hue-rotate(180deg); border-radius: 8px;}
        
        [data-testid="stMetric"] {
            background-color: #161b22 !important; 
            border: 1px solid #21262d !important; 
            border-left: 4px solid #3498db !important; 
            padding: 15px 20px !important; 
            border-radius: 8px !important; 
            box-shadow: 0 4px 6px rgba(0,0,0,0.4) !important; 
            transition: transform 0.2s ease, box-shadow 0.2s ease; 
        }
        [data-testid="stMetric"]:hover {
            transform: translateY(-3px); 
            box-shadow: 0 6px 12px rgba(52, 152, 219, 0.25) !important; 
            border-left: 4px solid #00ff88 !important; 
        }
        [data-testid="stMetricLabel"] * { color: #8b949e !important; }
        [data-testid="stMetricValue"] { color: #ffffff !important; }
        
        .stButton > button, [data-testid="stDownloadButton"] > button {
            background-color: #161b22 !important;
            border: 1px solid #3498db !important;
            color: #ffffff !important;
        }
        .stButton > button *, [data-testid="stDownloadButton"] > button * {
            color: #ffffff !important;
        }
        .stButton > button:hover, [data-testid="stDownloadButton"] > button:hover {
            background-color: #3498db !important;
            border-color: #3498db !important;
        }
        .stButton > button:hover *, [data-testid="stDownloadButton"] > button:hover * {
            color: #ffffff !important;
        }
    </style>
    """, unsafe_allow_html=True)
else:
    st.markdown("""
    <style>
        .stApp { background-color: #f4f6f9 !important; }
        [data-testid="stHeader"] { background-color: rgba(0,0,0,0) !important; }
        [data-testid="stSidebar"] > div:first-child { background-color: #ffffff !important; }
        .stApp p, .stApp h1, .stApp h2, .stApp h3, .stApp h4, .stApp h5, .stApp h6, .stApp label, .stApp span {
            color: #212529 !important;
        }
        [data-testid="stMetric"] {
            background-color: #ffffff !important; 
            border: 1px solid #e1e4e8 !important; 
            border-left: 4px solid #3498db !important; 
            padding: 15px 20px !important; 
            border-radius: 8px !important; 
            box-shadow: 0 4px 6px rgba(0,0,0,0.05) !important; 
            transition: transform 0.2s ease, box-shadow 0.2s ease; 
        }
        [data-testid="stMetric"]:hover {
            transform: translateY(-3px); 
            box-shadow: 0 6px 12px rgba(52, 152, 219, 0.2) !important; 
            border-left: 4px solid #00ff88 !important; 
        }
        [data-testid="stMetricLabel"] * { color: #586069 !important; }
        [data-testid="stMetricValue"] { color: #24292e !important; }
    </style>
    """, unsafe_allow_html=True)


# 1. FUNÇÕES AUXILIARES E PREPARAÇÃO DO PDF
def padronizar_unidade(texto):
    if pd.isna(texto) or texto == '': return "OUTROS / NÃO INFORMADA"
    
    t = str(texto).strip().upper()
    t_norm = ''.join(c for c in unicodedata.normalize('NFD', t) if unicodedata.category(c) != 'Mn')
    
    if 'TOTAL' in t_norm and 'CLINICA' in t_norm: 
        return 'CLÍNICA VISÃO total'
    elif 'OLHOS' in t_norm: 
        return 'CLINICA DE OLHOS'
    elif 'CLINICA' in t_norm: 
        return 'CLINICA VISÃO'
    elif 'HOSPITAL' in t_norm: 
        return 'HOSPITAL VISÃO'
    elif 'SOS' in t_norm: 
        return 'SOS'
    elif 'PRIME' in t_norm: 
        return 'PRIME LIV MALL'
        
    return t

def texto_pdf(texto):
    if pd.isna(texto): return ""
    return unicodedata.normalize('NFKD', str(texto)).encode('ASCII', 'ignore').decode('utf-8').upper()


# 2. CARREGAMENTO DOS DADOS DINÂMICOS DA BARRA LATERAL
st.sidebar.divider()
st.sidebar.header("Upload Arquivos")
arquivo_cadastro = st.sidebar.file_uploader("Cadastro de Funcionários (.xlsx)", type=["xlsx"])
arquivo_rh = st.sidebar.file_uploader("Planilha de RH (.xlsx)", type=["xlsx"])
arquivo_fat = st.sidebar.file_uploader("Planilha Tratada Faturamento (.xlsx)", type=["xlsx"])

# Lógica Dinâmica para Mapeamento de Cargo e Unidade
map_unidades_dyn = {}
map_cargos_dyn = {}

if arquivo_cadastro:
    try:
        df_cad = pd.read_excel(arquivo_cadastro)
        df_cad['Nome_Norm'] = df_cad['Funcionário'].astype(str).str.strip().str.lower()
        
        # Normaliza o texto que vier do Excel (Gestor ou Colaborador) para C ou G no motor matemático
        def norm_cargo(c):
            c_str = str(c).strip().upper()
            return 'G' if c_str.startswith('G') else 'C'
            
        df_cad['Cargo_Norm'] = df_cad['Cargo'].apply(norm_cargo)
        
        map_unidades_dyn = dict(zip(df_cad['Nome_Norm'], df_cad['Unidade']))
        map_cargos_dyn = dict(zip(df_cad['Nome_Norm'], df_cad['Cargo_Norm']))
    except Exception as e:
        st.sidebar.error("Erro no arquivo de Cadastro. Verifique as colunas 'Funcionário', 'Unidade' e 'Cargo'.")

st.sidebar.divider()

# 3. FUNÇÃO PARA LIMPEZA DA BASE DE RH
@st.cache_data
def carregar_dados_rh(arquivo, map_unid):
    df = pd.read_excel(arquivo)
    df = df.dropna(subset=['NOME DO COLABORADOR'])
    df = df[df['NOME DO COLABORADOR'].str.strip().str.lower() != 'total']
    
    colunas_renomear = {'AUSÊNCIAS': 'AUSÊNCIAS EM FRAÇÃO DE HORAS', 'Férias': 'FÉRIAS', 'Fim Férias': 'fim de férias'}
    df = df.rename(columns=colunas_renomear)
    nomes_limpos = df['NOME DO COLABORADOR'].astype(str).str.strip().str.lower()
    
    df['UNIDADE'] = nomes_limpos.map(map_unid).fillna('Outros / Não Informada')
    df['UNIDADE'] = df['UNIDADE'].apply(padronizar_unidade)

    if 'observação' not in df.columns:
        df['observação'] = ''
    df['observação'] = df['observação'].fillna('')

    def converter_para_numero(valor):
        if pd.isna(valor) or valor == '': return 0.0
        if isinstance(valor, str):
            try: return float(valor.strip().replace(',', '.'))
            except: return 0.0
        return float(valor)

    for col in ['FALTAS', 'AUSÊNCIAS EM FRAÇÃO DE HORAS']:
        df[col] = df[col].apply(converter_para_numero) if col in df.columns else 0.0
            
    for col_data in ['FÉRIAS', 'fim de férias']:
        df[col_data] = pd.to_datetime(df[col_data], errors='coerce', dayfirst=True) if col_data in df.columns else pd.NaT

    df['DIAS FÉRIAS'] = (df['fim de férias'] - df['FÉRIAS']).dt.days.fillna(0).astype(int)
    df['falta por ausência'] = np.where(df['AUSÊNCIAS EM FRAÇÃO DE HORAS'] >= 2.0, 1.0, 0.0)
    df['total trabalhado'] = (30 - df['DIAS FÉRIAS'] - df['FALTAS']).apply(lambda x: max(0, x))
    df['% Bônus'] = np.where((df['FALTAS'] + df['falta por ausência']) > 0, 0.0, df['total trabalhado'] / 30.0)

    if 'DATA' not in df.columns:
        df['DATA'] = datetime.now()
    return df

if arquivo_rh:
    df_rh = carregar_dados_rh(arquivo_rh, map_unidades_dyn)

    st.sidebar.header("Filtros RH")
    anos_na_base = list(df_rh['DATA'].dt.year.dropna().unique().astype(int))
    anos_disponiveis = sorted(list(set(anos_na_base + [2025, 2026])))
    filtro_ano = st.sidebar.multiselect("Filtrar por Ano", options=anos_disponiveis, default=[2025, 2026])
    
    meses_nomes = ['Janeiro', 'Fevereiro', 'Março', 'Abril', 'Maio', 'Junho', 'Julho', 'Agosto', 'Setembro', 'Outubro', 'Novembro', 'Dezembro']
    mes_map = {nome: i+1 for i, nome in enumerate(meses_nomes)}
    filtro_mes_nome = st.sidebar.multiselect("Filtrar por Mês", options=meses_nomes, default=meses_nomes)
    filtro_mes = [mes_map[m] for m in filtro_mes_nome]

    unidades_disponiveis = sorted(df_rh['UNIDADE'].unique())
    filtro_unidade = st.sidebar.multiselect("Filtrar por Unidade", options=unidades_disponiveis, default=unidades_disponiveis)

    df_filtrado = df_rh.copy()
    if filtro_ano: df_filtrado = df_filtrado[df_filtrado['DATA'].dt.year.isin(filtro_ano)]
    if filtro_mes: df_filtrado = df_filtrado[df_filtrado['DATA'].dt.month.isin(filtro_mes)]
    if filtro_unidade: df_filtrado = df_filtrado[df_filtrado['UNIDADE'].isin(filtro_unidade)]
else:
    df_filtrado = pd.DataFrame()

# 4. ABAS E INTERFACE
st.title("Gestão de Resultados")

aba_graficos, aba_dados, aba_bonificacao, aba_relatorios, aba_faturamento = st.tabs([
    "Visão Gráfica", "Base de Dados", "Bonificação", "Relatórios e PDFs", "Faturamento e Metas"
])

with aba_graficos:
    if not arquivo_rh: st.info("Faça o upload da planilha de RH.")
    elif df_filtrado.empty: st.warning("Nenhum dado encontrado.")
    else:
        df_filtrado['Faltas Acumuladas'] = df_filtrado['FALTAS'] + df_filtrado['falta por ausência']
        
        # Mapeando os cargos para o painel superior
        df_filtrado['Cargo_Classificado'] = df_filtrado['NOME DO COLABORADOR'].astype(str).str.strip().str.lower().map(map_cargos_dyn).fillna('C')
        
        total_pessoas = len(df_filtrado)
        total_c = len(df_filtrado[df_filtrado['Cargo_Classificado'] == 'C'])
        total_g = len(df_filtrado[df_filtrado['Cargo_Classificado'] == 'G'])
        
        aptos_bonus = len(df_filtrado[df_filtrado['% Bônus'] >= 1.0])
        perc_aptos = (aptos_bonus / total_pessoas) * 100 if total_pessoas > 0 else 0

        st.markdown("### Resumo do Período")
        kpi1, kpi2, kpi3, kpi4, kpi5 = st.columns(5)
        kpi1.metric("Total da Equipe", total_pessoas)
        kpi2.metric("Colaboradores (C)", total_c)
        kpi3.metric("Gestores (G)", total_g)
        kpi4.metric("Média de Faltas", f"{df_filtrado['Faltas Acumuladas'].mean():.1f}")
        kpi5.metric("Aptos ao Bônus", f"{perc_aptos:.1f}%")
        st.markdown("<br>", unsafe_allow_html=True)

        col_graf1, col_graf2 = st.columns(2)
        with col_graf1:
            fig_faltas = px.bar(df_filtrado.groupby('UNIDADE')['Faltas Acumuladas'].sum().reset_index(), x='UNIDADE', y='Faltas Acumuladas', title='Faltas Totais por Unidade', color='UNIDADE', text_auto='.1f')
            st.plotly_chart(fig_faltas, use_container_width=True)

        with col_graf2:
            df_filtrado['Status Bônus'] = np.where(df_filtrado['% Bônus'] == 0, 'Sem Bônus (0%)', np.where(df_filtrado['% Bônus'] >= 1, 'Bônus Integral (100%)', 'Bônus Proporcional'))
            fig_bonus = px.pie(df_filtrado['Status Bônus'].value_counts().reset_index(), names='Status Bônus', values='count', title='Proporção de Recebimento do Bônus', hole=0.4)
            st.plotly_chart(fig_bonus, use_container_width=True)
            
        st.divider()
        st.markdown("### Histórico Mensal de Faltas")
        
        # Cria a coluna Mês/Ano para plotagem
        df_filtrado['Mês/Ano'] = df_filtrado['DATA'].dt.strftime('%m/%Y')
        df_mensal = df_filtrado.groupby(['Mês/Ano', 'UNIDADE'])['Faltas Acumuladas'].sum().reset_index()
        
        # Ordenando cronologicamente para o gráfico
        df_mensal['Data_Sort'] = pd.to_datetime(df_mensal['Mês/Ano'], format='%m/%Y')
        df_mensal = df_mensal.sort_values('Data_Sort')
        
        fig_mensal = px.bar(
            df_mensal, 
            x='Mês/Ano', 
            y='Faltas Acumuladas', 
            color='UNIDADE', 
            barmode='group', 
            title='Número Total de Faltas Acumuladas por Mês',
            text_auto='.1f'
        )
        st.plotly_chart(fig_mensal, use_container_width=True)

with aba_dados:
    st.subheader("Lista Detalhada")
    if arquivo_rh and not df_filtrado.empty:
        df_exibicao = df_filtrado.copy()
        df_exibicao['FÉRIAS'] = df_exibicao['FÉRIAS'].dt.strftime('%d/%m/%Y').fillna('')
        df_exibicao['fim de férias'] = df_exibicao['fim de férias'].dt.strftime('%d/%m/%Y').fillna('')
        df_exibicao['% Bônus'] = (df_exibicao['% Bônus'] * 100).round(1).astype(str).str.replace('.', ',') + '%'
        colunas_finais = ['NOME DO COLABORADOR', 'UNIDADE', 'FALTAS', 'AUSÊNCIAS EM FRAÇÃO DE HORAS', 'FÉRIAS', 'fim de férias', 'DIAS FÉRIAS', 'falta por ausência', 'total trabalhado', '% Bônus', 'observação']
        st.dataframe(df_exibicao[colunas_finais], use_container_width=True, hide_index=True)

with aba_bonificacao:
    st.subheader("Quadro de Metas e Bônus")
    if not arquivo_cadastro:
        st.info("Para automatizar os cargos, anexe também a planilha de 'Cadastro de Funcionários'.")
    elif not arquivo_rh:
        st.info("Faça o upload da planilha de RH para iniciar.")
    elif not arquivo_fat:
        st.info("Para o cálculo, anexe também a Planilha Tratada de Faturamento.")
    elif not df_filtrado.empty:
        try:
            df_fat = pd.read_excel(arquivo_fat, sheet_name='Base_Faturamento')
            df_metas = pd.read_excel(arquivo_fat, sheet_name='Base_Metas')
            
            df_fat['Unidade'] = df_fat['Unidade'].apply(padronizar_unidade)
            df_metas['Unidade'] = df_metas['Unidade'].apply(padronizar_unidade)
            
            # --- CONFIGURAÇÕES BASE ---
            col_peso1, col_peso2 = st.columns(2)
            peso_c = col_peso1.number_input("Peso Colaborador (C)", value=1.0, step=0.1)
            peso_g = col_peso2.number_input("Peso Gestor (G)", value=1.2, step=0.1)
            
            st.divider()
            
            col_tx1, col_tx2 = st.columns(2)
            taxa_realistica = col_tx1.number_input("% Bônus (Meta Realística)", value=1.0, step=0.5, format="%.1f") / 100.0
            taxa_aspiracional = col_tx2.number_input("% Bônus (Meta Aspiracional)", value=1.5, step=0.5, format="%.1f") / 100.0

            st.divider()
            
            # --- SELEÇÃO DE METAS ---
            datas_disponiveis = sorted(df_fat['Data da Coleta'].unique().tolist())
            
            col_sel1, col_sel2, col_sel3, col_sel4 = st.columns(4)
            data_meta = col_sel1.selectbox("Calcular com base na coleta de:", datas_disponiveis, index=len(datas_disponiveis)-1, key="sel_coleta_bonus")
            
            df_fat_meta = df_fat[df_fat['Data da Coleta'] == data_meta].copy()
            df_fat_meta['Mês/Ano'] = df_fat_meta['Mês'].astype(str) + '/' + df_fat_meta['Ano'].astype(str)
            meses_disp = df_fat_meta['Mês/Ano'].unique().tolist()
            
            idx_mes = meses_disp.index('Janeiro/2026') if 'Janeiro/2026' in meses_disp else len(meses_disp)-1
            mes_meta = col_sel2.selectbox("Mês de Faturamento para Cálculo:", meses_disp, index=idx_mes, key="sel_mes_bonus")

            tipos_fat = df_fat_meta['Tipo de Faturamento'].unique().tolist()
            idx_tipo = tipos_fat.index('Total') if 'Total' in tipos_fat else 0
            tipo_fat_sel = col_sel3.selectbox("Tipo de Faturamento:", tipos_fat, index=idx_tipo, key="sel_tipo_bonus")

            tipos_metas_disp = df_metas['Tipo de Meta'].dropna().unique().tolist()
            tipo_meta_sel = col_sel4.selectbox("Tipo de Meta Aplicada:", tipos_metas_disp, index=0, key="sel_tipo_meta_calc")

            # --- CÁLCULO DE STATUS DE META ---
            df_fat_atual = df_fat_meta[(df_fat_meta['Mês/Ano'] == mes_meta) & (df_fat_meta['Tipo de Faturamento'] == tipo_fat_sel)]
            fat_por_unidade = df_fat_atual.groupby('Unidade')['Valor Faturado (R$)'].sum().reset_index()
            
            df_metas_filtrada = df_metas[df_metas['Tipo de Meta'] == tipo_meta_sel]

            df_metas_mes = pd.merge(df_metas_filtrada, fat_por_unidade, on='Unidade', how='left')
            df_metas_mes['Valor Faturado (R$)'] = df_metas_mes['Valor Faturado (R$)'].fillna(0)
            
            condicoes = [
                df_metas_mes['Valor Faturado (R$)'] >= df_metas_mes['Meta Aspiracional (R$)'],
                df_metas_mes['Valor Faturado (R$)'] >= df_metas_mes['Meta Realística (R$)']
            ]
            escolhas_status = ['Bonus aspiracional', 'Bonus realistica']
            escolhas_taxa = [taxa_aspiracional, taxa_realistica]
            
            df_metas_mes['Status Meta'] = np.select(condicoes, escolhas_status, default='Não bateu Meta')
            df_metas_mes['% Aplicado'] = np.select(condicoes, escolhas_taxa, default=0.0)
            df_metas_mes['Montante a Distribuir (R$)'] = df_metas_mes['Valor Faturado (R$)'] * df_metas_mes['% Aplicado']
            
            # --- PREPARAÇÃO DOS DADOS DOS COLABORADORES ---
            calc_df = df_filtrado[['NOME DO COLABORADOR', 'UNIDADE', '% Bônus']].copy()
            calc_df.rename(columns={'% Bônus': 'Proporção Bônus'}, inplace=True)
            
            calc_df['Apto (0 ou 1)'] = np.where(calc_df['Proporção Bônus'] > 0, 1, 0)
            calc_df['Cargo (C/G)'] = calc_df['NOME DO COLABORADOR'].astype(str).str.strip().str.lower().map(map_cargos_dyn).fillna('C')
            
            calc_df['Peso Aplicado'] = np.where(calc_df['Cargo (C/G)'] == 'G', peso_g, peso_c) * calc_df['Apto (0 ou 1)'] * calc_df['Proporção Bônus']
            
            # --- CÁLCULO DE PESSOAS E PONTOS ---
            resumo_unidade = calc_df.groupby('UNIDADE').agg(
                qt_colaborador=('Cargo (C/G)', lambda x: ((x == 'C') & (calc_df.loc[x.index, 'Apto (0 ou 1)'] == 1)).sum()),
                qt_gestor=('Cargo (C/G)', lambda x: ((x == 'G') & (calc_df.loc[x.index, 'Apto (0 ou 1)'] == 1)).sum()),
                COTA_TOTAL=('Peso Aplicado', 'sum')
            ).reset_index()
            
            df_resumo_final = pd.merge(df_metas_mes, resumo_unidade, left_on='Unidade', right_on='UNIDADE', how='left')
            
            df_resumo_final['qt_colaborador'] = df_resumo_final['qt_colaborador'].fillna(0)
            df_resumo_final['qt_gestor'] = df_resumo_final['qt_gestor'].fillna(0)
            df_resumo_final['COTA_TOTAL'] = df_resumo_final['COTA_TOTAL'].fillna(0)
            
            df_resumo_final['Valor da cota'] = np.where(df_resumo_final['COTA_TOTAL'] > 0, df_resumo_final['Montante a Distribuir (R$)'] / df_resumo_final['COTA_TOTAL'], 0)
            
            # --- RATEIO POR PESSOA ---
            df_final_pessoas = pd.merge(calc_df, df_resumo_final[['Unidade', 'Valor da cota']], left_on='UNIDADE', right_on='Unidade', how='left')
            df_final_pessoas['Valor da Bonificação'] = df_final_pessoas['Peso Aplicado'] * df_final_pessoas['Valor da cota'].fillna(0)
            
            # Salvando estado para Relatórios
            st.session_state['df_final_pessoas'] = df_final_pessoas
            st.session_state['df_resumo_final'] = df_resumo_final
            st.session_state['mes_meta'] = mes_meta
            
            # --- EXIBIÇÃO: RESUMO METAS (COM ZEROS CORRIGIDOS) ---
            st.markdown("### Resumo Metas Visão")
            
            tabela_resumo_exib = df_resumo_final[['Unidade', 'Valor Faturado (R$)', '% Aplicado', 'Montante a Distribuir (R$)', 'Valor da cota', 'Status Meta', 'qt_colaborador', 'qt_gestor', 'COTA_TOTAL']].copy()
            total_fat = tabela_resumo_exib['Valor Faturado (R$)'].sum()
            total_boni = tabela_resumo_exib['Montante a Distribuir (R$)'].sum()
            
            st.dataframe(
                tabela_resumo_exib.style.format({
                    'Valor Faturado (R$)': 'R$ {:,.2f}',
                    '% Aplicado': '{:.1%}',
                    'Montante a Distribuir (R$)': 'R$ {:,.2f}',
                    'Valor da cota': 'R$ {:,.2f}',
                    'qt_colaborador': '{:.0f}',  # Remove os decimais indesejados
                    'qt_gestor': '{:.0f}',
                    'COTA_TOTAL': '{:.2f}'
                }),
                use_container_width=True, hide_index=True
            )
            
            col_t1, col_t2 = st.columns(2)
            col_t1.metric("Faturamento Total Apurado", f"R$ {total_fat:,.2f}")
            col_t2.metric("Bonificação Total Distribuída", f"R$ {total_boni:,.2f}")
            
            st.divider()
            
            # --- EXIBIÇÃO: TABELA ÚNICA E CONSOLIDADA ---
            st.markdown("### Tabela Consolidada de Rateio")
            
            # Prepara a tabela bonita para a tela (sem atrapalhar a matemática original do session_state)
            df_display = df_final_pessoas[['NOME DO COLABORADOR', 'UNIDADE', 'Cargo (C/G)', 'Apto (0 ou 1)', 'Proporção Bônus', 'Valor da Bonificação']].copy()
            df_display.columns = ['Funcionário', 'Unidade', 'Cargo', 'Apto', 'Proporção Bônus', 'Valor da Bonificação']
            
            # Formatações Visuais Amigáveis
            df_display['Cargo'] = df_display['Cargo'].map({'C': 'Colaborador', 'G': 'Gestor'})
            df_display['Apto'] = df_display['Apto'].map({1: 'Sim', 0: 'Não'})
            
            st.dataframe(
                df_display.style.format({
                    'Proporção Bônus': '{:.2f}',
                    'Valor da Bonificação': 'R$ {:,.2f}'
                }),
                use_container_width=True, hide_index=True
            )

        except Exception as e:
            st.error(f"Erro ao processar as planilhas. Detalhe: {e}")

with aba_relatorios:
    st.subheader("Emissão de Relatórios e Holerites de Bônus")
    
    if 'df_final_pessoas' not in st.session_state or st.session_state['df_final_pessoas'].empty:
        st.warning("⚠️ Carregue as 3 planilhas (Cadastro, RH e Faturamento) para visualizar relatórios.")
    else:
        df_final_pessoas_rel = st.session_state['df_final_pessoas']
        mes_meta_rel = st.session_state['mes_meta']
        df_resumo_final_rel = st.session_state['df_resumo_final']
        
        modo_relatorio = st.radio("Selecione o tipo de relatório:", ["Visão por Colaborador", "Visão por Unidade"], horizontal=True)
        
        if modo_relatorio == "Visão por Colaborador":
            col_selecao, col_download_todos = st.columns([3, 1])
            
            lista_funcionarios = sorted(df_final_pessoas_rel['NOME DO COLABORADOR'].unique())
            funcionario_selecionado = col_selecao.selectbox("Escolha o Colaborador:", lista_funcionarios)
            
            dados_func = df_final_pessoas_rel[df_final_pessoas_rel['NOME DO COLABORADOR'] == funcionario_selecionado].iloc[0]
            
            st.divider()
            
            cor_status = "#00b894" if dados_func['Valor da Bonificação'] > 0 else "#d63031"
            html_cartao = f"""
            <div style="background-color: white; padding: 30px; border-radius: 10px; border: 2px solid #e1e4e8; color: #2d3436; max-width: 800px; margin: auto;">
                <h2 style="color: #0984e3; margin-top: 0; text-transform: uppercase;">Programa de Metas e Bonificação</h2>
                <hr style="border: 1px solid #dfe6e9;">
                <table style="width: 100%; font-size: 18px;">
                    <tr>
                        <td style="color: #0984e3; font-weight: bold; width: 30%;">COLABORADOR:</td>
                        <td style="text-transform: uppercase;"><b>{dados_func['NOME DO COLABORADOR']}</b></td>
                    </tr>
                    <tr>
                        <td style="color: #0984e3; font-weight: bold;">UNIDADE:</td>
                        <td>{dados_func['UNIDADE']}</td>
                    </tr>
                    <tr>
                        <td style="color: #0984e3; font-weight: bold;">MÊS REFERÊNCIA:</td>
                        <td>{mes_meta_rel}</td>
                    </tr>
                </table>
                <br>
                <div style="background-color: {cor_status}; color: white; padding: 15px; border-radius: 5px; margin-bottom: 10px; display: flex; justify-content: space-between;">
                    <b>STATUS:</b> 
                    <span>{'APTO AO BÔNUS' if dados_func['Apto (0 ou 1)'] == 1 else 'INAPTO (Faltas/Ausências)'}</span>
                </div>
                <div style="background-color: #0984e3; color: white; padding: 15px; border-radius: 5px; margin-bottom: 10px; display: flex; justify-content: space-between;">
                    <b>VALOR DA COTA (UNIDADE):</b> 
                    <span>R$ {dados_func['Valor da cota']:,.2f}</span>
                </div>
                <div style="background-color: #0984e3; color: white; padding: 15px; border-radius: 5px; display: flex; justify-content: space-between; font-size: 20px;">
                    <b>VALOR TOTAL DO SEU BÔNUS:</b> 
                    <b>R$ {dados_func['Valor da Bonificação']:,.2f}</b>
                </div>
            </div>
            """
            st.markdown(html_cartao, unsafe_allow_html=True)
            st.markdown("<br>", unsafe_allow_html=True)
            
            def gerar_pdf_funcionario(dados):
                pdf = FPDF()
                pdf.add_page()
                
                # --- INSERÇÃO DAS LOGOS ---
                # logo_empresa na esquerda, logo_hospital na direita
                if os.path.exists("logo_empresa.png"):
                    pdf.image("logo_empresa.png", x=10, y=8, w=30)
                if os.path.exists("logo_hospital.png"):
                    pdf.image("logo_hospital.png", x=170, y=8, w=30)
                
                # Desce o cursor para o título
                pdf.set_y(35)
                # --------------------------

                pdf.set_font("Arial", 'B', 16)
                pdf.set_text_color(0, 168, 168)
                pdf.cell(200, 10, txt="PROGRAMA DE METAS E BONIFICACAO", ln=True, align='C')
                
                pdf.ln(10)
                pdf.set_font("Arial", 'B', 12)
                pdf.set_text_color(0, 0, 0)
                
                pdf.cell(50, 10, txt="COLABORADOR:", border=0)
                pdf.set_font("Arial", '', 12)
                pdf.cell(100, 10, txt=texto_pdf(dados['NOME DO COLABORADOR']), border=0, ln=True)
                
                pdf.set_font("Arial", 'B', 12)
                pdf.cell(50, 10, txt="UNIDADE:", border=0)
                pdf.set_font("Arial", '', 12)
                pdf.cell(100, 10, txt=texto_pdf(dados['UNIDADE']), border=0, ln=True)
                
                pdf.set_font("Arial", 'B', 12)
                pdf.cell(50, 10, txt="MES REFERENCIA:", border=0)
                pdf.set_font("Arial", '', 12)
                pdf.cell(100, 10, txt=texto_pdf(mes_meta_rel), border=0, ln=True)
                
                pdf.ln(10)
                
                pdf.set_font("Arial", 'B', 12)
                pdf.set_fill_color(0, 168, 168)
                pdf.set_text_color(255, 255, 255)
                
                status = "APTO AO BONUS" if dados['Apto (0 ou 1)'] == 1 else "INAPTO (FALTAS)"
                pdf.cell(95, 10, txt=f"STATUS: {status}", border=0, fill=True)
                pdf.cell(10, 10, txt="", border=0) 
                pdf.cell(85, 10, txt=f"COTA: R$ {dados['Valor da cota']:,.2f}", border=0, fill=True, ln=True)
                
                pdf.ln(5)
                pdf.set_font("Arial", 'B', 14)
                pdf.cell(190, 15, txt=f"VALOR TOTAL DO BONUS: R$ {dados['Valor da Bonificação']:,.2f}", border=0, fill=True, align='C', ln=True)
                
                return bytes(pdf.output())

            col_btn1, col_btn2 = st.columns(2)
            pdf_bytes = gerar_pdf_funcionario(dados_func)
            col_btn1.download_button(
                label=f"📄 Baixar PDF Individual",
                data=pdf_bytes,
                file_name=f"Bonus_{texto_pdf(dados_func['NOME DO COLABORADOR']).replace(' ', '_')}.pdf",
                mime="application/pdf"
            )
            
            with col_download_todos:
                if st.button("📦 Gerar ZIP com TODOS os PDFs"):
                    with st.spinner("Gerando PDFs... isso pode levar alguns segundos."):
                        zip_buffer = io.BytesIO()
                        with zipfile.ZipFile(zip_buffer, "a", zipfile.ZIP_DEFLATED, False) as zip_file:
                            for index, linha in df_final_pessoas_rel.iterrows():
                                pdf_individual_bytes = gerar_pdf_funcionario(linha)
                                nome_arquivo = f"Bonus_{texto_pdf(linha['NOME DO COLABORADOR']).replace(' ', '_')}.pdf"
                                zip_file.writestr(nome_arquivo, pdf_individual_bytes)
                        
                        st.download_button(
                            label="📥 Baixar ZIP Completo",
                            data=zip_buffer.getvalue(),
                            file_name=f"Todos_Bonus_{mes_meta_rel.replace('/','-')}.zip",
                            mime="application/zip",
                            type="primary"
                        )
                        
        elif modo_relatorio == "Visão por Unidade":
            unidades_com_equipe = sorted(df_final_pessoas_rel['UNIDADE'].unique())
            unidade_selecionada = st.selectbox("Escolha a Unidade para visualizar o fechamento:", unidades_com_equipe)
            
            st.divider()
            
            dados_unidade = df_resumo_final_rel[df_resumo_final_rel['Unidade'] == unidade_selecionada].iloc[0]
            colaboradores_unidade = df_final_pessoas_rel[df_final_pessoas_rel['UNIDADE'] == unidade_selecionada].copy()
            
            col_k1, col_k2, col_k3 = st.columns(3)
            col_k1.metric("Montante a Distribuir", f"R$ {dados_unidade['Montante a Distribuir (R$)']:,.2f}")
            col_k2.metric("Valor da Cota Base", f"R$ {dados_unidade['Valor da cota']:,.2f}")
            col_k3.metric("Status Fechamento Meta", dados_unidade['Status Meta'])
            
            # Aqui também aplicamos a tradução visual para a tela
            colaboradores_unidade_exib = colaboradores_unidade.copy()
            colaboradores_unidade_exib['Cargo (C/G)'] = colaboradores_unidade_exib['Cargo (C/G)'].map({'C': 'Colaborador', 'G': 'Gestor'})
            colaboradores_unidade_exib['Apto (0 ou 1)'] = colaboradores_unidade_exib['Apto (0 ou 1)'].map({1: 'Sim', 0: 'Não'})
            
            st.dataframe(
                colaboradores_unidade_exib[['NOME DO COLABORADOR', 'Cargo (C/G)', 'Apto (0 ou 1)', 'Proporção Bônus', 'Valor da Bonificação']].style.format({
                    'Valor da Bonificação': 'R$ {:,.2f}',
                    'Proporção Bônus': '{:.2f}'
                }), use_container_width=True, hide_index=True
            )
            
            def gerar_pdf_fechamento_unidade(resumo, colaboradores):
                pdf = FPDF()
                pdf.add_page()
                
                # --- INSERÇÃO DAS LOGOS ---
                # logo_empresa na esquerda, logo_hospital na direita
                if os.path.exists("logo_empresa.png"):
                    pdf.image("logo_empresa.png", x=10, y=8, w=30)
                if os.path.exists("logo_hospital.png"):
                    pdf.image("logo_hospital.png", x=170, y=8, w=30)
                
                # Desce o cursor para o título
                pdf.set_y(35)
                # --------------------------

                pdf.set_font("Arial", 'B', 16)
                pdf.set_text_color(0, 168, 168)
                pdf.cell(200, 10, txt=f"FECHAMENTO METAS - {texto_pdf(resumo['Unidade'])}", ln=True, align='C')
                
                pdf.ln(8)
                pdf.set_font("Arial", 'B', 11)
                pdf.set_text_color(0, 0, 0)
                pdf.cell(60, 8, txt="MES DE REFERENCIA:", border=0)
                pdf.set_font("Arial", '', 11)
                pdf.cell(100, 8, txt=texto_pdf(mes_meta_rel), border=0, ln=True)
                
                pdf.set_font("Arial", 'B', 11)
                pdf.cell(60, 8, txt="STATUS DA META:", border=0)
                pdf.set_font("Arial", '', 11)
                pdf.cell(100, 8, txt=texto_pdf(resumo['Status Meta']), border=0, ln=True)
                
                pdf.set_font("Arial", 'B', 11)
                pdf.cell(60, 8, txt="MONTANTE RATEADO:", border=0)
                pdf.set_font("Arial", '', 11)
                pdf.cell(100, 8, txt=f"R$ {resumo['Montante a Distribuir (R$)']:,.2f}", border=0, ln=True)
                
                pdf.ln(5)
                pdf.set_font("Arial", 'B', 12)
                pdf.set_fill_color(0, 168, 168)
                pdf.set_text_color(255, 255, 255)
                pdf.cell(105, 8, txt="COLABORADOR", border=1, fill=True)
                pdf.cell(40, 8, txt="STATUS", border=1, align='C', fill=True)
                pdf.cell(45, 8, txt="VALOR (R$)", border=1, align='C', fill=True, ln=True)
                
                pdf.set_font("Arial", '', 10)
                pdf.set_text_color(0, 0, 0)
                
                for idx, row in colaboradores.iterrows():
                    status_colab = "APTO" if row['Apto (0 ou 1)'] == 1 else "INAPTO"
                    nome = texto_pdf(row['NOME DO COLABORADOR'])
                    if len(nome) > 45: nome = nome[:42] + "..."
                    
                    pdf.cell(105, 8, txt=nome, border=1)
                    pdf.cell(40, 8, txt=status_colab, border=1, align='C')
                    pdf.cell(45, 8, txt=f"R$ {row['Valor da Bonificação']:,.2f}", border=1, align='R', ln=True)
                
                return bytes(pdf.output())

            pdf_unidade_bytes = gerar_pdf_fechamento_unidade(dados_unidade, colaboradores_unidade)
            st.download_button(
                label=f"📄 Gerar PDF de Fechamento - {unidade_selecionada}",
                data=pdf_unidade_bytes,
                file_name=f"Fechamento_{texto_pdf(unidade_selecionada).replace(' ', '_')}.pdf",
                mime="application/pdf",
                type="primary"
            )

with aba_faturamento:
    st.subheader("Auditoria de Faturamento e Metas")
    
    if arquivo_fat:
        try:
            df_fat = pd.read_excel(arquivo_fat, sheet_name='Base_Faturamento')
            df_metas = pd.read_excel(arquivo_fat, sheet_name='Base_Metas')
            
            df_fat['Unidade'] = df_fat['Unidade'].apply(padronizar_unidade)
            df_metas['Unidade'] = df_metas['Unidade'].apply(padronizar_unidade)
            
            st.divider()
            st.markdown("### 1. Auditoria de Variação")
            
            datas_disponiveis = sorted(df_fat['Data da Coleta'].unique().tolist())
            
            if len(datas_disponiveis) >= 2:
                col1, col2 = st.columns(2)
                data_antiga = col1.selectbox("Coleta Anterior:", datas_disponiveis, index=0)
                data_nova = col2.selectbox("Coleta Atual:", datas_disponiveis, index=len(datas_disponiveis)-1)
                
                tipos_fat_var = df_fat['Tipo de Faturamento'].unique().tolist()
                filtro_tipo_var = st.multiselect("Filtrar por Tipo de Faturamento (Variação):", tipos_fat_var, default=tipos_fat_var)
                
                if data_antiga != data_nova:
                    df_compare = df_fat[df_fat['Data da Coleta'].isin([data_antiga, data_nova])].copy()
                    if filtro_tipo_var:
                        df_compare = df_compare[df_compare['Tipo de Faturamento'].isin(filtro_tipo_var)]
                        
                    df_compare['Mês/Ano'] = df_compare['Mês'].astype(str) + '/' + df_compare['Ano'].astype(str)
                    
                    pivot = pd.pivot_table(
                        df_compare, 
                        values='Valor Faturado (R$)', 
                        index=['Unidade', 'Tipo de Faturamento', 'Mês/Ano'], 
                        columns='Data da Coleta', 
                        aggfunc='sum', 
                        fill_value=0
                    ).reset_index()
                    
                    pivot['Variação (R$)'] = pivot[data_nova] - pivot[data_antiga]
                    
                    def colorir_variacao(val):
                        if pd.isna(val) or val == 0: return 'color: gray'
                        elif val > 0: return 'color: #00ff88; font-weight: bold'
                        else: return 'color: #ff4b4b; font-weight: bold'

                    st.dataframe(
                        pivot.style.map(colorir_variacao, subset=['Variação (R$)'])
                                   .format({data_antiga: "R$ {:,.2f}", data_nova: "R$ {:,.2f}", 'Variação (R$)': "R$ {:,.2f}"}),
                        use_container_width=True, hide_index=True
                    )
                else:
                    st.info("Selecione datas diferentes para a análise de variação.")
            else:
                st.info("O arquivo possui apenas uma data de coleta. Adicione coletas futuras para visualizar a variação.")

            st.divider()
            st.markdown("### 2. Verificação de Atingimento de Metas")
            
            col_m1, col_m2, col_m3 = st.columns(3)
            data_meta = col_m1.selectbox("Avaliar Metas com dados da coleta de:", datas_disponiveis, index=len(datas_disponiveis)-1)
            
            df_fat_meta = df_fat[df_fat['Data da Coleta'] == data_meta].copy()
            df_fat_meta['Mês/Ano'] = df_fat_meta['Mês'].astype(str) + '/' + df_fat_meta['Ano'].astype(str)
            meses_disp = df_fat_meta['Mês/Ano'].unique().tolist()
            
            idx_mes = meses_disp.index('Fevereiro/2026') if 'Fevereiro/2026' in meses_disp else len(meses_disp)-1
            mes_meta = col_m2.selectbox("Mês de Referência do Faturamento:", meses_disp, index=idx_mes)
            
            tipos_fat_m = df_fat_meta['Tipo de Faturamento'].unique().tolist()
            idx_tipo_m = tipos_fat_m.index('Total') if 'Total' in tipos_fat_m else 0
            tipo_fat_meta_sel = col_m3.selectbox("Tipo de Faturamento:", tipos_fat_m, index=idx_tipo_m, key="sel_tipo_meta_audit")
            
            df_fat_atual = df_fat_meta[(df_fat_meta['Mês/Ano'] == mes_meta) & (df_fat_meta['Tipo de Faturamento'] == tipo_fat_meta_sel)]
            fat_por_unidade = df_fat_atual.groupby('Unidade')['Valor Faturado (R$)'].sum().reset_index()
            
            df_resultado = pd.merge(df_metas, fat_por_unidade, on='Unidade', how='left')
            df_resultado['Valor Faturado (R$)'] = df_resultado['Valor Faturado (R$)'].fillna(0)
            
            condicoes = [
                df_resultado['Valor Faturado (R$)'] >= df_resultado['Meta Aspiracional (R$)'],
                df_resultado['Valor Faturado (R$)'] >= df_resultado['Meta Realística (R$)']
            ]
            escolhas = ['✅ Bateu Aspiracional', '⚠️ Bateu Realística']
            df_resultado['Status da Meta'] = np.select(condicoes, escolhas, default='❌ Não Atingiu')
            
            df_resultado = df_resultado[['Unidade', 'Tipo de Meta', 'Período', 'Meta Realística (R$)', 'Meta Aspiracional (R$)', 'Valor Faturado (R$)', 'Status da Meta']]
            
            st.dataframe(
                df_resultado.style.format({
                    'Meta Realística (R$)': 'R$ {:,.2f}',
                    'Meta Aspiracional (R$)': 'R$ {:,.2f}',
                    'Valor Faturado (R$)': 'R$ {:,.2f}'
                }),
                use_container_width=True, hide_index=True
            )

        except Exception as e:
            st.error(f"Erro ao processar o arquivo. Verifique se o formato está correto. Detalhe técnico: {e}")
    else:
        st.info("Para visualizar, anexe a Planilha Tratada de Faturamento na barra lateral.")