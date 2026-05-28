import os
import sys
import site
import streamlit as st
import pandas as pd
import numpy as np
import plotly.express as px
from datetime import datetime
import warnings
import unicodedata
import io
import zipfile
import tempfile
import re
from docxtpl import DocxTemplate, RichText

try:
    if hasattr(site, 'getsitepackages'):
        for p in site.getsitepackages():
            sys32_dir = os.path.join(p, 'pywin32_system32')
            if os.path.exists(sys32_dir):
                os.environ['PATH'] = sys32_dir + ';' + os.environ.get('PATH', '')
                sys.path.insert(0, sys32_dir)
                break
except Exception:
    pass

PDF_HABILITADO = False
try:
    import pythoncom
    from docx2pdf import convert
    PDF_HABILITADO = True
except ImportError:
    PDF_HABILITADO = False

warnings.filterwarnings('ignore')

st.set_page_config(page_title="Dashboard RH e Faturamento", layout="wide")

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
            transition: transform 0.2s ease; 
        }
        [data-testid="stMetric"]:hover {
            transform: translateY(-3px); 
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
            transition: transform 0.2s ease; 
        }
        [data-testid="stMetric"]:hover {
            transform: translateY(-3px); 
            border-left: 4px solid #00ff88 !important; 
        }
        [data-testid="stMetricLabel"] * { color: #586069 !important; }
        [data-testid="stMetricValue"] { color: #24292e !important; }
    </style>
    """, unsafe_allow_html=True)

def padronizar_unidade(texto):
    if pd.isna(texto) or texto == '': return "OUTROS / NÃO INFORMADA"
    t = str(texto).strip().upper()
    t_norm = ''.join(c for c in unicodedata.normalize('NFD', t) if unicodedata.category(c) != 'Mn')
    
    if 'OLHOS' in t_norm: return 'CLINICA DE OLHOS'
    elif 'SOS' in t_norm: return 'HV SOS'
    elif 'HOSPITAL' in t_norm: return 'HOSPITAL VISÃO'
    elif 'PRIME' in t_norm or 'LIV' in t_norm or 'MALL' in t_norm: return 'PRIME LIV MALL'
    elif 'CLINICA' in t_norm: return 'CLINICA VISÃO'
        
    return t

def texto_pdf(texto):
    if pd.isna(texto): return ""
    return unicodedata.normalize('NFKD', str(texto)).encode('ASCII', 'ignore').decode('utf-8').upper()

def limpar_nome_exibicao(nome):
    if pd.isna(nome): return ""
    return re.sub(r'(?i)\s*\(\s*s[aá]bado\s*\)', '', str(nome)).strip()

CAMINHO_TEMPLATE_WORD_COLABORADOR = r"C:\Users\user\Downloads\dados_metas_Hospital_Visao\Template_relatorio\template_metas.docx"
CAMINHO_TEMPLATE_WORD_UNIDADE = r"C:\Users\user\Downloads\dados_metas_Hospital_Visao\Template_relatorio\template_metas_unidades.docx"

st.sidebar.divider()
st.sidebar.header("Upload Arquivos")
arquivo_cadastro = st.sidebar.file_uploader("Cadastro de Funcionários (.xlsx)", type=["xlsx"])
arquivo_rh = st.sidebar.file_uploader("Planilha de RH (.xlsx)", type=["xlsx"])
arquivo_fat = st.sidebar.file_uploader("Base de Faturamento e Metas", type=["xlsx"])

map_unidades_dyn = {}
map_cargos_dyn = {}

if arquivo_cadastro:
    try:
        doc_cad = pd.read_excel(arquivo_cadastro)
        doc_cad['Nome_Norm'] = doc_cad['Funcionário'].astype(str).str.strip().str.lower()
        
        def norm_cargo(c):
            c_str = str(c).strip().upper()
            return 'G' if c_str.startswith('G') else 'C'
            
        doc_cad['Cargo_Norm'] = doc_cad['Cargo'].apply(norm_cargo)
        map_unidades_dyn = dict(zip(doc_cad['Nome_Norm'], doc_cad['Unidade']))
        map_cargos_dyn = dict(zip(doc_cad['Nome_Norm'], doc_cad['Cargo_Norm']))
    except Exception as e:
        st.sidebar.error("Erro no arquivo de Cadastro.")

df_fat_global = pd.DataFrame()
df_metas_global = pd.DataFrame()

if arquivo_fat:
    try:
        arquivo_fat.seek(0)
        xls_fat_global = pd.ExcelFile(arquivo_fat)
        if 'Base_Faturamento' in xls_fat_global.sheet_names and 'Base_Metas' in xls_fat_global.sheet_names:
            df_fat_global = pd.read_excel(xls_fat_global, sheet_name='Base_Faturamento')
            df_metas_global = pd.read_excel(xls_fat_global, sheet_name='Base_Metas')
        else:
            df_fat_global = pd.read_excel(xls_fat_global, sheet_name=0)
            df_metas_global = pd.read_excel(xls_fat_global, sheet_name=1)

        df_fat_global['Unidade'] = df_fat_global['Unidade'].apply(padronizar_unidade)
        df_metas_global['Unidade'] = df_metas_global['Unidade'].apply(padronizar_unidade)
    except Exception as e:
        st.sidebar.error(f"Erro na base de Faturamento: {e}")

@st.cache_data
def carregar_dados_rh(arquivo, map_unid):
    df = pd.read_excel(arquivo)
    df = df.dropna(subset=['NOME DO COLABORADOR'])
    df = df[df['NOME DO COLABORADOR'].astype(str).str.strip().str.lower() != 'total']
    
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

st.sidebar.divider()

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

    if not df_fat_global.empty:
        unidades_disponiveis = sorted(df_fat_global['Unidade'].dropna().unique())
    else:
        unidades_disponiveis = sorted(df_rh['UNIDADE'].unique())

    filtro_unidade = st.sidebar.multiselect("Filtrar por Unidade", options=unidades_disponiveis, default=unidades_disponiveis)

    df_filtrado = df_rh.copy()
    if filtro_ano: df_filtrado = df_filtrado[df_filtrado['DATA'].dt.year.isin(filtro_ano)]
    if filtro_mes: df_filtrado = df_filtrado[df_filtrado['DATA'].dt.month.isin(filtro_mes)]
    if filtro_unidade: df_filtrado = df_filtrado[df_filtrado['UNIDADE'].isin(filtro_unidade)]
else:
    df_filtrado = pd.DataFrame()

st.title("Gestão de Resultados")

aba_graficos, aba_dados, aba_bonificacao, aba_relatorios, aba_faturamento, aba_analise_metas = st.tabs([
    "Visão Gráfica", "Base de Dados", "Bonificação", "Relatórios e Holerites", "Faturamento e Metas", "Análise de Metas"
])

with aba_graficos:
    if not arquivo_rh: st.info("Faça o upload da planilha de RH.")
    elif df_filtrado.empty: st.warning("Nenhum dado encontrado.")
    else:
        df_filtrado['Faltas Acumuladas'] = df_filtrado['FALTAS'] + df_filtrado['falta por ausência']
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
        
        col_graf1, col_graf2 = st.columns(2)
        with col_graf1:
            df_faltas_agrup = df_filtrado.groupby('UNIDADE')['Faltas Acumuladas'].sum().reset_index()
            fig_faltas = px.bar(df_faltas_agrup, x='UNIDADE', y='Faltas Acumuladas', title='Faltas Totais por Unidade', color='UNIDADE', text_auto='.0f')
            fig_faltas.update_traces(textposition='outside')
            fig_faltas.update_layout(
                plot_bgcolor='rgba(0,0,0,0)', paper_bgcolor='rgba(0,0,0,0)',
                xaxis_title="", yaxis_title="",
                showlegend=False
            )
            fig_faltas.update_xaxes(showgrid=False)
            fig_faltas.update_yaxes(showgrid=False, showticklabels=False)
            st.plotly_chart(fig_faltas, use_container_width=True)

        with col_graf2:
            df_filtrado['Status Bônus'] = np.where(df_filtrado['% Bônus'] == 0, 'Sem Bônus (0%)', np.where(df_filtrado['% Bônus'] >= 1, 'Bônus Integral (100%)', 'Bônus Proporcional'))
            fig_bonus = px.pie(df_filtrado['Status Bônus'].value_counts().reset_index(), names='Status Bônus', values='count', title='Proporção de Bônus', hole=0.4)
            fig_bonus.update_layout(plot_bgcolor='rgba(0,0,0,0)', paper_bgcolor='rgba(0,0,0,0)')
            st.plotly_chart(fig_bonus, use_container_width=True)

with aba_dados:
    st.subheader("Lista Detalhada")
    if arquivo_rh and not df_filtrado.empty:
        df_exibicao = df_filtrado.copy()
        
        df_exibicao['NOME DO COLABORADOR'] = df_exibicao['NOME DO COLABORADOR'].apply(limpar_nome_exibicao)
        df_exibicao = df_exibicao.sort_values('NOME DO COLABORADOR')
        
        df_exibicao['FÉRIAS'] = df_exibicao['FÉRIAS'].dt.strftime('%d/%m/%Y').fillna('')
        df_exibicao['fim de férias'] = df_exibicao['fim de férias'].dt.strftime('%d/%m/%Y').fillna('')
        df_exibicao['% Bônus'] = (df_exibicao['% Bônus'] * 100).round(1).astype(str).str.replace('.', ',') + '%'
        colunas_finais = ['NOME DO COLABORADOR', 'UNIDADE', 'FALTAS', 'AUSÊNCIAS EM FRAÇÃO DE HORAS', 'FÉRIAS', 'fim de férias', 'DIAS FÉRIAS', 'falta por ausência', 'total trabalhado', '% Bônus', 'observação']
        st.dataframe(df_exibicao[colunas_finais], use_container_width=True, hide_index=True)

with aba_bonificacao:
    st.subheader("Quadro de Metas e Bônus")
    if not arquivo_cadastro or not arquivo_rh or not arquivo_fat:
        st.info("Carregue as 3 planilhas para calcular.")
    elif not df_filtrado.empty and not df_fat_global.empty:
        try:
            df_fat = df_fat_global.copy()
            df_metas = df_metas_global.copy()
            
            col_peso1, col_peso2 = st.columns(2)
            peso_c = col_peso1.number_input("Peso Colaborador (C)", value=1.0, step=0.1)
            peso_g = col_peso2.number_input("Peso Gestor (G)", value=1.2, step=0.1)
            
            st.divider()
            
            col_tx1, col_tx2 = st.columns(2)
            taxa_realistica = col_tx1.number_input("% Bônus (Meta Realística)", value=1.0, step=0.5, format="%.1f") / 100.0
            taxa_aspiracional = col_tx2.number_input("% Bônus (Meta Aspiracional)", value=1.5, step=0.5, format="%.1f") / 100.0

            st.divider()
            
            datas_disponiveis = sorted(df_fat['Data da Coleta'].unique().tolist(), key=lambda x: datetime.strptime(x, '%d/%m/%Y'))
            col_sel1, col_sel2, col_sel3, col_sel4 = st.columns(4)
            data_meta = col_sel1.selectbox("Calcular com base na coleta de:", datas_disponiveis, index=len(datas_disponiveis)-1)
            
            df_fat_meta = df_fat[df_fat['Data da Coleta'] == data_meta].copy()
            df_fat_meta['Mês/Ano'] = df_fat_meta['Mês'].astype(str) + '/' + df_fat_meta['Ano'].astype(str)
            
            meses_map_ordem = {'Janeiro': 1, 'Fevereiro': 2, 'Março': 3, 'Abril': 4, 'Maio': 5, 'Junho': 6, 'Julho': 7, 'Agosto': 8, 'Setembro': 9, 'Outubro': 10, 'Novembro': 11, 'Dezembro': 12}
            def sort_mes_ano(ma):
                m, a = ma.split('/')
                return int(a) * 100 + meses_map_ordem.get(m, 0)
                
            meses_disp = sorted(df_fat_meta['Mês/Ano'].unique().tolist(), key=sort_mes_ano)
            idx_mes = len(meses_disp) - 1
            mes_meta = col_sel2.selectbox("Mês para Cálculo (Faturamento):", meses_disp, index=idx_mes)

            tipos_fat = df_fat_meta['Tipo de Faturamento'].unique().tolist()
            idx_tipo = tipos_fat.index('Total') if 'Total' in tipos_fat else 0
            tipo_fat_sel = col_sel3.selectbox("Tipo de Faturamento:", tipos_fat, index=idx_tipo)

            tipos_metas_disp = df_metas['Tipo de Meta'].dropna().unique().tolist()
            tipo_meta_sel = col_sel4.selectbox("Tipo de Meta:", tipos_metas_disp, index=0)

            df_fat_atual = df_fat_meta[(df_fat_meta['Mês/Ano'] == mes_meta) & (df_fat_meta['Tipo de Faturamento'] == tipo_fat_sel)]
            fat_por_unidade = df_fat_atual.groupby('Unidade')['Valor Faturado (R$)'].sum().reset_index()
            
            df_metas_filtrada = df_metas[df_metas['Tipo de Meta'] == tipo_meta_sel].drop_duplicates(subset=['Unidade'], keep='last')

            df_metas_mes = pd.merge(df_metas_filtrada, fat_por_unidade, on='Unidade', how='left')
            df_metas_mes['Valor Faturado (R$)'] = df_metas_mes['Valor Faturado (R$)'].fillna(0)
            
            condicoes = [
                df_metas_mes['Valor Faturado (R$)'] >= df_metas_mes['Meta Aspiracional (R$)'],
                df_metas_mes['Valor Faturado (R$)'] >= df_metas_mes['Meta Realística (R$)']
            ]
            df_metas_mes['Status Meta'] = np.select(condicoes, ['Bonus aspiracional', 'Bonus realistica'], default='Não bateu Meta')
            df_metas_mes['% Aplicado'] = np.select(condicoes, [float(taxa_aspiracional), float(taxa_realistica)], default=0.0)
            df_metas_mes['Montante a Distribuir (R$)'] = df_metas_mes['Valor Faturado (R$)'] * df_metas_mes['% Aplicado']
            
            if not df_filtrado.empty:
                df_rh_mes = df_filtrado.sort_values('DATA').drop_duplicates(subset=['NOME DO COLABORADOR'], keep='last')
            else:
                df_rh_mes = pd.DataFrame()
            
            calc_df = df_rh_mes[['NOME DO COLABORADOR', 'UNIDADE', '% Bônus']].copy()
            calc_df.rename(columns={'% Bônus': 'Proporção Bônus'}, inplace=True)
            calc_df['Apto (0 ou 1)'] = np.where(calc_df['Proporção Bônus'] > 0, 1, 0)
            calc_df['Cargo (C/G)'] = calc_df['NOME DO COLABORADOR'].astype(str).str.strip().str.lower().map(map_cargos_dyn).fillna('C')
            calc_df['Peso Aplicado'] = np.where(calc_df['Cargo (C/G)'] == 'G', peso_g, peso_c) * calc_df['Apto (0 ou 1)'] * calc_df['Proporção Bônus']
            
            resumo_unidade = calc_df.groupby('UNIDADE').agg(
                qt_colaborador=('Cargo (C/G)', lambda x: ((x == 'C') & (calc_df.loc[x.index, 'Apto (0 ou 1)'] == 1)).sum()),
                qt_gestor=('Cargo (C/G)', lambda x: ((x == 'G') & (calc_df.loc[x.index, 'Apto (0 ou 1)'] == 1)).sum()),
                COTA_TOTAL=('Peso Aplicado', 'sum')
            ).reset_index()
            
            df_resumo_final = pd.merge(df_metas_mes, resumo_unidade, left_on='Unidade', right_on='UNIDADE', how='left')
            df_resumo_final['Valor da cota'] = np.where(df_resumo_final['COTA_TOTAL'] > 0, df_resumo_final['Montante a Distribuir (R$)'] / df_resumo_final['COTA_TOTAL'], 0)
            
            df_final_pessoas = pd.merge(calc_df, df_resumo_final[['Unidade', 'Valor da cota']], left_on='UNIDADE', right_on='Unidade', how='left')
            df_final_pessoas['Valor da Bonificação'] = df_final_pessoas['Peso Aplicado'] * df_final_pessoas['Valor da cota'].fillna(0)
            
            df_final_pessoas = df_final_pessoas.drop_duplicates(subset=['NOME DO COLABORADOR'], keep='last')
            
            st.session_state['df_final_pessoas'] = df_final_pessoas
            st.session_state['df_resumo_final'] = df_resumo_final
            st.session_state['mes_meta'] = mes_meta
            
            st.markdown("### Resumo Metas Visão")
            st.dataframe(df_resumo_final[['Unidade', 'Valor Faturado (R$)', '% Aplicado', 'Montante a Distribuir (R$)', 'Valor da cota', 'Status Meta', 'qt_colaborador', 'qt_gestor', 'COTA_TOTAL']].style.format({'Valor Faturado (R$)': 'R$ {:,.2f}', '% Aplicado': '{:.1%}', 'Montante a Distribuir (R$)': 'R$ {:,.2f}', 'Valor da cota': 'R$ {:,.2f}', 'qt_colaborador': '{:.0f}', 'qt_gestor': '{:.0f}', 'COTA_TOTAL': '{:.2f}'}), use_container_width=True, hide_index=True)

        except Exception as e:
            st.error(f"Erro no processamento. Detalhe: {e}")

with aba_relatorios:
    st.subheader("Emissão de Relatórios e Holerites (.DOCX e .PDF)")
    
    if not PDF_HABILITADO:
        st.warning("⚠️ O Windows bloqueou a ferramenta de conversão para PDF na sua máquina. Apenas o download em Word (DOCX) está disponível no momento.")
    
    if 'df_final_pessoas' not in st.session_state or st.session_state['df_final_pessoas'].empty:
        st.warning("⚠️ Calcule os bônus na aba anterior primeiro.")
    else:
        df_final_pessoas_rel = st.session_state['df_final_pessoas'].copy()
        
        df_final_pessoas_rel['Nome_Limpo_Ordenacao'] = df_final_pessoas_rel['NOME DO COLABORADOR'].apply(limpar_nome_exibicao)
        df_final_pessoas_rel = df_final_pessoas_rel.sort_values('Nome_Limpo_Ordenacao')
        
        mes_meta_rel = st.session_state['mes_meta']
        df_resumo_final_rel = st.session_state['df_resumo_final']
        
        modo_relatorio = st.radio("Selecione a Visão:", ["Por Colaborador (Holerite)", "Por Unidade (Fechamento)"], horizontal=True)
        
        def obter_contexto_funcionario(dados):
            return {
                "nome_colaborador": limpar_nome_exibicao(dados['NOME DO COLABORADOR']),
                "nome_unidade": dados['UNIDADE'],
                "mes_referencia": mes_meta_rel,
                "status_meta": "APTO AO BÔNUS" if dados['Apto (0 ou 1)'] == 1 else "INAPTO (FALTAS)",
                "valor_cota": f"{dados['Valor da cota']:,.2f}",
                "valor_bonus": f"{dados['Valor da Bonificação']:,.2f}"
            }

        def obter_contexto_unidade(resumo, colaboradores):
            percentual_limpo = float(resumo['% Aplicado']) * 100 if pd.notna(resumo['% Aplicado']) else 0
            
            df_c = colaboradores[colaboradores['Cargo (C/G)'] == 'C'].drop_duplicates(subset=['NOME DO COLABORADOR']).copy()
            df_g = colaboradores[colaboradores['Cargo (C/G)'] == 'G'].drop_duplicates(subset=['NOME DO COLABORADOR']).copy()
            
            soma_c = df_c['Valor da Bonificação'].sum()
            soma_g = df_g['Valor da Bonificação'].sum()
            
            def formata_valor(v):
                return f"{v:,.2f}" if v > 0 else "-"

            rt_nomes_c = RichText()
            rt_valores_c = RichText()
            for i, (_, row) in enumerate(df_c.iterrows()):
                rt_nomes_c.add(limpar_nome_exibicao(row['NOME DO COLABORADOR']))
                rt_valores_c.add(f"R$ {formata_valor(row['Valor da Bonificação'])}")
                if i < len(df_c) - 1:
                    rt_nomes_c.add("\n")
                    rt_valores_c.add("\n")

            rt_nomes_g = RichText()
            rt_valores_g = RichText()
            for i, (_, row) in enumerate(df_g.iterrows()):
                rt_nomes_g.add(limpar_nome_exibicao(row['NOME DO COLABORADOR']))
                rt_valores_g.add(f"R$ {formata_valor(row['Valor da Bonificação'])}")
                if i < len(df_g) - 1:
                    rt_nomes_g.add("\n")
                    rt_valores_g.add("\n")

            return {
                "nome_unidade": resumo['Unidade'],
                "mes_referencia": mes_meta_rel,
                "valor_percentual_bonus": f"{percentual_limpo:.0f}%",
                "valor_total_bonus": f"{resumo['Montante a Distribuir (R$)']:,.2f}",
                "valor_cota": f"{resumo['Valor da cota']:,.2f}",
                "status_meta": resumo['Status Meta'],
                "nomes_c": rt_nomes_c,
                "valores_c": rt_valores_c,
                "total_c": f"{soma_c:,.2f}",
                "nomes_g": rt_nomes_g,
                "valores_g": rt_valores_g,
                "total_g": f"{soma_g:,.2f}",
                "total_geral": f"{(soma_c + soma_g):,.2f}"
            }

        if modo_relatorio == "Por Colaborador (Holerite)":
            if not os.path.exists(CAMINHO_TEMPLATE_WORD_COLABORADOR):
                st.error(f"⚠️ Template Word não encontrado: {CAMINHO_TEMPLATE_WORD_COLABORADOR}")
                st.stop()
                
            col_selecao, col_download_todos = st.columns([2, 2])
            lista_funcionarios = df_final_pessoas_rel['NOME DO COLABORADOR'].unique().tolist()
            funcionario_selecionado = col_selecao.selectbox("Escolha o Colaborador:", lista_funcionarios)
            dados_func = df_final_pessoas_rel[df_final_pessoas_rel['NOME DO COLABORADOR'] == funcionario_selecionado].iloc[0]
            
            st.divider()
            html_cartao = f"""
            <div style="background-color: white; padding: 20px; border-radius: 10px; border: 2px solid #e1e4e8; max-width: 600px; margin: auto;">
                <h3 style="color: #0984e3; margin-top: 0;">Pré-visualização dos Dados</h3>
                <b>Nome:</b> {limpar_nome_exibicao(dados_func['NOME DO COLABORADOR'])}<br>
                <b>Unidade:</b> {dados_func['UNIDADE']}<br>
                <b>Mês:</b> {mes_meta_rel}<br>
                <b>Status:</b> {'APTO' if dados_func['Apto (0 ou 1)'] == 1 else 'INAPTO'}<br>
                <div style="margin-top: 10px; background-color: #f1f2f6; padding: 10px; border-radius: 5px;">
                    <h4 style="margin: 0; color: #2d3436;">Bônus: {dados_func['Valor da Bonificação']:,.2f}</h4>
                </div>
            </div>
            """
            st.markdown(html_cartao, unsafe_allow_html=True)
            st.markdown("<br>", unsafe_allow_html=True)
            
            col_ind1, col_ind2 = st.columns(2)
            doc_f = DocxTemplate(CAMINHO_TEMPLATE_WORD_COLABORADOR)
            doc_f.render(obter_contexto_funcionario(dados_func))
            buf_f_word = io.BytesIO()
            doc_f.save(buf_f_word)
            col_ind1.download_button(
                label="📄 Baixar Holerite Word (.docx)",
                data=buf_f_word.getvalue(),
                file_name=f"Holerite_{texto_pdf(dados_func['NOME DO COLABORADOR']).replace(' ', '_')}.docx",
                mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document"
            )
            
            if PDF_HABILITADO:
                with tempfile.TemporaryDirectory() as td:
                    w_path = os.path.join(td, "temp.docx")
                    p_path = os.path.join(td, "temp.pdf")
                    doc_f.save(w_path)
                    
                    if col_ind2.button("📕 Gerar Holerite PDF (.pdf)"):
                        with st.spinner("Gerando PDF..."):
                            pythoncom.CoInitialize() 
                            try:
                                convert(w_path, p_path)
                            finally:
                                pythoncom.CoUninitialize()
                            
                            with open(p_path, "rb") as f:
                                pdf_bytes = f.read()
                            
                            st.download_button(
                                label="📥 Clique aqui para Baixar seu PDF",
                                data=pdf_bytes,
                                file_name=f"Holerite_{texto_pdf(dados_func['NOME DO COLABORADOR']).replace(' ', '_')}.pdf",
                                mime="application/pdf",
                                type="primary"
                            )

            col_todos1, col_todos2 = col_download_todos.columns(2)
            
            if col_todos1.button("📦 Gerar ZIP de TODOS em Word"):
                with st.spinner("Gerando Words..."):
                    zip_w_buf = io.BytesIO()
                    with zipfile.ZipFile(zip_w_buf, "a", zipfile.ZIP_DEFLATED, False) as zip_file:
                        for idx, linha in df_final_pessoas_rel.iterrows():
                            doc_l = DocxTemplate(CAMINHO_TEMPLATE_WORD_COLABORADOR)
                            doc_l.render(obter_contexto_funcionario(linha))
                            b = io.BytesIO()
                            doc_l.save(b)
                            zip_file.writestr(f"Holerite_{texto_pdf(linha['NOME DO COLABORADOR']).replace(' ', '_')}.docx", b.getvalue())
                st.download_button("📥 Baixar ZIP (Word)", zip_w_buf.getvalue(), f"Holerites_Word_{mes_meta_rel.replace('/','-')}.zip", "application/zip", type="primary")

            if PDF_HABILITADO and col_todos2.button("📦 Gerar ZIP de TODOS em PDF"):
                with st.spinner("Convertendo lote para PDF (isso pode levar um minuto)..."):
                    with tempfile.TemporaryDirectory() as td:
                        for idx, linha in df_final_pessoas_rel.iterrows():
                            doc_l = DocxTemplate(CAMINHO_TEMPLATE_WORD_COLABORADOR)
                            doc_l.render(obter_contexto_funcionario(linha))
                            nome_f = texto_pdf(linha['NOME DO COLABORADOR']).replace(' ', '_')
                            doc_l.save(os.path.join(td, f"Holerite_{nome_f}.docx"))
                        
                        pythoncom.CoInitialize()
                        try:
                            convert(td)
                        finally:
                            pythoncom.CoUninitialize()
                        
                        zip_p_buf = io.BytesIO()
                        with zipfile.ZipFile(zip_p_buf, "a", zipfile.ZIP_DEFLATED, False) as zip_file:
                            for arquivo in os.listdir(td):
                                if arquivo.endswith(".pdf"):
                                    with open(os.path.join(td, arquivo), "rb") as f:
                                        zip_file.writestr(arquivo, f.read())
                    st.download_button("📥 Baixar ZIP (PDF)", zip_p_buf.getvalue(), f"Holerites_PDF_{mes_meta_rel.replace('/','-')}.zip", "application/zip", type="primary")
                        
        elif modo_relatorio == "Por Unidade (Fechamento)":
            if not os.path.exists(CAMINHO_TEMPLATE_WORD_UNIDADE):
                st.error(f"⚠️ Template Word não encontrado: {CAMINHO_TEMPLATE_WORD_UNIDADE}")
                st.stop()
                
            col_selecao, col_download_lote = st.columns([2, 2])
            unidades_alvo = ["HOSPITAL VISÃO", "CLINICA VISÃO", "HV SOS", "CLINICA DE OLHOS", "PRIME LIV MALL"]
            unidade_selecionada = col_selecao.selectbox("Escolha a Unidade:", unidades_alvo)
            
            dados_unidade = df_resumo_final_rel[df_resumo_final_rel['Unidade'] == unidade_selecionada].iloc[0]
            colaboradores_unidade = df_final_pessoas_rel[df_final_pessoas_rel['UNIDADE'] == unidade_selecionada].copy()
            
            st.divider()
            
            col_uni1, col_uni2 = st.columns(2)
            doc_u = DocxTemplate(CAMINHO_TEMPLATE_WORD_UNIDADE)
            doc_u.render(obter_contexto_unidade(dados_unidade, colaboradores_unidade))
            buf_u_word = io.BytesIO()
            doc_u.save(buf_u_word)
            col_uni1.download_button(
                label=f"📄 Gerar Word de Fechamento",
                data=buf_u_word.getvalue(),
                file_name=f"Fechamento_{texto_pdf(unidade_selecionada).replace(' ', '_')}.docx",
                mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document"
            )
            
            if PDF_HABILITADO:
                with tempfile.TemporaryDirectory() as td:
                    w_path = os.path.join(td, "temp.docx")
                    p_path = os.path.join(td, "temp.pdf")
                    doc_u.save(w_path)
                    
                    if col_uni2.button("📕 Gerar PDF de Fechamento"):
                        with st.spinner("Gerando PDF..."):
                            pythoncom.CoInitialize()
                            try:
                                convert(w_path, p_path)
                            finally:
                                pythoncom.CoUninitialize()
                                
                            with open(p_path, "rb") as f:
                                pdf_u_bytes = f.read()
                            
                            st.download_button(
                                label="📥 Clique aqui para Baixar seu PDF",
                                data=pdf_u_bytes,
                                file_name=f"Fechamento_{texto_pdf(unidade_selecionada).replace(' ', '_')}.pdf",
                                mime="application/pdf",
                                type="primary"
                            )

            col_lote1, col_lote2 = col_download_lote.columns(2)
            
            if col_lote1.button("📦 ZIP Unidades em Word"):
                with st.spinner("Gerando Words corporativos..."):
                    zip_u_w = io.BytesIO()
                    with zipfile.ZipFile(zip_u_w, "a", zipfile.ZIP_DEFLATED, False) as zip_file:
                        for unid in unidades_alvo:
                            resumo_u = df_resumo_final_rel[df_resumo_final_rel['Unidade'] == unid]
                            if not resumo_u.empty:
                                doc_l = DocxTemplate(CAMINHO_TEMPLATE_WORD_UNIDADE)
                                doc_l.render(obter_contexto_unidade(resumo_u.iloc[0], df_final_pessoas_rel[df_final_pessoas_rel['UNIDADE'] == unid]))
                                b = io.BytesIO()
                                doc_l.save(b)
                                zip_file.writestr(f"Fechamento_{texto_pdf(unid).replace(' ', '_')}.docx", b.getvalue())
                st.download_button("📥 Baixar Lote Word", zip_u_w.getvalue(), f"Fechamentos_Unidades_Word_{mes_meta_rel.replace('/','-')}.zip", "application/zip", type="primary")

            if PDF_HABILITADO and col_lote2.button("📦 ZIP Unidades em PDF"):
                with st.spinner("Convertendo lote corporativo para PDF..."):
                    with tempfile.TemporaryDirectory() as td:
                        for unid in unidades_alvo:
                            resumo_u = df_resumo_final_rel[df_resumo_final_rel['Unidade'] == unid]
                            if not resumo_u.empty:
                                doc_l = DocxTemplate(CAMINHO_TEMPLATE_WORD_UNIDADE)
                                doc_l.render(obter_contexto_unidade(resumo_u.iloc[0], df_final_pessoas_rel[df_final_pessoas_rel['UNIDADE'] == unid]))
                                doc_l.save(os.path.join(td, f"Fechamento_{texto_pdf(unid).replace(' ', '_')}.docx"))
                        
                        pythoncom.CoInitialize()
                        try:
                            convert(td)
                        finally:
                            pythoncom.CoUninitialize()
                        
                        zip_u_p = io.BytesIO()
                        with zipfile.ZipFile(zip_u_p, "a", zipfile.ZIP_DEFLATED, False) as zip_file:
                            for arquivo in os.listdir(td):
                                if arquivo.endswith(".pdf"):
                                    with open(os.path.join(td, arquivo), "rb") as f:
                                        zip_file.writestr(arquivo, f.read())
                    st.download_button("📥 Baixar Lote PDF", zip_u_p.getvalue(), f"Fechamentos_Unidades_PDF_{mes_meta_rel.replace('/','-')}.zip", "application/zip", type="primary")

with aba_faturamento:
    st.subheader("Auditoria de Faturamento e Metas")
    if not df_fat_global.empty:
        try:
            df_fat = df_fat_global.copy()
            df_metas = df_metas_global.copy()
            
            datas_disponiveis = sorted(df_fat['Data da Coleta'].unique().tolist(), key=lambda x: datetime.strptime(x, '%d/%m/%Y'))
            
            if len(datas_disponiveis) >= 2:
                col1, col2 = st.columns(2)
                data_antiga = col1.selectbox("Coleta Anterior:", datas_disponiveis, index=0)
                data_nova = col2.selectbox("Coleta Atual:", datas_disponiveis, index=len(datas_disponiveis)-1)
                if data_antiga != data_nova:
                    df_compare = df_fat[df_fat['Data da Coleta'].isin([data_antiga, data_nova])].copy()
                    df_compare['Mês/Ano'] = df_compare['Mês'].astype(str) + '/' + df_compare['Ano'].astype(str)
                    pivot = pd.pivot_table(df_compare, values='Valor Faturado (R$)', index=['Unidade', 'Tipo de Faturamento', 'Mês/Ano'], columns='Data da Coleta', aggfunc='sum', fill_value=0).reset_index()
                    pivot['Variação (R$)'] = pivot[data_nova] - pivot[data_antiga]
                    st.dataframe(pivot.style.format({data_antiga: "R$ {:,.2f}", data_nova: "R$ {:,.2f}", 'Variação (R$)': "R$ {:,.2f}"}), use_container_width=True, hide_index=True)
        except Exception as e:
            st.error(f"Erro: {e}")

with aba_analise_metas:
    st.subheader("Análise Evolutiva de Metas vs Realizado")
    
    if df_fat_global.empty:
        st.info("Carregue a Base de Faturamento e Metas no menu lateral para visualizar esta análise.")
    else:
        try:
            df_fat_a = df_fat_global.copy()
            df_metas_a = df_metas_global.copy()
            
            unidades_alvo = ["CLINICA VISÃO", "HOSPITAL VISÃO", "HV SOS", "CLINICA DE OLHOS", "PRIME LIV MALL"]
            df_fat_a = df_fat_a[df_fat_a['Unidade'].isin(unidades_alvo)]
            df_metas_a = df_metas_a[df_metas_a['Unidade'].isin(unidades_alvo)]
            
            col_filt1, col_filt2 = st.columns(2)
            
            tipos_fat_a = df_fat_a['Tipo de Faturamento'].dropna().unique().tolist()
            idx_tf = tipos_fat_a.index('Total') if 'Total' in tipos_fat_a else 0
            tipo_fat_sel_a = col_filt1.selectbox("Filtrar Tipo de Faturamento:", tipos_fat_a, index=idx_tf, key='tf_analise')
            
            tipos_metas_a = df_metas_a['Tipo de Meta'].dropna().unique().tolist()
            tipo_meta_sel_a = col_filt2.selectbox("Filtrar Tipo de Meta:", tipos_metas_a, index=0, key='tm_analise')
            
            ultima_coleta = sorted(df_fat_a['Data da Coleta'].unique().tolist(), key=lambda x: datetime.strptime(x, '%d/%m/%Y'))[-1]
            df_fat_recente = df_fat_a[(df_fat_a['Data da Coleta'] == ultima_coleta) & (df_fat_a['Tipo de Faturamento'] == tipo_fat_sel_a)].copy()
            
            df_fat_recente['Mês/Ano'] = df_fat_recente['Mês'].astype(str) + '/' + df_fat_recente['Ano'].astype(str)
            
            fat_agrupado = df_fat_recente.groupby(['Unidade', 'Mês/Ano'])['Valor Faturado (R$)'].sum().reset_index()
            
            metas_aplicaveis = df_metas_a[df_metas_a['Tipo de Meta'] == tipo_meta_sel_a].drop_duplicates(subset=['Unidade'], keep='last')
            
            df_analise = pd.merge(fat_agrupado, metas_aplicaveis[['Unidade', 'Meta Realística (R$)', 'Meta Aspiracional (R$)']], on='Unidade', how='left')
            df_analise['Meta Realística (R$)'] = df_analise['Meta Realística (R$)'].fillna(0)
            df_analise['Meta Aspiracional (R$)'] = df_analise['Meta Aspiracional (R$)'].fillna(0)
            
            df_analise['Diferença Realística (R$)'] = df_analise['Valor Faturado (R$)'] - df_analise['Meta Realística (R$)']
            df_analise['% Realística'] = np.where(df_analise['Meta Realística (R$)'] > 0, (df_analise['Valor Faturado (R$)'] / df_analise['Meta Realística (R$)']) - 1, 0)
            
            df_analise['Diferença Aspiracional (R$)'] = df_analise['Valor Faturado (R$)'] - df_analise['Meta Aspiracional (R$)']
            df_analise['% Aspiracional'] = np.where(df_analise['Meta Aspiracional (R$)'] > 0, (df_analise['Valor Faturado (R$)'] / df_analise['Meta Aspiracional (R$)']) - 1, 0)
            
            condicoes_st = [
                df_analise['Valor Faturado (R$)'] >= df_analise['Meta Aspiracional (R$)'],
                df_analise['Valor Faturado (R$)'] >= df_analise['Meta Realística (R$)']
            ]
            df_analise['Status Atingimento'] = np.select(condicoes_st, ['Aspiracional Atingida 🏆', 'Realística Atingida ✅'], default='Não Atingida ❌')
            
            colunas_mostrar = [
                'Unidade', 'Mês/Ano', 'Valor Faturado (R$)', 
                'Meta Realística (R$)', 'Diferença Realística (R$)', '% Realística', 
                'Meta Aspiracional (R$)', 'Diferença Aspiracional (R$)', '% Aspiracional', 
                'Status Atingimento'
            ]
            df_mostrar = df_analise[colunas_mostrar].copy()
            
            st.markdown(f"**Dados extraídos com base na coleta de:** {ultima_coleta}")
            
            def color_negatives(val):
                if pd.isna(val) or isinstance(val, str): return ''
                color = '#ff4b4b' if val < 0 else '#00ff88'
                return f'color: {color}'
                
            styled_df = df_mostrar.style.format({
                'Valor Faturado (R$)': 'R$ {:,.2f}',
                'Meta Realística (R$)': 'R$ {:,.2f}',
                'Diferença Realística (R$)': 'R$ {:,.2f}',
                '% Realística': '{:,.1%}',
                'Meta Aspiracional (R$)': 'R$ {:,.2f}',
                'Diferença Aspiracional (R$)': 'R$ {:,.2f}',
                '% Aspiracional': '{:,.1%}'
            })
            
            if hasattr(styled_df, 'map'):
                styled_df = styled_df.map(color_negatives, subset=['Diferença Realística (R$)', '% Realística', 'Diferença Aspiracional (R$)', '% Aspiracional'])
            else:
                styled_df = styled_df.applymap(color_negatives, subset=['Diferença Realística (R$)', '% Realística', 'Diferença Aspiracional (R$)', '% Aspiracional'])
                
            st.dataframe(styled_df, use_container_width=True, hide_index=True)
            
            st.divider()
            st.markdown("### Visualização de Faturamento vs Meta (Realística)")
            
            fig_analise = px.bar(df_analise, x='Unidade', y=['Valor Faturado (R$)', 'Meta Realística (R$)'],
                                 barmode='group', facet_col='Mês/Ano', facet_col_wrap=2,
                                 title="Faturamento e Metas ao longo dos meses",
                                 text_auto='.0f',
                                 color_discrete_sequence=['#6c5ce7', '#00cec9'])
            
            fig_analise.update_traces(textposition='outside')
            
            fig_analise.update_layout(
                plot_bgcolor='rgba(0,0,0,0)', paper_bgcolor='rgba(0,0,0,0)',
                legend_title_text='',
                margin=dict(t=60, l=10, r=10, b=10)
            )
            
            fig_analise.for_each_yaxis(lambda y: y.update(showgrid=False, showticklabels=False, title=''))
            fig_analise.for_each_xaxis(lambda x: x.update(showgrid=False, title=''))
            
            st.plotly_chart(fig_analise, use_container_width=True)
            
        except Exception as e:
            st.error(f"Erro ao processar análise de metas: {e}")