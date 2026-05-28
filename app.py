import streamlit as st
import pandas as pd
import numpy as np
import io
import os

# Configuração da Página
st.set_page_config(page_title="Gestão de Metas e Bônus - Visão", layout="wide", page_icon="🏥")

# Estilização para métricas
st.markdown("""
    <style>
    [data-testid="stMetricValue"] { font-size: 25px; }
    </style>
    """, unsafe_allow_html=True)

# =====================================================================
# CAMINHO DO ARQUIVO FIXO (AJUSTE SE NECESSÁRIO)
# =====================================================================
CAMINHO_ARQUIVO = r"C:\Users\user\Downloads\dados_metas_Hospital_Visao\Faltas_Dezembro2025_Extraido.xlsx"

# =====================================================================
# FUNÇÕES DE APOIO
# =====================================================================
@st.cache_data
def carregar_dados_base(caminho):
    xls = pd.ExcelFile(caminho)
    # Carrega a lista de faltas como base de colaboradores
    df = pd.read_excel(xls, sheet_name='lista de ausencias e faltas', skiprows=2)
    df.columns = df.columns.str.strip()
    return df

def tratar_horas(valor):
    if pd.isna(valor) or valor == "": return 0.0
    v = str(valor).strip()
    if ":" in v:
        try:
            h, m = v.split(':')
            return int(h) + (int(m) / 60.0)
        except: return 0.0
    try: return float(v)
    except: return 0.0

# =====================================================================
# INTERFACE - BARRA LATERAL (INPUTS MANUAIS DO EXCEL)
# =====================================================================
st.sidebar.header("💰 Configuração de Faturamento e Metas")

# Lista de Unidades para configurar
unidades = ["Hospital Visão", "Clínica Visão", "SOS", "Liv Mall", "Santa Rita"]
config_metas = {}

for und in unidades:
    with st.sidebar.expander(f"📍 {und}"):
        fat_real = st.number_input(f"Faturamento Real - {und}", value=0.0, step=1000.0, key=f"fat_{und}")
        
        col1, col2 = st.columns(2)
        with col1:
            m_real = st.number_input("Meta Realística", value=1445000.0 if und=="Hospital Visão" else 368000.0, key=f"mr_{und}")
            p_real = st.number_input("% Bônus Real", value=0.01, format="%.3f", key=f"pr_{und}")
        with col2:
            m_asp = st.number_input("Meta Aspiracional", value=1818200.0 if und=="Hospital Visão" else 460000.0, key=f"ma_{und}")
            p_asp = st.number_input("% Bônus Asp.", value=0.015, format="%.3f", key=f"pa_{und}")
        
        # Lógica de decisão de qual bônus aplicar
        if fat_real >= m_asp:
            status, pct = "Aspiracional", p_asp
        elif fat_real >= m_real:
            status, pct = "Realística", p_real
        else:
            status, pct = "Não Atingida", 0.0
            
        config_metas[und] = {
            "faturamento": fat_real,
            "percentual": pct,
            "status": status,
            "bonus_total": fat_real * pct
        }

st.sidebar.header("⚖️ Pesos")
peso_c = st.sidebar.number_input("Peso Colaborador (C)", value=1.0)
peso_g = st.sidebar.number_input("Peso Gestor (G)", value=1.2)

# =====================================================================
# PROCESSAMENTO DOS DADOS
# =====================================================================
if not os.path.exists(CAMINHO_ARQUIVO):
    st.error("Arquivo Excel não encontrado. Verifique o caminho configurado.")
else:
    df_raw = carregar_dados_base(CAMINHO_ARQUIVO)
    df = df_raw.copy()
    
    # 1. Identificar Colunas
    col_nome = 'NOME DO COLABORADOR'
    col_und = 'UNIDADE'
    
    # 2. Calcular Presença e Aptidão
    df['FALTAS_N'] = pd.to_numeric(df['FALTAS'], errors='coerce').fillna(0)
    df['AUS_DEC'] = df['AUSÊNCIAS EM FRAÇÃO DE HORAS'].apply(tratar_horas)
    df['FERIAS_N'] = pd.to_numeric(df['DIAS FÉRIAS'], errors='coerce').fillna(0)
    
    # Regra: Se faltas > 0 ou ausência >= 2h, não ganha bônus (Apto = 0)
    df['Apto_Calculado'] = np.where((df['FALTAS_N'] > 0) | (df['AUS_DEC'] >= 2.0), 0, 1)
    
    # Dias proporcionais (para quem teve férias ou entrou no meio do mês)
    df['Proporcional_Presenca'] = (30 - df['FERIAS_N']) / 30
    df['Fator_Apto'] = df['Apto_Calculado'] * df['Proporcional_Presenca']
    
    # 3. Atribuir Pesos (Gestor vs Colaborador)
    # O código assume que se o nome contém "GESTOR" ou se está mapeado como tal
    df['Peso'] = peso_c
    if 'Cargo' in df.columns:
        df['Peso'] = np.where(df['Cargo'].str.contains('G', na=False), peso_g, peso_c)
    
    # Pontos Individuais = Peso * Fator Apto
    df['Pontos_Individuais'] = df['Peso'] * df['Fator_Apto']

    # 4. Cálculo de Rateio por Unidade
    resumo_unidades = []
    
    for und, meta in config_metas.items():
        # Soma de pontos dos aptos na unidade
        pontos_unidade = df[df[col_und] == und]['Pontos_Individuais'].sum()
        
        valor_cota = 0
        if pontos_unidade > 0:
            valor_cota = meta['bonus_total'] / pontos_unidade
            
        resumo_unidades.append({
            "Unidade": und,
            "Faturamento": meta['faturamento'],
            "Status": meta['status'],
            "Bônus Total (R$)": meta['bonus_total'],
            "Total Pontos": pontos_unidade,
            "Valor da Cota": valor_cota
        })
        
        # Aplica o valor da cota no dataframe principal para os membros desta unidade
        df.loc[df[col_und] == und, 'Valor_Cota_Unidade'] = valor_cota

    df_resumo_und = pd.DataFrame(resumo_unidades)

    # 5. Valor Final do Colaborador
    df['Bonus_Final'] = df['Pontos_Individuais'] * df['Valor_Cota_Unidade']

    # =====================================================================
    # EXIBIÇÃO
    # =====================================================================
    st.title("📊 Painel de Resultados")
    
    # Metricas de Topo
    c1, c2, c3 = st.columns(3)
    c1.metric("Bônus Total Distribuído", f"R$ {df['Bonus_Final'].sum():,.2f}")
    c2.metric("Colaboradores Aptos", f"{df[df['Apto_Calculado']==1].shape[0]}")
    c3.metric("Faturamento Global", f"R$ {df_resumo_und['Faturamento'].sum():,.2f}")

    tab_resumo, tab_detalhe = st.tabs(["📈 Resumo por Unidade", "👥 Detalhamento por Pessoa"])

    with tab_resumo:
        st.dataframe(df_resumo_und.style.format({
            "Faturamento": "R$ {:,.2f}",
            "Bônus Total (R$)": "R$ {:,.2f}",
            "Valor da Cota": "R$ {:,.2f}",
            "Total Pontos": "{:.2f}"
        }), use_container_width=True)

    with tab_detalhe:
        # Filtro de Unidade
        filt_und = st.multiselect("Filtrar Unidade", options=unidades, default=unidades)
        
        exibir = df[df[col_und].isin(filt_und)][[
            col_nome, col_und, 'FALTAS_N', 'AUS_DEC', 'FERIAS_N', 'Fator_Apto', 'Bonus_Final'
        ]].sort_values(by="Bonus_Final", ascending=False)
        
        st.dataframe(exibir.style.format({
            "AUS_DEC": "{:.2f}h",
            "Fator_Apto": "{:.2%}",
            "Bonus_Final": "R$ {:,.2f}"
        }), height=600, use_container_width=True)

    # Exportação
    buffer = io.BytesIO()
    with pd.ExcelWriter(buffer, engine='xlsxwriter') as writer:
        df.to_excel(writer, index=False, sheet_name='Relatorio_Geral')
        df_resumo_und.to_excel(writer, index=False, sheet_name='Resumo_Unidades')
    
    st.download_button(
        label="📥 Baixar Relatório de Pagamento",
        data=buffer.getvalue(),
        file_name="pagamento_bonus_visao.xlsx",
        mime="application/vnd.ms-excel"
    )