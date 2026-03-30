import streamlit as st
import pandas as pd
from datetime import datetime
import os
import plotly.express as px

# -----------------------------
# CONFIGURAÇÃO DA PÁGINA
# -----------------------------
st.set_page_config(
    page_title="SESAB - Painel Reguladora Ocular",
    page_icon="👁️",
    layout="wide"
)

# -----------------------------
# ESTILIZAÇÃO CUSTOMIZADA (CSS)
# -----------------------------
st.markdown("""
<style>
    /* Estilo para fundo e containers */
    .stApp {
        background: linear-gradient(135deg, #e0f2f1 0%, #ffffff 100%);
    }
    [data-testid="stMetricValue"] {
        color: #00509d;
        font-weight: bold;
    }
    /* Estilizar blocos de seção */
    div.stExpander, div.stForm {
        background-color: rgba(255, 255, 255, 0.8) !important;
        border: 1px solid #25b1b1;
        border-radius: 12px;
        box-shadow: 2px 4px 8px rgba(0,0,0,0.05);
    }
    .stButton>button {
        background-color: #25b1b1;
        color: white;
        border-radius: 8px;
        border: none;
        padding: 0.5rem 1rem;
    }
</style>
""", unsafe_allow_html=True)

# -----------------------------
# SIDEBAR - LOGO E INFO
# -----------------------------
if os.path.exists("logo_ceom.png"):
    st.sidebar.image("logo_ceom.png", use_container_width=True)
else:
    st.sidebar.title("🏥 CEOM")

st.sidebar.markdown("---")
st.sidebar.info("Dashboard Reguladora - Unidade Ocular")

# -----------------------------
# AUTENTICAÇÃO
# -----------------------------
if "logado_reg" not in st.session_state:
    st.session_state.logado_reg = False

if not st.session_state.logado_reg:
    st.title("🔒 Acesso - Reguladora")
    st.markdown("Faça login para acessar os dados de aplicações cirúrgicas.")
    
    with st.form("login_form"):
        usuario = st.text_input("Usuário")
        senha = st.text_input("Senha", type="password")
        submit_button = st.form_submit_button("Entrar")
        
        if submit_button:
            if usuario == "admin" and senha == "admin":
                st.session_state.logado_reg = True
                st.rerun()
            else:
                st.error("Usuário ou senha incorretos.")
    
    st.stop()

# -----------------------------
# CORPO PRINCIPAL DO DASHBOARD
# -----------------------------
st.title("📊 Painel da Reguladora - Aplicações Oculares")

col_vazia, col_sair = st.columns([9, 1])
with col_sair:
    if st.button("Sair 👋"):
        st.session_state.logado_reg = False
        st.rerun()

# -----------------------------
# CARREGAMENTO DO DATASET FIXO
# -----------------------------
@st.cache_data
def carregar_dados():
    ARQUIVO_BANCO = "BANCO PACIENTES APLICACOES.xlsx"
    
    if not os.path.exists(ARQUIVO_BANCO):
        return None
    
    # Lemos sem cabeçalho para referenciar por índice exato
    df = pd.read_excel(ARQUIVO_BANCO, header=None)
    df = df.iloc[1:].reset_index(drop=True)
    
    # Novo Mapeamento após inclusão de Gênero (Excel index 2)
    mapeamento_completo = {
        0: "CONTATO",
        1: "PACIENTE",
        2: "genero",
        3: "MUNICIPIO",
        4: "OLHO",
        5: "CNS",
        6: "DN",
        7: "LISTA_UNICA_CONSULTA",
        8: "OBS_STATUS",
        9: "TELEFONE",
        10: "DATA_CONSULTA",
        11: "CID",
        12: "1_INDICACAO",
        13: "STATUS_S1", 14: "DATA_S1",
        15: "STATUS_S2", 16: "DATA_S2",
        17: "STATUS_S3", 18: "DATA_S3",
        19: "2_INDICACAO",
        20: "OLHO_2",
        21: "STATUS_S4", 22: "DATA_S4",
        23: "STATUS_S5", 24: "DATA_S5",
        25: "STATUS_S6", 26: "DATA_S6",
        28: "DATA_FATURADO",
        29: "COMPETENCIA",
        30: "MEDICO",
        31: "2_APLIC_LISTA",
        32: "3_SESSAO",
        33: "DATA_ORIGINAL_EXTRA",
        34: "DATA_FATURADO_EXTRA",
        35: "COMPETENCIA_EXTRA",
        36: "MEDICO_EXTRA",
        37: "3_APLIC_LISTA",
        38: "AUTORIZACAO",
        39: "VENCIMENTO",
        40: "OBS"
    }
    
    df = df.rename(columns=mapeamento_completo)
    
    # Limpeza básica
    df["PACIENTE"] = df["PACIENTE"].fillna("").astype(str).str.strip()
    df = df[df["PACIENTE"] != ""]
    
    # Padronizar Gênero (M/F -> Masculino/Feminino)
    def formatar_genero(v):
        v = str(v).upper().strip()
        if v == "M": return "Masculino"
        if v == "F": return "Feminino"
        return v if v != "NAN" else "Não Informado"
    
    df["genero"] = df["genero"].apply(formatar_genero)
    
    # Garantir datas
    for col in ["DN", "DATA_CONSULTA"]:
        if col in df.columns:
            df[col] = pd.to_datetime(df[col], errors='coerce')

    # Calcular Idade e Faixa Etária
    hoje = datetime.today()
    df["Idade"] = df["DN"].apply(lambda x: hoje.year - x.year - ((hoje.month, hoje.day) < (x.month, x.day)) if pd.notnull(x) else None)
    
    bins = [0, 18, 40, 60, 75, 120]
    labels = ["0-18", "19-40", "41-60", "61-75", "76+"]
    df["Faixa Etária"] = pd.cut(df["Idade"], bins=bins, labels=labels, right=False)
    # Contar sessões realizadas ("OK")
    colunas_status = ["STATUS_S1", "STATUS_S2", "STATUS_S3", "STATUS_S4", "STATUS_S5", "STATUS_S6"]
    df["QTD_APLICACOES"] = df[colunas_status].apply(lambda row: row.map(lambda v: 1 if "OK" in str(v).upper() else 0).sum(), axis=1)
                
    return df

@st.cache_data
def carregar_dados_tag():
    ARQUIVO_TAG = "EVOLUCÃO PACIENTES TAG.xlsx"
    if not os.path.exists(ARQUIVO_TAG):
        return None
    try:
        # Busca dinâmica pelo cabeçalho (procura a linha que contém "PACIENTE")
        df_header_search = pd.read_excel(ARQUIVO_TAG, header=None)
        header_row = 0
        for i, row in df_header_search.iterrows():
            if "PACIENTE" in [str(val).upper() for val in row.values]:
                header_row = i
                break
        
        df_tag = pd.read_excel(ARQUIVO_TAG, header=header_row)
        df_tag.columns = [str(c).replace('\n', ' ').strip() for c in df_tag.columns]
        
        # Filtro para encontrar a coluna de paciente mesmo com nomes variados
        col_paciente = next((c for c in df_tag.columns if "PACIENTE" in c.upper()), None)
        
        if col_paciente:
            df_tag = df_tag.dropna(subset=[col_paciente])
            df_tag = df_tag[df_tag[col_paciente].astype(str).str.upper() != "OBS:"]
            df_tag[col_paciente] = df_tag[col_paciente].fillna("").astype(str).str.strip()
            # Padronizamos o nome para 'PACIENTE' internamente
            if col_paciente != 'PACIENTE':
                df_tag = df_tag.rename(columns={col_paciente: 'PACIENTE'})
        cols_data = [c for c in df_tag.columns if any(x in c.upper() for x in ['REV', 'DATA', 'ALTA', 'INTERNA'])]
        for col in cols_data:
            df_tag[col] = pd.to_datetime(df_tag[col], errors='coerce', dayfirst=True)
        return df_tag
    except:
        return None

with st.spinner("Lendo bases de dados local..."):
    df_original = carregar_dados()
    df_tag = carregar_dados_tag()

if df_original is None or df_original.empty:
    st.error("Arquivo `BANCO PACIENTES APLICACOES.xlsx` não encontrado ou vazio.")
    st.stop()

df = df_original.copy()

# -----------------------------
# NAVEGAÇÃO PRINCIPAL (ABAS)
# -----------------------------

df = df_original.copy()

# --- KPIs NO TOPO DO DASHBOARD ---
st.markdown("### 📈 Visão Geral do Banco")
col_g1, col_g2, col_g3 = st.columns(3)

with col_g1:
    st.markdown("##### Gênero Atendido")
    gen_counts = df["genero"].value_counts().reset_index()
    gen_counts.columns = ["Gênero", "Quantidade"]
    sesab_palette = ["#25b1b1", "#00509d", "#ffc20e", "#f39200", "#e6007e", "#e30613", "#a6ce39"]
    fig_gen = px.pie(gen_counts, names="Gênero", values="Quantidade", hole=0.4, color_discrete_sequence=sesab_palette)
    fig_gen.update_layout(height=280, margin=dict(t=20, b=0, l=0, r=0))
    st.plotly_chart(fig_gen, use_container_width=True)

with col_g2:
    st.markdown("##### Distribuição por Faixa Etária")
    faixa_counts = df["Faixa Etária"].value_counts().sort_index().reset_index()
    faixa_counts.columns = ["Faixa", "Qtd"]
    fig_faixa = px.bar(faixa_counts, x="Faixa", y="Qtd", color_discrete_sequence=["#25b1b1"])
    fig_faixa.update_layout(height=280, margin=dict(t=20, b=0, l=0, r=0))
    st.plotly_chart(fig_faixa, use_container_width=True)

with col_g3:
    st.markdown("##### Evolução Mensal (345 total)")
    dados_mensais = {
        "MesNome": ["Out/2025", "Nov/2025", "Dez/2025", "Jan/2026", "Fev/2026"],
        "Quantidade": [20, 62, 72, 109, 82]
    }
    df_fixo = pd.DataFrame(dados_mensais)
    fig_mes = px.bar(df_fixo, x="MesNome", y="Quantidade", color_discrete_sequence=["#00509d"], text_auto=True)
    fig_mes.update_layout(height=280, margin=dict(t=20, b=0, l=0, r=0), xaxis_title=None, yaxis_title=None, showlegend=False)
    st.plotly_chart(fig_mes, use_container_width=True)

st.markdown("---")
st.markdown("### 🔍 Filtros e Busca")
col_f1, col_f2, col_f3 = st.columns(3)

with col_f1:
    lista_cidades = sorted([c for c in df["MUNICIPIO"].unique() if c])
    cidade_selecionada = st.multiselect("Filtre pelo Município:", lista_cidades, placeholder="Selecione os Municípios")
if cidade_selecionada:
    df = df[df["MUNICIPIO"].isin(cidade_selecionada)]

with col_f3:
    lista_datas_obj = sorted([d for d in df["DATA_CONSULTA"].dropna().unique() if d], reverse=True)
    lista_datas_fmt = [d.strftime('%d/%m/%Y') for d in lista_datas_obj]
    data_selecionada_fmt = st.multiselect("Filtrar Data da Consulta:", lista_datas_fmt, placeholder="Todas as Datas")
if data_selecionada_fmt:
    df = df[df["DATA_CONSULTA"].dt.strftime('%d/%m/%Y').isin(data_selecionada_fmt)]

with col_f2:
    lista_pacientes = sorted(df["PACIENTE"].unique())
    paciente_selecionado = st.selectbox("Busca de Paciente (digite o nome):", ["-- Selecione --"] + list(lista_pacientes))

st.markdown("---")
if paciente_selecionado and paciente_selecionado != "-- Selecione --":
    df_paciente = df[df["PACIENTE"] == paciente_selecionado].iloc[0]
    
    st.markdown(f"### 📋 Histórico Completo: **{paciente_selecionado}**")
    
    with st.expander("👤 Dados do Paciente e Contato", expanded=True):
        c1, c2, c3, c4 = st.columns(4)
        dn_str = df_paciente["DN"].strftime('%d/%m/%Y') if pd.notna(df_paciente["DN"]) else "-"
        c1.markdown(f"**Nascimento:** {dn_str}")
        c1.markdown(f"**Gênero:** {df_paciente['genero']}")
        c2.markdown(f"**Contato:** {df_paciente['CONTATO'] if pd.notna(df_paciente['CONTATO']) else '-'}")
        c2.markdown(f"**Telefone:** {df_paciente['TELEFONE'] if pd.notna(df_paciente['TELEFONE']) else '-'}")
        c3.markdown(f"**CNS:** {df_paciente['CNS'] if pd.notna(df_paciente['CNS']) else '-'}")
        c3.markdown(f"**Município:** {df_paciente['MUNICIPIO']}")
        c4.markdown(f"**Olho Princ.:** {df_paciente['OLHO']}")

    with st.expander("👁️ Detalhes Clínicos e Sessões", expanded=True):
        c_kpi1, c_kpi2, c_kpi3, c_kpi4 = st.columns(4)
        c_kpi1.metric("🏥 Total Aplicações OK", value=int(df_paciente["QTD_APLICACOES"]))
        c_kpi2.metric("📋 1ª Indicação", value=str(df_paciente["1_INDICACAO"]) if pd.notna(df_paciente["1_INDICACAO"]) else "-")
        c_kpi3.metric("📅 Data Consulta", value=df_paciente["DATA_CONSULTA"].strftime('%d/%m/%Y') if pd.notna(df_paciente["DATA_CONSULTA"]) else "-")
        c_kpi4.metric("⚖️ Lateralidade S4", value=str(df_paciente["OLHO_2"]) if pd.notna(df_paciente["OLHO_2"]) else "-")
        
        tem_2_ind = pd.notna(df_paciente["2_INDICACAO"])
        tem_sessao_extra = pd.notna(df_paciente["DATA_S4"]) or pd.notna(df_paciente["DATA_S5"]) or pd.notna(df_paciente["DATA_S6"])
        st.markdown("---")
        c_sessao1, c_sessao2 = st.columns(2)
        with c_sessao1:
            st.markdown("**📌 1ª Indicação (Sessões 1-3):**")
            sessoes_1_3 = []
            pares_1_3 = [("1ª Sessão", "STATUS_S1", "DATA_S1"), ("2ª Sessão", "STATUS_S2", "DATA_S2"), ("3ª Sessão", "STATUS_S3", "DATA_S3")]
            for nome, cs, cd in pares_1_3:
                sv = str(df_paciente[cs]).upper() if pd.notna(df_paciente[cs]) else "PENDENTE"
                dv = df_paciente[cd]
                ds = dv.strftime('%d/%m/%Y') if isinstance(dv, (pd.Timestamp, datetime)) else "-"
                ic = "✅" if "OK" in sv else ("⏳" if "PENDENTE" in sv or sv == "" else "⚠️")
                sessoes_1_3.append({"Sessão": f"{ic} {nome}", "Data": ds, "Status": sv})
            st.table(pd.DataFrame(sessoes_1_3))

        with c_sessao2:
            if tem_2_ind or tem_sessao_extra:
                st.markdown(f"**📍 2ª Indicação (Ativa)** (Sessões 4-6):")
                if tem_2_ind: st.caption(f"_{df_paciente['2_INDICACAO']}_")
            else:
                st.markdown("**⚪ 2ª Indicação (Inativa):**")
            sessoes_4_6 = []
            pares_4_6 = [("4ª Sessão", "STATUS_S4", "DATA_S4"), ("5ª Sessão", "STATUS_S5", "DATA_S5"), ("6ª Sessão", "STATUS_S6", "DATA_S6")]
            for nome, cs, cd in pares_4_6:
                sv = str(df_paciente[cs]).upper() if pd.notna(df_paciente[cs]) else "PENDENTE"
                dv = df_paciente[cd]
                ds = dv.strftime('%d/%m/%Y') if isinstance(dv, (pd.Timestamp, datetime)) else "-"
                ic = "✅" if "OK" in sv else ("⏳" if "PENDENTE" in sv or sv == "" else "⚠️")
                sessoes_4_6.append({"Sessão": f"{ic} {nome}", "Data": ds, "Status": sv})
            st.table(pd.DataFrame(sessoes_4_6))

        with st.expander("💰 Faturamento e Observações"):
            f1, f2, f3 = st.columns(3)
            f1.markdown("**Dados Principais:**")
            f1.markdown(f"- **Data Fat.:** {df_paciente['DATA_FATURADO'] if pd.notna(df_paciente['DATA_FATURADO']) else '-'}")
            f1.markdown(f"- **Comp.:** {df_paciente['COMPETENCIA'] if pd.notna(df_paciente['COMPETENCIA']) else '-'}")
            f1.markdown(f"- **Médico:** {df_paciente['MEDICO'] if pd.notna(df_paciente['MEDICO']) else '-'}")
            f2.markdown("**Vencimento:**")
            f2.markdown(f"- **Autoriz.:** {df_paciente['AUTORIZACAO'] if pd.notna(df_paciente['AUTORIZACAO']) else '-'}")
            f2.markdown(f"- **Venc.:** {df_paciente['VENCIMENTO'] if pd.notna(df_paciente['VENCIMENTO']) else '-'}")
            f3.markdown("**Observações Gerais:**")
            f3.markdown(f"_{df_paciente['OBS'] if pd.notna(df_paciente['OBS']) else 'Nenhuma observação.'}_")
            f3.markdown(f"**Obs Status:** {df_paciente['OBS_STATUS'] if pd.notna(df_paciente['OBS_STATUS']) else '-'}")

        # --- SEÇÃO TAG INTEGRADA ---
        if df_tag is not None:
            pac_tag_data = df_tag[df_tag["PACIENTE"].str.upper() == paciente_selecionado.upper()]
            if not pac_tag_data.empty:
                with st.expander("🧬 Evolução TAG (Dados do Registro)", expanded=True):
                    row = pac_tag_data.iloc[0]
                    c1, c2 = st.columns(2)
                    col_idx = 0
                    for col in df_tag.columns:
                        if col == "PACIENTE": continue
                        val = row[col]
                        if pd.notna(val):
                            if isinstance(val, (pd.Timestamp, datetime)):
                                val_str = val.strftime('%d/%m/%Y')
                            else:
                                val_str = str(val)
                            with (c1 if col_idx % 2 == 0 else c2):
                                st.write(f"**{col}:** {val_str}")
                            col_idx += 1


elif paciente_selecionado == "-- Selecione --":
    st.info("👈 Selecione um paciente no filtro acima para carregar as datas cirúrgicas.")
    st.subheader(f"Visão Geral (Mostrando {len(df)} registros)")
    c1, c2 = st.columns(2)
    c1.metric("Total de Pacientes Filtrados", value=len(df))
    c2.metric("Total de Olhos Aplicados", value="345")
    st.markdown("---")
    st.subheader("🌍 Resumo por Município (Total de Pacientes)")
    stats_cidade = df.groupby("MUNICIPIO")["PACIENTE"].nunique().reset_index().sort_values("PACIENTE", ascending=False)
    if not stats_cidade.empty and stats_cidade["PACIENTE"].sum() > 0:
        fig = px.bar(stats_cidade.head(15), x="PACIENTE", y="MUNICIPIO", orientation='h', title="Top 15 Municípios por Nº de Pacientes Únicos", labels={"PACIENTE": "Total de Pacientes", "MUNICIPIO": "Município"}, color="PACIENTE", color_continuous_scale=["#f0f2f6", "#25b1b1", "#00509d"])
        fig.update_layout(yaxis={'categoryorder':'total ascending'}, height=400)
        st.plotly_chart(fig, use_container_width=True)
    st.markdown("---")
    st.subheader("📋 Tabela de Dados Completa")
    resumo_df = df[["PACIENTE", "MUNICIPIO", "DATA_CONSULTA", "QTD_APLICACOES", "OLHO"]].copy()
    resumo_df["DATA_CONSULTA"] = resumo_df["DATA_CONSULTA"].dt.strftime('%d/%m/%Y').fillna("-")
    resumo_df.columns = ["Nome do Paciente", "Município", "Data da Consulta", "Nº de Aplicações", "Lateralidade"]
    st.dataframe(resumo_df, use_container_width=True, hide_index=True)

    # --- NOVA TABELA: PACIENTES COM COMPLICAÇÕES ---
    st.markdown("---")
    st.markdown(
        """
        <div style="background-color: #0d4d4d; color: white; padding: 10px; border-radius: 8px; margin-bottom: 15px;">
            <h3 style="margin: 0; font-size: 20px;">🧬 PACIENTES COM COMPLICAÇÕES (EVOLUÇÃO TAG)</h3>
        </div>
        """,
        unsafe_allow_html=True
    )
    
    if df_tag is not None:
        # Preparamos uma versão limpa da tabela TAG para exibição geral
        resumo_tag = df_tag.copy()
        
        # Selecionamos todas as colunas que não sejam "Unnamed" para exibição
        colunas_reais = [c for c in resumo_tag.columns if "Unnamed" not in str(c)]
        
        # Formatação de datas para todas as colunas de data na tabela
        for col in resumo_tag.columns:
            if resumo_tag[col].dtype == 'datetime64[ns]':
                resumo_tag[col] = resumo_tag[col].dt.strftime('%d/%m/%Y').fillna("-")
        
        st.dataframe(resumo_tag[colunas_reais], use_container_width=True, hide_index=True)
    else:
        st.info("Nenhum dado de complicação (TAG) encontrado.")


