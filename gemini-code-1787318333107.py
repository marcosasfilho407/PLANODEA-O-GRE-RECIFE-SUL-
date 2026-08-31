import streamlit as st
import pandas as pd
import plotly.express as px

# Configuração da página
st.set_page_config(
    page_title="Plano de Ação - Matemática (GRE Recife Sul)",
    layout="wide",
    initial_sidebar_state="expanded"
)

st.title("📊 Painel Diagnóstico: Plano de Ação de Matemática")
st.caption("Acompanhamento das Escolas Prioritárias - GRE Recife Sul")

# 1. Função para carregar a base de dados padrão / inicial com base no modelo da EREM Joaquim Nabuco
@st.cache_data
def load_initial_data():
    data = [
        {
            "Escola": "EREM Joaquim Nabuco",
            "Turno": "Tarde",
            "Ano": "1º Ano",
            "Componente": "Matemática (FGB)",
            "Habilidades_Curriculo": "EM13MAT502PE41, EM13MAT308PE24a",
            "Descritores_SAEPE": "D025_M, D158_M",
            "Habilidades_ENEM": "EM13MAT402, EM13MAT503, EF09MA12",
            "Metodologias": ["Modelagem Matemática", "Investigação", "Tecnologias Digitais"],
            "Avaliacoes": ["Questionário", "Trabalho Oral", "Mapa Mental"],
            "Papel_Monitoria": "Auxiliar o professor na aplicação das atividades e tirar dúvidas dos colegas."
        },
        {
            "Escola": "EREM Joaquim Nabuco",
            "Turno": "Tarde",
            "Ano": "2º Ano",
            "Componente": "Matemática (FGB)",
            "Habilidades_Curriculo": "EM13MAT502PE41, EF09MA05PE",
            "Descritores_SAEPE": "D025_M, D045_M",
            "Habilidades_ENEM": "EM13MAT402, EM13MAT503, EF09MA05",
            "Metodologias": ["Resolução de problemas", "Modelagem Matemática", "Investigação", "Tecnologias Digitais"],
            "Avaliacoes": ["Questionário", "Trabalho Oral", "Mapa Mental"],
            "Papel_Monitoria": "Auxiliar o professor na aplicação das atividades e tirar dúvidas dos colegas."
        },
        {
            "Escola": "EREM Joaquim Nabuco",
            "Turno": "Tarde",
            "Ano": "3º Ano",
            "Componente": "Matemática (FGB)",
            "Habilidades_Curriculo": "EM13MAT304PE20, EM13MAT309PE25",
            "Descritores_SAEPE": "D112_M, D219_M",
            "Habilidades_ENEM": "EM13MAT304, EM13MAT309",
            "Metodologias": ["Resolução de problemas", "Modelagem Matemática", "Investigação"],
            "Avaliacoes": ["Questionário", "Trabalho Oral", "Mapa Mental"],
            "Papel_Monitoria": "Auxiliar o professor na aplicação das atividades e tirar dúvidas dos colegas."
        }
    ]
    return pd.DataFrame(data)

# Armazenamento em estado da sessão (permite edição viva)
if "df_escolas" not in st.session_state:
    st.session_state.df_escolas = load_initial_data()

# 2. Barra Lateral (Filtros e Gestão de Dados)
st.sidebar.header("📁 Gestão e Filtros")

# Opção de carregar arquivo externo (CSV / Excel)
uploaded_file = st.sidebar.file_uploader("Upload de nova base (CSV/Excel)", type=["csv", "xlsx"])
if uploaded_file:
    try:
        if uploaded_file.name.endswith('.csv'):
            st.session_state.df_escolas = pd.read_csv(uploaded_file)
        else:
            st.session_state.df_escolas = pd.read_excel(uploaded_file)
        st.sidebar.success("Base atualizada com sucesso!")
    except Exception as e:
        st.sidebar.error(f"Erro ao ler arquivo: {e}")

# Filtro por Escola
lista_escolas = list(st.session_state.df_escolas["Escola"].unique())
escola_selecionada = st.sidebar.selectbox("Selecione a Escola para Análise", lista_escolas)

# Filtro por Ano
lista_anos = list(st.session_state.df_escolas[st.session_state.df_escolas["Escola"] == escola_selecionada]["Ano"].unique())
ano_selecionado = st.sidebar.multiselect("Filtrar Ano(s) Letivo(s)", options=lista_anos, default=lista_anos)

# Filtrando os dados
df_filtered = st.session_state.df_escolas[
    (st.session_state.df_escolas["Escola"] == escola_selecionada) & 
    (st.session_state.df_escolas["Ano"].isin(ano_selecionado))
]

# 3. Abas Principais da Aplicação
tab_resumo, tab_diagnostico, tab_edicao = st.tabs([
    "📋 Tabela Estruturada", 
    "📈 Análise Diagnóstica (Gráficos)", 
    "✏️ Editor e Alimentação de Dados"
])

# ABAS 1: Exibição da Tabela mantendo a estrutura do documento
with tab_resumo:
    st.subheader(f"Plano de Ação - {escola_selecionada}")
    
    if df_filtered.empty:
        st.warning("Nenhum dado encontrado para os filtros selecionados.")
    else:
        for idx, row in df_filtered.iterrows():
            with st.expander(f"📌 {row['Ano']} - Componente: {row['Componente']} ({row['Turno']})", expanded=True):
                col1, col2 = st.columns(2)
                with col1:
                    st.markdown("**Matrizes e Habilidades:**")
                    st.write(f"• **Currículo PE:** {row['Habilidades_Curriculo']}")
                    st.write(f"• **SAEPE:** {row['Descritores_SAEPE']}")
                    st.write(f"• **ENEM:** {row['Habilidades_ENEM']}")
                
                with col2:
                    st.markdown("**Estratégia Pedagógica:**")
                    st.write(f"• **Metodologias Usadas:** {', '.join(row['Metodologias']) if isinstance(row['Metodologias'], list) else row['Metodologias']}")
                    st.write(f"• **Instrumentos de Avaliação:** {', '.join(row['Avaliacoes']) if isinstance(row['Avaliacoes'], list) else row['Avaliacoes']}")
                    st.write(f"• **Papel da Monitoria:** {row['Papel_Monitoria']}")

# ABA 2: Análise Diagnóstica em Gráficos
with tab_diagnostico:
    st.subheader("Análise Diagnóstica Consolidada")
    
    # Preparar dados para gráficos de metodologias e avaliações
    # Desaninhar listas se necessário
    def explode_column(df, col):
        df_copy = df.copy()
        if df_copy[col].apply(lambda x: isinstance(x, list)).any():
            return df_copy.explode(col)
        elif df_copy[col].apply(lambda x: isinstance(x, str)).any():
            df_copy[col] = df_copy[col].apply(lambda x: [i.strip() for i in x.split(",")] if isinstance(x, str) else x)
            return df_copy.explode(col)
        return df_copy

    df_metodologias = explode_column(st.session_state.df_escolas, "Metodologias")
    df_avaliacoes = explode_column(st.session_state.df_escolas, "Avaliacoes")
    
    col_g1, col_g2 = st.columns(2)
    
    with col_g1:
        st.markdown("#### 🛠️ Metodologias mais adotadas")
        df_met_counts = df_metodologias[df_metodologias["Escola"] == escola_selecionada]["Metodologias"].value_counts().reset_index()
        df_met_counts.columns = ["Metodologia", "Frequência"]
        fig_met = px.bar(df_met_counts, x="Metodologia", y="Frequência", color="Metodologia", text_auto=True, title="Frequência de Metodologias Utilizadas")
        st.plotly_chart(fig_met, use_container_width=True)
        
    with col_g2:
        st.markdown("#### 📝 Tipos de Avaliação Empregados")
        df_av_counts = df_avaliacoes[df_avaliacoes["Escola"] == escola_selecionada]["Avaliacoes"].value_counts().reset_index()
        df_av_counts.columns = ["Avaliação", "Frequência"]
        fig_av = px.pie(df_av_counts, names="Avaliação", values="Frequência", title="Distribuição dos Instrumentos Avaliativos", hole=0.3)
        st.plotly_chart(fig_av, use_container_width=True)

    st.markdown("---")
    st.markdown("#### 🎯 Cobertura de Descritores SAEPE por Ano")
    df_saepe = explode_column(st.session_state.df_escolas, "Descritores_SAEPE")
    fig_saepe = px.histogram(df_saepe, x="Escola", color="Descritores_SAEPE", barmode="group", title="Descritores SAEPE Trabalhados por Escola")
    st.plotly_chart(fig_saepe, use_container_width=True)

# ABA 3: Edição e Alimentação dos Dados das 20 Escolas Prioritárias
with tab_edicao:
    st.subheader("⚙️ Alimentação e Edição de Dados")
    st.info("Você pode alterar os valores da tabela abaixo diretamente ou adicionar novas escolas prioritárias.")
    
    # Editor da tabela do pandas
    edited_df = st.data_editor(
        st.session_state.df_escolas,
        num_rows="dynamic",
        use_container_width=True
    )
    
    if st.button("💾 Salvar Alterações"):
        st.session_state.df_escolas = edited_df
        st.success("Dados atualizados com sucesso no sistema!")