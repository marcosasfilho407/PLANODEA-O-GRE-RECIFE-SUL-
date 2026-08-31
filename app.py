import os
import re
import streamlit as st
import pandas as pd
import plotly.express as px
import docx

# Caminhos de armazenamento local
DATA_FILE = "dados_escolas.csv"
ATTACHMENTS_DIR = "anexos_atividades"

os.makedirs(ATTACHMENTS_DIR, exist_ok=True)

# Configuração da página
st.set_page_config(
    page_title="GRE Recife Sul - Acompanhamento Formativo",
    layout="wide",
    initial_sidebar_state="expanded"
)

# Estilização CSS para Cards e Badges
st.markdown("""
<style>
    .hab-box {
        background-color: #f8f9fa;
        border-radius: 8px;
        padding: 14px 18px;
        border-left: 6px solid #0d47a1;
        margin-bottom: 20px;
        box-shadow: 0 1px 3px rgba(0,0,0,0.05);
    }
    .badge-item { 
        background-color: #e8f5e9; 
        color: #1b5e20; 
        padding: 4px 8px; 
        border-radius: 6px; 
        font-weight: 500; 
        font-size: 12px; 
        display: inline-block; 
        margin: 2px 2px 4px 0px; 
    }
    .badge-av { 
        background-color: #fff8e1; 
        color: #e65100; 
        padding: 4px 8px; 
        border-radius: 6px; 
        font-weight: 500; 
        font-size: 12px; 
        display: inline-block; 
        margin: 2px 2px 4px 0px; 
    }
    .activity-box {
        background-color: #eef3f8;
        border-radius: 6px;
        padding: 12px 16px;
        border-left: 4px solid #1976d2;
        margin-bottom: 12px;
        font-size: 14px;
        color: #1c2833;
    }
</style>
""", unsafe_allow_html=True)

st.title("📊 Painel Formativo de Matemática — GRE Recife Sul")
st.caption("Acompanhamento das Escolas Prioritárias (Ensino Médio)")

def save_data_to_disk(df):
    df.to_csv(DATA_FILE, index=False)

def parse_habilidades_from_text(text):
    """Extrai os três descritores de qualquer bloco de texto ou tabela."""
    text_clean = " ".join(text.split())
    
    cur, sae, ene = None, None, None
    
    m_cur = re.search(r'(?:curr[íi]culo)\s*[:\-–—]?\s*(.*?)(?=\b(?:saepe|enem|habilidade)\b|$)', text_clean, re.IGNORECASE)
    if m_cur and m_cur.group(1).strip():
        cur = m_cur.group(1).strip()

    m_sae = re.search(r'\bsaepe\b\s*[:\-–—]?\s*(.*?)(?=\b(?:curr[íi]culo|enem|habilidade)\b|$)', text_clean, re.IGNORECASE)
    if m_sae and m_sae.group(1).strip():
        sae = m_sae.group(1).strip()

    m_ene = re.search(r'\benem\b\s*[:\-–—]?\s*(.*?)(?=\b(?:curr[íi]culo|saepe|habilidade)\b|$)', text_clean, re.IGNORECASE)
    if m_ene and m_ene.group(1).strip():
        ene = m_ene.group(1).strip()

    return cur, sae, ene

def parse_docx_plan(file, ano_selecionado):
    doc = docx.Document(file)
    extracted_rows = []
    
    current_ano = "1º Ano"
    current_curriculo = "Não especificado"
    current_saepe = "Não especificado"
    current_enem = "Não especificado"
    
    for child in doc.element.body:
        if child.tag.endswith('p'):
            p = docx.text.paragraph.Paragraph(child, doc)
            txt = p.text.strip()
            if not txt or txt.startswith("___"):
                continue
            
            txt_lower = txt.lower()
            if "1º" in txt_lower or "1°" in txt_lower:
                current_ano = "1º Ano"
            elif "2º" in txt_lower or "2°" in txt_lower:
                current_ano = "2º Ano"
            elif "3º" in txt_lower or "3°" in txt_lower:
                current_ano = "3º Ano"
                
            cur, sae, ene = parse_habilidades_from_text(txt)
            if cur and cur.lower() != "não especificado": current_curriculo = cur
            if sae and sae.lower() != "não especificado": current_saepe = sae
            if ene and ene.lower() != "não especificado": current_enem = ene

        elif child.tag.endswith('tbl'):
            tbl = docx.table.Table(child, doc)
            tbl_text = " ".join([cell.text.strip() for row in tbl.rows for cell in row.cells if cell.text.strip()])
            
            cur, sae, ene = parse_habilidades_from_text(tbl_text)
            if cur and cur.lower() != "não especificado": current_curriculo = cur
            if sae and sae.lower() != "não especificado": current_saepe = sae
            if ene and ene.lower() != "não especificado": current_enem = ene
            
            for row in tbl.rows:
                row_cells = [cell.text.strip().replace('\n', ' ') for cell in row.cells]
                first_cell = row_cells[0].lower() if row_cells else ""
                
                if any(k in first_cell for k in ["componente", "currículo", "curriculo", "habilidade", "saepe", "enem", "plano de ação"]):
                    continue

                if len(row_cells) >= 5:
                    ano_final = ano_selecionado if ano_selecionado != "Auto-detectar" else current_ano
                    extracted_rows.append({
                        "Ano": ano_final,
                        "Componente": row_cells[0],
                        "Metodologias": row_cells[1],
                        "Desenvolvimento": row_cells[2],
                        "Papel_Monitoria": row_cells[3],
                        "Avaliacoes": row_cells[4],
                        "Habilidades_Curriculo": current_curriculo,
                        "Descritores_SAEPE": current_saepe,
                        "Habilidades_ENEM": current_enem,
                        "Detalhamento_Extra": ""
                    })

    return pd.DataFrame(extracted_rows)

def load_initial_data():
    # Lista atualizada sem EREF EDUCADOR PAULO FREIRE, EREFEM Educador Paulo Freire e Jornalista Costa Porto
    escolas_prioritarias = [
        "ALBERTO TÔRRES", 
        "AMAURY DE MEDEIROS", 
        "Aníbal Falcão", 
        "Eleanor Roosevelt",
        "EREM DOM SEBASTIÃO LEME",
        "EREM Joaquim Nabuco", 
        "EREM Trajano Chacon", 
        "Joaquim Xavier de Brito",
        "Jordão Emerenciano", 
        "José Mariano",
        "Mar. Eurico Gaspar Dutra", 
        "MARIA DA CONCEIÇÃO", 
        "Maria Rita Lessa", 
        "Senador Novaes Filho"
    ]

    hab_curr = "(EM13MAT501PE40) Investigar relações entre números expressos em tabelas..."
    hab_saepe = "D19 – Resolver problema envolvendo uma função do 1º grau."
    hab_enem = "H21 - Resolver situação-problema cuja modelagem envolva conhecimentos algébricos."

    dados_iniciais = [
        {
            "Escola": "Joaquim Xavier de Brito", "Turno": "Manhã/Tarde", "Ano": "1º Ano", "Componente": "Matemática (FGB)",
            "Habilidades_Curriculo": hab_curr, "Descritores_SAEPE": hab_saepe, "Habilidades_ENEM": hab_enem,
            "Metodologias": "Resolução de problemas, Modelagem, Tecnologias digitais",
            "Desenvolvimento": "Estudo formal da função afim...",
            "Papel_Monitoria": "Auxiliar os estudantes...",
            "Avaliacoes": "Questionário, Mapa mental", "Detalhamento_Extra": ""
        }
    ]

    data = list(dados_iniciais)
    componentes_padrao = ["Matemática (FGB)", "Matemática Básica", "IFA Matemática e suas Tecnologias"]
    
    for escola in escolas_prioritarias:
        if escola == "Joaquim Xavier de Brito":
            continue
        for ano in ["1º Ano", "2º Ano", "3º Ano"]:
            for comp in componentes_padrao:
                data.append({
                    "Escola": escola, "Turno": "Manhã/Tarde", "Ano": ano, "Componente": comp,
                    "Habilidades_Curriculo": "Pendente", "Descritores_SAEPE": "Pendente", "Habilidades_ENEM": "Pendente",
                    "Metodologias": "Pendente", "Desenvolvimento": "Pendente", "Papel_Monitoria": "Pendente", "Avaliacoes": "Pendente",
                    "Detalhamento_Extra": ""
                })
    return pd.DataFrame(data)

# Inicialização Persistente com remoção de escolas descontinuadas
escolas_remover = ["EREF EDUCADOR PAULO FREIRE", "EREFEM Educador Paulo Freire", "Jornalista Costa Porto"]

if os.path.exists(DATA_FILE):
    df_carregado = pd.read_csv(DATA_FILE)
    # Filtra mantendo apenas escolas válidas
    df_carregado = df_carregado[~df_carregado["Escola"].isin(escolas_remover)]
    st.session_state.df_escolas = df_carregado
    save_data_to_disk(df_carregado)
else:
    st.session_state.df_escolas = load_initial_data()
    save_data_to_disk(st.session_state.df_escolas)

def save_attachment(key_sugestao, uploaded_file):
    file_path = os.path.join(ATTACHMENTS_DIR, f"{key_sugestao}___{uploaded_file.name}")
    with open(file_path, "wb") as f:
        f.write(uploaded_file.getbuffer())

def get_attachments(key_sugestao):
    files = []
    if os.path.exists(ATTACHMENTS_DIR):
        for fname in os.listdir(ATTACHMENTS_DIR):
            if fname.startswith(f"{key_sugestao}___"):
                original_name = fname.split("___", 1)[1]
                fpath = os.path.join(ATTACHMENTS_DIR, fname)
                with open(fpath, "rb") as f:
                    files.append({"nome": original_name, "bytes": f.read(), "path": fpath})
    return files

def obter_dados_componente(df, escola, ano, tipo_componente):
    df_base = df[(df["Escola"] == escola) & (df["Ano"] == ano)]
    
    if tipo_componente == "FGB":
        mask = df_base["Componente"].str.contains("FGB", case=False, na=False) | (
            df_base["Componente"].str.contains("Matemática", case=False, na=False) & 
            ~df_base["Componente"].str.contains("Básica|Basica|IFA", case=False, na=False)
        )
    elif tipo_componente == "Básica":
        mask = df_base["Componente"].str.contains("Básica|Basica", case=False, na=False)
    elif tipo_componente == "IFA":
        mask = df_base["Componente"].str.contains("IFA", case=False, na=False)
    else:
        mask = pd.Series(False, index=df_base.index)
        
    res = df_base[mask]
    return res.drop_duplicates(subset=["Ano", "Componente", "Desenvolvimento"])

# Barra Lateral
st.sidebar.header("📁 Upload de Documentos (.docx)")
escola_upload = st.sidebar.selectbox("Escola para carregar relatório:", sorted(list(st.session_state.df_escolas["Escola"].unique())))
ano_upload = st.sidebar.selectbox("Ano referente ao arquivo:", ["Auto-detectar", "1º Ano", "2º Ano", "3º Ano"])
uploaded_files = st.sidebar.file_uploader("Upload relatórios (.docx)", type=["docx"], accept_multiple_files=True)

if uploaded_files:
    for file in uploaded_files:
        try:
            df_doc = parse_docx_plan(file, ano_upload)
            if not df_doc.empty:
                df_doc["Escola"] = escola_upload
                df_doc["Turno"] = "Manhã/Tarde"
                
                anos_no_doc = df_doc["Ano"].unique()
                for a_item in anos_no_doc:
                    st.session_state.df_escolas = st.session_state.df_escolas[
                        ~((st.session_state.df_escolas["Escola"] == escola_upload) & 
                          (st.session_state.df_escolas["Ano"] == a_item))
                    ]
                
                st.session_state.df_escolas = pd.concat([st.session_state.df_escolas, df_doc], ignore_index=True)
                save_data_to_disk(st.session_state.df_escolas)
                st.sidebar.success(f"✅ {file.name} gravado para {', '.join(anos_no_doc)}!")
        except Exception as e:
            st.sidebar.error(f"Erro ao ler {file.name}: {e}")

st.sidebar.markdown("---")
if st.sidebar.button("🗑️ Redefinir Dados / Apagar Cache"):
    if os.path.exists(DATA_FILE):
        os.remove(DATA_FILE)
    st.session_state.df_escolas = load_initial_data()
    st.rerun()

st.sidebar.markdown("---")
st.sidebar.header("📍 Navegação e Filtros")
escola_sel = st.sidebar.selectbox("Selecionar Escola:", sorted(list(st.session_state.df_escolas["Escola"].unique())))
ano_sel = st.sidebar.selectbox("Filtrar por Ano Letivo:", ["Todos", "1º Ano", "2º Ano", "3º Ano"])

# Abas Principais
tab1, tab2, tab3 = st.tabs(["📋 Plano de Ação por Componente", "📊 Diagnóstico Avançado", "✏️ Editor Geral"])

# --- ABA 1 ---
with tab1:
    st.subheader(f"Plano de Ação Formativo: {escola_sel}")
    anos_para_exibir = ["1º Ano", "2º Ano", "3º Ano"] if ano_sel == "Todos" else [ano_sel]

    for ano in anos_para_exibir:
        st.markdown(f"### 🎓 {ano}")
        
        subtab_fgb, subtab_basica, subtab_ifa = st.tabs([
            "📘 Matemática (FGB)", 
            "📗 Matemática Básica", 
            "📙 IFA Matemática e suas Tecnologias"
        ])
        
        subtabs_map = {
            "FGB": ("Matemática (FGB)", subtab_fgb),
            "Básica": ("Matemática Básica", subtab_basica),
            "IFA": ("IFA Matemática e suas Tecnologias", subtab_ifa)
        }

        for termo_chave, (comp_nome_oficial, subtab_obj) in subtabs_map.items():
            with subtab_obj:
                st.markdown("#### 📌 Sequência Didática")
                
                df_filtered = obter_dados_componente(st.session_state.df_escolas, escola_sel, ano, termo_chave)
                df_validos_comp = df_filtered[df_filtered["Metodologias"] != "Pendente"]

                if df_validos_comp.empty:
                    st.info(f"Nenhum registro formativo detalhado para **{comp_nome_oficial}** no **{ano}**.")
                else:
                    for idx, row in df_validos_comp.iterrows():
                        st.markdown(f"""
                        <div class="hab-box">
                            <p style="margin: 0 0 4px 0; font-size: 13px;"><b>Habilidade(s):</b></p>
                            <p style="margin: 0 0 4px 0; font-size: 13px;"><b>Currículo:</b> {row['Habilidades_Curriculo']}</p>
                            <p style="margin: 0 0 4px 0; font-size: 13px;"><b>SAEPE:</b> {row['Descritores_SAEPE']}</p>
                            <p style="margin: 0; font-size: 13px;"><b>ENEM:</b> {row['Habilidades_ENEM']}</p>
                        </div>
                        """, unsafe_allow_html=True)
                        
                        col_met, col_mon, col_av = st.columns([1.5, 2.5, 1.5])
                        
                        with col_met:
                            st.caption("📌 **Metodologia**")
                            mets = [m.strip() for m in str(row['Metodologias']).split(",")]
                            for m in mets:
                                st.markdown(f'<span class="badge-item">☑️ {m}</span>', unsafe_allow_html=True)
                                
                        with col_mon:
                            st.caption("🤝 **Papel da Monitoria**")
                            st.write(row.get('Papel_Monitoria', 'Não informado'))
                            
                        with col_av:
                            st.caption("📝 **Avaliação**")
                            avs = [a.strip() for a in str(row['Avaliacoes']).split(",")]
                            for a in avs:
                                st.markdown(f'<span class="badge-av">☑️ {a}</span>', unsafe_allow_html=True)

                st.markdown("---")
                st.markdown("#### 📝 Atividades a Desenvolver")
                
                if not df_validos_comp.empty:
                    for idx, row in df_validos_comp.iterrows():
                        dev_tabela = row.get('Desenvolvimento', 'Não informado')
                        extra_detalhe = row.get('Detalhamento_Extra', '')
                        
                        st.markdown(f"""
                        <div class="activity-box">
                            <b>📌 Planejamento Quinzenal:</b><br>{dev_tabela}
                        </div>
                        """, unsafe_allow_html=True)
                        
                        if pd.notna(extra_detalhe) and str(extra_detalhe).strip() and str(extra_detalhe).strip() != "nan":
                            st.markdown("**📖 Detalhamento Metodológico e Roteiro de Aulas:**")
                            blocos = str(extra_detalhe).split("\n\n")
                            for blk in blocos:
                                if blk.strip():
                                    st.info(blk.strip())
                else:
                    st.caption("Nenhum detalhamento de atividades registrado no documento para este componente.")

                key_sugestao = f"{escola_sel}_{ano}_{termo_chave}"
                with st.expander(f"📁 Anexos e Materiais de Apoio — {comp_nome_oficial} ({ano})"):
                    st.write("Anexe arquivos complementares em **PDF** ou **GeoGebra (.ggb)** para este componente:")
                    uploaded_atividades = st.file_uploader(f"Carregar arquivo para {comp_nome_oficial}", type=["pdf", "ggb"], key=f"file_{key_sugestao}")
                    
                    if uploaded_atividades is not None:
                        save_attachment(key_sugestao, uploaded_atividades)
                        st.success(f"Arquivo '{uploaded_atividades.name}' salvo permanentemente!")

                    atividades_salvas = get_attachments(key_sugestao)
                    if atividades_salvas:
                        st.markdown("**Materiais Disponíveis para Download:**")
                        for sub_i, item in enumerate(atividades_salvas):
                            st.download_button(
                                label=f"📥 Baixar {item['nome']}",
                                data=item["bytes"],
                                file_name=item["nome"],
                                mime="application/octet-stream",
                                key=f"dl_{key_sugestao}_{sub_i}"
                            )
        st.markdown("---")

# --- ABA 2: GRÁFICOS DIAGNÓSTICOS ---
with tab2:
    st.subheader("Análise Diagnóstica Consolidada — GRE Recife Sul")
    df_validos = st.session_state.df_escolas[st.session_state.df_escolas["Metodologias"] != "Pendente"].copy()
    if ano_sel != "Todos":
        df_validos = df_validos[df_validos["Ano"] == ano_sel]
    
    if not df_validos.empty:
        m1, m2, m3 = st.columns(3)
        m1.metric("Escolas Analisadas", len(df_validos["Escola"].unique()))
        m2.metric("Registros Formatados", len(df_validos))
        m3.metric("Descritores Mapeados", len(df_validos["Descritores_SAEPE"].dropna().unique()))
        st.markdown("---")
        
        col_g1, col_g2 = st.columns(2)
        df_met = df_validos.assign(Metodologias=df_validos['Metodologias'].astype(str).str.split(',')).explode('Metodologias')
        df_met['Metodologias'] = df_met['Metodologias'].str.strip()
        
        df_av = df_validos.assign(Avaliacoes=df_validos['Avaliacoes'].astype(str).str.split(',')).explode('Avaliacoes')
        df_av['Avaliacoes'] = df_av['Avaliacoes'].str.strip()

        with col_g1:
            st.markdown(f"#### 🛠️ Metodologias Adotadas ({ano_sel})")
            met_counts = df_met['Metodologias'].value_counts().reset_index()
            met_counts.columns = ['Metodologia', 'Frequência']
            fig_met = px.bar(met_counts, y='Metodologia', x='Frequência', orientation='h', color='Frequência', color_continuous_scale='Blues', text_auto=True)
            fig_met.update_layout(yaxis={'categoryorder': 'total ascending'}, showlegend=False, margin=dict(l=0, r=0, t=30, b=0))
            st.plotly_chart(fig_met, use_container_width=True)

        with col_g2:
            st.markdown(f"#### 📝 Instrumentos Avaliativos ({ano_sel})")
            av_col = 'Avaliação' if 'Avaliação' in df_av.columns else 'Avaliacoes'
            av_counts = df_av[av_col].value_counts().reset_index()
            av_counts.columns = ['Avaliação', 'Frequência']
            fig_av = px.pie(av_counts, names='Avaliação', values='Frequência', hole=0.4, color_discrete_sequence=px.colors.qualitative.Pastel)
            fig_av.update_traces(textinfo='percent+label')
            fig_av.update_layout(margin=dict(l=0, r=0, t=30, b=0))
            st.plotly_chart(fig_av, use_container_width=True)

# --- ABA 3: EDITOR GENERALIZADO ---
with tab3:
    st.subheader("✏️ Editor Geral de Dados")
    edited_df = st.data_editor(st.session_state.df_escolas, num_rows="dynamic", use_container_width=True)
    if st.button("💾 Salvar Alterações"):
        st.session_state.df_escolas = edited_df
        save_data_to_disk(edited_df)
        st.success("Tabela geral atualizada e salva no disco!")