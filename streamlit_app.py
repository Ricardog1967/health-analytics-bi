import streamlit as st
import pandas as pd
import numpy as np
import plotly.express as px
import plotly.graph_objects as go
import zipfile
import xml.etree.ElementTree as ET
import os
import io

st.set_page_config(
    page_title="Health Analytics BI | Gestão Populacional",
    page_icon="🏥",
    layout="wide",
    initial_sidebar_state="expanded"
)

st.markdown("""
<style>
    .stApp { background-color: #F1F5F9; color: #0F172A; }
    section[data-testid="stSidebar"] { background-color: #FFFFFF; border-right: 1px solid #E2E8F0; }
    .kpi-card { background: #FFFFFF; border: 1px solid #E2E8F0; border-radius: 12px; padding: 18px; box-shadow: 0 2px 5px rgba(15,23,42,0.03); }
    .kpi-top { display: flex; justify-content: space-between; align-items: center; font-size: 12px; font-weight: 600; color: #64748B; }
    .badge { padding: 3px 8px; border-radius: 99px; font-size: 11px; font-weight: 700; }
    .b-blue { background: #DBEAFE; color: #1D4ED8; }
    .b-green { background: #DCFCE7; color: #15803D; }
    .b-red { background: #FEE2E2; color: #B91C1C; }
    .kpi-val { font-size: 26px; font-weight: 800; margin: 8px 0; color: #0F172A; }
    .prog-bg { width: 100%; height: 7px; background: #E2E8F0; border-radius: 99px; overflow: hidden; }
    .prog-fill { height: 100%; border-radius: 99px; }
    .kpi-foot { font-size: 12px; color: #64748B; margin-top: 8px; }
</style>
""", unsafe_allow_html=True)


def extrair_celula(celula):
    t = celula.attrib.get("t", "")
    if t == "inlineStr":
        return "".join([el.text for el in celula.iter() if el.tag.endswith("}t") and el.text])
    for el in celula.iter():
        if el.tag.endswith("}v") and el.text is not None:
            txt = el.text.strip()
            try:
                return float(txt) if "." in txt else int(txt)
            except ValueError:
                return txt
    return ""


@st.cache_data
def carregar_excel_nativo(conteudo_bytes):
    abas = {}
    with zipfile.ZipFile(io.BytesIO(conteudo_bytes), "r") as zf:
        wb_xml = ET.fromstring(zf.read("xl/workbook.xml"))
        nomes = [el.attrib["name"] for el in wb_xml.iter() if el.tag.endswith("}sheet")]
        for idx, nome in enumerate(nomes, start=1):
            sheet_xml = ET.fromstring(zf.read(f"xl/worksheets/sheet{idx}.xml"))
            linhas = []
            for row in sheet_xml.iter():
                if row.tag.endswith("}row"):
                    vals = [extrair_celula(c) for c in row if c.tag.endswith("}c")]
                    if vals:
                        linhas.append(vals)
            if len(linhas) >= 2:
                cab = [str(h).strip() for h in linhas[0]]
                abas[nome] = pd.DataFrame(linhas[1:], columns=cab)

    df_ben = abas.get("Beneficiarios", pd.DataFrame())
    df_uti = abas.get("Utilizacao_Sinistros", pd.DataFrame())
    df_reg = abas.get("Regras_Elegibilidade", pd.DataFrame())

    if not df_ben.empty and not df_uti.empty:
        cols_uti = [c for c in df_uti.columns if c not in ["ID_Beneficiario", "Carteira"]]
        df_full = pd.merge(df_ben, df_uti[["ID_Beneficiario"] + cols_uti], on="ID_Beneficiario", how="left")
    else:
        df_full = df_ben

    cols_num = [
        "Idade", "Receita_Mensal_R$", "Custo_Mensal_PMPM_R$", "Custo_Total_Anual_R$",
        "Qtd_Consultas_12m", "Qtd_Exames_12m", "Idas_Pronto_Socorro_12m", "Internacoes_12m",
        "Custo_Consultas_R$", "Custo_Exames_R$", "Custo_PS_Internacao_R$"
    ]
    for col in cols_num:
        if col in df_full.columns:
            df_full[col] = pd.to_numeric(df_full[col], errors="coerce").fillna(0)

    return df_full, df_reg
if not os.path.exists("base_health_analytics.xlsx"):
    from gerar_dados import exportar_excel
    exportar_excel("base_health_analytics.xlsx")

with st.sidebar:
    st.markdown("### 🏥 Health Analytics")
    st.caption("Inteligência em Saúde Populacional")
    st.divider()

    modulo = st.radio(
        "MÓDULOS ANALÍTICOS",
        [
            "📊 Visão Geral & Demografia",
            "🏥 Custos & Utilização Médica",
            "📈 Projeção Preditiva & ROI",
            "🎯 Elegibilidade & Programas",
            "🏛️ Comitê & Relatórios"
        ]
    )

    st.divider()
    upload = st.file_uploader("Importar Nova Planilha (.xlsx)", type=["xlsx"])
    if upload is not None:
        df_raw, df_regras = carregar_excel_nativo(upload.read())
        st.success("Nova base carregada!")
    else:
        with open("base_health_analytics.xlsx", "rb") as f:
            df_raw, df_regras = carregar_excel_nativo(f.read())

    st.divider()
    st.markdown("**FILTROS GLOBAIS**")
    carteiras_sel = st.multiselect("Carteira", sorted(df_raw["Carteira"].dropna().unique()), default=sorted(df_raw["Carteira"].dropna().unique()))
    planos_sel = st.multiselect("Tipo de Plano", sorted(df_raw["Tipo_Plano"].dropna().unique()), default=sorted(df_raw["Tipo_Plano"].dropna().unique()))
    riscos_sel = st.multiselect("Estratificação de Risco", ["Alto Risco", "Médio Risco", "Baixo Risco"], default=["Alto Risco", "Médio Risco", "Baixo Risco"])
    status_sel = st.selectbox("Status", ["Todos", "Ativo", "Inativo"])

df = df_raw[
    df_raw["Carteira"].isin(carteiras_sel) &
    df_raw["Tipo_Plano"].isin(planos_sel) &
    df_raw["Nivel_Risco"].isin(riscos_sel)
]
if status_sel != "Todos":
    df = df[df["Status"] == status_sel]

c_top1, c_top2 = st.columns([3, 1])
with c_top1:
    st.markdown("## Population Health Dashboard")
    st.caption(f"Exibindo **{len(df):,}** de **{len(df_raw):,}** beneficiários cadastrados")
with c_top2:
    csv_data = df.to_csv(index=False, sep=";").encode("utf-8-sig")
    st.download_button("📥 Exportar Relatório Filtrado (CSV)", csv_data, "relatorio_health_analytics.csv", "text/csv", use_container_width=True)

n = len(df)
ativos = len(df[df["Status"] == "Ativo"])
pct_ativos = (ativos / n * 100) if n else 0
custo_m = df["Custo_Mensal_PMPM_R$"].sum()
rec_m = df["Receita_Mensal_R$"].sum()
pmpm = (custo_m / n) if n else 0
sinistralidade = (custo_m / rec_m * 100) if rec_m else 0
qualidade = max(0.0, min(100.0, 100.0 - (sinistralidade - 65.0) * 0.8))

altos = df[df["Nivel_Risco"] == "Alto Risco"]
pct_alto = (len(altos) / n * 100) if n else 0
custo_a = df["Custo_Total_Anual_R$"].sum()
conc_alto = (altos["Custo_Total_Anual_R$"].sum() / custo_a * 100) if custo_a else 0

k1, k2, k3, k4 = st.columns(4)
with k1:
    st.markdown(f'<div class="kpi-card"><div class="kpi-top"><span>Custo Médio PMPM</span><span class="badge b-blue">Meta: R$ 650</span></div><div class="kpi-val">R$ {pmpm:,.2f}</div><div class="prog-bg"><div class="prog-fill" style="width:{min(100, pmpm/650*100):.0f}%;background:#2563EB;"></div></div><div class="kpi-foot">Sinistralidade global: <b>{sinistralidade:.1f}%</b></div></div>', unsafe_allow_html=True)
with k2:
    st.markdown(f'<div class="kpi-card"><div class="kpi-top"><span>Índice de Qualidade</span><span class="badge b-green">Benchmark 80%</span></div><div class="kpi-val">{qualidade:.1f}%</div><div class="prog-bg"><div class="prog-fill" style="width:{qualidade:.0f}%;background:#0D9488;"></div></div><div class="kpi-foot">Estabilidade clínica e prevenção</div></div>', unsafe_allow_html=True)
with k3:
    st.markdown(f'<div class="kpi-card"><div class="kpi-top"><span>Beneficiários Alto Risco</span><span class="badge b-red">{len(altos):,} vidas</span></div><div class="kpi-val">{pct_alto:.1f}%</div><div class="prog-bg"><div class="prog-fill" style="width:{min(100, pct_alto*2.5):.0f}%;background:#D97706;"></div></div><div class="kpi-foot">Concentram <b>{conc_alto:.1f}%</b> do custo anual</div></div>', unsafe_allow_html=True)
with k4:
    st.markdown(f'<div class="kpi-card"><div class="kpi-top"><span>Beneficiários Ativos</span><span class="badge b-green">{ativos:,} ativos</span></div><div class="kpi-val">{pct_ativos:.1f}%</div><div class="prog-bg"><div class="prog-fill" style="width:{pct_ativos:.0f}%;background:#2563EB;"></div></div><div class="kpi-foot">Total na seleção: <b>{n:,}</b></div></div>', unsafe_allow_html=True)

st.markdown("<br>", unsafe_allow_html=True)
if modulo == "📊 Visão Geral & Demografia":
    c1, c2 = st.columns(2)
    with c1:
        tipo_faixa = st.radio("Visualização Demográfica", ["Barras", "Rosca"], horizontal=True, key="v_faixa")
        ordem = ["0-17", "18-34", "35-49", "50-64", "65-79", "80+"]
        df_f = df["Faixa_Etaria"].value_counts().reindex(ordem).fillna(0).reset_index()
        df_f.columns = ["Faixa_Etaria", "Vidas"]
        if tipo_faixa == "Barras":
            fig = px.bar(df_f, x="Vidas", y="Faixa_Etaria", orientation="h", text="Vidas", title="Demografia por Faixa Etária", color_discrete_sequence=["#2563EB"])
        else:
            fig = px.pie(df_f, values="Vidas", names="Faixa_Etaria", hole=0.55, title="Demografia por Faixa Etária")
        fig.update_layout(paper_bgcolor="white", plot_bgcolor="white")
        st.plotly_chart(fig, use_container_width=True)

    with c2:
        met_cron = st.radio("Métrica Condições Crônicas", ["Volume de Vidas", "Custo Anual (R$)"], horizontal=True, key="m_cron")
        df_c = df[df["Condicao_Cronica"] != "Nenhuma"].groupby("Condicao_Cronica").agg(Vidas=("ID_Beneficiario", "count"), Custo=("Custo_Total_Anual_R$", "sum")).reset_index()
        col_y = "Vidas" if met_cron == "Volume de Vidas" else "Custo"
        df_c = df_c.sort_values(col_y, ascending=True)
        fig_c = px.bar(df_c, x=col_y, y="Condicao_Cronica", orientation="h", text_auto=".2s", title="Principais Condições Crônicas", color="Condicao_Cronica", color_discrete_sequence=px.colors.qualitative.Set2)
        fig_c.update_layout(paper_bgcolor="white", plot_bgcolor="white", showlegend=False)
        st.plotly_chart(fig_c, use_container_width=True)

    c3, c4 = st.columns(2)
    with c3:
        tipo_pl = st.radio("Visualização Tipo de Plano", ["Rosca", "Barras"], horizontal=True, key="v_pl")
        df_p = df["Tipo_Plano"].value_counts().reset_index()
        df_p.columns = ["Tipo_Plano", "Vidas"]
        if tipo_pl == "Rosca":
            fig_p = px.pie(df_p, values="Vidas", names="Tipo_Plano", hole=0.55, title="Distribuição por Tipo de Plano", color_discrete_sequence=["#2563EB", "#0D9488", "#F59E0B", "#7C3AED"])
        else:
            fig_p = px.bar(df_p, x="Vidas", y="Tipo_Plano", orientation="h", text="Vidas", title="Distribuição por Tipo de Plano", color="Tipo_Plano")
        fig_p.update_layout(paper_bgcolor="white", plot_bgcolor="white")
        st.plotly_chart(fig_p, use_container_width=True)

    with c4:
        met_r = st.radio("Métrica Risco Assistencial", ["Volume de Vidas", "Custo Anual (R$)"], horizontal=True, key="m_r")
        df_r = df.groupby("Nivel_Risco").agg(Vidas=("ID_Beneficiario", "count"), Custo=("Custo_Total_Anual_R$", "sum")).reset_index()
        col_r = "Vidas" if met_r == "Volume de Vidas" else "Custo"
        fig_r = px.pie(df_r, values=col_r, names="Nivel_Risco", hole=0.55, title="Estratificação de Risco Assistencial", color="Nivel_Risco", color_discrete_map={"Baixo Risco": "#10B981", "Médio Risco": "#F59E0B", "Alto Risco": "#EF4444"})
        fig_r.update_layout(paper_bgcolor="white")
        st.plotly_chart(fig_r, use_container_width=True)

elif modulo == "🏥 Custos & Utilização Médica":
    c1, c2 = st.columns(2)
    with c1:
        df_comp = pd.DataFrame({
            "Categoria": ["Consultas Médicas", "Exames Complementares", "PS & Internações"],
            "Valor": [df["Custo_Consultas_R$"].sum(), df["Custo_Exames_R$"].sum(), df["Custo_PS_Internacao_R$"].sum()]
        })
        fig_comp = px.pie(df_comp, values="Valor", names="Categoria", hole=0.55, title="Composição dos Custos Assistenciais (R$)", color_discrete_sequence=["#3B82F6", "#14B8A6", "#EF4444"])
        fig_comp.update_layout(paper_bgcolor="white")
        st.plotly_chart(fig_comp, use_container_width=True)

    with c2:
        st.markdown("#### Indicadores de Utilização Médica (12 meses)")
        div_n = n if n > 0 else 1
        df_ind = pd.DataFrame([
            {"Indicador": "Consultas Médicas", "Volume Total": f"{int(df['Qtd_Consultas_12m'].sum()):,}", "Média / Taxa": f"{df['Qtd_Consultas_12m'].sum()/div_n:.2f} / vida"},
            {"Indicador": "Exames Complementares", "Volume Total": f"{int(df['Qtd_Exames_12m'].sum()):,}", "Média / Taxa": f"{df['Qtd_Exames_12m'].sum()/div_n:.2f} / vida"},
            {"Indicador": "Idas ao Pronto-Socorro", "Volume Total": f"{int(df['Idas_Pronto_Socorro_12m'].sum()):,}", "Média / Taxa": f"{df['Idas_Pronto_Socorro_12m'].sum()/div_n*1000:.0f} / mil vidas"},
            {"Indicador": "Internações Hospitalares", "Volume Total": f"{int(df['Internacoes_12m'].sum()):,}", "Média / Taxa": f"{df['Internacoes_12m'].sum()/div_n*1000:.1f} / mil vidas"}
        ])
        st.dataframe(df_ind, use_container_width=True, hide_index=True)

elif modulo == "📈 Projeção Preditiva & ROI":
    st.markdown("#### Simulação Preditiva de Sinistralidade e Custo (Horizonte 12 Meses)")
    p1, p2 = st.columns(2)
    vcmh = p1.slider("Inflação Médica Anual (VCMH %)", 0, 40, 14) / 100.0
    adesao = p2.slider("Adesão aos Programas Preventivos (%)", 0, 100, 70) / 100.0

    meses = [f"Mês {i}" for i in range(1, 13)]
    taxa_m = (1 + vcmh) ** (1 / 12) - 1
    red_max = 0.16 * adesao
    serie_base = [custo_m * ((1 + taxa_m) ** m) for m in range(1, 13)]
    serie_otim = [serie_base[m - 1] * (1 - red_max * (m / 12)) for m in range(1, 13)]

    tot_base, tot_otim = sum(serie_base), sum(serie_otim)
    m1, m2, m3 = st.columns(3)
    m1.metric("Projeção Anual Sem Intervenção", f"R$ {tot_base:,.2f}")
    m2.metric("Projeção Com Gestão Preventiva", f"R$ {tot_otim:,.2f}")
    m3.metric("Economia Estimada (Cost Avoidance)", f"R$ {tot_base - tot_otim:,.2f}", f"-{(1 - tot_otim/tot_base)*100:.1f}%" if tot_base else "0%")

    fig_pred = go.Figure()
    fig_pred.add_trace(go.Scatter(x=meses, y=serie_base, mode="lines+markers", name="Tendência Inercial (VCMH)", line=dict(color="#DC2626", width=3)))
    fig_pred.add_trace(go.Scatter(x=meses, y=serie_otim, mode="lines+markers", name="Cenário com Gestão Preventiva", line=dict(color="#0D9488", width=3)))
    fig_pred.update_layout(title="Evolução Projetada de Custos Assistenciais (12 Meses)", paper_bgcolor="white", plot_bgcolor="white", hovermode="x unified")
    st.plotly_chart(fig_pred, use_container_width=True)
elif modulo == "🎯 Elegibilidade & Programas":
    st.markdown("#### Regras Paramétricas de Elegibilidade")
    contagem = df["Programa_Elegivel"].value_counts().to_dict()
    df_reg_view = df_regras.copy()
    df_reg_view["Elegiveis_na_Selecao"] = df_reg_view["Programa"].map(contagem).fillna(0).astype(int)
    st.dataframe(df_reg_view, use_container_width=True, hide_index=True)

    st.markdown("#### Simulador de Busca Ativa")
    s1, s2, s3 = st.columns(3)
    idade_min = s1.number_input("Idade Mínima", 0, 100, 50)
    ps_min = s2.number_input("Idas ao PS >=", 0, 20, 2)
    custo_min = s3.number_input("Custo Anual >= (R$)", 0, 200000, 5000, step=1000)

    df_sim = df[
        (df["Idade"] >= idade_min) &
        (df["Idas_Pronto_Socorro_12m"] >= ps_min) &
        (df["Custo_Total_Anual_R$"] >= custo_min)
    ].sort_values("Custo_Total_Anual_R$", ascending=False)

    st.info(f"**{len(df_sim):,} beneficiários elegíveis** • Impacto Financeiro Anual do Grupo: **R$ {df_sim['Custo_Total_Anual_R$'].sum():,.2f}**")
    st.dataframe(
        df_sim[["ID_Beneficiario", "Idade", "Tipo_Plano", "Condicao_Cronica", "Programa_Elegivel", "Idas_Pronto_Socorro_12m", "Internacoes_12m", "Custo_Total_Anual_R$"]].head(30),
        use_container_width=True, hide_index=True
    )

elif modulo == "🏛️ Comitê & Relatórios":
    st.markdown("#### Consolidação Executiva para Comitê de Saúde")
    df_comite = df.groupby("Carteira").agg(
        Total_Vidas=("ID_Beneficiario", "count"),
        Receita_Mensal=("Receita_Mensal_R$", "sum"),
        Custo_Mensal=("Custo_Mensal_PMPM_R$", "sum"),
        PMPM_Medio=("Custo_Mensal_PMPM_R$", "mean"),
        Alto_Risco=("Nivel_Risco", lambda x: (x == "Alto Risco").sum()),
        Internacoes=("Internacoes_12m", "sum")
    ).reset_index()
    df_comite["Sinistralidade_%"] = (df_comite["Custo_Mensal"] / df_comite["Receita_Mensal"] * 100).round(1)
    df_comite["PMPM_Medio"] = df_comite["PMPM_Medio"].round(2)
    st.dataframe(df_comite, use_container_width=True, hide_index=True)

    fig_com = go.Figure(data=[
        go.Bar(name="Receita Mensal (R$)", x=df_comite["Carteira"], y=df_comite["Receita_Mensal"], marker_color="#2563EB"),
        go.Bar(name="Custo Mensal (R$)", x=df_comite["Carteira"], y=df_comite["Custo_Mensal"], marker_color="#0D9488")
    ])
    fig_com.update_layout(barmode="group", title="Receita vs. Custo Assistencial por Carteira", paper_bgcolor="white", plot_bgcolor="white")
    st.plotly_chart(fig_com, use_container_width=True)
