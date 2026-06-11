"""
╔══════════════════════════════════════════════════════════════════╗
║     DASHBOARD DE GESTÃO DE ALMOXARIFADO - ANÁLISE DE COMPRAS    ║
║     Desenvolvido com: Streamlit + Plotly + Pandas               ║
╚══════════════════════════════════════════════════════════════════╝

Como rodar localmente:
  1. pip install streamlit pandas plotly openpyxl
  2. streamlit run dashboard_almoxarifado.py

Como publicar gratuitamente (Streamlit Community Cloud):
  1. Suba este arquivo para um repositório GitHub público ou privado.
  2. Acesse https://share.streamlit.io e clique em "New app".
  3. Conecte seu repositório, aponte para este arquivo e clique em "Deploy".
  4. Em ~2 minutos sua URL pública estará disponível.
"""

import streamlit as st
import pandas as pd
import plotly.graph_objects as go
from plotly.subplots import make_subplots
import warnings
warnings.filterwarnings("ignore")

# ═══════════════════════════════════════════════════════
# 1. CONFIGURAÇÃO GLOBAL DA PÁGINA
# ═══════════════════════════════════════════════════════
st.set_page_config(
    page_title="Gestão de Almoxarifado",
    page_icon="📦",
    layout="wide",
    initial_sidebar_state="expanded",
)

# ═══════════════════════════════════════════════════════
# 2. PALETA DE CORES E CSS CUSTOMIZADO (Dark Mode Premium)
# ═══════════════════════════════════════════════════════
COLORS = {
    "bg_main":       "#0e1117",
    "bg_card":       "#1a1d27",
    "bg_card2":      "#20232e",
    "border":        "#2a2d3a",
    "neon_green":    "#39ff85",
    "cyan":          "#00c9e4",
    "cyan_dim":      "#00788a",
    "white":         "#f0f2f6",
    "gray_text":     "#8b93a7",
    "yellow_alert":  "#f5c842",
    "red_alert":     "#ff4d6d",
}

BAR_GRADIENT = [
    "#39ff85", "#2de076", "#22c267", "#17a358", "#0c8549",
    "#065c33", "#033d22", "#011f12",
]

CSS = f"""
<style>
  @import url('https://fonts.googleapis.com/css2?family=Inter:wght@300;400;500;600;700;800&display=swap');

  html, body, [class*="css"] {{
      font-family: 'Inter', sans-serif;
      background-color: {COLORS['bg_main']};
      color: {COLORS['white']};
  }}
  [data-testid="stSidebar"] {{
      background-color: {COLORS['bg_card']} !important;
      border-right: 1px solid {COLORS['border']};
  }}
  [data-testid="stSidebar"] h1,
  [data-testid="stSidebar"] h2,
  [data-testid="stSidebar"] h3,
  [data-testid="stSidebar"] label {{
      color: {COLORS['white']} !important;
  }}
  .kpi-card {{
      background: {COLORS['bg_card']};
      border: 1px solid {COLORS['border']};
      border-radius: 14px;
      padding: 22px 20px 18px 20px;
      text-align: center;
  }}
  .kpi-card:hover {{ border-color: {COLORS['cyan']}; }}
  .kpi-label {{
      font-size: 11px;
      font-weight: 600;
      letter-spacing: 1.4px;
      text-transform: uppercase;
      color: {COLORS['gray_text']};
      margin-bottom: 8px;
  }}
  .kpi-value {{
      font-size: 32px;
      font-weight: 800;
      color: {COLORS['neon_green']};
      line-height: 1.1;
  }}
  .kpi-sub {{
      font-size: 12px;
      color: {COLORS['gray_text']};
      margin-top: 4px;
  }}
  .section-title {{
      font-size: 13px;
      font-weight: 700;
      letter-spacing: 1.6px;
      text-transform: uppercase;
      color: {COLORS['cyan']};
      border-left: 3px solid {COLORS['neon_green']};
      padding-left: 10px;
      margin: 24px 0 14px 0;
  }}
  .chart-box {{
      background: {COLORS['bg_card']};
      border: 1px solid {COLORS['border']};
      border-radius: 14px;
      padding: 6px;
  }}
  [data-testid="stFileUploader"] {{
      background: {COLORS['bg_card2']};
      border: 1.5px dashed {COLORS['cyan_dim']};
      border-radius: 12px;
      padding: 12px;
  }}
  div[data-baseweb="select"] > div {{
      background-color: {COLORS['bg_card2']} !important;
      border-color: {COLORS['border']} !important;
      color: {COLORS['white']} !important;
  }}
  footer {{ visibility: hidden; }}
</style>
"""
st.markdown(CSS, unsafe_allow_html=True)

# ═══════════════════════════════════════════════════════
# 3. UTILITÁRIOS
# ═══════════════════════════════════════════════════════
PLOTLY_LAYOUT = dict(
    template="plotly_dark",
    paper_bgcolor="rgba(0,0,0,0)",
    plot_bgcolor="rgba(0,0,0,0)",
    font=dict(family="Inter, sans-serif", color=COLORS["white"], size=12),
    margin=dict(l=14, r=14, t=36, b=14),
    legend=dict(bgcolor="rgba(0,0,0,0)", bordercolor=COLORS["border"],
                borderwidth=1, font=dict(size=11)),
)

def fmt_brl(v):
    return f"R$ {v:,.2f}".replace(",", "X").replace(".", ",").replace("X", ".")

def fmt_num(v, suffix=""):
    if v >= 1_000_000: return f"{v/1_000_000:.1f}M{suffix}"
    if v >= 1_000:     return f"{v/1_000:.1f}K{suffix}"
    return f"{v:,.0f}{suffix}"

def kpi_card(label, value, sub=""):
    sub_html = f'<div class="kpi-sub">{sub}</div>' if sub else ""
    return (f'<div class="kpi-card"><div class="kpi-label">{label}</div>'
            f'<div class="kpi-value">{value}</div>{sub_html}</div>')

def section_title(text):
    st.markdown(f'<div class="section-title">{text}</div>', unsafe_allow_html=True)

def find_col(df, candidates):
    """Retorna o primeiro nome de coluna encontrado no DataFrame."""
    for c in candidates:
        if c in df.columns:
            return c
    return None

# ═══════════════════════════════════════════════════════
# 4. CARREGAMENTO E MERGE DAS ABAS
# ═══════════════════════════════════════════════════════
def load_and_merge(file):
    """
    Lê as abas 'base total' e 'meus materiais' do Excel,
    realiza INNER JOIN por CODIGO_PRODUTO e trata tipos.
    """
    xl = pd.ExcelFile(file)

    # Valida abas obrigatórias
    sheet_map = {s.strip().lower(): s for s in xl.sheet_names}
    for required in ["base total", "meus materiais"]:
        if required not in sheet_map:
            raise ValueError(
                f"Aba '{required}' não encontrada. "
                f"Abas disponíveis: {xl.sheet_names}"
            )

    df_base = pd.read_excel(file, sheet_name=sheet_map["base total"])
    df_mats = pd.read_excel(file, sheet_name=sheet_map["meus materiais"])

    # Normaliza nomes de colunas
    df_base.columns = [str(c).strip().upper() for c in df_base.columns]
    df_mats.columns = [str(c).strip().upper() for c in df_mats.columns]

    # Detecta coluna de join
    join_candidates = [
        "CODIGO_PRODUTO", "COD_PRODUTO", "CODIGO PRODUTO",
        "CÓDIGO_PRODUTO", "CÓDIGO PRODUTO", "PRODUCT_CODE",
    ]
    cb = find_col(df_base, join_candidates)
    cm = find_col(df_mats, join_candidates)
    if not cb or not cm:
        raise ValueError(
            "Coluna CODIGO_PRODUTO não encontrada.\n"
            f"base total: {list(df_base.columns)[:8]}\n"
            f"meus materiais: {list(df_mats.columns)[:8]}"
        )

    df_base = df_base.rename(columns={cb: "CODIGO_PRODUTO"})
    df_mats = df_mats.rename(columns={cm: "CODIGO_PRODUTO"})

    # INNER JOIN
    df = pd.merge(df_base, df_mats, on="CODIGO_PRODUTO", how="inner")

    # Tratamento de datas
    for col in ["DATA_EMISSAO", "DATA_ENTRADA"]:
        if col in df.columns:
            df[col] = pd.to_datetime(df[col], errors="coerce", dayfirst=True)

    if "DATA_EMISSAO" in df.columns and "DATA_ENTRADA" in df.columns:
        df["LEAD_TIME_DIAS"] = (df["DATA_ENTRADA"] - df["DATA_EMISSAO"]).dt.days.clip(lower=0)

    if "DATA_ENTRADA" in df.columns:
        df["MES_NOME"] = df["DATA_ENTRADA"].dt.strftime("%b/%Y")
        df["MES_NUM"]  = df["DATA_ENTRADA"].dt.to_period("M")

    # Normaliza coluna de quantidade
    qtd_col = find_col(df, ["SUM(IE.QTD_ITEM)", "QTD_ITEM", "QUANTIDADE", "QTD"])
    if qtd_col and qtd_col != "QTD_ITEM":
        df = df.rename(columns={qtd_col: "QTD_ITEM"})

    # Converte numéricas
    for col in ["VALOR_LIQUIDO", "VALOR_ITEM", "QTD_ITEM", "LEAD_TIME_DIAS"]:
        if col in df.columns:
            df[col] = pd.to_numeric(df[col], errors="coerce").fillna(0)

    return df

# ═══════════════════════════════════════════════════════
# 5. SIDEBAR — UPLOAD E FILTROS
# ═══════════════════════════════════════════════════════
with st.sidebar:
    st.markdown(
        f"""<div style='text-align:center; padding:10px 0 20px 0;'>
            <div style='font-size:30px;'>📦</div>
            <div style='font-size:16px; font-weight:800; color:{COLORS["white"]};'>
                Gestão de Almoxarifado</div>
            <div style='font-size:10px; color:{COLORS["gray_text"]}; letter-spacing:2px;
                        text-transform:uppercase; margin-top:4px;'>
                Análise de Recebimentos</div></div>""",
        unsafe_allow_html=True,
    )

    st.markdown("---")
    st.markdown(
        f"<div style='font-size:11px; font-weight:700; letter-spacing:1.4px; "
        f"text-transform:uppercase; color:{COLORS['gray_text']}; margin-bottom:8px;'>"
        f"📂 Importar Planilha</div>",
        unsafe_allow_html=True,
    )
    uploaded_file = st.file_uploader(
        label="Selecione o arquivo Excel (.xlsx)",
        type=["xlsx"],
        help="Deve conter as abas 'base total' e 'meus materiais'.",
    )

    df_filtrado = None
    df_raw      = None

    if uploaded_file:
        try:
            df_raw = load_and_merge(uploaded_file)

            st.markdown("---")
            st.markdown(
                f"<div style='font-size:11px; font-weight:700; letter-spacing:1.4px; "
                f"text-transform:uppercase; color:{COLORS['gray_text']}; margin-bottom:8px;'>"
                f"🎛️ Filtros Globais</div>",
                unsafe_allow_html=True,
            )

            # Filtro Tipo de Material
            tipo_col = find_col(df_raw, [
                "TIPO DE MATERIAL", "TIPO_DE_MATERIAL", "TIPO_MATERIAL", "TIPO MATERIAL"
            ])
            tipos = ["Todos"]
            if tipo_col:
                tipos += sorted(df_raw[tipo_col].dropna().unique().tolist())
            sel_tipo = st.selectbox("Tipo de Material", tipos)

            # Filtro Mês
            meses = ["Todos"]
            if "MES_NOME" in df_raw.columns:
                meses_ord = (
                    df_raw.dropna(subset=["MES_NUM"])
                    .sort_values("MES_NUM")["MES_NOME"]
                    .unique().tolist()
                )
                meses += meses_ord
            sel_mes = st.selectbox("Mês de Entrada", meses)

            # Aplica filtros
            df_filtrado = df_raw.copy()
            if sel_tipo != "Todos" and tipo_col:
                df_filtrado = df_filtrado[df_filtrado[tipo_col] == sel_tipo]
            if sel_mes != "Todos" and "MES_NOME" in df_filtrado.columns:
                df_filtrado = df_filtrado[df_filtrado["MES_NOME"] == sel_mes]

            st.markdown("---")
            st.markdown(
                f"<div style='font-size:11px; color:{COLORS['gray_text']};'>"
                f"✅ <b style='color:{COLORS['neon_green']};'>{len(df_filtrado):,}</b> registros"
                f"</div>",
                unsafe_allow_html=True,
            )

        except Exception as e:
            st.error(f"❌ Erro ao processar o arquivo:\n\n{e}")

# ═══════════════════════════════════════════════════════
# 6. ÁREA PRINCIPAL
# ═══════════════════════════════════════════════════════
st.markdown(
    f"""<div style='padding:6px 0 20px 0;'>
        <h1 style='font-size:26px; font-weight:800; color:{COLORS["white"]}; margin:0;'>
            Dashboard de Recebimentos & Spend</h1>
        <p style='font-size:13px; color:{COLORS["gray_text"]}; margin:4px 0 0 0;'>
            Cruzamento automático · Aba
            <b style="color:{COLORS['cyan']}">base total</b> ×
            <b style="color:{COLORS['cyan']}">meus materiais</b></p></div>""",
    unsafe_allow_html=True,
)

# ── Estado sem upload ──
if df_filtrado is None:
    st.markdown(
        f"""<div style='background:{COLORS["bg_card"]}; border:1.5px dashed {COLORS["cyan_dim"]};
                border-radius:18px; padding:56px 40px; text-align:center; margin-top:20px;'>
            <div style='font-size:52px; margin-bottom:16px;'>📂</div>
            <h2 style='font-size:22px; font-weight:700; color:{COLORS["white"]}; margin:0 0 10px 0;'>
                Nenhum arquivo carregado</h2>
            <p style='color:{COLORS["gray_text"]}; font-size:14px; max-width:480px; margin:0 auto;'>
                Faça o upload da planilha Excel pela barra lateral à esquerda.<br>
                O arquivo deve conter as abas
                <b style="color:{COLORS['cyan']}">base total</b> e
                <b style="color:{COLORS['cyan']}">meus materiais</b> com a coluna
                <b style="color:{COLORS['neon_green']}">CODIGO_PRODUTO</b> em ambas.
            </p>
            <div style='margin-top:24px; font-size:12px; color:{COLORS["gray_text"]}; letter-spacing:.8px;'>
                Formato suportado: <b>.xlsx</b></div></div>""",
        unsafe_allow_html=True,
    )
    st.stop()

df = df_filtrado  # alias

# ═══════════════════════════════════════════════════════
# 7. LINHA 1 — KPIs PRINCIPAIS
# ═══════════════════════════════════════════════════════
section_title("📊 Indicadores Principais")

spend_total  = df["VALOR_LIQUIDO"].sum()   if "VALOR_LIQUIDO"    in df.columns else 0
volume_total = df["QTD_ITEM"].sum()        if "QTD_ITEM"         in df.columns else 0
lead_medio   = df["LEAD_TIME_DIAS"].mean() if "LEAD_TIME_DIAS"   in df.columns else 0
total_nfs    = df["NF"].nunique()          if "NF"               in df.columns else len(df)

k1, k2, k3, k4 = st.columns(4)
with k1:
    st.markdown(kpi_card("Spend Total Líquido", fmt_brl(spend_total), "Valor líquido acumulado"),
                unsafe_allow_html=True)
with k2:
    st.markdown(kpi_card("Volume Recebido", fmt_num(volume_total, " un/kg"), "Quantidade total"),
                unsafe_allow_html=True)
with k3:
    st.markdown(kpi_card("Lead Time Médio", f"{lead_medio:.1f} dias", "Emissão → Entrada"),
                unsafe_allow_html=True)
with k4:
    st.markdown(kpi_card("NFs Processadas", f"{total_nfs:,}", "Notas fiscais distintas"),
                unsafe_allow_html=True)

# ═══════════════════════════════════════════════════════
# 8. LINHA 2 — GRÁFICOS DE TENDÊNCIA
# ═══════════════════════════════════════════════════════
section_title("📈 Tendência Mensal & Custo Unitário")

g1, g2 = st.columns([3, 2], gap="medium")

# ── Gráfico 1: Evolução Mensal Gasto × Volume ──
with g1:
    st.markdown('<div class="chart-box">', unsafe_allow_html=True)
    if "MES_NUM" in df.columns and "VALOR_LIQUIDO" in df.columns:
        df_monthly = (
            df.dropna(subset=["MES_NUM"])
            .groupby("MES_NUM", as_index=False)
            .agg(MES_NOME=("MES_NOME", "first"),
                 GASTO=("VALOR_LIQUIDO", "sum"),
                 VOLUME=("QTD_ITEM", "sum"))
            .sort_values("MES_NUM")
        )
        fig1 = make_subplots(specs=[[{"secondary_y": True}]])
        fig1.add_trace(
            go.Scatter(
                x=df_monthly["MES_NOME"], y=df_monthly["GASTO"],
                name="Gasto (R$)", mode="lines+markers",
                line=dict(color=COLORS["neon_green"], width=2.5, shape="spline"),
                marker=dict(size=7, color=COLORS["neon_green"],
                            line=dict(width=1.5, color=COLORS["bg_main"])),
                fill="tozeroy", fillcolor="rgba(57,255,133,0.07)",
            ), secondary_y=False,
        )
        fig1.add_trace(
            go.Scatter(
                x=df_monthly["MES_NOME"], y=df_monthly["VOLUME"],
                name="Volume (un/kg)", mode="lines+markers",
                line=dict(color=COLORS["cyan"], width=2, dash="dot", shape="spline"),
                marker=dict(size=6, color=COLORS["cyan"]),
            ), secondary_y=True,
        )
        fig1.update_layout(
            **PLOTLY_LAYOUT, height=330,
            title=dict(text="Gasto Total vs Volume Recebido — Evolução Mensal",
                       font=dict(size=13, color=COLORS["white"]), x=0.01),
        )
        fig1.update_yaxes(title_text="Gasto (R$)", secondary_y=False,
                          gridcolor=COLORS["border"], tickfont=dict(size=10))
        fig1.update_yaxes(title_text="Volume", secondary_y=True,
                          gridcolor="rgba(0,0,0,0)", tickfont=dict(size=10))
        fig1.update_xaxes(gridcolor=COLORS["border"], tickfont=dict(size=10))
        st.plotly_chart(fig1, use_container_width=True)
    else:
        st.info("Colunas DATA_ENTRADA e VALOR_LIQUIDO necessárias.")
    st.markdown('</div>', unsafe_allow_html=True)

# ── Gráfico 2: Top 5 Custo Médio Unitário ──
with g2:
    st.markdown('<div class="chart-box">', unsafe_allow_html=True)
    if "VALOR_ITEM" in df.columns and "QTD_ITEM" in df.columns:
        desc_col = find_col(df, ["DESCRICAO_PRODUTO", "DESCRICAO", "DESC_PRODUTO",
                                 "NOME_PRODUTO", "PRODUTO"])
        grp_col = desc_col if desc_col else "CODIGO_PRODUTO"
        df_cmu = (
            df[df["QTD_ITEM"] > 0]
            .groupby(grp_col, as_index=False)
            .agg(TOTAL_VALOR=("VALOR_ITEM", "sum"), QTD=("QTD_ITEM", "sum"))
        )
        df_cmu["CMU"] = df_cmu["TOTAL_VALOR"] / df_cmu["QTD"]
        df_cmu = df_cmu.nlargest(5, "CMU").sort_values("CMU")
        df_cmu[grp_col] = df_cmu[grp_col].astype(str).str[:28]

        fig2 = go.Figure()
        fig2.add_trace(go.Bar(
            x=df_cmu["CMU"], y=df_cmu[grp_col], orientation="h",
            marker=dict(color=BAR_GRADIENT[:len(df_cmu)], line=dict(width=0)),
            text=[fmt_brl(v) for v in df_cmu["CMU"]],
            textposition="outside", textfont=dict(size=10, color=COLORS["white"]),
        ))
        fig2.update_layout(
            **PLOTLY_LAYOUT, height=330,
            title=dict(text="Top 5 — Custo Médio Unitário (R$/un)",
                       font=dict(size=13, color=COLORS["white"]), x=0.01),
            xaxis=dict(gridcolor=COLORS["border"], tickfont=dict(size=10)),
            yaxis=dict(tickfont=dict(size=10)),
        )
        st.plotly_chart(fig2, use_container_width=True)
    else:
        st.info("Colunas VALOR_ITEM e QTD_ITEM necessárias.")
    st.markdown('</div>', unsafe_allow_html=True)

# ═══════════════════════════════════════════════════════
# 9. LINHA 3 — TABELAS: FORNECEDORES, LEAD TIME, UF
# ═══════════════════════════════════════════════════════
section_title("🏆 Fornecedores · Lead Time · Distribuição Geográfica")

t1, t2, t3 = st.columns(3, gap="medium")

# ── Tabela 1: Curva ABC Fornecedores ──
with t1:
    st.markdown(
        f"<div style='font-size:12px; font-weight:600; color:{COLORS['cyan']}; "
        f"margin-bottom:8px;'>📋 Curva ABC — Top Fornecedores</div>",
        unsafe_allow_html=True,
    )
    forn_col = find_col(df, ["NOME_FORNECEDOR", "FORNECEDOR", "RAZAO_SOCIAL", "NOME FORNECEDOR"])
    if forn_col and "VALOR_LIQUIDO" in df.columns:
        df_abc = (
            df.groupby(forn_col, as_index=False)["VALOR_LIQUIDO"]
            .sum().sort_values("VALOR_LIQUIDO", ascending=False).head(10)
        )
        total_gasto = df["VALOR_LIQUIDO"].sum()
        df_abc["% Part."]   = (df_abc["VALOR_LIQUIDO"] / total_gasto * 100).round(1).astype(str) + "%"
        df_abc["Gasto (R$)"] = df_abc["VALOR_LIQUIDO"].apply(fmt_brl)
        df_abc = df_abc.rename(columns={forn_col: "Fornecedor"})
        st.dataframe(df_abc[["Fornecedor", "Gasto (R$)", "% Part."]],
                     use_container_width=True, hide_index=True)
    else:
        st.info("Coluna FORNECEDOR e VALOR_LIQUIDO necessárias.")

# ── Painel 2: Lead Time e Variabilidade ──
with t2:
    st.markdown(
        f"<div style='font-size:12px; font-weight:600; color:{COLORS['cyan']}; "
        f"margin-bottom:8px;'>⚡ Lead Time — Variabilidade por Produto</div>",
        unsafe_allow_html=True,
    )
    if "LEAD_TIME_DIAS" in df.columns:
        grp_lt = find_col(df, ["DESCRICAO_PRODUTO", "DESCRICAO", "CODIGO_PRODUTO"])
        if grp_lt:
            df_lt = (
                df[df["LEAD_TIME_DIAS"] > 0]
                .groupby(grp_lt)["LEAD_TIME_DIAS"]
                .agg(Media="mean", Min="min", Max="max", DP="std", N="count")
                .reset_index()
            )
            df_lt = (df_lt[df_lt["N"] >= 2]
                     .sort_values("DP", ascending=False).head(10))
            df_lt["Media"] = df_lt["Media"].round(1)
            df_lt["DP"]    = df_lt["DP"].round(1)
            df_lt[grp_lt]  = df_lt[grp_lt].astype(str).str[:22]
            df_lt.columns  = [grp_lt, "Média (d)", "Mín", "Máx", "Desvio (σ)", "Qtd"]
            st.dataframe(df_lt, use_container_width=True, hide_index=True)

            # Mini gráfico
            if len(df_lt) > 0:
                fig_lt = go.Figure()
                fig_lt.add_trace(go.Bar(
                    x=df_lt[grp_lt], y=df_lt["Desvio (σ)"],
                    marker_color=COLORS["yellow_alert"],
                    name="Desvio (dias)",
                ))
                fig_lt.update_layout(
                    **PLOTLY_LAYOUT, height=210,
                    margin=dict(l=8, r=8, t=28, b=42),
                    title=dict(text="Instabilidade de Entrega (σ)",
                               font=dict(size=11), x=0.01),
                    xaxis=dict(tickfont=dict(size=8), tickangle=-30),
                    yaxis=dict(gridcolor=COLORS["border"], tickfont=dict(size=9)),
                )
                st.plotly_chart(fig_lt, use_container_width=True)
    else:
        st.info("Colunas DATA_EMISSAO e DATA_ENTRADA necessárias.")

# ── Gráfico 3: Gasto por UF ──
with t3:
    st.markdown(
        f"<div style='font-size:12px; font-weight:600; color:{COLORS['cyan']}; "
        f"margin-bottom:8px;'>🌎 Gasto Total por Estado (COD_UF)</div>",
        unsafe_allow_html=True,
    )
    uf_col = find_col(df, ["COD_UF", "UF", "ESTADO"])
    if uf_col and "VALOR_LIQUIDO" in df.columns:
        df_uf = (
            df.groupby(uf_col, as_index=False)["VALOR_LIQUIDO"]
            .sum().sort_values("VALOR_LIQUIDO", ascending=False).head(12)
        )
        fig3 = go.Figure()
        fig3.add_trace(go.Bar(
            x=df_uf[uf_col].astype(str), y=df_uf["VALOR_LIQUIDO"],
            marker=dict(
                color=df_uf["VALOR_LIQUIDO"],
                colorscale=[[0, COLORS["cyan_dim"]], [1, COLORS["cyan"]]],
                showscale=False, line=dict(width=0),
            ),
            text=[fmt_brl(v) for v in df_uf["VALOR_LIQUIDO"]],
            textposition="outside", textfont=dict(size=9, color=COLORS["white"]),
        ))
        fig3.update_layout(
            **PLOTLY_LAYOUT, height=320,
            title=dict(text="Top Estados por Gasto (R$)",
                       font=dict(size=12), x=0.01),
            xaxis=dict(tickfont=dict(size=11), title="UF"),
            yaxis=dict(gridcolor=COLORS["border"], tickfont=dict(size=9)),
        )
        st.plotly_chart(fig3, use_container_width=True)

        df_uf["Gasto (R$)"] = df_uf["VALOR_LIQUIDO"].apply(fmt_brl)
        st.dataframe(df_uf[[uf_col, "Gasto (R$)"]].rename(columns={uf_col: "UF"}),
                     use_container_width=True, hide_index=True)
    else:
        st.info("Coluna COD_UF/UF e VALOR_LIQUIDO necessárias.")

# ═══════════════════════════════════════════════════════
# 10. RODAPÉ
# ═══════════════════════════════════════════════════════
st.markdown(
    f"""<div style='margin-top:40px; padding-top:16px;
                border-top:1px solid {COLORS["border"]};
                text-align:center; font-size:11px; color:{COLORS["gray_text"]};'>
        Dashboard de Gestão de Almoxarifado &nbsp;·&nbsp;
        Construído com <b style="color:{COLORS['cyan']}">Streamlit</b> +
        <b style="color:{COLORS['neon_green']}">Plotly</b> +
        <b style="color:{COLORS['white']}">Pandas</b></div>""",
    unsafe_allow_html=True,
)
