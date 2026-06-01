import streamlit as st
import pandas as pd
import numpy as np
import plotly.express as px
import plotly.graph_objects as go
from plotly.subplots import make_subplots
import os
import re
from datetime import datetime
import glob

# ─────────────────────────────────────────────
#  CONFIGURAÇÃO DA PÁGINA
# ─────────────────────────────────────────────
st.set_page_config(
    page_title="Dashboard Compras & Logística",
    page_icon="📊",
    layout="wide",
    initial_sidebar_state="expanded"
)

# ─────────────────────────────────────────────
#  ESTILO CSS
# ─────────────────────────────────────────────
st.markdown("""
<style>
    .main { background-color: #0f1117; }
    .block-container { padding-top: 1.5rem; padding-bottom: 1rem; }

    .kpi-card {
        background: linear-gradient(135deg, #1e2130 0%, #252840 100%);
        border-radius: 12px;
        padding: 20px 24px;
        border-left: 4px solid;
        margin-bottom: 10px;
        box-shadow: 0 4px 15px rgba(0,0,0,0.3);
    }
    .kpi-card.verde  { border-color: #00c9a7; }
    .kpi-card.azul   { border-color: #4e7fff; }
    .kpi-card.laranja{ border-color: #ff9f43; }
    .kpi-card.roxo   { border-color: #a29bfe; }
    .kpi-card.vermelho{ border-color: #ff6b6b; }

    .kpi-label { color: #a0aec0; font-size: 0.78rem; font-weight: 600; text-transform: uppercase; letter-spacing: 0.05em; margin-bottom: 4px; }
    .kpi-value { color: #ffffff; font-size: 1.6rem; font-weight: 800; line-height: 1.2; }
    .kpi-sub   { color: #718096; font-size: 0.75rem; margin-top: 4px; }

    .section-title {
        color: #e2e8f0;
        font-size: 1.1rem;
        font-weight: 700;
        border-bottom: 2px solid #2d3748;
        padding-bottom: 6px;
        margin: 20px 0 14px 0;
    }
    .status-badge {
        display: inline-block;
        padding: 3px 10px;
        border-radius: 12px;
        font-size: 0.75rem;
        font-weight: 600;
    }
    .sidebar-info {
        background: #1e2130;
        border-radius: 8px;
        padding: 12px;
        margin-top: 10px;
        font-size: 0.8rem;
        color: #a0aec0;
    }
</style>
""", unsafe_allow_html=True)

# ─────────────────────────────────────────────
#  FUNÇÕES DE CARREGAMENTO
# ─────────────────────────────────────────────
PASTA = os.path.join(os.path.dirname(__file__), "planilhas")
CORTE_PAGTO = pd.Timestamp('2026-05-01')


def encontrar_arquivo(pasta, padrao):
    """Encontra o arquivo mais recente que bate com o padrão."""
    arquivos = glob.glob(os.path.join(pasta, f"*{padrao}*"))
    if not arquivos:
        return None
    return max(arquivos, key=os.path.getmtime)


def conv_data_excel(val):
    if pd.isna(val):
        return None
    try:
        if isinstance(val, (int, float)):
            return pd.Timestamp('1899-12-30') + pd.Timedelta(days=int(val))
        return pd.to_datetime(val, errors='coerce')
    except Exception:
        return None


@st.cache_data(ttl=300)
def carregar_reducao(pasta):
    """Lê todas as abas mensais da planilha de redução."""
    arq = encontrar_arquivo(pasta, "REDUCAO")
    if not arq:
        return pd.DataFrame()

    import openpyxl
    wb = openpyxl.load_workbook(arq, read_only=True)
    abas_mes = [a for a in wb.sheetnames if re.match(r'\d{2}[-/]\d{4}|\d{2}-\d{2}', a)]

    def parse_mes(nome):
        nome = nome.replace('/', '-')
        partes = nome.split('-')
        if len(partes) == 2:
            m, a = partes
            if len(a) == 2:
                a = '20' + a
            try:
                return pd.Timestamp(f"{a}-{m}-01")
            except Exception:
                return None
        return None

    registros = []
    for aba in abas_mes:
        dt = parse_mes(aba)
        if dt is None:
            continue
        try:
            df = pd.read_excel(arq, sheet_name=aba, header=None)
            total = float(df.iloc[0, 2]) if pd.notna(df.iloc[0, 2]) else 0

            fornecedor_atual = None

            # Formato antigo: "Fornecedor: XXX" + linha "Subtotal"
            tem_formato_antigo = any(
                isinstance(row.iloc[0], str) and 'Fornecedor:' in str(row.iloc[0])
                for _, row in df.iterrows()
            )

            if tem_formato_antigo:
                for _, row in df.iterrows():
                    val0 = row.iloc[0]
                    if isinstance(val0, str) and 'Fornecedor:' in val0:
                        fornecedor_atual = val0.replace('Fornecedor:', '').strip()
                    for j, val in enumerate(row):
                        if isinstance(val, str) and 'Subtotal' in val:
                            sub_val = row.iloc[j + 1] if j + 1 < len(row) else 0
                            if pd.notna(sub_val) and float(sub_val) > 0 and fornecedor_atual:
                                registros.append({
                                    'mes': dt, 'aba': aba,
                                    'fornecedor': fornecedor_atual,
                                    'subtotal': float(sub_val),
                                    'total_mes': total
                                })
                                fornecedor_atual = None
            else:
                # Formato novo: título em célula isolada + subtotal em linha com 1 número
                IGNORAR = {'descrição', 'descontos', 'total descontos', 'total  descontos',
                           'descontos mês', 'pc', 'quant', 'metros', 'descrição filial'}
                for i, row in df.iterrows():
                    if i == 0:
                        continue
                    vals = [(j, v) for j, v in enumerate(row)
                            if pd.notna(v) and str(v).strip() != '']
                    if len(vals) == 1:
                        j, v = vals[0]
                        if isinstance(v, str):
                            txt = v.strip()
                            txt_lower = txt.lower()
                            if (txt and len(txt) > 3
                                    and not any(ig in txt_lower for ig in IGNORAR)
                                    and not txt_lower.startswith('desconto')
                                    and not txt_lower.startswith('preço')
                                    and not txt_lower.startswith('custo')):
                                fornecedor_atual = txt
                        elif isinstance(v, (int, float)) and fornecedor_atual and float(v) > 0:
                            registros.append({
                                'mes': dt, 'aba': aba,
                                'fornecedor': fornecedor_atual,
                                'subtotal': float(v),
                                'total_mes': total
                            })
                            fornecedor_atual = None
        except Exception:
            continue

    return pd.DataFrame(registros) if registros else pd.DataFrame()


@st.cache_data(ttl=300)
def carregar_fretes(pasta):
    arq = encontrar_arquivo(pasta, "FRETE")
    if not arq:
        return pd.DataFrame()
    try:
        df = pd.read_excel(arq, sheet_name="BASE")
        for col in ['DATA EXP. PRODUÇÃO', 'DATA REAL EXPEDIÇÃO', 'DATA ENTREGA']:
            df[col] = df[col].apply(conv_data_excel)
        df['ORC. FRETE POLIMETAL'] = pd.to_numeric(df['ORC. FRETE POLIMETAL'], errors='coerce').fillna(0)
        df['VALOR TOTAL CONTRATADO'] = pd.to_numeric(df['VALOR TOTAL CONTRATADO'], errors='coerce').fillna(0)
        df['RESULTADO'] = df['ORC. FRETE POLIMETAL'] - df['VALOR TOTAL CONTRATADO']
        df['STATUS_CLEAN'] = df['STATUS ENTREGA'].astype(str).str.strip()
        return df
    except Exception:
        return pd.DataFrame()


@st.cache_data(ttl=300)
def carregar_contas(pasta):
    arq = encontrar_arquivo(pasta, "ALLANA")
    if not arq:
        return pd.DataFrame()

    try:
        df = pd.read_excel(arq)
    except Exception:
        return pd.DataFrame()

    parc_cols = ['PRIMEIRA PARCELA','SEGUNDA PARCELA','TERCEIRA PARCELA','QUARTA PARCELA',
                 'QUINTA PARCELA','SEXTA PARCELA','SETIMA PARCELA','OITAVA PARCELA']

    col_nf      = 'NUMERO_NF'        if 'NUMERO_NF'        in df.columns else 'NUMERO DA NF'
    col_total   = 'VALOR_TOTAL'      if 'VALOR_TOTAL'      in df.columns else 'VALOR TOTAL'
    col_item    = 'DESC_ITEM'        if 'DESC_ITEM'        in df.columns else 'DESC_ITEM'
    col_grupo   = 'DESC_GRUPO'       if 'DESC_GRUPO'       in df.columns else 'DESC_GRUPO'
    col_comprad = 'COMPRADOR_PC'     if 'COMPRADOR_PC'     in df.columns else 'COMPRADOR'
    col_cond    = 'CONDICAO_PAGTO_PC' if 'CONDICAO_PAGTO_PC' in df.columns else 'CONDIÇAO DE PAGAMENTO'
    venc_cols   = ['VENC 1','VENC 2','VENC 3','VENC 4','VENC 5','VENC 6','VENC 7','VENC 8']

    registros = []
    for _, row in df.iterrows():
        valor_total = pd.to_numeric(row.get(col_total, 0), errors='coerce') or 0
        valor_parc  = pd.to_numeric(row.get('VALOR DA PARCELA', 0), errors='coerce') or 0

        # Detectar datas: colunas PRIMEIRA/SEGUNDA... já são datas; ou VENC 1/2... serial
        for p_col in parc_cols:
            if p_col not in row.index:
                continue
            raw = row[p_col]
            if pd.isna(raw):
                continue
            try:
                data_venc = pd.Timestamp(raw)
            except Exception:
                data_venc = conv_data_excel(raw)
            if data_venc and data_venc >= CORTE_PAGTO and valor_parc > 0:
                registros.append({
                    'fornecedor': str(row.get('NOME_FORNECEDOR', '')).strip(),
                    'nf':         str(row.get(col_nf, '')).strip(),
                    'comprador':  str(row.get(col_comprad, '')).strip(),
                    'grupo':      str(row.get(col_grupo, '')).strip(),
                    'item':       str(row.get(col_item, '')).strip(),
                    'vencimento': data_venc,
                    'valor_parcela':  valor_parc,
                    'valor_total_nf': valor_total,
                    'cond_pagto': str(row.get(col_cond, '')).strip(),
                })

    return pd.DataFrame(registros) if registros else pd.DataFrame()


# ─────────────────────────────────────────────
#  HELPERS DE UI
# ─────────────────────────────────────────────
def kpi(label, valor, sub="", cor="azul"):
    st.markdown(f"""
    <div class="kpi-card {cor}">
        <div class="kpi-label">{label}</div>
        <div class="kpi-value">{valor}</div>
        {"<div class='kpi-sub'>" + sub + "</div>" if sub else ""}
    </div>""", unsafe_allow_html=True)


def fmt_brl(v):
    return f"R$ {v:,.2f}".replace(",", "X").replace(".", ",").replace("X", ".")


# ─────────────────────────────────────────────
#  CARREGAMENTO DOS DADOS
# ─────────────────────────────────────────────
df_red = carregar_reducao(PASTA)
df_fre = carregar_fretes(PASTA)
df_con = carregar_contas(PASTA)

# ─────────────────────────────────────────────
#  SIDEBAR
# ─────────────────────────────────────────────
with st.sidebar:
    st.image("https://img.icons8.com/fluency/96/combo-chart.png", width=60)
    st.title("Painel de Gestão")
    st.markdown("---")

    pagina = st.radio(
        "Navegar para:",
        ["📉 Redução de Custos", "🚚 Fretes Expedição", "💳 Contas a Pagar"],
        label_visibility="collapsed"
    )

    st.markdown("---")
    st.markdown(f"""
    <div class="sidebar-info">
    🕒 Atualizado ao abrir<br>
    📁 Pasta: <code>planilhas/</code><br>
    📅 {datetime.now().strftime('%d/%m/%Y %H:%M')}
    </div>
    """, unsafe_allow_html=True)

    st.markdown("---")
    if st.button("🔄 Recarregar dados"):
        st.cache_data.clear()
        st.rerun()


# ══════════════════════════════════════════════════════
#  PÁGINA 1 — REDUÇÃO DE CUSTOS
# ══════════════════════════════════════════════════════
if pagina == "📉 Redução de Custos":
    st.title("📉 Redução de Custos em Compras")
    st.caption("Negociações mensais com fornecedores — descontos obtidos")

    if df_red.empty:
        st.error("⚠️ Planilha de Redução não encontrada na pasta `planilhas/`.")
        st.stop()

    # ── Filtro de período
    meses_disp = sorted(df_red['mes'].unique())
    col_f1, col_f2 = st.columns([1, 3])
    with col_f1:
        mes_selecionado = st.selectbox(
            "Mês de referência",
            options=meses_disp,
            index=len(meses_disp) - 1,
            format_func=lambda x: x.strftime('%b/%Y')
        )

    df_mes = df_red[df_red['mes'] == mes_selecionado]
    total_mes = df_mes['total_mes'].max() if not df_mes.empty else 0
    top_forn_mes = df_mes.groupby('fornecedor')['subtotal'].sum().sort_values(ascending=False)
    n_forn = len(top_forn_mes)
    maior_neg = top_forn_mes.index[0] if n_forn > 0 else "—"
    maior_val = top_forn_mes.iloc[0] if n_forn > 0 else 0

    total_acum = df_red.groupby('mes')['total_mes'].max().sum()
    media_mensal = df_red.groupby('mes')['total_mes'].max().mean()

    # ── KPIs
    st.markdown('<div class="section-title">Indicadores do Mês</div>', unsafe_allow_html=True)
    c1, c2, c3, c4 = st.columns(4)
    with c1:
        kpi("💰 Economia no Mês", fmt_brl(total_mes), mes_selecionado.strftime('%B/%Y'), "verde")
    with c2:
        kpi("🏆 Maior Negociação", fmt_brl(maior_val), maior_neg[:30], "azul")
    with c3:
        kpi("🤝 Fornecedores Negociados", str(n_forn), "no mês selecionado", "laranja")
    with c4:
        kpi("📈 Acumulado Total", fmt_brl(total_acum), f"Média: {fmt_brl(media_mensal)}/mês", "roxo")

    st.markdown("---")

    # ── Gráfico evolução mensal
    c_esq, c_dir = st.columns([3, 2])

    with c_esq:
        st.markdown('<div class="section-title">Evolução Mensal de Economia</div>', unsafe_allow_html=True)
        df_evol = df_red.groupby('mes')['total_mes'].max().reset_index()
        df_evol.columns = ['mes', 'total']
        df_evol['mes_label'] = df_evol['mes'].dt.strftime('%b/%y')

        fig_evol = go.Figure()
        fig_evol.add_trace(go.Bar(
            x=df_evol['mes_label'], y=df_evol['total'],
            marker_color=['#4e7fff' if m != mes_selecionado else '#00c9a7' for m in df_evol['mes']],
            text=[fmt_brl(v) for v in df_evol['total']],
            textposition='outside', textfont=dict(size=10, color='white'),
            hovertemplate='%{x}<br>Economia: R$ %{y:,.2f}<extra></extra>'
        ))
        fig_evol.update_layout(
            plot_bgcolor='#1a1d2e', paper_bgcolor='#1a1d2e',
            font=dict(color='white', size=11),
            xaxis=dict(gridcolor='#2d3748', showgrid=False),
            yaxis=dict(gridcolor='#2d3748', tickprefix='R$ ', tickformat=',.0f'),
            showlegend=False, margin=dict(t=20, b=10, l=10, r=10),
            height=300
        )
        st.plotly_chart(fig_evol, use_container_width=True)

    with c_dir:
        st.markdown('<div class="section-title">Top 10 Fornecedores do Mês</div>', unsafe_allow_html=True)
        top10 = top_forn_mes.head(10).reset_index()
        top10.columns = ['Fornecedor', 'Economia']
        top10['Fornecedor'] = top10['Fornecedor'].str[:25]

        fig_top = go.Figure(go.Bar(
            x=top10['Economia'], y=top10['Fornecedor'],
            orientation='h',
            marker=dict(
                color=top10['Economia'],
                colorscale=[[0, '#2d3a8c'], [0.5, '#4e7fff'], [1, '#00c9a7']],
                showscale=False
            ),
            text=[fmt_brl(v) for v in top10['Economia']],
            textposition='outside', textfont=dict(size=9, color='white'),
            hovertemplate='%{y}<br>R$ %{x:,.2f}<extra></extra>'
        ))
        fig_top.update_layout(
            plot_bgcolor='#1a1d2e', paper_bgcolor='#1a1d2e',
            font=dict(color='white', size=10),
            xaxis=dict(gridcolor='#2d3748', showgrid=True, tickprefix='R$ ', tickformat=',.0f'),
            yaxis=dict(gridcolor='#2d3748', autorange='reversed'),
            showlegend=False, margin=dict(t=20, b=10, l=10, r=80),
            height=300
        )
        st.plotly_chart(fig_top, use_container_width=True)

    # ── Tabela detalhada
    st.markdown('<div class="section-title">Detalhamento por Fornecedor</div>', unsafe_allow_html=True)
    df_tab = top_forn_mes.reset_index()
    df_tab.columns = ['Fornecedor', 'Economia (R$)']
    df_tab['% do Total'] = (df_tab['Economia (R$)'] / total_mes * 100).round(1).astype(str) + '%'
    df_tab['Economia (R$)'] = df_tab['Economia (R$)'].apply(fmt_brl)
    st.dataframe(df_tab, use_container_width=True, hide_index=True, height=300)

    # ── Ranking acumulado anual
    st.markdown('<div class="section-title">🏅 Ranking Acumulado — Todos os Meses</div>', unsafe_allow_html=True)
    rank_acum = df_red.groupby('fornecedor')['subtotal'].sum().sort_values(ascending=False).head(15).reset_index()
    rank_acum.columns = ['Fornecedor', 'Total Economizado']

    fig_rank = px.bar(
        rank_acum, x='Fornecedor', y='Total Economizado',
        color='Total Economizado',
        color_continuous_scale=['#2d3a8c', '#4e7fff', '#00c9a7'],
        text=[fmt_brl(v) for v in rank_acum['Total Economizado']]
    )
    fig_rank.update_traces(textposition='outside', textfont=dict(size=9, color='white'))
    fig_rank.update_layout(
        plot_bgcolor='#1a1d2e', paper_bgcolor='#1a1d2e',
        font=dict(color='white', size=10),
        xaxis=dict(tickangle=-30),
        yaxis=dict(gridcolor='#2d3748', tickprefix='R$ ', tickformat=',.0f'),
        coloraxis_showscale=False,
        margin=dict(t=20, b=80, l=10, r=10), height=320
    )
    st.plotly_chart(fig_rank, use_container_width=True)


# ══════════════════════════════════════════════════════
#  PÁGINA 2 — FRETES
# ══════════════════════════════════════════════════════
elif pagina == "🚚 Fretes Expedição":
    st.title("🚚 Fretes — Expedição")
    st.caption("Orçado vs Contratado · Resultado por transportadora · Status de entregas")

    if df_fre.empty:
        st.error("⚠️ Planilha de Fretes não encontrada na pasta `planilhas/`.")
        st.stop()

    df_exp = df_fre[df_fre['VALOR TOTAL CONTRATADO'] > 0].copy()

    total_orcado    = df_exp['ORC. FRETE POLIMETAL'].sum()
    total_contrat   = df_exp['VALOR TOTAL CONTRATADO'].sum()
    resultado_liq   = total_orcado - total_contrat
    total_ops       = len(df_exp)

    status_counts = df_exp['STATUS_CLEAN'].value_counts()
    entregues  = status_counts.get('✔ ENTREGUE', 0)
    em_transito = status_counts.get('🚚 EM TRÂNSITO', 0)
    pendentes  = status_counts.get('⏳ PENDENTE', 0)

    ops_ganho  = (df_exp['RESULTADO'] > 0).sum()
    ops_perda  = (df_exp['RESULTADO'] < 0).sum()

    # ── KPIs
    st.markdown('<div class="section-title">Visão Geral</div>', unsafe_allow_html=True)
    c1, c2, c3, c4, c5 = st.columns(5)
    with c1:
        kpi("📋 Total de OPs", str(total_ops), f"{ops_ganho} ganho · {ops_perda} perda", "azul")
    with c2:
        kpi("💼 Frete Orçado", fmt_brl(total_orcado), "vendido ao cliente", "laranja")
    with c3:
        kpi("💸 Frete Pago", fmt_brl(total_contrat), "à transportadora", "roxo")
    with c4:
        cor_res = "verde" if resultado_liq >= 0 else "vermelho"
        kpi("📊 Resultado Líquido", fmt_brl(resultado_liq), "orçado - pago", cor_res)
    with c5:
        kpi("🏁 Status", f"✔ {entregues}", f"🚚 {em_transito}  ⏳ {pendentes}", "verde")

    st.markdown("---")

    c_esq, c_dir = st.columns([2, 2])

    with c_esq:
        st.markdown('<div class="section-title">Resultado por Transportadora</div>', unsafe_allow_html=True)
        df_transp = df_exp.groupby('TRANSPORTADORA').agg(
            OPs=('OP', 'count'),
            Orcado=('ORC. FRETE POLIMETAL', 'sum'),
            Pago=('VALOR TOTAL CONTRATADO', 'sum')
        ).reset_index()
        df_transp['Resultado'] = df_transp['Orcado'] - df_transp['Pago']
        df_transp = df_transp.sort_values('Resultado', ascending=True)

        cores = ['#ff6b6b' if r < 0 else '#00c9a7' for r in df_transp['Resultado']]
        fig_tr = go.Figure(go.Bar(
            x=df_transp['Resultado'],
            y=df_transp['TRANSPORTADORA'].str[:22],
            orientation='h',
            marker_color=cores,
            text=[fmt_brl(v) for v in df_transp['Resultado']],
            textposition='outside',
            textfont=dict(size=9, color='white'),
            hovertemplate='%{y}<br>Resultado: R$ %{x:,.2f}<extra></extra>'
        ))
        fig_tr.add_vline(x=0, line_color='white', line_width=1, opacity=0.4)
        fig_tr.update_layout(
            plot_bgcolor='#1a1d2e', paper_bgcolor='#1a1d2e',
            font=dict(color='white', size=10),
            xaxis=dict(gridcolor='#2d3748', tickprefix='R$ ', tickformat=',.0f'),
            yaxis=dict(autorange='reversed'),
            showlegend=False, margin=dict(t=20, b=10, l=10, r=90),
            height=280
        )
        st.plotly_chart(fig_tr, use_container_width=True)

    with c_dir:
        st.markdown('<div class="section-title">Status das Entregas</div>', unsafe_allow_html=True)
        labels = ['✔ Entregue', '🚚 Em Trânsito', '⏳ Pendente']
        values = [entregues, em_transito, pendentes]
        colors = ['#00c9a7', '#4e7fff', '#ff9f43']

        fig_pie = go.Figure(go.Pie(
            labels=labels, values=values,
            marker=dict(colors=colors, line=dict(color='#0f1117', width=2)),
            textinfo='label+percent+value',
            textfont=dict(size=11, color='white'),
            hole=0.45
        ))
        fig_pie.update_layout(
            plot_bgcolor='#1a1d2e', paper_bgcolor='#1a1d2e',
            font=dict(color='white'),
            showlegend=False, margin=dict(t=20, b=20, l=20, r=20),
            height=280
        )
        st.plotly_chart(fig_pie, use_container_width=True)

    # ── Tabela de OPs
    st.markdown('<div class="section-title">Detalhamento por OP</div>', unsafe_allow_html=True)

    col_f1, col_f2 = st.columns([2, 2])
    with col_f1:
        filtro_status = st.multiselect(
            "Filtrar por status:",
            options=['✔ ENTREGUE', '🚚 EM TRÂNSITO', '⏳ PENDENTE'],
            default=['✔ ENTREGUE', '🚚 EM TRÂNSITO', '⏳ PENDENTE']
        )
    with col_f2:
        transportadoras = ['Todas'] + sorted(df_exp['TRANSPORTADORA'].dropna().unique().tolist())
        filtro_transp = st.selectbox("Transportadora:", transportadoras)

    df_tab = df_exp[df_exp['STATUS_CLEAN'].isin(filtro_status)].copy()
    if filtro_transp != 'Todas':
        df_tab = df_tab[df_tab['TRANSPORTADORA'] == filtro_transp]

    df_tab['GANHO/PERDA'] = df_tab['RESULTADO'].apply(lambda x: '▲ GANHO' if x > 0 else '▼ PERDA')
    colunas = ['OP', 'CLIENTE', 'BANDEIRA', 'TRANSPORTADORA', 'ORC. FRETE POLIMETAL',
               'VALOR TOTAL CONTRATADO', 'RESULTADO', 'GANHO/PERDA', 'STATUS_CLEAN',
               'CIDADE DESTINO', 'UF DESTINO']
    colunas_ex = [c for c in colunas if c in df_tab.columns]

    st.dataframe(
        df_tab[colunas_ex].rename(columns={
            'ORC. FRETE POLIMETAL': 'Orçado (R$)',
            'VALOR TOTAL CONTRATADO': 'Pago (R$)',
            'RESULTADO': 'Resultado (R$)',
            'STATUS_CLEAN': 'Status'
        }),
        use_container_width=True, hide_index=True, height=350
    )


# ══════════════════════════════════════════════════════
#  PÁGINA 3 — CONTAS A PAGAR
# ══════════════════════════════════════════════════════
elif pagina == "💳 Contas a Pagar":
    st.title("💳 Contas a Pagar")
    st.caption(f"Vencimentos a partir de Maio/2026 — Parcelas em aberto")

    if df_con.empty:
        st.error("⚠️ Planilha de NFs não encontrada na pasta `planilhas/`.")
        st.stop()

    total_pagar  = df_con['valor_parcela'].sum()
    total_nfs    = df_con['nf'].nunique()
    n_forn       = df_con['fornecedor'].nunique()
    prox_30      = df_con[df_con['vencimento'] <= pd.Timestamp.now() + pd.Timedelta(days=30)]['valor_parcela'].sum()
    venc_hoje    = df_con[df_con['vencimento'].dt.date == pd.Timestamp.now().date()]['valor_parcela'].sum()

    # ── KPIs
    st.markdown('<div class="section-title">Resumo de Pagamentos</div>', unsafe_allow_html=True)
    c1, c2, c3, c4, c5 = st.columns(5)
    with c1:
        kpi("💰 Total a Pagar", fmt_brl(total_pagar), "parcelas em aberto", "vermelho")
    with c2:
        kpi("📅 Vence em 30 dias", fmt_brl(prox_30), "atenção próxima", "laranja")
    with c3:
        kpi("🔔 Vence Hoje", fmt_brl(venc_hoje) if venc_hoje > 0 else "R$ 0,00", "urgente", "vermelho")
    with c4:
        kpi("📄 NFs em aberto", str(total_nfs), "notas fiscais", "azul")
    with c5:
        kpi("🏭 Fornecedores", str(n_forn), "com saldo em aberto", "roxo")

    st.markdown("---")

    c_esq, c_dir = st.columns([3, 2])

    with c_esq:
        st.markdown('<div class="section-title">Pagamentos por Mês</div>', unsafe_allow_html=True)
        df_mes = df_con.copy()
        df_mes['mes'] = df_mes['vencimento'].dt.to_period('M').dt.to_timestamp()
        df_mensal = df_mes.groupby('mes')['valor_parcela'].sum().reset_index()
        df_mensal['mes_label'] = df_mensal['mes'].dt.strftime('%b/%Y')

        hoje = pd.Timestamp.now().normalize()
        cores_bar = ['#ff6b6b' if m <= hoje else '#4e7fff' for m in df_mensal['mes']]

        fig_mensal = go.Figure(go.Bar(
            x=df_mensal['mes_label'],
            y=df_mensal['valor_parcela'],
            marker_color=cores_bar,
            text=[fmt_brl(v) for v in df_mensal['valor_parcela']],
            textposition='outside', textfont=dict(size=10, color='white'),
            hovertemplate='%{x}<br>Total: R$ %{y:,.2f}<extra></extra>'
        ))
        fig_mensal.update_layout(
            plot_bgcolor='#1a1d2e', paper_bgcolor='#1a1d2e',
            font=dict(color='white', size=11),
            xaxis=dict(gridcolor='#2d3748'),
            yaxis=dict(gridcolor='#2d3748', tickprefix='R$ ', tickformat=',.0f'),
            showlegend=False, margin=dict(t=20, b=10, l=10, r=10),
            height=300
        )
        st.plotly_chart(fig_mensal, use_container_width=True)

    with c_dir:
        st.markdown('<div class="section-title">Top Fornecedores a Pagar</div>', unsafe_allow_html=True)
        top_forn = df_con.groupby('fornecedor')['valor_parcela'].sum().sort_values(ascending=False).head(10)
        top_forn_df = top_forn.reset_index()
        top_forn_df.columns = ['Fornecedor', 'Valor']
        top_forn_df['Fornecedor'] = top_forn_df['Fornecedor'].str[:22]

        fig_forn = go.Figure(go.Bar(
            x=top_forn_df['Valor'],
            y=top_forn_df['Fornecedor'],
            orientation='h',
            marker=dict(
                color=top_forn_df['Valor'],
                colorscale=[[0, '#2d3a8c'], [0.5, '#4e7fff'], [1, '#ff6b6b']],
                showscale=False
            ),
            text=[fmt_brl(v) for v in top_forn_df['Valor']],
            textposition='outside', textfont=dict(size=9, color='white'),
            hovertemplate='%{y}<br>R$ %{x:,.2f}<extra></extra>'
        ))
        fig_forn.update_layout(
            plot_bgcolor='#1a1d2e', paper_bgcolor='#1a1d2e',
            font=dict(color='white', size=10),
            xaxis=dict(gridcolor='#2d3748', tickprefix='R$ ', tickformat=',.0f'),
            yaxis=dict(autorange='reversed'),
            showlegend=False, margin=dict(t=20, b=10, l=10, r=90),
            height=300
        )
        st.plotly_chart(fig_forn, use_container_width=True)

    # ── Calendário de vencimentos
    st.markdown('<div class="section-title">📆 Próximos Vencimentos</div>', unsafe_allow_html=True)

    col_f1, col_f2 = st.columns([2, 2])
    with col_f1:
        forn_lista = ['Todos'] + sorted(df_con['fornecedor'].dropna().unique().tolist())
        filtro_forn = st.selectbox("Fornecedor:", forn_lista)
    with col_f2:
        meses_op = sorted(df_con['vencimento'].dt.to_period('M').unique())
        meses_str = ['Todos'] + [str(m) for m in meses_op]
        filtro_mes = st.selectbox("Mês de vencimento:", meses_str)

    df_prox = df_con.copy()
    if filtro_forn != 'Todos':
        df_prox = df_prox[df_prox['fornecedor'] == filtro_forn]
    if filtro_mes != 'Todos':
        df_prox = df_prox[df_prox['vencimento'].dt.to_period('M').astype(str) == filtro_mes]

    df_prox = df_prox.sort_values('vencimento')
    df_prox['vencimento_fmt'] = df_prox['vencimento'].dt.strftime('%d/%m/%Y')
    df_prox['valor_parcela_fmt'] = df_prox['valor_parcela'].apply(fmt_brl)
    df_prox['valor_total_nf_fmt'] = df_prox['valor_total_nf'].apply(fmt_brl)

    st.dataframe(
        df_prox[['vencimento_fmt', 'fornecedor', 'nf', 'item', 'valor_parcela_fmt', 'valor_total_nf_fmt', 'cond_pagto']].rename(columns={
            'vencimento_fmt': 'Vencimento',
            'fornecedor': 'Fornecedor',
            'nf': 'NF',
            'item': 'Item',
            'valor_parcela_fmt': 'Valor Parcela',
            'valor_total_nf_fmt': 'Valor Total NF',
            'cond_pagto': 'Condição Pgto'
        }),
        use_container_width=True, hide_index=True, height=380
    )

    # ── Total por fornecedor até fim do ano
    st.markdown('<div class="section-title">📊 Total a Pagar por Fornecedor — Até Fim do Ano</div>', unsafe_allow_html=True)
    fim_ano = pd.Timestamp('2026-12-31')
    df_ano = df_con[df_con['vencimento'] <= fim_ano]
    df_forn_ano = df_ano.groupby('fornecedor')['valor_parcela'].sum().sort_values(ascending=False).reset_index()
    df_forn_ano.columns = ['Fornecedor', 'Total a Pagar (R$)']
    df_forn_ano['Total a Pagar (R$)'] = df_forn_ano['Total a Pagar (R$)'].apply(fmt_brl)
    st.dataframe(df_forn_ano, use_container_width=True, hide_index=True, height=300)
