import streamlit as st
import pandas as pd
import numpy as np
import plotly.graph_objects as go
import plotly.express as px
from io import BytesIO

st.set_page_config(
    page_title="AUTOSTRADA - Análise de Compras Colômbia",
    page_icon="🔍",
    layout="wide",
    initial_sidebar_state="expanded",
)

# ── PALETA MAXPAR ──────────────────────────────────────────────
NAVY   = "#000C3C"
DARK   = "#051669"
BLUE   = "#0054FD"
MID    = "#4790FD"
LIGHT  = "#99D8FD"
ORANGE = "#FF6720"
AMBER  = "#FF7D01"
YELL   = "#FBBC04"
WHITE  = "#FFFFFF"
GRAY1  = "#F2F2F2"

AGRUP_EXCLUIR = ['ACCESORIOS','HERRAMIENTAS','PELICULAS','EMPAQUE','SERVICIO','INSUMO']
COB_VERM = 1.0; COB_AMAR = 2.0; COB_EXC = 8.0; COB_OBJ = 4.0

AGRUP_COLORS = {
    'PARABRISAS': NAVY, 'LATERALES': DARK, 'LUNETAS': BLUE,
    'BUMPERS': "#4809B1", 'ESPEJOS': ORANGE, 'CAPO': AMBER,
    'GUARDA BARROS': MID, 'FAROLAS - STOPS': "#721AE9",
    'PARRILLAS': "#ABAEB0", 'ADHESIVOS': BLUE,
}

# ── CSS GLOBAL ─────────────────────────────────────────────────
st.markdown(f"""
<style>
@import url('https://fonts.googleapis.com/css2?family=Inter:wght@400;500;600&display=swap');

html, body, [class*="css"] {{
    font-family: 'Inter', sans-serif;
}}
.stApp {{ background: #F8F9FB; }}

[data-testid="stSidebar"] {{
    background: {NAVY} !important;
    border-right: none;
}}
[data-testid="stSidebar"] * {{ color: {LIGHT} !important; }}
[data-testid="stSidebar"] h1,
[data-testid="stSidebar"] h2,
[data-testid="stSidebar"] h3 {{ color: white !important; }}
[data-testid="stSidebar"] .stRadio label {{ color: #99D8FD !important; }}
[data-testid="stSidebar"] hr {{ border-color: rgba(71,144,253,0.3) !important; }}

div[data-testid="metric-container"] {{
    background: white;
    border: 0.5px solid #E5E7EB;
    border-radius: 10px;
    padding: 14px 16px;
    border-left: 3px solid {BLUE};
}}
div[data-testid="metric-container"] > div > div:first-child {{
    font-size: 11px !important;
    font-weight: 600 !important;
    text-transform: uppercase;
    letter-spacing: .05em;
    color: #6B7280 !important;
}}
div[data-testid="metric-container"] > div > div:nth-child(2) {{
    font-size: 24px !important;
    font-weight: 600 !important;
    color: {NAVY} !important;
}}

.card {{
    background: white;
    border: 0.5px solid #E5E7EB;
    border-radius: 10px;
    padding: 16px;
    margin-bottom: 12px;
}}
.card-title {{
    font-size: 13px;
    font-weight: 600;
    color: {NAVY};
    margin-bottom: 12px;
    padding-bottom: 8px;
    border-bottom: 0.5px solid #F3F4F6;
}}
.pill {{
    display: inline-block;
    padding: 2px 10px;
    border-radius: 20px;
    font-size: 11px;
    font-weight: 600;
}}
.pill-A {{ background:#DBEAFE; color:#1e3a8a; }}
.pill-B {{ background:#EDE9FE; color:#4C1D95; }}
.pill-C {{ background:#F3F4F6; color:#4B5563; }}
.pill-crit {{ background:#FEE2E2; color:#7F1D1D; }}
.pill-warn {{ background:#FEF3C7; color:#78350F; }}
.pill-ok   {{ background:#D1FAE5; color:#065F46; }}
.pill-exc  {{ background:#EDE9FE; color:#4C1D95; }}

.header-banner {{
    background: {NAVY};
    color: white;
    padding: 16px 24px;
    border-radius: 10px;
    margin-bottom: 16px;
    display: flex;
    justify-content: space-between;
    align-items: center;
}}
.upload-area {{
    background: white;
    border: 2px dashed {MID};
    border-radius: 10px;
    padding: 32px;
    text-align: center;
    margin: 40px auto;
    max-width: 500px;
}}

div[data-testid="stDataFrame"] {{ border-radius: 10px; overflow: hidden; }}
thead tr th {{
    background: {NAVY} !important;
    color: white !important;
    font-weight: 600 !important;
}}
</style>
""", unsafe_allow_html=True)


# ══════════════════════════════════════════════════════════════
# SIDEBAR
# ══════════════════════════════════════════════════════════════
with st.sidebar:
    st.markdown(f"""
    <div style="padding:8px 0 16px">
        <div style="width:38px;height:38px;background:{BLUE};border-radius:8px;
             display:flex;align-items:center;justify-content:center;margin-bottom:10px">
            <span style="font-size:20px;color:white">📦</span>
        </div>
        <div style="font-size:16px;font-weight:600;color:white">AUTOSTRADA</div>
        <div style="font-size:10px;color:{MID};text-transform:uppercase;
             letter-spacing:.08em;margin-top:2px">ANÁLISE DE COMPRAS · COLÔMBIA</div>
    </div>
    """, unsafe_allow_html=True)

    st.markdown("---")
    st.markdown(f"<div style='font-size:10px;font-weight:600;color:{MID};text-transform:uppercase;letter-spacing:.08em;margin-bottom:6px'>PAINÉIS</div>", unsafe_allow_html=True)

    pagina = st.radio(
        "Navegação",
        ["📊  Dashboard executivo", "📋  Análise do comprador"],
        label_visibility="collapsed"
    )

    st.markdown("---")
    st.markdown(f"<div style='font-size:10px;font-weight:600;color:{MID};text-transform:uppercase;letter-spacing:.08em;margin-bottom:6px'>DADOS</div>", unsafe_allow_html=True)

    uploaded_est = st.file_uploader("📥 Estoque (OASIS)", type=["xlsx","csv"], key="est")
    uploaded_vnd = st.file_uploader("📥 Vendas", type=["xlsx","csv"], key="vnd")

    st.markdown("---")
    st.markdown(f"""
    <div style="font-size:10px;color:{MID};line-height:1.7">
        <b style="color:{LIGHT}">Ciclo ativo:</b> Mai/2026<br>
        Cobertura objetivo: 4 meses<br>
        Parâmetro ativo: 6 meses
    </div>
    """, unsafe_allow_html=True)


# ══════════════════════════════════════════════════════════════
# PROCESSAMENTO DE DADOS
# ══════════════════════════════════════════════════════════════
@st.cache_data(show_spinner=False)
def processar(est_bytes, vnd_bytes):
    df_est = pd.read_excel(BytesIO(est_bytes), sheet_name='Base_Estoque')
    df_vf  = pd.read_excel(BytesIO(vnd_bytes),  sheet_name='Vendas_Final')
    df_vp  = pd.read_excel(BytesIO(vnd_bytes),  sheet_name='Vendas_Puras')

    # Estoque
    df_e = df_est.copy()
    df_e.columns = ['Cod','Descricao','LV','VD','Custo']
    df_e['Cod'] = df_e['Cod'].astype(str).str.strip()
    df_e = df_e[~df_e['Descricao'].str.contains('NO COMPRAR', na=False, case=False)]
    df_e['Descricao'] = df_e['Descricao'].str.replace(r'";[^"]*"','', regex=True).str.strip()
    df_e = df_e.groupby('Cod', as_index=False).agg(
        Descricao=('Descricao','first'), LV=('LV','sum'),
        VD=('VD','sum'), Custo=('Custo','mean'))
    df_e = df_e[~((df_e['Custo']==0) & ((df_e['LV']>0)|(df_e['VD']>0)))]
    df_e = df_e[~((df_e['LV']==0) & (df_e['VD']==0) & (df_e['Custo']==0))]

    # Vendas Final
    df_vf['Cod'] = df_vf['Cód. Produto'].astype(str).str.strip()
    df_vf = df_vf[~df_vf['Agrupamento'].str.upper().str.strip().isin(AGRUP_EXCLUIR)]
    df_vf = df_vf[df_vf['Total Vendas'] > 0]
    df_vf_map = df_vf[['Cod','Agrupamento','Total Vendas']].drop_duplicates('Cod')

    # Vendas Puras mai/2026
    df_vp['Cod'] = df_vp['Cód. Produto'].astype(str).str.strip()
    df_vp = df_vp[~df_vp['Agrupamento'].str.upper().str.strip().isin(AGRUP_EXCLUIR)]
    df_vp_agg = df_vp.groupby('Cod', as_index=False)['Qtd Oasis'].sum()
    df_vp_agg.columns = ['Cod','Dem_Mai26']

    # Join
    df = df_e.merge(df_vf_map, on='Cod', how='inner')
    df = df.merge(df_vp_agg, on='Cod', how='left')
    df['Dem_Mai26'] = df['Dem_Mai26'].fillna(0)

    # Médias
    df['Media_Hist'] = (df['Total Vendas'] / 100).round(2)
    df['Media3M']    = ((df['Dem_Mai26']*2 + df['Media_Hist']) / 3).round(2)
    df['Media6M']    = ((df['Dem_Mai26'] + df['Media_Hist']*2) / 3).round(2)
    df['Prod_Novo']  = df['Total Vendas'] < 30
    df['DemRef']     = np.where(df['Prod_Novo'], df['Media3M'], df['Media6M']).clip(0.01)

    # Cobertura
    df['Cob_SS'] = (df['LV'] / df['DemRef']).clip(upper=99).round(2)
    df['Cob_CS'] = ((df['LV']+df['VD']) / df['DemRef']).clip(upper=99).round(2)

    # Demanda de compra
    df['Dem_Simples'] = df.apply(
        lambda r: max(0, round((COB_OBJ - r['Cob_SS']) * r['DemRef'])), axis=1)

    # Tendência
    df['Tend_Pct'] = ((df['Media3M']-df['Media6M'])/df['Media6M'].clip(lower=0.01)*100).round(1)
    df['Dem_Tend'] = df.apply(
        lambda r: max(0, round(r['Dem_Simples']*(1+r['Tend_Pct']/100))), axis=1)

    # Indicador
    df['Indicador'] = df['Tend_Pct'].apply(
        lambda x: f"▲ +{abs(x):.0f}%" if x>5 else (f"▼ -{abs(x):.0f}%" if x<-5 else f"● {x:+.0f}%"))

    # Nível
    def nivel(c):
        if c<COB_VERM: return 'Crítico'
        if c<COB_AMAR: return 'Atenção'
        if c>COB_EXC:  return 'Excesso'
        return 'Normal'
    df['Nivel'] = df['Cob_SS'].apply(nivel)

    # Curva ABC
    df = df.sort_values(['Agrupamento','Total Vendas'], ascending=[True,False]).copy()
    df['_ac'] = df.groupby('Agrupamento')['Total Vendas'].transform(
        lambda x: x.cumsum()/x.sum() if x.sum()>0 else pd.Series(1.0,index=x.index))
    df['Curva'] = np.where(df['Total Vendas']<=0,'Z',
                  np.where(df['_ac']<=0.80,'A',
                  np.where(df['_ac']<=0.95,'B','C')))
    df = df.drop(columns='_ac').reset_index(drop=True)

    # Classificação
    def classif(r):
        if r['Prod_Novo']:                                    return 'Novo'
        if r['Curva']=='Z':                                   return 'Encalhe'
        if r['Cob_SS']>8 and r['Tend_Pct']<-20:             return 'Est. Parado'
        if r['Cob_SS']>8:                                     return 'Excesso'
        if r['Curva']=='A' and r['Cob_SS']<COB_OBJ:         return 'Alto Giro'
        if r['Tend_Pct']>20:                                  return 'Oportunidade'
        if r['Custo']>200000:                                 return 'Alta Gama'
        if r['Curva'] in ('A','B'):                           return 'Alto Giro'
        return 'Giro Normal'
    df['Classif'] = df.apply(classif, axis=1)

    # Score
    abc_s = {'A':100,'B':60,'C':30,'Z':0}
    tend_s_map = lambda t: 100 if t>5 else (10 if t<-5 else 50)
    df['Score'] = (
        (100*(1-df['Cob_SS']/COB_OBJ)).clip(0,100)*0.45 +
        df['Curva'].map(abc_s).fillna(0)*0.35 +
        df['Tend_Pct'].apply(tend_s_map)*0.20
    ).round(0).astype(int)
    df['Prioridade'] = np.where(df['Score']>=80,'CRÍTICA',
                       np.where(df['Score']>=55,'ALTA',
                       np.where(df['Score']>=30,'MÉDIA','BAIXA')))

    # Valor sugerido
    df['Val_Sug'] = (df['Dem_Simples'] * df['Custo']).round(0)

    return df.sort_values(['Agrupamento','Score'], ascending=[True,False]).reset_index(drop=True)


# ══════════════════════════════════════════════════════════════
# ESTADO — dados carregados ou demo
# ══════════════════════════════════════════════════════════════
if uploaded_est and uploaded_vnd:
    with st.spinner("Processando dados..."):
        df = processar(uploaded_est.read(), uploaded_vnd.read())
    st.session_state['df'] = df
    st.session_state['ciclo'] = "Dados carregados"
elif 'df' in st.session_state:
    df = st.session_state['df']
else:
    df = None


# ══════════════════════════════════════════════════════════════
# SEM DADOS — tela de upload
# ══════════════════════════════════════════════════════════════
if df is None:
    st.markdown(f"""
    <div style="text-align:center;padding:60px 20px">
        <div style="font-size:48px;margin-bottom:16px">📦</div>
        <div style="font-size:24px;font-weight:600;color:{NAVY};margin-bottom:8px">
            AUTOSTRADA - Análise de Compras Colômbia
        </div>
        <div style="font-size:14px;color:#6B7280;margin-bottom:32px">
            Carregue os arquivos de estoque e vendas na barra lateral para iniciar
        </div>
        <div style="background:white;border:2px dashed {MID};border-radius:12px;
             padding:32px;max-width:440px;margin:0 auto">
            <div style="font-size:13px;color:#374151;line-height:1.8">
                <b>1.</b> Exporte o estoque do OASIS → salve como <code>Estoque_COLÔMBIA.xlsx</code><br>
                <b>2.</b> Exporte as vendas → salve como <code>VendasGeral.xlsx</code><br>
                <b>3.</b> Carregue os dois arquivos na barra lateral<br>
                <b>4.</b> O sistema processa automaticamente
            </div>
        </div>
    </div>
    """, unsafe_allow_html=True)
    st.stop()


# ══════════════════════════════════════════════════════════════
# PÁGINA 1 — DASHBOARD EXECUTIVO
# ══════════════════════════════════════════════════════════════
if "Dashboard" in pagina:

    # Filtros
    col_f1, col_f2, col_f3, col_f4 = st.columns([2,2,2,1])
    with col_f1:
        agrup_opts = ["Todos"] + sorted(df['Agrupamento'].dropna().unique().tolist())
        f_agrup = st.selectbox("Agrupamento", agrup_opts, key="d_agrup")
    with col_f2:
        f_curva = st.selectbox("Curva ABC", ["Todas","A","B","C","Z"], key="d_curva")
    with col_f3:
        f_nivel = st.selectbox("Status estoque", ["Todos","Crítico","Atenção","Normal","Excesso"], key="d_nivel")
    with col_f4:
        st.markdown("<br>", unsafe_allow_html=True)
        if st.button("🔄 Limpar filtros", use_container_width=True):
            st.rerun()

    # Aplicar filtros
    dff = df.copy()
    if f_agrup != "Todos":   dff = dff[dff['Agrupamento']==f_agrup]
    if f_curva != "Todas":   dff = dff[dff['Curva']==f_curva]
    if f_nivel != "Todos":   dff = dff[dff['Nivel']==f_nivel]

    total = len(dff)
    crit  = (dff['Nivel']=='Crítico').sum()
    atenc = (dff['Nivel']=='Atenção').sum()
    norm  = (dff['Nivel']=='Normal').sum()
    exc   = (dff['Nivel']=='Excesso').sum()
    cob_m = dff['Cob_SS'].mean()
    val_s = dff['Val_Sug'].sum()
    comprar = (dff['Dem_Simples']>0).sum()

    # KPIs
    st.markdown(f"<div style='font-size:11px;font-weight:600;color:#6B7280;text-transform:uppercase;letter-spacing:.05em;margin-bottom:8px'>Resumo do ciclo</div>", unsafe_allow_html=True)
    k1,k2,k3,k4,k5 = st.columns(5)
    k1.metric("SKUs ativos",    f"{total:,}",   "portfólio filtrado")
    k2.metric("Estoque crítico",f"{crit:,}",    f"cobertura <1 mês",  delta_color="inverse")
    k3.metric("Em atenção",     f"{atenc:,}",   f"cobertura 1–2 meses", delta_color="inverse")
    k4.metric("Cobertura média",f"{cob_m:.1f}m","meses de estoque")
    k5.metric("Valor sugerido", f"COP {val_s/1e6:.1f}M", f"{comprar} produtos")

    st.markdown("<br>", unsafe_allow_html=True)

    # Row 1: distribuição estoque | curva ABC | urgência
    c1, c2, c3 = st.columns(3)

    with c1:
        st.markdown(f"<div class='card'><div class='card-title'>Distribuição do estoque</div>", unsafe_allow_html=True)
        nivel_data = {'Crítico':(crit,'#EF4444'),'Atenção':(atenc,'#FF7D01'),
                      'Normal':(norm,'#16A34A'),'Excesso':(exc,'#7C3AED')}
        for label,(val,color) in nivel_data.items():
            pct = val/total*100 if total>0 else 0
            st.markdown(f"""
            <div style="display:flex;align-items:center;justify-content:space-between;
                 padding:7px 0;border-bottom:1px solid #F3F4F6">
                <div style="display:flex;align-items:center;gap:8px">
                    <span style="width:9px;height:9px;border-radius:50%;
                         background:{color};display:inline-block"></span>
                    <span style="font-size:12px;font-weight:500">{label}</span>
                </div>
                <div style="text-align:right">
                    <span style="font-size:13px;font-weight:600">{val:,}</span>
                    <span style="font-size:10px;color:#9CA3AF;margin-left:4px">{pct:.0f}%</span>
                </div>
            </div>""", unsafe_allow_html=True)
        st.markdown("</div>", unsafe_allow_html=True)

    with c2:
        curva_counts = dff['Curva'].value_counts().reindex(['A','B','C','Z'], fill_value=0)
        fig_abc = go.Figure(go.Pie(
            labels=[f"Curva {k}" for k in curva_counts.index],
            values=curva_counts.values,
            hole=0.62,
            marker_colors=['#1e3a8a','#4C1D95','#9CA3AF','#E5E7EB'],
            textinfo='none',
            hovertemplate='%{label}: %{value} produtos<extra></extra>'
        ))
        fig_abc.update_layout(
            title=dict(text="Curva ABC", font=dict(size=13, color=NAVY, family='Inter'), x=0),
            showlegend=True,
            legend=dict(font=dict(size=11), orientation='h', y=-0.1),
            margin=dict(t=40,b=20,l=0,r=0), height=240,
            paper_bgcolor='white', plot_bgcolor='white'
        )
        st.plotly_chart(fig_abc, use_container_width=True, config={'displayModeBar':False})

    with c3:
        prio_counts = dff['Prioridade'].value_counts().reindex(
            ['CRÍTICA','ALTA','MÉDIA','BAIXA'], fill_value=0)
        fig_urg = go.Figure(go.Bar(
            x=prio_counts.index, y=prio_counts.values,
            marker_color=['#EF4444','#FF7D01','#4790FD','#ABAEB0'],
            text=prio_counts.values, textposition='outside',
            textfont=dict(size=11),
        ))
        fig_urg.update_layout(
            title=dict(text="Urgência de compra", font=dict(size=13,color=NAVY,family='Inter'), x=0),
            showlegend=False,
            margin=dict(t=40,b=10,l=0,r=0), height=240,
            paper_bgcolor='white', plot_bgcolor='white',
            xaxis=dict(showgrid=False),
            yaxis=dict(showgrid=True, gridcolor='#F3F4F6'),
        )
        st.plotly_chart(fig_urg, use_container_width=True, config={'displayModeBar':False})

    # Row 2: cobertura por agrupamento | ranking urgência
    c4, c5 = st.columns([1.4, 1])

    with c4:
        agrup_sum = dff.groupby('Agrupamento').agg(
            SKUs=('Cod','count'), CobMedia=('Cob_SS','mean'),
            Criticos=('Nivel', lambda x:(x=='Crítico').sum()),
            ValSug=('Val_Sug','sum')
        ).reset_index().sort_values('CobMedia')

        fig_cob = go.Figure()
        colors_bar = agrup_sum['CobMedia'].apply(
            lambda c: '#EF4444' if c<1 else '#FF7D01' if c<2 else '#7C3AED' if c>8 else '#16A34A')
        fig_cob.add_trace(go.Bar(
            y=agrup_sum['Agrupamento'],
            x=agrup_sum['CobMedia'],
            orientation='h',
            marker_color=colors_bar.tolist(),
            text=[f"{v:.1f}m" for v in agrup_sum['CobMedia']],
            textposition='outside',
            textfont=dict(size=11),
        ))
        fig_cob.add_vline(x=COB_OBJ, line_dash="dash", line_color=BLUE,
                          annotation_text="Objetivo 4m", annotation_font_size=10)
        fig_cob.update_layout(
            title=dict(text="Cobertura média por agrupamento",
                       font=dict(size=13,color=NAVY,family='Inter'), x=0),
            showlegend=False,
            margin=dict(t=40,b=10,l=0,r=60),
            height=max(len(agrup_sum)*38+60, 240),
            paper_bgcolor='white', plot_bgcolor='white',
            xaxis=dict(showgrid=True, gridcolor='#F3F4F6', title="meses"),
            yaxis=dict(showgrid=False),
        )
        st.plotly_chart(fig_cob, use_container_width=True, config={'displayModeBar':False})

    with c5:
        st.markdown("<div class='card'><div class='card-title'>Top urgência de compra</div>", unsafe_allow_html=True)
        top = dff[dff['Dem_Simples']>0].sort_values('Score', ascending=False).head(12)

        nivel_emoji = {'Crítico':'🔴','Atenção':'🟡','Normal':'🟢','Excesso':'🟣'}
        for _, r in top.iterrows():
            emoji = nivel_emoji.get(r['Nivel'],'⚪')
            st.markdown(f"""
            <div style="display:flex;align-items:center;justify-content:space-between;
                 padding:5px 0;border-bottom:1px solid #F9FAFB">
                <div style="flex:1;min-width:0">
                    <div style="font-size:11px;font-weight:500;color:#111827;
                         white-space:nowrap;overflow:hidden;text-overflow:ellipsis">
                        {emoji} {r['Descricao'][:32]}...
                    </div>
                    <div style="font-size:10px;color:#9CA3AF">{r['Agrupamento']} · Curva {r['Curva']} · Cob. {r['Cob_SS']:.1f}m</div>
                </div>
                <div style="text-align:right;margin-left:8px;flex-shrink:0">
                    <div style="font-size:12px;font-weight:600;color:{NAVY}">{int(r['Score'])}</div>
                    <div style="font-size:10px;color:#9CA3AF">{r['Prioridade']}</div>
                </div>
            </div>""", unsafe_allow_html=True)
        st.markdown("</div>", unsafe_allow_html=True)


# ══════════════════════════════════════════════════════════════
# PÁGINA 2 — ANÁLISE DO COMPRADOR
# ══════════════════════════════════════════════════════════════
elif "comprador" in pagina:

    # Filtros
    col_f1,col_f2,col_f3,col_f4,col_f5 = st.columns([2,2,2,2,1])
    with col_f1:
        agrup_opts2 = ["Todos"] + sorted(df['Agrupamento'].dropna().unique().tolist())
        f2_agrup = st.selectbox("Agrupamento", agrup_opts2, key="c_agrup")
    with col_f2:
        f2_curva = st.selectbox("Curva ABC", ["Todas","A","B","C"], key="c_curva")
    with col_f3:
        f2_nivel = st.selectbox("Status", ["Todos","Crítico","Atenção","Normal","Excesso"], key="c_nivel")
    with col_f4:
        f2_sug = st.selectbox("Com sugestão", ["Todos","Sim — comprar","Não — sem necessidade"], key="c_sug")
    with col_f5:
        st.markdown("<br>", unsafe_allow_html=True)
        st.button("🔄", key="c_clear")

    # Aplicar filtros
    dfc = df.copy()
    if f2_agrup != "Todos":  dfc = dfc[dfc['Agrupamento']==f2_agrup]
    if f2_curva != "Todas":  dfc = dfc[dfc['Curva']==f2_curva]
    if f2_nivel != "Todos":  dfc = dfc[dfc['Nivel']==f2_nivel]
    if "Sim" in f2_sug:      dfc = dfc[dfc['Dem_Simples']>0]
    if "Não" in f2_sug:      dfc = dfc[dfc['Dem_Simples']==0]

    # Métricas rápidas
    m1,m2,m3,m4 = st.columns(4)
    m1.metric("Produtos filtrados", f"{len(dfc):,}")
    m2.metric("Com sugestão de compra", f"{(dfc['Dem_Simples']>0).sum():,}")
    m3.metric("Valor estimado", f"COP {dfc['Val_Sug'].sum()/1e6:.1f}M")
    m4.metric("Estoque crítico", f"{(dfc['Nivel']=='Crítico').sum():,}", delta_color="inverse")

    st.markdown("<br>", unsafe_allow_html=True)

    # Tabela
    def colorir_nivel(val):
        cores = {'Crítico':'background-color:#FEE2E2;color:#7F1D1D;font-weight:600',
                 'Atenção':'background-color:#FEF3C7;color:#78350F;font-weight:600',
                 'Normal': 'background-color:#D1FAE5;color:#065F46',
                 'Excesso':'background-color:#EDE9FE;color:#4C1D95'}
        return cores.get(val,'')

    def colorir_curva(val):
        cores = {'A':'background-color:#DBEAFE;color:#1e3a8a;font-weight:600',
                 'B':'background-color:#EDE9FE;color:#4C1D95;font-weight:600',
                 'C':'background-color:#F3F4F6;color:#4B5563',
                 'Z':'background-color:#F9FAFB;color:#9CA3AF'}
        return cores.get(val,'')

    def colorir_prio(val):
        cores = {'CRÍTICA':'background-color:#FEE2E2;color:#7F1D1D;font-weight:600',
                 'ALTA':   'background-color:#FEF3C7;color:#78350F;font-weight:600',
                 'MÉDIA':  'background-color:#DBEAFE;color:#1e3a8a',
                 'BAIXA':  'background-color:#F3F4F6;color:#6B7280'}
        return cores.get(val,'')

    def colorir_ind(val):
        if '▲' in str(val): return 'color:#16A34A;font-weight:600'
        if '▼' in str(val): return 'color:#DC2626;font-weight:600'
        return 'color:#6B7280'

    tabela = dfc[[
        'Agrupamento','Cod','Descricao','Curva','Classif','Prod_Novo',
        'DemRef','LV','VD','Cob_SS','Cob_CS','Nivel',
        'Dem_Simples','Dem_Tend','Indicador',
        'Custo','Prioridade','Score'
    ]].copy()

    tabela.columns = [
        'Agrupamento','Código','Descrição','Curva','Classificação','Novo?',
        'Dem. Ref.','Est. LV','Est. VD','Cob. s/Saldo','Cob. c/Saldo','Nível',
        'Dem. Simples','Dem. Tendência','Indicador',
        'Custo (COP)','Prioridade','Score'
    ]

    tabela['Novo?'] = tabela['Novo?'].map({True:'SIM',False:'NÃO'})

    styled = (tabela.style
        .applymap(colorir_nivel,  subset=['Nível'])
        .applymap(colorir_curva,  subset=['Curva'])
        .applymap(colorir_prio,   subset=['Prioridade'])
        .applymap(colorir_ind,    subset=['Indicador'])
        .format({'Dem. Ref.':'{:.1f}','Est. LV':'{:,.0f}','Est. VD':'{:,.0f}',
                 'Cob. s/Saldo':'{:.1f}','Cob. c/Saldo':'{:.1f}',
                 'Dem. Simples':'{:,.0f}','Dem. Tendência':'{:,.0f}',
                 'Custo (COP)':'{:,.0f}'})
        .set_table_styles([
            {'selector':'thead th','props':[
                ('background-color',NAVY),('color','white'),
                ('font-weight','600'),('font-size','11px'),
                ('text-transform','uppercase'),('letter-spacing','.04em'),
                ('padding','8px 10px'),
            ]},
            {'selector':'tbody td','props':[('font-size','11px'),('padding','6px 10px')]},
            {'selector':'tbody tr:nth-child(even)','props':[('background-color','#F9FAFB')]},
            {'selector':'tbody tr:hover','props':[('background-color','#EFF6FF')]},
        ])
    )

    st.dataframe(styled, use_container_width=True, height=520)

    # Download
    st.markdown("<br>", unsafe_allow_html=True)
    col_dl1, col_dl2 = st.columns([1,4])
    with col_dl1:
        csv = tabela.to_csv(index=False, encoding='utf-8-sig')
        st.download_button(
            label="⬇️  Exportar CSV",
            data=csv,
            file_name="maxpar_analise_compras.csv",
            mime="text/csv",
            use_container_width=True
        )
    with col_dl2:
        st.markdown(f"<div style='font-size:11px;color:#9CA3AF;padding-top:8px'>Mostrando {len(dfc):,} de {len(df):,} produtos · Ciclo Mai/2026</div>", unsafe_allow_html=True)
