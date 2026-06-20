# -*- coding: utf-8 -*-
"""
COR360 - Streamlit Cockpit
Dashboard ejecutivo interactivo para evaluacion de proveedores.
"""
import streamlit as st
import pandas as pd
import plotly.graph_objects as go
import numpy as np
from datetime import datetime

st.set_page_config(
    page_title="COR360 Cockpit",
    page_icon="🛡️",
    layout="wide",
    initial_sidebar_state="expanded"
)

# ─── CONSTANTES ───
EXCEL_PATH = "COR360_Piloto.xlsx"

BLOQUES = [
    (1, "Constitucion Legal y Fiscal"),
    (2, "Cumplimiento Tributario y Laboral"),
    (3, "Solidez Financiera"),
    (4, "Capacidad Tecnica"),
    (5, "Gestion de Calidad"),
    (6, "Infraestructura y Equipamiento"),
    (7, "Ciberseguridad"),
    (8, "Metricas OTIF/NPS"),
    (9, "Derechos Humanos"),
    (10, "Medio Ambiente"),
    (11, "Continuidad de Negocio"),
    (12, "Gobierno Corporativo"),
]

NIM_LABELS = [
    "I","I","N","N","N",
    "I","I","I","N","N",
    "N","N","N","N","N",
    "N","N","N","N","N",
    "N","N","N","N","N",
    "I","N","N","N","M",
    "I","I","N","I","N",
    "N","N","N","N","M",
    "I","I","N","N","N",
    "N","N","N","N","N",
    "N","N","N","N","M",
    "N","N","N","N","M",
]

NIM_PESO = {"I": 3, "N": 2, "M": 1}


@st.cache_data
def cargar_datos():
    df_base = pd.read_excel(EXCEL_PATH, sheet_name="BASE_DATOS")
    df_catalogo = pd.read_excel(EXCEL_PATH, sheet_name="CATALOGO_NORMAS")
    return df_base, df_catalogo


def calcular_metricas_proveedor(df_base, prov_idx):
    row = df_base.iloc[prov_idx]
    # 60 reactivos x 4 evidencias = 240 columnas desde indice 5
    ev_cols = df_base.columns[5:]
    puntuaciones = []
    for r in range(60):
        vals = []
        for e in range(4):
            v = row[ev_cols[r * 4 + e]]
            if v == "N/A" or pd.isna(v):
                vals.append("N/A")
            else:
                vals.append(int(v))
        na_count = vals.count("N/A")
        if na_count == 4:
            puntuaciones.append(None)
        else:
            numeric = [x for x in vals if x != "N/A"]
            puntuaciones.append(sum(numeric) / (4 - na_count))

    # Promedios por bloque
    bloques_avg = []
    for b in range(12):
        scores = puntuaciones[b * 5:(b + 1) * 5]
        valid = [s for s in scores if s is not None]
        bloques_avg.append(np.mean(valid) if valid else 0)

    # Promedio global
    all_valid = [s for s in puntuaciones if s is not None]
    global_avg = np.mean(all_valid) if all_valid else 0

    # Mapa de calor: severidad por reactivo
    severidad = []
    for r in range(60):
        s = puntuaciones[r]
        nim = NIM_LABELS[r]
        if s is None:
            severidad.append("N/A")
        elif s >= 1.0:
            severidad.append("SIN RIESGO")
        elif nim == "I":
            severidad.append("CATASTROFICO")
        elif nim == "N":
            severidad.append("ALTO")
        else:
            severidad.append("MEDIO")

    # Heatmap 3x3 (Probabilidad x Impacto)
    conteo_pi = {
        ("Baja", "Bajo"): 0, ("Baja", "Medio"): 0, ("Baja", "Catastrofico"): 0,
        ("Media", "Bajo"): 0, ("Media", "Medio"): 0, ("Media", "Catastrofico"): 0,
        ("Alta", "Bajo"): 0, ("Alta", "Medio"): 0, ("Alta", "Catastrofico"): 0,
    }
    for r in range(60):
        s = puntuaciones[r]
        nim = NIM_LABELS[r]
        if s is not None and s < 1.0:
            if nim == "I":
                impacto = "Catastrofico"
            elif nim == "N":
                impacto = "Medio"
            else:
                impacto = "Bajo"

            if s == 0:
                prob = "Alta"
            elif s < 0.5:
                prob = "Media"
            else:
                prob = "Baja"

            conteo_pi[(prob, impacto)] += 1

    return {
        "puntuaciones": puntuaciones,
        "bloques_avg": bloques_avg,
        "global_avg": global_avg,
        "severidad": severidad,
        "conteo_pi": conteo_pi,
    }


def color_nivel(nivel):
    colores = {"ORO": "#FFD700", "PLATA": "#C0C0C0", "BRONCE": "#CD7F32"}
    return colores.get(nivel, "#808080")


def color_pct(pct):
    if pct >= 90:
        return "#006100"
    elif pct >= 70:
        return "#9C6500"
    else:
        return "#9C0006"


# ─── GRAFICOS ───

def grafico_radar(bloques_avg, nombres_bloques, nivel):
    valores = [v * 100 for v in bloques_avg]
    colores_nivel = {"ORO": "rgba(255, 215, 0, 0.3)", "PLATA": "rgba(192, 192, 192, 0.3)",
                     "BRONCE": "rgba(205, 127, 50, 0.3)"}
    lineas_nivel = {"ORO": "#FFD700", "PLATA": "#808080", "BRONCE": "#CD7F32"}

    fig = go.Figure()
    fig.add_trace(go.Scatterpolar(
        r=valores + [valores[0]],
        theta=nombres_bloques + [nombres_bloques[0]],
        fill='toself',
        fillcolor=colores_nivel.get(nivel, "rgba(31, 78, 121, 0.3)"),
        line=dict(color=lineas_nivel.get(nivel, "#1F4E79"), width=3),
        name="Proveedor",
        marker=dict(size=8, color=lineas_nivel.get(nivel, "#1F4E79")),
        hovertemplate="<b>%{theta}</b><br>Cumplimiento: %{r:.1f}%<extra></extra>"
    ))
    fig.add_trace(go.Scatterpolar(
        r=[100] * 12 + [100],
        theta=nombres_bloques + [nombres_bloques[0]],
        fill='toself',
        fillcolor='rgba(0,128,0,0.05)',
        line=dict(color='rgba(0,128,0,0.3)', width=1, dash='dash'),
        name="Objetivo 100%",
        hoverinfo='skip'
    ))
    fig.update_layout(
        polar=dict(
            radialaxis=dict(visible=True, range=[0, 105], tickfont=dict(size=10)),
            angularaxis=dict(tickfont=dict(size=10, color="#1F4E79"), direction="clockwise")
        ),
        showlegend=True,
        legend=dict(x=0.85, y=1.1),
        margin=dict(l=60, r=60, t=30, b=30),
        height=500,
        paper_bgcolor='rgba(0,0,0,0)',
        plot_bgcolor='rgba(0,0,0,0)',
    )
    return fig


def grafico_velocimetro(valor_pct):
    color = "#006100" if valor_pct >= 90 else ("#9C6500" if valor_pct >= 70 else "#9C0006")
    fig = go.Figure(go.Indicator(
        mode="gauge+number+delta",
        value=valor_pct,
        number={"font": {"size": 50, "color": color}, "suffix": "%"},
        delta={"reference": 80, "increasing": {"color": "#006100"}, "decreasing": {"color": "#9C0006"}},
        gauge={
            "axis": {"range": [0, 100], "tickwidth": 1, "tickcolor": "darkgray"},
            "bar": {"color": color, "thickness": 0.2},
            "bgcolor": "white",
            "borderwidth": 1,
            "bordercolor": "gray",
            "steps": [
                {"range": [0, 50], "color": "rgba(255,0,0,0.25)"},
                {"range": [50, 80], "color": "rgba(255,165,0,0.25)"},
                {"range": [80, 100], "color": "rgba(0,128,0,0.25)"},
            ],
            "threshold": {
                "line": {"color": "#1F4E79", "width": 4},
                "thickness": 0.75,
                "value": valor_pct
            }
        },
        title={"text": "Cumplimiento Global COR360", "font": {"size": 16, "color": "#1F4E79"}}
    ))
    fig.update_layout(height=380, margin=dict(l=30, r=30, t=60, b=20),
                       paper_bgcolor='rgba(0,0,0,0)')
    return fig


def grafico_barras_bloques(bloques_avg, nombres_bloques):
    df_barras = pd.DataFrame({
        "Bloque": nombres_bloques,
        "Cumplimiento": [v * 100 for v in bloques_avg],
        "Color": ["#006100" if v >= 0.9 else ("#9C6500" if v >= 0.7 else "#9C0006") for v in bloques_avg]
    })
    fig = go.Figure(go.Bar(
        x=df_barras["Bloque"],
        y=df_barras["Cumplimiento"],
        marker_color=df_barras["Color"],
        text=[f"{v:.0f}%" for v in df_barras["Cumplimiento"]],
        textposition="outside",
        hovertemplate="<b>%{x}</b><br>Cumplimiento: %{y:.1f}%<extra></extra>"
    ))
    fig.add_hline(y=90, line_dash="dash", line_color="green", opacity=0.5,
                  annotation_text="Meta ORO (90%)")
    fig.add_hline(y=70, line_dash="dash", line_color="orange", opacity=0.5,
                  annotation_text="Minimo PLATA (70%)")
    fig.update_layout(
        yaxis=dict(range=[0, 110], title="% Cumplimiento", tickformat=".0f"),
        margin=dict(l=20, r=20, t=30, b=60),
        height=450,
        paper_bgcolor='rgba(0,0,0,0)',
        plot_bgcolor='rgba(0,0,0,0)',
    )
    return fig


def grafico_dona_esg(bloques_avg, nivel):
    esg_val = (bloques_avg[8] + bloques_avg[9]) / 2 * 100  # Bloques 9 y 10
    resto = 100 - esg_val
    color_centro = "#006100" if esg_val >= 80 else ("#9C6500" if esg_val >= 60 else "#9C0006")
    fig = go.Figure(go.Pie(
        values=[esg_val, max(resto, 0)],
        labels=["Madurez ESG", "Brecha"],
        hole=0.7,
        marker=dict(colors=[color_centro, "#E0E0E0"]),
        textinfo="none",
        hoverinfo="label+percent",
        sort=False,
    ))
    fig.add_annotation(
        x=0.5, y=0.5,
        text=f"<b>{esg_val:.0f}%</b><br><span style='font-size:12px'>ESG</span>",
        showarrow=False,
        font=dict(size=28, color=color_centro),
    )
    if esg_val >= 80:
        badge = "🌿 SOCIO SUSTENTABLE"
        badge_color = "#006100"
    elif esg_val >= 60:
        badge = "🌱 EN DESARROLLO"
        badge_color = "#9C6500"
    else:
        badge = "⚠️ REQUIERE ATENCION"
        badge_color = "#9C0006"
    fig.add_annotation(x=0.5, y=-0.12, text=f"<b>{badge}</b>",
                       showarrow=False, font=dict(size=14, color=badge_color))
    fig.update_layout(height=420, margin=dict(l=20, r=20, t=20, b=80),
                       paper_bgcolor='rgba(0,0,0,0)')
    return fig


def grafico_heatmap_3x3(conteo_pi):
    filas = ["Alta", "Media", "Baja"]
    columnas = ["Bajo", "Medio", "Catastrofico"]
    z = [[conteo_pi[(f, c)] for c in columnas] for f in filas]
    annotations = []
    for i, f in enumerate(filas):
        for j, c in enumerate(columnas):
            color = "white" if z[i][j] > 3 else ("black" if z[i][j] > 0 else "gray")
            annotations.append(dict(
                x=j, y=i, text=f"<b>{z[i][j]}</b><br>reactivos",
                showarrow=False, font=dict(size=15, color=color),
            ))
    colorscale = [
        [0, "#C6EFCE"], [0.15, "#FFEB9C"], [0.35, "#FFA500"],
        [0.6, "#FF6B6B"], [1, "#8B0000"]
    ]
    fig = go.Figure(go.Heatmap(
        z=z, x=columnas, y=filas, colorscale=colorscale,
        showscale=True, text=[[str(v) for v in row] for row in z],
        hoverinfo="text", name="",
        hovertemplate="Probabilidad: %{y}<br>Impacto: %{x}<br>Reactivos: %{z}<extra></extra>"
    ))
    fig.update_layout(
        annotations=annotations,
        xaxis=dict(title="<b>IMPACTO</b>", side="top", tickfont=dict(size=13)),
        yaxis=dict(title="<b>PROBABILIDAD</b>", tickfont=dict(size=13), autorange="reversed"),
        height=420,
        margin=dict(l=60, r=20, t=50, b=50),
        paper_bgcolor='rgba(0,0,0,0)',
    )
    return fig


def semaforo_ti(bloques_avg):
    ciber_val = bloques_avg[6] * 100
    bcp_val = bloques_avg[10] * 100
    ti_val = (ciber_val + bcp_val) / 2

    def estado(val):
        if val >= 85:
            return "VERDE", "#006100", "✅"
        elif val >= 60:
            return "AMARILLO", "#9C6500", "⚠️"
        return "ROJO", "#9C0006", "🔴"

    ciber_estado, ciber_color, ciber_icon = estado(ciber_val)
    bcp_estado, bcp_color, bcp_icon = estado(bcp_val)
    ti_estado, ti_color, ti_icon = estado(ti_val)

    fig = go.Figure()
    indicadores = [
        ("Ciberseguridad", ciber_val, ciber_color, ciber_icon),
        ("Continuidad TI", bcp_val, bcp_color, bcp_icon),
        ("RIESGO TI GLOBAL", ti_val, ti_color, ti_icon),
    ]
    for i, (nombre, val, col, icon) in enumerate(indicadores):
        fig.add_trace(go.Indicator(
            mode="gauge+number",
            value=val,
            number={"suffix": "%", "font": {"size": 30, "color": col}},
            gauge={
                "axis": {"range": [0, 100]},
                "bar": {"color": col},
                "steps": [
                    {"range": [0, 60], "color": "rgba(255,0,0,0.15)"},
                    {"range": [60, 85], "color": "rgba(255,165,0,0.15)"},
                    {"range": [85, 100], "color": "rgba(0,128,0,0.15)"},
                ]
            },
            title={"text": f"{icon} {nombre}", "font": {"size": 15}},
            domain={"row": 0, "column": i}
        ))
    fig.update_layout(
        grid={"rows": 1, "columns": 3, "pattern": "independent"},
        height=320, margin=dict(l=20, r=20, t=40, b=20),
        paper_bgcolor='rgba(0,0,0,0)',
    )
    return fig


# ─── CSS Y ESTILOS ───
st.markdown("""
<style>
    .main-header { font-size: 2rem; font-weight: 700; color: #1F4E79; margin-bottom: 0; }
    .sub-header { font-size: 1rem; color: #666; margin-top: 0; }
    .metric-card {
        background: linear-gradient(135deg, #1F4E79 0%, #2B6BA0 100%);
        padding: 1.2rem; border-radius: 12px; color: white;
        text-align: center; box-shadow: 0 4px 15px rgba(0,0,0,0.1);
    }
    .metric-card .value { font-size: 2.5rem; font-weight: 700; }
    .metric-card .label { font-size: 0.85rem; opacity: 0.9; text-transform: uppercase; letter-spacing: 1px; }
    .alert-box {
        padding: 1rem; border-radius: 8px; margin: 10px 0;
        font-weight: 600; text-align: center; font-size: 1.1rem;
    }
    .badge-oro { background: linear-gradient(135deg, #FFD700, #FFA500); color: #333; }
    .badge-plata { background: linear-gradient(135deg, #C0C0C0, #808080); color: #333; }
    .badge-bronce { background: linear-gradient(135deg, #CD7F32, #8B4513); color: white; }
    .badge-catastrofico { background: #9C0006; color: white; font-size: 1.3rem; padding: 1.5rem; }
</style>
""", unsafe_allow_html=True)


# ─── MAIN ───
def main():
    df_base, df_catalogo = cargar_datos()

    # Sidebar
    with st.sidebar:
        st.image("https://img.icons8.com/fluency/96/shield.png", width=60)
        st.markdown("## 🛡️ COR360 Cockpit")
        st.markdown("*Sistema de Evaluacion de Proveedores*")
        st.divider()

        proveedores_lista = df_base["RAZON_SOCIAL"].tolist()
        prov_nombre = st.selectbox("🔍 **Proveedor**", proveedores_lista,
                                   index=0, help="Selecciona un proveedor para ver su evaluacion")
        prov_idx = proveedores_lista.index(prov_nombre)
        prov_data = df_base.iloc[prov_idx]

        nivel = prov_data["NIVEL_SOLICITADO"]
        col_badge = f"badge-{nivel.lower()}"
        st.markdown(f"<div class='alert-box {col_badge}'>{nivel}</div>", unsafe_allow_html=True)

        st.divider()
        st.markdown("### 📊 MENU DE INFORMES")
        pagina = st.radio("Seleccionar vista:", [
            "🎯 Dashboard Master (CEO)",
            "📋 Brechas y Regularizacion",
            "⚖️ Juridico / Compliance / REPSE",
            "💰 Solidez Financiera",
            "📦 Operativo / Capacidad / Calidad",
            "🌱 Sostenibilidad ESG",
            "💻 Ciberseguridad y Riesgo TI",
            "🔥 Mapa de Calor de Riesgo Residual",
        ], label_visibility="collapsed")

        st.divider()
        st.caption(f"RFC: {prov_data['RFC']}")
        st.caption(f"Tipo: {prov_data['TIPO_PERSONA']}")
        st.caption(f"ID: {prov_data['ID_PROVEEDOR']}")
        st.caption("---")
        st.caption(f"© COR360 Demo | {datetime.now().year}")

    # Calcular metricas
    metricas = calcular_metricas_proveedor(df_base, prov_idx)
    nombres_bloques = [f"B{b[0]}" for b in BLOQUES]

    # ─── HEADER ───
    col_title, col_export = st.columns([3, 1])
    with col_title:
        st.markdown(f'<p class="main-header">🛡️ COR360 - {prov_nombre}</p>', unsafe_allow_html=True)
        st.markdown(f'<p class="sub-header">Dashboard de Evaluacion Integral de Proveedores</p>', unsafe_allow_html=True)
    with col_export:
        st.download_button("📥 Descargar Excel", data=open(EXCEL_PATH, "rb"),
                           file_name="COR360_Evaluacion.xlsx", mime="application/vnd.ms-excel")

    # ─── KPIs superiores ───
    col1, col2, col3, col4 = st.columns(4)
    with col1:
        st.markdown(f"""
        <div class="metric-card">
            <div class="value">{metricas["global_avg"]*100:.1f}%</div>
            <div class="label">Cumplimiento Global</div>
        </div>""", unsafe_allow_html=True)
    with col2:
        brechas = sum(1 for s in metricas["severidad"] if s in ("CATASTROFICO", "ALTO"))
        st.markdown(f"""
        <div class="metric-card" style="background: linear-gradient(135deg, {'#9C0006' if brechas > 5 else '#9C6500' if brechas > 0 else '#006100'} 0%, {'#CC0000' if brechas > 5 else '#CC9900' if brechas > 0 else '#008000'} 100%);">
            <div class="value">{brechas}</div>
            <div class="label">Brechas Criticas</div>
        </div>""", unsafe_allow_html=True)
    with col3:
        cumplidos = sum(1 for s in metricas["severidad"] if s == "SIN RIESGO")
        st.markdown(f"""
        <div class="metric-card" style="background: linear-gradient(135deg, #006100 0%, #008000 100%);">
            <div class="value">{cumplidos}/60</div>
            <div class="label">Reactivos Cumplidos</div>
        </div>""", unsafe_allow_html=True)
    with col4:
        catastroficos = sum(1 for s in metricas["severidad"] if s == "CATASTROFICO")
        if catastroficos > 0:
            st.markdown(f'<div class="alert-box badge-catastrofico">⚠️ {catastroficos} RIESGOS<br>CATASTROFICOS</div>',
                        unsafe_allow_html=True)
        else:
            st.markdown(f'<div class="alert-box badge-oro">✅ SIN RIESGOS<br>CATASTROFICOS</div>',
                        unsafe_allow_html=True)

    st.divider()

    # ─── PAGINAS ───
    if "Dashboard Master" in pagina:
        render_dashboard_master(metricas, nombres_bloques, nivel, prov_nombre)
    elif "Brechas" in pagina:
        render_brechas(metricas, df_catalogo, prov_nombre)
    elif "Juridico" in pagina:
        render_juridico(metricas, df_catalogo)
    elif "Financiera" in pagina:
        render_financiera(metricas, df_catalogo)
    elif "Operativo" in pagina:
        render_operativo(metricas, nombres_bloques)
    elif "ESG" in pagina:
        render_esg(metricas, nivel)
    elif "Ciberseguridad" in pagina:
        render_ciberseguridad(metricas, df_catalogo)
    elif "Mapa de Calor" in pagina:
        render_mapa_calor(metricas)


def render_dashboard_master(metricas, nombres_bloques, nivel, prov_nombre):
    st.markdown("### 🎯 Radar 360° COR360")
    col_radar, col_vel = st.columns([3, 2])
    with col_radar:
        fig_radar = grafico_radar(metricas["bloques_avg"], [b[1][:20] for b in BLOQUES], nivel)
        st.plotly_chart(fig_radar, use_container_width=True)
    with col_vel:
        fig_vel = grafico_velocimetro(metricas["global_avg"] * 100)
        st.plotly_chart(fig_vel, use_container_width=True)

    st.markdown("### 📊 Desglose por Bloque")
    fig_barras = grafico_barras_bloques(metricas["bloques_avg"], nombres_bloques)
    st.plotly_chart(fig_barras, use_container_width=True)

    # Tabla resumen
    st.markdown("### 📋 Resumen Ejecutivo")
    datos_resumen = []
    for i, b in enumerate(BLOQUES):
        avg = metricas["bloques_avg"][i] * 100
        estado_icon = "✅" if avg >= 90 else ("⚠️" if avg >= 70 else "🔴")
        datos_resumen.append({
            "Bloque": f"{b[0]}. {b[1]}",
            "% Cumplimiento": f"{avg:.1f}%",
            "Estado": estado_icon
        })
    st.dataframe(pd.DataFrame(datos_resumen), use_container_width=True, hide_index=True,
                 column_config={"Bloque": st.column_config.TextColumn(width="large")})


def render_brechas(metricas, df_catalogo, prov_nombre):
    st.markdown("### 📋 Reporte de Brechas y Plan de Regularizacion")
    gaps = []
    for r in range(60):
        if metricas["puntuaciones"][r] is not None and metricas["puntuaciones"][r] < 1.0:
            cat_row = df_catalogo.iloc[r]
            gaps.append({
                "ID": cat_row["ID_REACTIVO"],
                "Bloque": cat_row["BLOQUE"],
                "NIM": cat_row["ETIQUETA_NIM"],
                "Pregunta": cat_row["PREGUNTA_UNIFICADA"],
                "% Actual": f"{metricas['puntuaciones'][r]*100:.0f}%",
                "Brecha": f"{(1-metricas['puntuaciones'][r])*100:.0f}%",
                "Severidad": metricas["severidad"][r],
            })
    if gaps:
        df_gaps = pd.DataFrame(gaps)
        # Aplicar color a la severidad
        def color_severidad(val):
            if val == "CATASTROFICO":
                return "background-color: #FFC7CE; font-weight: bold"
            elif val == "ALTO":
                return "background-color: #FFA500; font-weight: bold"
            elif val == "MEDIO":
                return "background-color: #FFEB9C"
            return ""
        st.dataframe(df_gaps.style.map(color_severidad, subset=["Severidad"]),
                     use_container_width=True, hide_index=True)
        total_brechas = len(gaps)
        brechas_criticas = sum(1 for g in gaps if g["Severidad"] in ("CATASTROFICO", "ALTO"))
        col1, col2, col3 = st.columns(3)
        with col1:
            st.metric("Total Brechas", total_brechas)
        with col2:
            st.metric("Brechas Criticas (I/N)", brechas_criticas,
                      delta=f"{'-' if brechas_criticas > 0 else ''}{brechas_criticas}")
        with col3:
            costo_base = 5000
            costo_estimado = total_brechas * costo_base + brechas_criticas * costo_base * 2
            st.metric("Cotizacion Estimada", f"${costo_estimado:,.0f} MXN",
                      help="Estimacion de costo de regularizacion")
    else:
        st.success("✅ No se detectaron brechas. El proveedor cumple con todos los reactivos.")


def render_juridico(metricas, df_catalogo):
    st.markdown("### ⚖️ Reporte Juridico, Compliance y Escudo REPSE")
    st.markdown("*Reactivos criticos que eliminan la responsabilidad solidaria corporativa*")

    juridicos_ids = ["1.5", "2.1", "2.2", "6.1"]
    juridicos_desc = {
        "1.5": "Registro REPSE vigente",
        "2.1": "Opinion SAT 32-D positiva",
        "2.2": "Altas IMSS/INFONAVIT y SUA",
        "6.1": "Plantilla en nomina / SUA"
    }
    juridicos_idx = [4, 5, 6, 25]  # Indices 0-based

    hay_alerta = False
    cols_jur = st.columns(4)
    for i, (rid, idx) in enumerate(zip(juridicos_ids, juridicos_idx)):
        s = metricas["puntuaciones"][idx]
        cumple = s is not None and s >= 1.0
        if not cumple:
            hay_alerta = True
        color_border = "#006100" if cumple else "#9C0006"
        bg = "#C6EFCE" if cumple else "#FFC7CE"
        icon = "✅" if cumple else "🔴"
        pct = f"{s*100:.0f}%" if s is not None else "N/A"
        with cols_jur[i]:
            st.markdown(f"""
            <div style="border:2px solid {color_border}; border-radius:10px; padding:15px;
                        background:{bg}; text-align:center; height:180px;">
                <h4 style="color:{color_border};">{rid}</h4>
                <p style="font-size:0.85rem;">{juridicos_desc[rid]}</p>
                <h2>{icon}</h2>
                <p style="font-weight:bold;">{pct}</p>
            </div>""", unsafe_allow_html=True)

    st.divider()
    if hay_alerta:
        st.error("🚨 RESPONSABILIDAD SOLIDARIA ACTIVA / RIESGO LEGAL DETECTADO")
        st.markdown("""
        > **Accion requerida:** El proveedor presenta brechas en uno o mas reactivos criticos legales.
        > Esto expone a la corporacion a responsabilidad solidaria fiscal y laboral.
        > Se recomienda exigir regularizacion inmediata o descartar al proveedor.
        """)
    else:
        st.success("🛡️ ESCUDO REPSE ACTIVO - Sin riesgo legal detectado")
        st.markdown("> El proveedor cumple todos los requisitos juridicos criticos. Responsabilidad solidaria mitigada.")


def render_financiera(metricas, df_catalogo):
    st.markdown("### 💰 Solidez Financiera y Viabilidad")
    st.markdown("*Evaluacion del Bloque 3 - Para el CFO*")

    # Reactivos del bloque 3 (indices 10-14, 0-based -> reactivos 3.1-3.5)
    fin_data = []
    for r in range(10, 15):
        cat_row = df_catalogo.iloc[r]
        s = metricas["puntuaciones"][r]
        pct = f"{s*100:.0f}%" if s is not None else "N/A"
        cumple = s is not None and s >= 1.0
        fin_data.append({
            "Reactivo": cat_row["ID_REACTIVO"],
            "Descripcion": cat_row["PREGUNTA_UNIFICADA"],
            "Calificacion": pct,
            "Estado": "✅ CUMPLE" if cumple else "❌ NO CUMPLE"
        })

    st.dataframe(pd.DataFrame(fin_data), use_container_width=True, hide_index=True)

    # KPIs financieros
    col1, col2, col3 = st.columns(3)
    liquidez = metricas["puntuaciones"][11]  # 3.2
    endeudamiento = metricas["puntuaciones"][12]  # 3.3
    fondos = metricas["puntuaciones"][14]  # 3.5

    with col1:
        val = liquidez * 100 if liquidez is not None else 0
        st.metric("Razon de Liquidez (>= 1.0)", f"{val:.0f}%",
                  delta="Saludable" if val >= 100 else "Riesgo")
    with col2:
        val = endeudamiento * 100 if endeudamiento is not None else 0
        st.metric("Endeudamiento (< 60%)", f"{val:.0f}%",
                  delta="Controlado" if val >= 60 else "Elevado",
                  delta_color="inverse" if val < 60 else "normal")
    with col3:
        val = fondos * 100 if fondos is not None else 0
        if val < 50:
            st.warning("⚠️ Riesgo de Flujo de Efectivo: Fondos cubren < 45 dias de nomina")
        else:
            st.success("✅ Fondos suficientes para 45+ dias de nomina operativa")

    # Grafico financiero
    fig = go.Figure()
    categories = ["Liquidez", "Endeudamiento", "Capital", "Fondos 45d", "Auditoria"]
    values = [
        (metricas["puntuaciones"][10] or 0) * 100,
        (metricas["puntuaciones"][11] or 0) * 100,
        (metricas["puntuaciones"][12] or 0) * 100,
        (metricas["puntuaciones"][13] or 0) * 100,
        (metricas["puntuaciones"][14] or 0) * 100,
    ]
    colors = ["#006100" if v >= 80 else ("#9C6500" if v >= 50 else "#9C0006") for v in values]
    fig.add_trace(go.Bar(x=categories, y=values, marker_color=colors,
                         text=[f"{v:.0f}%" for v in values], textposition="outside"))
    fig.add_hline(y=80, line_dash="dash", line_color="green", opacity=0.4)
    fig.update_layout(yaxis=dict(range=[0, 115]), height=350,
                       paper_bgcolor='rgba(0,0,0,0)', plot_bgcolor='rgba(0,0,0,0)')
    st.plotly_chart(fig, use_container_width=True)


def render_operativo(metricas, nombres_bloques):
    st.markdown("### 📦 Reporte Operativo, Capacidad y Calidad")
    st.markdown("*Validacion de Infraestructura (Bloque 6) vs Desempeno (Bloque 8) - Para Compras y Operaciones*")

    col1, col2 = st.columns(2)
    with col1:
        st.markdown("#### 🏭 Infraestructura y Activos (Bloque 6)")
        inf_data = {
            "Indicador": ["Plantilla en Nomina", "Maquinaria y Equipo", "Instalaciones Fisicas",
                          "Flotilla Vehicular", "Seguros de Activos"],
            "%": [metricas["puntuaciones"][i] * 100 for i in range(25, 30)]
        }
        fig_inf = go.Figure(go.Bar(
            y=inf_data["Indicador"], x=inf_data["%"], orientation='h',
            marker_color=["#006100" if v >= 80 else ("#9C6500" if v >= 50 else "#9C0006") for v in inf_data["%"]],
            text=[f"{v:.0f}%" for v in inf_data["%"]], textposition="outside",
        ))
        fig_inf.update_layout(xaxis=dict(range=[0, 115]), height=280,
                               paper_bgcolor='rgba(0,0,0,0)', plot_bgcolor='rgba(0,0,0,0)')
        st.plotly_chart(fig_inf, use_container_width=True)
        st.caption("Evalua si el proveedor posee activos reales o es una empresa fachada")

    with col2:
        st.markdown("#### 📊 Desempeno Operativo (Bloque 8)")
        perf_data = {
            "Indicador": ["OTIF >= 95%", "NPS >= 50", "SLA Documentado",
                          "QBR Trimestral", "Plan de Mejora"],
            "%": [metricas["puntuaciones"][i] * 100 for i in range(35, 40)]
        }
        fig_perf = go.Figure(go.Bar(
            y=perf_data["Indicador"], x=perf_data["%"], orientation='h',
            marker_color=["#006100" if v >= 80 else ("#9C6500" if v >= 50 else "#9C0006") for v in perf_data["%"]],
            text=[f"{v:.0f}%" for v in perf_data["%"]], textposition="outside",
        ))
        fig_perf.update_layout(xaxis=dict(range=[0, 115]), height=280,
                               paper_bgcolor='rgba(0,0,0,0)', plot_bgcolor='rgba(0,0,0,0)')
        st.plotly_chart(fig_perf, use_container_width=True)
        st.caption("Evalua niveles de servicio y satisfaccion del cliente")

    # Comparativo
    st.markdown("#### 📈 Comparativo Infraestructura vs Desempeno")
    inf_avg = np.mean([metricas["puntuaciones"][i] for i in range(25, 30)]) * 100
    perf_avg = np.mean([metricas["puntuaciones"][i] for i in range(35, 40)]) * 100
    fig_comp = go.Figure([
        go.Bar(name="Infraestructura (B6)", x=["Capacidad Operativa"], y=[inf_avg],
               marker_color="#1F4E79", text=[f"{inf_avg:.1f}%"], textposition="outside"),
        go.Bar(name="Desempeno (B8)", x=["Capacidad Operativa"], y=[perf_avg],
               marker_color="#2B6BA0", text=[f"{perf_avg:.1f}%"], textposition="outside"),
    ])
    fig_comp.update_layout(barmode='group', yaxis=dict(range=[0, 115]), height=300,
                            paper_bgcolor='rgba(0,0,0,0)', plot_bgcolor='rgba(0,0,0,0)')
    st.plotly_chart(fig_comp, use_container_width=True)


def render_esg(metricas, nivel):
    st.markdown("### 🌱 Sostenibilidad Ambiental y Derechos Humanos (ESG)")
    st.markdown("*Pacto Mundial ONU - Metrica Alcance 3 para inversionistas*")

    col1, col2 = st.columns([1, 1])
    with col1:
        fig_dona = grafico_dona_esg(metricas["bloques_avg"], nivel)
        st.plotly_chart(fig_dona, use_container_width=True)

    with col2:
        st.markdown("#### 👥 Derechos Humanos (Bloque 9)")
        dhh_data = []
        for r in range(40, 45):
            cat_row = None  # we'll use indices directly
            rid = f"9.{r-39}"
            s = metricas["puntuaciones"][r]
            cumple = s is not None and s >= 1.0
            dhh_data.append({
                "Reactivo": rid,
                "Cumplimiento": f"{s*100:.0f}%" if s is not None else "N/A",
                "Estado": "✅" if cumple else "❌"
            })
        st.dataframe(pd.DataFrame(dhh_data), use_container_width=True, hide_index=True)

        st.markdown("#### 🌍 Medio Ambiente (Bloque 10)")
        amb_data = []
        for r in range(45, 50):
            rid = f"10.{r-44}"
            s = metricas["puntuaciones"][r]
            cumple = s is not None and s >= 1.0
            amb_data.append({
                "Reactivo": rid,
                "Cumplimiento": f"{s*100:.0f}%" if s is not None else "N/A",
                "Estado": "✅" if cumple else "❌"
            })
        st.dataframe(pd.DataFrame(amb_data), use_container_width=True, hide_index=True)

    # NOM-035 y SEMARNAT check
    nom035 = metricas["puntuaciones"][41]  # 9.2
    semarnat = metricas["puntuaciones"][45]  # 10.1

    col_a, col_b = st.columns(2)
    with col_a:
        if nom035 is not None and nom035 >= 1.0:
            st.success("✅ NOM-035: Carpeta completa al 100%")
        else:
            st.error("❌ NOM-035: Pendiente de cumplimiento")
    with col_b:
        if semarnat is not None and semarnat >= 1.0:
            st.success("✅ SEMARNAT: Registro vigente")
        else:
            st.error("❌ SEMARNAT: Registro faltante")


def render_ciberseguridad(metricas, df_catalogo):
    st.markdown("### 💻 Riesgo Tecnologico y Ciberseguridad")
    st.markdown("*Semaforo TI para el CIO/CISO - Bloques 7 y 11*")

    fig_ti = semaforo_ti(metricas["bloques_avg"])
    st.plotly_chart(fig_ti, use_container_width=True)

    st.markdown("#### 🔐 Detalle de Reactivos de Ciberseguridad (Bloque 7)")
    cyber_data = []
    for r in range(30, 35):
        cat_row = df_catalogo.iloc[r]
        s = metricas["puntuaciones"][r]
        cumple = s is not None and s >= 1.0
        icon = "🟢" if cumple else "🔴"
        cyber_data.append({
            "ID": cat_row["ID_REACTIVO"],
            "Requisito": cat_row["PREGUNTA_UNIFICADA"],
            "NIM": cat_row["ETIQUETA_NIM"],
            "Estado": icon,
            "%": f"{s*100:.0f}%" if s is not None else "N/A",
            "Tooltip": cat_row["TEXTO_EVIDENCIA_1"] if not cumple else "Cumplido"
        })
    st.dataframe(pd.DataFrame(cyber_data), use_container_width=True, hide_index=True)

    # Alerta 2FA y backups
    col1, col2 = st.columns(2)
    with col1:
        fa2 = metricas["puntuaciones"][31]  # 7.2
        if fa2 is not None and fa2 >= 1.0:
            st.success("✅ Doble Factor de Autenticacion (2FA): ACTIVO")
        else:
            st.error("🔴 Doble Factor de Autenticacion (2FA): FALTANTE - Riesgo de acceso no autorizado")
    with col2:
        backup = metricas["puntuaciones"][33]  # 7.4
        if backup is not None and backup >= 1.0:
            st.success("✅ Respaldos Inmutables anti-Ransomware: ACTIVOS")
        else:
            st.error("🔴 Respaldos Inmutables: FALTANTE - Vulnerabilidad ante ransomware")


def render_mapa_calor(metricas):
    st.markdown("### 🔥 Mapa de Calor de Riesgo Residual 3x3")
    st.markdown("*Cuadricula Probabilidad x Impacto - Para el Comite de Riesgos*")

    fig_hm = grafico_heatmap_3x3(metricas["conteo_pi"])
    st.plotly_chart(fig_hm, use_container_width=True)

    # Tabla de detalle de reactivos con riesgo
    st.markdown("#### 🔍 Drill-Down: Reactivos con Riesgo")
    riesgo_data = []
    for r in range(60):
        sev = metricas["severidad"][r]
        if sev != "SIN RIESGO" and sev != "N/A":
            rid = f"{r//5+1}.{r%5+1}"
            s = metricas["puntuaciones"][r]
            pct = f"{s*100:.0f}%" if s is not None else "N/A"
            riesgo_data.append({
                "Reactivo": rid,
                "Bloque": r // 5 + 1,
                "NIM": NIM_LABELS[r],
                "Severidad": sev,
                "% Cumplimiento": pct,
            })
    if riesgo_data:
        df_riesgo = pd.DataFrame(riesgo_data)
        def color_sev(val):
            if val == "CATASTROFICO":
                return "background-color: #FF0000; color: white; font-weight: bold"
            elif val == "ALTO":
                return "background-color: #FFA500; font-weight: bold"
            elif val == "MEDIO":
                return "background-color: #FFEB9C"
            return ""
        st.dataframe(df_riesgo.style.map(color_sev, subset=["Severidad"]),
                     use_container_width=True, hide_index=True)

        st.markdown("""
        **Leyenda:**
        - 🔴 **CATASTROFICO:** Reactivo Indispensable (I) con calificacion < 100%. Requiere accion inmediata.
        - 🟠 **ALTO:** Reactivo Necesario (N) con calificacion < 100%. Requiere plan de regularizacion.
        - 🟡 **MEDIO:** Reactivo Minimo (M) con calificacion < 100%. Baja prioridad.
        """)
    else:
        st.success("✅ No se detectaron riesgos en ningun reactivo.")


if __name__ == "__main__":
    main()
