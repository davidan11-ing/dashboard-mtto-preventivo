"""
=============================================================================
DASHBOARD DE MANTENIMIENTO PREVENTIVO GFT - PERMODA
=============================================================================
Réplica del Power BI "INDICADORES DE MANTENIMIENTO PREVENTIVO"
conectado a SharePoint Online.

REQUISITOS:
    pip install streamlit plotly pandas requests msal openpyxl
    pip install Office365-REST-Python-Client shareplum

CONEXIÓN A SHAREPOINT (NO requiere Azure AD Admin):
    Usa tu correo y contraseña corporativa de Permoda.
    Configurar en .streamlit/secrets.toml:

    [sharepoint]
    username = "tu_correo@permoda.com.co"
    password = "tu_contraseña"
    site_url = "https://permodaco.sharepoint.com/sites/CONFIABILIDAD"
    list_name = "MANTENIMIENTOS PREVENTIVOS"
=============================================================================
"""

import streamlit as st
import pandas as pd
import plotly.express as px
import plotly.graph_objects as go
import requests
import json
from datetime import datetime

# =============================================================================
# CONFIGURACIÓN DE PÁGINA
# =============================================================================
st.set_page_config(
    page_title="MTTO Preventivo GFT - PERMODA",
    page_icon="🔧",
    layout="wide",
    initial_sidebar_state="expanded"
)

# =============================================================================
# COLORES DEL DASHBOARD (idénticos al Power BI)
# =============================================================================
COLORES_ESTADO = {
    "COMPLETADO": "#00B050",      # Verde
    "PENDIENTE": "#FF8C00",       # Naranja
    "POR APROBACIÓN": "#4472C4",  # Azul
}

COLORES_AREA = [
    "#4472C4", "#264478", "#ED7D31", "#9B59B6", "#E74C3C",
    "#2ECC71", "#F39C12", "#1ABC9C", "#E91E63", "#3498DB",
    "#8E44AD", "#2C3E50", "#D35400", "#27AE60", "#C0392B",
    "#7F8C8D", "#16A085", "#F1C40F", "#E67E22", "#95A5A6",
]

# Mapeo de pestañas GFT según el PDF
TABS_GFT = {
    "ÍNDICE": None,
    "NC": "NC",
    "CO": "CO",
    "SB": "SB",
    "GTAR": "GTAR",
    "PTAR (PT)": "PTAR (PT)",
    "PTAR (PTF)": "PTAR (PTF)",
    "NCF": "NCF",
    "SF": "SF",
    "LO": "LO",
    "COF": "COF",
}

# Nombres completos de cada pestaña
TABS_NOMBRES = {
    "ÍNDICE": "Índice General",
    "NC": "No Confección",
    "CO": "Confección",
    "SB": "Servicios Bogotá",
    "GTAR": "Gestión de Activos y Reparaciones",
    "PTAR (PT)": "PTAR Bogotá",
    "PTAR (PTF)": "PTAR / PTAP Funza",
    "NCF": "No Confección Funza",
    "SF": "Servicios Funza",
    "LO": "Logística",
    "COF": "Confección Funza",
}


# =============================================================================
# CSS PERSONALIZADO (estilo Power BI)
# =============================================================================
def inject_css():
    st.markdown("""
    <style>
        /* Fondo general */
        .stApp {
            background-color: #F0F0F5;
        }
        /* Ocultar header y footer de Streamlit */
        #MainMenu {visibility: hidden;}
        footer {visibility: hidden;}
        header {visibility: hidden;}
        /* Tarjetas KPI */
        .kpi-card {
            background: white;
            border-radius: 8px;
            padding: 20px 15px;
            text-align: center;
            box-shadow: 0 2px 8px rgba(0,0,0,0.08);
            border-left: 5px solid;
            margin-bottom: 10px;
        }
        .kpi-card h2 {
            margin: 0;
            font-size: 2.2rem;
            font-weight: 700;
        }
        .kpi-card p {
            margin: 5px 0 0 0;
            font-size: 0.85rem;
            color: #666;
            font-weight: 600;
            text-transform: uppercase;
        }
        /* Contenedor de gráficos */
        .chart-container {
            background: white;
            border-radius: 8px;
            padding: 15px;
            box-shadow: 0 2px 8px rgba(0,0,0,0.08);
            margin-bottom: 15px;
            border: 1px solid #E8E8F0;
        }
        /* Tabla de datos */
        .table-container {
            background: white;
            border-radius: 8px;
            padding: 15px;
            box-shadow: 0 2px 8px rgba(0,0,0,0.08);
            border: 1px solid #E8E8F0;
        }
        /* Título principal */
        .main-title {
            text-align: center;
            color: #1a1a2e;
            font-size: 2rem;
            font-weight: 800;
            margin-bottom: 5px;
            letter-spacing: 1px;
        }
        .sub-title {
            text-align: center;
            color: #555;
            font-size: 1.1rem;
            font-weight: 600;
            margin-bottom: 20px;
        }
        /* Sidebar */
        section[data-testid="stSidebar"] {
            background-color: #1a1a2e;
        }
        section[data-testid="stSidebar"] .stMarkdown {
            color: white;
        }
        /* Tabs estilo Power BI */
        .stTabs [data-baseweb="tab-list"] {
            gap: 2px;
            background-color: #E8E8F0;
            border-radius: 8px;
            padding: 4px;
        }
        .stTabs [data-baseweb="tab"] {
            background-color: #F5F5F5;
            border-radius: 6px;
            padding: 8px 16px;
            font-weight: 600;
            font-size: 0.8rem;
            color: #333;
        }
        .stTabs [aria-selected="true"] {
            background-color: #1a1a2e !important;
            color: white !important;
        }
        /* Borde púrpura como en Power BI */
        .purple-border {
            border: 2px solid #C8C0D8;
            border-radius: 10px;
            padding: 15px;
            background: white;
            margin-bottom: 15px;
        }
        /* Tabla de resumen de estado */
        .status-table {
            width: 100%;
            border-collapse: collapse;
            font-size: 0.85rem;
        }
        .status-table th {
            text-align: left;
            padding: 6px 12px;
            border-bottom: 2px solid #333;
            font-weight: 700;
        }
        .status-table td {
            padding: 4px 12px;
            border-bottom: 1px solid #eee;
        }
        .status-table tr:last-child td {
            font-weight: 700;
            border-top: 2px solid #333;
        }
        /* Tabla de asignados */
        .assigned-table {
            width: 100%;
            border-collapse: collapse;
            font-size: 0.82rem;
        }
        .assigned-table th {
            text-align: left;
            padding: 5px 10px;
            border-bottom: 2px solid #333;
            font-weight: 700;
            background: #f8f8f8;
        }
        .assigned-table td {
            padding: 3px 10px;
            border-bottom: 1px solid #eee;
        }
        .assigned-table tr:last-child td {
            font-weight: 700;
            border-top: 2px solid #333;
        }
    </style>
    """, unsafe_allow_html=True)


# =============================================================================
# CARGA DE DATOS - Excel desde OneDrive / Power Automate / Subida manual
# =============================================================================

# Rutas del Excel con conexión query a SharePoint
# El archivo conserva la conexión: solo abrirlo → Datos → Actualizar todo → Guardar
# Se buscan ambas rutas en orden de prioridad
import os as _os
_SCRIPT_DIR = _os.path.dirname(_os.path.abspath(__file__))

EXCEL_PATHS = [
    # 1. Ruta en Streamlit Cloud (data.xlsx junto al app.py)
    _os.path.join(_SCRIPT_DIR, "data.xlsx"),
    # 2. Rutas locales OneDrive
    r"C:\Users\davidan\OneDrive - PERMODA LTDA\Documents\Cumplimiento\MTTO_PREVENTIVO_GFT.xlsx",
    r"C:\Users\davidan\OneDrive - PERMODA LTDA\Escritorio\Excel Workbook.xlsx",
]


def normalize_columns(df):
    """
    Normaliza los nombres de columna del DataFrame para que coincidan
    con los nombres esperados por el dashboard, sin importar cómo vengan
    del Excel de SharePoint.

    NOTA: El Excel exportado de SharePoint via .iqy tiene encoding latin-1
    que causa que tildes aparezcan como caracteres rotos (Ã, Ó, etc.)
    """
    # Paso 1: Limpiar espacios al inicio/final de nombres de columna
    df.columns = [str(c).strip() for c in df.columns]

    # Paso 2: Intentar corregir encoding roto (latin-1 → utf-8)
    fixed_cols = {}
    for col in df.columns:
        try:
            fixed = col.encode('latin-1').decode('utf-8')
            if fixed != col:
                fixed_cols[col] = fixed
        except (UnicodeDecodeError, UnicodeEncodeError):
            pass
    if fixed_cols:
        df = df.rename(columns=fixed_cols)

    # Paso 3: Mapeo flexible nombre esperado → posibles nombres en el Excel
    column_map = {
        "SEMANA": ["SEMANA", "Semana", "semana"],
        "AÑO": ["AÑO", "Año", "año", "ANO", "A_x00d1_O", "MESES"],
        "ÁREA": ["ÁREA", "Área", "Area", "área", "area", "_x00c1_REA", "ÀREA"],
        "PEDIDO DE TRABAJO": ["PEDIDO DE TRABAJO", "Pedido de Trabajo",
                              "PEDIDO_DE_TRABAJO", "Pedido de trabajo", "Title"],
        "AF": ["AF", "af", "Af"],
        "DESCRIPCIÓN AF": ["DESCRIPCIÓN AF", "Descripción AF", "DESCRIPCION AF",
                           "Descripcion AF", "DescripcionAF"],
        "GFT": ["GFT", "gft", "Gft"],
        "FRECUENCIA": ["FRECUENCIA", "Frecuencia", "frecuencia"],
        "ESTADO": ["ESTADO", "Estado", "estado"],
        "ASIGNADO A": ["ASIGNADO A", "ASIGANDO A", "Asignado A", "Asignado a",
                       "ASIGANDO_A", "AsignadoA"],
        "RESPONSABLE": ["RESPONSABLE", "Responsable", "responsable"],
        "DIA PROGRAMADO": ["DIA PROGRAMADO", "Dia Programado", "Día Programado",
                           "DiaProgramado", "Dia programado"],
    }

    rename_dict = {}
    for target, sources in column_map.items():
        for src in sources:
            if src in df.columns and target not in df.columns:
                rename_dict[src] = target
                break
            elif src in df.columns and src != target:
                rename_dict[src] = target
                break

    if rename_dict:
        df = df.rename(columns=rename_dict)

    return df


def clean_dataframe(df):
    """Limpia y estandariza el DataFrame."""
    df = normalize_columns(df)

    # Conversiones de tipo
    if "SEMANA" in df.columns:
        df["SEMANA"] = pd.to_numeric(df["SEMANA"], errors="coerce")

    # --- Extraer AÑO ---
    # Buscar en TODAS las columnas que puedan tener fecha y extraer el año
    df["AÑO"] = pd.NA  # Inicializar vacío

    for col in df.columns:
        col_upper = str(col).upper()
        if any(x in col_upper for x in ["DIA PROG", "FECHA RECEP", "FECHA DE INICIO",
                                         "FECHA INICIO"]):
            try:
                dates = pd.to_datetime(df[col], errors="coerce", dayfirst=True)
                valid_count = dates.notna().sum()
                if valid_count > len(df) * 0.3:
                    df["AÑO"] = dates.dt.year
                    break
            except Exception:
                continue

    df["AÑO"] = pd.to_numeric(df["AÑO"], errors="coerce")

    # Estandarizar texto a mayúsculas
    for col in ["ESTADO", "ÁREA", "GFT", "FRECUENCIA"]:
        if col in df.columns:
            df[col] = df[col].astype(str).str.strip().str.upper()

    # Limpiar columnas de texto
    for col in ["ASIGNADO A", "RESPONSABLE", "DESCRIPCIÓN AF", "PEDIDO DE TRABAJO"]:
        if col in df.columns:
            df[col] = df[col].astype(str).str.strip()

    # --- Mapear GFT del SharePoint al dashboard ---
    # SharePoint usa "PTAR" para PTAR Bogotá y "PTAR FUNZA" para PTAP Funza
    if "GFT" in df.columns:
        gft_map = {
            "PTAR": "PTAR (PT)",
            "PTAR FUNZA": "PTAR (PTF)",
        }
        df["GFT"] = df["GFT"].replace(gft_map)

    # --- Filtrar solo estados válidos del dashboard ---
    # El Power BI muestra: COMPLETADO, PENDIENTE, POR APROBACIÓN
    # SharePoint también tiene: NO REALIZADO, TERMINADO, EN PROCESO, RECHAZADO, PROGRAMADO
    if "ESTADO" in df.columns:
        # Mapear estados similares
        estado_map = {
            "TERMINADO": "COMPLETADO",
            "EN PROCESO": "PENDIENTE",
            "PROGRAMADO": "PENDIENTE",
            "POR APROBACION": "POR APROBACIÓN",
        }
        df["ESTADO"] = df["ESTADO"].replace(estado_map)
        # Filtrar estados válidos para el dashboard
        df = df[df["ESTADO"].isin(["COMPLETADO", "PENDIENTE", "POR APROBACIÓN"])]

    # Asegurar que existan todas las columnas necesarias
    required_cols = ["SEMANA", "AÑO", "ÁREA", "PEDIDO DE TRABAJO", "AF",
                     "DESCRIPCIÓN AF", "GFT", "FRECUENCIA", "ESTADO",
                     "ASIGNADO A", "RESPONSABLE", "DIA PROGRAMADO"]
    for col in required_cols:
        if col not in df.columns:
            df[col] = ""

    return df


def load_data_from_excel_path(path):
    """
    Lee datos desde un archivo Excel en una ruta específica.
    Maneja archivos bloqueados por OneDrive/Excel leyendo bytes en modo compartido.
    """
    import os
    import io

    if not os.path.exists(path):
        return None
    try:
        # Intentar lectura directa
        df = pd.read_excel(path, engine="openpyxl")
        df = clean_dataframe(df)
        return df
    except PermissionError:
        # Si el archivo está bloqueado (abierto en Excel/OneDrive),
        # copiarlo a temp usando PowerShell (que sí puede copiar archivos abiertos)
        try:
            import subprocess
            import tempfile
            temp_path = os.path.join(tempfile.gettempdir(), "mtto_dashboard_data.xlsx")
            subprocess.run(
                ["powershell", "-Command",
                 f"Copy-Item '{path}' '{temp_path}' -Force"],
                capture_output=True, timeout=30
            )
            if os.path.exists(temp_path) and os.path.getsize(temp_path) > 0:
                df = pd.read_excel(temp_path, engine="openpyxl")
                df = clean_dataframe(df)
                return df
            else:
                st.error(f"❌ No se pudo copiar '{os.path.basename(path)}'.")
                return None
        except Exception as e2:
            st.error(f"❌ No se pudo leer '{os.path.basename(path)}'. Cierra Excel y recarga.")
            return None
    except Exception as e:
        st.error(f"❌ Error leyendo Excel: {e}")
        return None


def _get_file_mod_time():
    """Retorna timestamp de modificación para invalidar cache."""
    import os
    for path in EXCEL_PATHS:
        if os.path.exists(path):
            return os.path.getmtime(path)
    return 0


def load_data(_mod_time=None):
    """
    Carga datos buscando el Excel en las rutas configuradas.
    Sin cache para evitar problemas de datos vacíos.
    """
    for path in EXCEL_PATHS:
        df = load_data_from_excel_path(path)
        if df is not None and not df.empty:
            return df
    return None






# =============================================================================
# COMPONENTES DE VISUALIZACIÓN
# =============================================================================

def render_kpi_card(label, value, color, pct=None):
    """Renderiza una tarjeta KPI estilo Power BI."""
    pct_text = f"<span style='font-size:1rem;color:{color};'>({pct}%)</span>" if pct is not None else ""
    st.markdown(f"""
    <div class="kpi-card" style="border-left-color:{color};">
        <h2 style="color:{color};">{value} {pct_text}</h2>
        <p>{label}</p>
    </div>
    """, unsafe_allow_html=True)


def render_status_table(df):
    """Tabla de resumen Estado / Cantidad como en el Power BI."""
    status_counts = df["ESTADO"].value_counts().reset_index()
    status_counts.columns = ["ESTADO", "CANTIDAD"]

    order = ["COMPLETADO", "PENDIENTE", "POR APROBACIÓN"]
    status_counts["sort_key"] = status_counts["ESTADO"].apply(
        lambda x: order.index(x) if x in order else 99
    )
    status_counts = status_counts.sort_values("sort_key").drop(columns="sort_key")

    total = status_counts["CANTIDAD"].sum()

    html = '<div class="chart-container"><table class="status-table">'
    html += '<tr><th>ESTADO</th><th style="text-align:right">CANTIDAD</th></tr>'
    for _, row in status_counts.iterrows():
        color = COLORES_ESTADO.get(row["ESTADO"], "#333")
        html += f'<tr><td style="color:{color};font-weight:600;">{row["ESTADO"]}</td>'
        html += f'<td style="text-align:right">{row["CANTIDAD"]}</td></tr>'
    html += f'<tr><td><b>Total</b></td><td style="text-align:right"><b>{total}</b></td></tr>'
    html += '</table></div>'
    st.markdown(html, unsafe_allow_html=True)


def render_assigned_table(df, col="ASIGNADO A", title="ASIGNADO A"):
    """Tabla de asignados / cantidad como en el Power BI."""
    # Filtrar solo pendientes/por aprobación para la tabla de asignados
    df_pending = df[df["ESTADO"].isin(["PENDIENTE", "POR APROBACIÓN"])]
    if df_pending.empty:
        return

    assigned_counts = df_pending[col].value_counts().reset_index()
    assigned_counts.columns = [title, "CANTIDAD"]
    total = assigned_counts["CANTIDAD"].sum()

    html = f'<div class="chart-container"><table class="assigned-table">'
    html += f'<tr><th>{title}</th><th style="text-align:right">CANTIDAD</th></tr>'
    for _, row in assigned_counts.iterrows():
        html += f'<tr><td>{row[title]}</td><td style="text-align:right">{row["CANTIDAD"]}</td></tr>'
    html += f'<tr><td><b>Total</b></td><td style="text-align:right"><b>{total}</b></td></tr>'
    html += '</table></div>'
    st.markdown(html, unsafe_allow_html=True)


def create_donut_chart(df, title="ESTADO"):
    """
    Gráfico de dona (donut) de distribución por estado,
    idéntico al estilo del Power BI.
    """
    status_counts = df["ESTADO"].value_counts().reset_index()
    status_counts.columns = ["ESTADO", "CANTIDAD"]

    colors = [COLORES_ESTADO.get(s, "#999") for s in status_counts["ESTADO"]]

    fig = go.Figure(data=[go.Pie(
        labels=status_counts["ESTADO"],
        values=status_counts["CANTIDAD"],
        hole=0.55,
        marker=dict(colors=colors),
        textinfo="label+value+percent",
        texttemplate="%{label}<br>%{value} (%{percent})",
        textposition="outside",
        textfont=dict(size=12, color="#333"),
        pull=[0.02] * len(status_counts),
    )])

    total = status_counts["CANTIDAD"].sum()
    fig.update_layout(
        showlegend=True,
        legend=dict(
            orientation="v",
            yanchor="middle",
            y=0.5,
            xanchor="left",
            x=1.05,
            font=dict(size=11),
        ),
        annotations=[dict(
            text=f"<b>{total}</b>",
            x=0.5, y=0.5,
            font_size=24,
            showarrow=False,
            font_color="#333",
        )],
        margin=dict(l=20, r=120, t=30, b=20),
        height=320,
        paper_bgcolor="rgba(0,0,0,0)",
        plot_bgcolor="rgba(0,0,0,0)",
        title=dict(text=title, font=dict(size=14, color="#333"), x=0.5),
    )

    return fig


def create_area_pie_chart(df, title="ÁREA"):
    """
    Gráfico de pie de distribución por área,
    idéntico al estilo del Power BI.
    """
    # Contar solo pendientes y por aprobación (como en el PDF)
    df_pending = df[df["ESTADO"].isin(["PENDIENTE", "POR APROBACIÓN"])]
    if df_pending.empty:
        df_pending = df

    area_counts = df_pending["ÁREA"].value_counts().reset_index()
    area_counts.columns = ["ÁREA", "CANTIDAD"]

    n_areas = len(area_counts)
    colors = COLORES_AREA[:n_areas]

    fig = go.Figure(data=[go.Pie(
        labels=area_counts["ÁREA"],
        values=area_counts["CANTIDAD"],
        marker=dict(colors=colors),
        textinfo="label+value+percent",
        texttemplate="%{label}<br>%{value} (%{percent})",
        textposition="outside",
        textfont=dict(size=10),
    )])

    fig.update_layout(
        showlegend=True,
        legend=dict(
            orientation="v",
            yanchor="middle",
            y=0.5,
            xanchor="left",
            x=1.05,
            font=dict(size=10),
        ),
        margin=dict(l=20, r=140, t=30, b=20),
        height=350,
        paper_bgcolor="rgba(0,0,0,0)",
        plot_bgcolor="rgba(0,0,0,0)",
        title=dict(text=title, font=dict(size=14, color="#333"), x=0.5),
    )

    return fig


def render_data_table(df, columns=None, title="Mantenimientos Pendientes",
                      filter_pending=True):
    """
    Tabla de datos detallados como en el Power BI.
    """
    if filter_pending:
        df_show = df[df["ESTADO"].isin(["PENDIENTE", "POR APROBACIÓN"])].copy()
    else:
        df_show = df.copy()

    if columns:
        available_cols = [c for c in columns if c in df_show.columns]
        df_show = df_show[available_cols]

    st.markdown(f"""
    <div class="table-container">
        <h4 style="text-align:center;color:#1a1a2e;margin-bottom:10px;">
            {title}
        </h4>
    </div>
    """, unsafe_allow_html=True)

    if df_show.empty:
        st.info("No hay mantenimientos pendientes para los filtros seleccionados.")
    else:
        # Colorear la columna ESTADO
        def color_estado(val):
            color = COLORES_ESTADO.get(str(val).strip().upper(), "#333")
            return f"color: {color}; font-weight: 600;"

        styled = df_show.style.applymap(
            color_estado, subset=["ESTADO"] if "ESTADO" in df_show.columns else []
        )
        st.dataframe(
            styled,
            use_container_width=True,
            height=min(400, 35 * len(df_show) + 38),
            hide_index=True,
        )


# =============================================================================
# VISTA DE PESTAÑA GENÉRICA (replica el layout del Power BI)
# =============================================================================

def render_tab_view(df, gft_filter, tab_name):
    """
    Renderiza una vista de pestaña con el layout exacto del Power BI:
    - Fila superior: KPIs + Donut Estado + Tabla Asignados
    - Fila inferior: Pie Área + Tabla detallada
    """
    # Filtrar por GFT
    if gft_filter:
        df_tab = df[df["GFT"] == gft_filter].copy()
    else:
        df_tab = df.copy()

    if df_tab.empty:
        st.warning(f"No hay datos disponibles para {tab_name}.")
        return

    # --- FILA SUPERIOR ---
    col_kpi, col_donut, col_assigned = st.columns([1.2, 2, 1.5])

    with col_kpi:
        total = len(df_tab)
        completado = len(df_tab[df_tab["ESTADO"] == "COMPLETADO"])
        pendiente = len(df_tab[df_tab["ESTADO"] == "PENDIENTE"])
        por_aprob = len(df_tab[df_tab["ESTADO"] == "POR APROBACIÓN"])

        pct_comp = round(completado / total * 100, 1) if total > 0 else 0
        pct_pend = round(pendiente / total * 100, 1) if total > 0 else 0
        pct_aprob = round(por_aprob / total * 100, 1) if total > 0 else 0

        render_kpi_card("Total Trabajos", total, "#1a1a2e")
        render_kpi_card("Completado", completado, COLORES_ESTADO["COMPLETADO"], pct_comp)
        render_kpi_card("Pendiente", pendiente, COLORES_ESTADO["PENDIENTE"], pct_pend)
        if por_aprob > 0:
            render_kpi_card("Por Aprobación", por_aprob,
                          COLORES_ESTADO["POR APROBACIÓN"], pct_aprob)

        # Tabla resumen estado
        render_status_table(df_tab)

    with col_donut:
        st.markdown('<div class="chart-container">', unsafe_allow_html=True)
        fig_donut = create_donut_chart(df_tab, title="ESTADO")
        st.plotly_chart(fig_donut, use_container_width=True, key=f"donut_{tab_name}")
        st.markdown('</div>', unsafe_allow_html=True)

    with col_assigned:
        # Determinar qué columna usar para asignados
        if "ASIGNADO A" in df_tab.columns and df_tab["ASIGNADO A"].notna().any():
            asig_col = "ASIGNADO A"
        elif "RESPONSABLE" in df_tab.columns and df_tab["RESPONSABLE"].notna().any():
            asig_col = "RESPONSABLE"
        else:
            asig_col = "ASIGNADO A"
        render_assigned_table(df_tab, col=asig_col, title=asig_col)

    # --- FILA MEDIA: Gráficos ---
    col_pie, col_space = st.columns([1, 1])

    with col_pie:
        st.markdown('<div class="chart-container">', unsafe_allow_html=True)
        fig_pie = create_area_pie_chart(df_tab, title="DISTRIBUCIÓN POR ÁREA")
        st.plotly_chart(fig_pie, use_container_width=True, key=f"pie_{tab_name}")
        st.markdown('</div>', unsafe_allow_html=True)

    with col_space:
        # Gráfico de barras por área y estado
        st.markdown('<div class="chart-container">', unsafe_allow_html=True)
        area_estado = df_tab.groupby(["ÁREA", "ESTADO"]).size().reset_index(name="CANTIDAD")
        fig_bar = px.bar(
            area_estado, x="ÁREA", y="CANTIDAD", color="ESTADO",
            color_discrete_map=COLORES_ESTADO,
            barmode="group",
            title="CANTIDAD POR ÁREA Y ESTADO",
        )
        fig_bar.update_layout(
            height=350,
            margin=dict(l=20, r=20, t=40, b=80),
            paper_bgcolor="rgba(0,0,0,0)",
            plot_bgcolor="rgba(0,0,0,0)",
            xaxis_tickangle=-45,
            legend=dict(orientation="h", y=1.1),
        )
        st.plotly_chart(fig_bar, use_container_width=True, key=f"bar_{tab_name}")
        st.markdown('</div>', unsafe_allow_html=True)

    # --- FILA INFERIOR: Tabla detallada ---
    # Definir columnas según pestaña
    if tab_name in ["PTAR (PT)", "PTAR (PTF)"]:
        table_cols = ["SEMANA", "AF", "ÁREA", "PEDIDO DE TRABAJO",
                     "DESCRIPCIÓN AF", "FRECUENCIA", "DIA PROGRAMADO", "ESTADO"]
    elif tab_name == "SB":
        table_cols = ["ÁREA", "PEDIDO DE TRABAJO", "ASIGNADO A",
                     "DESCRIPCIÓN AF", "FRECUENCIA", "ESTADO", "RESPONSABLE"]
    elif tab_name in ["SF", "LO"]:
        table_cols = ["SEMANA", "ÁREA", "AF", "PEDIDO DE TRABAJO",
                     "DESCRIPCIÓN AF", "FRECUENCIA", "ESTADO", "RESPONSABLE"]
    elif tab_name == "NCF":
        table_cols = ["SEMANA", "ÁREA", "GFT", "PEDIDO DE TRABAJO", "AF",
                     "DESCRIPCIÓN AF", "FRECUENCIA", "ESTADO"]
    else:
        table_cols = ["SEMANA", "ÁREA", "PEDIDO DE TRABAJO", "AF",
                     "DESCRIPCIÓN AF", "GFT", "FRECUENCIA", "ESTADO", "ASIGNADO A"]

    render_data_table(df_tab, columns=table_cols, title="Mantenimientos Pendientes")


# =============================================================================
# VISTA ÍNDICE (Página principal)
# =============================================================================

def render_index_view(df):
    """Página de título / resumen general."""

    st.markdown("""
    <div style="text-align:center; padding:40px 20px 20px;">
        <h1 class="main-title">INDICADORES DE MANTENIMIENTO PREVENTIVO</h1>
        <p class="sub-title">DIRECCIÓN DE MANTENIMIENTO - PERMODA</p>
        <hr style="border:2px solid #C8C0D8; width:80%; margin:20px auto;">
    </div>
    """, unsafe_allow_html=True)

    if df.empty:
        st.info("No hay datos disponibles. Verifique la conexión a SharePoint.")
        return

    # Resumen global
    total = len(df)
    completado = len(df[df["ESTADO"] == "COMPLETADO"])
    pendiente = len(df[df["ESTADO"] == "PENDIENTE"])
    por_aprob = len(df[df["ESTADO"] == "POR APROBACIÓN"])

    col1, col2, col3, col4 = st.columns(4)
    with col1:
        render_kpi_card("TOTAL TRABAJOS", total, "#1a1a2e")
    with col2:
        pct = round(completado / total * 100, 1) if total > 0 else 0
        render_kpi_card("COMPLETADO", completado, COLORES_ESTADO["COMPLETADO"], pct)
    with col3:
        pct = round(pendiente / total * 100, 1) if total > 0 else 0
        render_kpi_card("PENDIENTE", pendiente, COLORES_ESTADO["PENDIENTE"], pct)
    with col4:
        pct = round(por_aprob / total * 100, 1) if total > 0 else 0
        render_kpi_card("POR APROBACIÓN", por_aprob,
                       COLORES_ESTADO["POR APROBACIÓN"], pct)

    st.markdown("<br>", unsafe_allow_html=True)

    # Resumen por GFT
    col_chart, col_table = st.columns([2, 1])

    with col_chart:
        st.markdown('<div class="chart-container">', unsafe_allow_html=True)
        gft_summary = df.groupby(["GFT", "ESTADO"]).size().reset_index(name="CANTIDAD")
        fig = px.bar(
            gft_summary, x="GFT", y="CANTIDAD", color="ESTADO",
            color_discrete_map=COLORES_ESTADO,
            barmode="stack",
            title="RESUMEN POR GFT",
        )
        fig.update_layout(
            height=400,
            margin=dict(l=20, r=20, t=40, b=60),
            paper_bgcolor="rgba(0,0,0,0)",
            plot_bgcolor="rgba(0,0,0,0)",
            legend=dict(orientation="h", y=1.12),
        )
        st.plotly_chart(fig, use_container_width=True, key="index_bar")
        st.markdown('</div>', unsafe_allow_html=True)

    with col_table:
        st.markdown('<div class="chart-container">', unsafe_allow_html=True)
        fig_donut = create_donut_chart(df, title="ESTADO GLOBAL")
        st.plotly_chart(fig_donut, use_container_width=True, key="index_donut")
        st.markdown('</div>', unsafe_allow_html=True)

    # Tabla resumen por GFT
    st.markdown('<div class="chart-container">', unsafe_allow_html=True)
    gft_pivot = pd.pivot_table(
        df, values="PEDIDO DE TRABAJO", index="GFT",
        columns="ESTADO", aggfunc="count", fill_value=0
    ).reset_index()
    gft_pivot["TOTAL"] = gft_pivot.select_dtypes(include="number").sum(axis=1)

    if "COMPLETADO" in gft_pivot.columns and gft_pivot["TOTAL"].sum() > 0:
        gft_pivot["% CUMPLIMIENTO"] = (
            gft_pivot.get("COMPLETADO", 0) / gft_pivot["TOTAL"] * 100
        ).round(1)

    st.markdown("<h4 style='text-align:center;color:#1a1a2e;'>RESUMEN POR GFT</h4>",
                unsafe_allow_html=True)
    st.dataframe(gft_pivot, use_container_width=True, hide_index=True)
    st.markdown('</div>', unsafe_allow_html=True)


# =============================================================================
# SIDEBAR - FILTROS
# =============================================================================

def render_filters(df):
    """
    Filtros en la parte superior de la página con st.expander.
    Estilo Power BI: Año, Semana, Área, Estado, Responsable.
    """
    with st.expander("🔍 **FILTROS** — Clic para abrir/cerrar", expanded=False):
        col1, col2, col3, col4, col5, col6 = st.columns([1, 1, 1.5, 1, 1.5, 0.8])

        with col1:
            años_raw = df["AÑO"].dropna().unique().tolist()
            años = sorted([int(a) for a in años_raw
                          if pd.notna(a) and str(a) not in ("", "nan")])
            if not años:
                años = [2024, 2025, 2026]
            año_sel = st.selectbox("📅 AÑO", ["Todas"] + años, index=0)

        with col2:
            if año_sel != "Todas":
                df_año = df[df["AÑO"] == año_sel]
            else:
                df_año = df
            semanas = sorted([int(s) for s in df_año["SEMANA"].dropna().unique()
                             if pd.notna(s)])
            semana_sel = st.selectbox("📅 SEMANA", ["Todas"] + semanas, index=0)

        with col3:
            areas = sorted([str(a) for a in df["ÁREA"].dropna().unique() if str(a) != "nan"])
            area_sel = st.selectbox("🏭 ÁREA", ["Todas"] + areas, index=0)

        with col4:
            estados = sorted([str(e) for e in df["ESTADO"].dropna().unique() if str(e) != "nan"])
            estado_sel = st.selectbox("📋 ESTADO", ["Todas"] + estados, index=0)

        with col5:
            resp_col = "ASIGNADO A" if "ASIGNADO A" in df.columns else "RESPONSABLE"
            responsables = sorted([str(r) for r in df[resp_col].dropna().unique()
                                  if str(r) not in ("nan", "")])
            resp_sel = st.selectbox("👤 RESPONSABLE", ["Todas"] + responsables, index=0)

        with col6:
            st.markdown("<br>", unsafe_allow_html=True)
            if st.button("🔄 Actualizar", use_container_width=True):
                st.cache_data.clear()
                st.rerun()

    return semana_sel, año_sel, area_sel, estado_sel, resp_sel


def apply_filters(df, semana, año, area, estado, responsable):
    """Aplica los filtros seleccionados."""
    df_filtered = df.copy()

    if semana != "Todas":
        sem_val = pd.to_numeric(semana, errors="coerce")
        df_filtered = df_filtered[pd.to_numeric(df_filtered["SEMANA"], errors="coerce") == sem_val]
    if año != "Todas":
        año_val = pd.to_numeric(año, errors="coerce")
        df_filtered = df_filtered[pd.to_numeric(df_filtered["AÑO"], errors="coerce") == año_val]
    if area != "Todas":
        df_filtered = df_filtered[df_filtered["ÁREA"] == area]
    if estado != "Todas":
        df_filtered = df_filtered[df_filtered["ESTADO"] == estado]
    if responsable != "Todas":
        resp_col = "ASIGNADO A" if "ASIGNADO A" in df_filtered.columns else "RESPONSABLE"
        df_filtered = df_filtered[df_filtered[resp_col] == responsable]

    return df_filtered


# =============================================================================
# FUNCIÓN PRINCIPAL
# =============================================================================

def main():
    inject_css()

    # --- Cargar datos desde Excel de SharePoint ---
    df = load_data()

    if df is None or df.empty:
        st.error(
            "❌ No se encontraron datos. Verifica que el archivo Excel exista en:\n\n"
            + "\n".join([f"- `{p}`" for p in EXCEL_PATHS])
        )
        st.stop()


    # --- Filtros en la parte superior ---
    semana, año, area, estado, responsable = render_filters(df)

    # --- Aplicar filtros ---
    df_filtered = apply_filters(df, semana, año, area, estado, responsable)

    # --- Barra de filtros activos ---
    filtros_activos = []
    if año != "Todas":
        filtros_activos.append(f"Año: <b>{año}</b>")
    if semana != "Todas":
        filtros_activos.append(f"Semana: <b>{semana}</b>")
    if area != "Todas":
        filtros_activos.append(f"Área: <b>{area}</b>")
    if estado != "Todas":
        filtros_activos.append(f"Estado: <b>{estado}</b>")
    if responsable != "Todas":
        filtros_activos.append(f"Resp: <b>{responsable}</b>")

    filtros_text = " | ".join(filtros_activos) if filtros_activos else "Mostrando todos los datos"
    st.markdown(
        f"<div style='background:#E8E8F0;padding:8px 15px;border-radius:6px;"
        f"font-size:0.85rem;'>"
        f"📊 {filtros_text} "
        f"&nbsp;— <b>{len(df_filtered):,}</b> registros"
        f"</div>",
        unsafe_allow_html=True,
    )

    # --- Pestañas del Power BI ---
    tab_names = list(TABS_GFT.keys())
    tabs = st.tabs(tab_names)

    for i, (tab_name, gft_value) in enumerate(TABS_GFT.items()):
        with tabs[i]:
            if tab_name == "ÍNDICE":
                render_index_view(df_filtered)
            else:
                st.markdown(f"""
                <div style="padding:5px 0 15px;">
                    <h3 style="color:#1a1a2e;margin:0;">
                        {tab_name} - {TABS_NOMBRES.get(tab_name, '')}
                    </h3>
                </div>
                """, unsafe_allow_html=True)
                render_tab_view(df_filtered, gft_value, tab_name)


if __name__ == "__main__":
    main()
