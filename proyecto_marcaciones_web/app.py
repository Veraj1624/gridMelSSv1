"""MARCA-GRID — Sistema web optimizado de extracción, validación y análisis de marcaciones biométricas."""

from __future__ import annotations

import hashlib
from datetime import time
import pandas as pd
import streamlit as st

from src.exporter import generar_excel_bytes
from src.parser import parse_pdf_marcaciones
from src.processor import EVENTO_ETIQUETA, EVENTOS_ORDEN, mins_to_hhmm, procesar_marcaciones

# Paleta personalizada exacta del usuario
PALETTE = {
    "primary": "#005187",
    "secondary": "#4d82bc",
    "accent": "#84b6f4",
    "soft": "#c4dafa",
    "bg": "#fcffff",
    "text": "#0b2545",
}

st.set_page_config(
    page_title="MARCA-GRID | Control de Marcaciones",
    page_icon="🕒",
    layout="wide",
    initial_sidebar_state="expanded",
)


# ---------------------------------------------------------
# Funciones cacheadas (@st.cache_data) para máxima velocidad
# ---------------------------------------------------------
@st.cache_data(show_spinner=False, max_entries=5)
def cached_parse_pdf(pdf_bytes: bytes) -> dict:
    """Extrae registros del PDF una sola vez por archivo subido."""
    return parse_pdf_marcaciones(pdf_bytes)


@st.cache_data(show_spinner=False, max_entries=16)
def cached_procesar_marcaciones(
    pdf_hash: str,
    hora_entrada_min: int,
    hora_salida_min: int,
    regla_ingreso: str,
    regla_break_out: str,
    regla_break_in: str,
    regla_salida: str,
    corregir_mal_etiquetadas: bool,
    incluir_dias_sin_registros: bool,
    usar_fallidos_respaldo: bool,
    _df_raw: pd.DataFrame,
) -> dict:
    """Procesa reglas y horas suplementarias solo cuando cambian parámetros."""
    h_ent = time(hora_entrada_min // 60, hora_entrada_min % 60)
    h_sal = time(hora_salida_min // 60, hora_salida_min % 60)
    reglas = {
        "INGRESO": regla_ingreso,
        "BREAK-OUT": regla_break_out,
        "BREAK-IN": regla_break_in,
        "SALIDA": regla_salida,
    }
    return procesar_marcaciones(
        _df_raw,
        hora_entrada_oficial=h_ent,
        hora_salida_oficial=h_sal,
        reglas_duplicados=reglas,
        corregir_mal_etiquetadas=corregir_mal_etiquetadas,
        incluir_dias_sin_registros=incluir_dias_sin_registros,
        usar_fallidos_respaldo=usar_fallidos_respaldo,
    )


@st.cache_data(show_spinner=False, max_entries=8)
def cached_generar_excel(
    pdf_hash: str,
    hora_entrada_min: int,
    hora_salida_min: int,
    regla_ingreso: str,
    regla_break_out: str,
    regla_break_in: str,
    regla_salida: str,
    corregir_mal_etiquetadas: bool,
    incluir_dias_sin_registros: bool,
    usar_fallidos_respaldo: bool,
    _metadata: dict,
    _resultado: dict,
) -> bytes:
    """Construye el libro Excel (.xlsx) únicamente cuando se abre Exportar Excel y cambian datos."""
    h_ent = time(hora_entrada_min // 60, hora_entrada_min % 60)
    h_sal = time(hora_salida_min // 60, hora_salida_min % 60)
    reglas = {
        "INGRESO": regla_ingreso,
        "BREAK-OUT": regla_break_out,
        "BREAK-IN": regla_break_in,
        "SALIDA": regla_salida,
    }
    return generar_excel_bytes(
        metadata=_metadata,
        resultado=_resultado,
        hora_entrada_oficial=h_ent,
        hora_salida_oficial=h_sal,
        reglas_duplicados=reglas,
    )


# ---------------------------------------------------------
# CSS personalizado con la paleta de colores solicitada
# ---------------------------------------------------------
st.markdown(
    f"""
    <style>
        .stApp {{
            background-color: {PALETTE["bg"]};
            color: {PALETTE["text"]};
        }}
        section[data-testid="stSidebar"] {{
            background-color: {PALETTE["soft"]};
            border-right: 2px solid {PALETTE["accent"]};
        }}
        section[data-testid="stSidebar"] .stMarkdown,
        section[data-testid="stSidebar"] label {{
            color: {PALETTE["primary"]} !important;
        }}
        .hero-banner {{
            background: linear-gradient(135deg, {PALETTE["primary"]} 0%, {PALETTE["secondary"]} 100%);
            padding: 1.4rem 1.8rem;
            border-radius: 14px;
            color: #ffffff;
            margin-bottom: 1.2rem;
            box-shadow: 0 4px 14px rgba(0, 81, 135, 0.18);
            border-left: 6px solid {PALETTE["accent"]};
        }}
        .hero-banner h1 {{
            margin: 0;
            font-size: 1.75rem;
            font-weight: 800;
            letter-spacing: 0.5px;
            color: #ffffff;
        }}
        .hero-banner p {{
            margin: 0.35rem 0 0 0;
            font-size: 0.96rem;
            color: {PALETTE["soft"]};
        }}
        .kpi-card {{
            background: #ffffff;
            border: 1.5px solid {PALETTE["accent"]};
            border-top: 4px solid {PALETTE["primary"]};
            border-radius: 12px;
            padding: 0.9rem 1rem;
            margin-bottom: 0.75rem;
            box-shadow: 0 2px 6px rgba(0, 81, 135, 0.06);
        }}
        .kpi-label {{
            font-size: 0.80rem;
            font-weight: 600;
            color: {PALETTE["secondary"]};
            text-transform: uppercase;
            letter-spacing: 0.3px;
        }}
        .kpi-value {{
            font-size: 1.75rem;
            font-weight: 800;
            color: {PALETTE["primary"]};
            line-height: 1.25;
            margin-top: 0.15rem;
        }}
        .kpi-sub {{
            font-size: 0.78rem;
            color: #475569;
            margin-top: 0.15rem;
        }}
        .legend-bar {{
            background-color: {PALETTE["soft"]};
            border-left: 4px solid {PALETTE["primary"]};
            padding: 0.6rem 1rem;
            border-radius: 8px;
            font-size: 0.86rem;
            color: {PALETTE["text"]};
            margin-bottom: 0.9rem;
        }}
        .section-title {{
            color: {PALETTE["primary"]};
            font-weight: 800;
            border-bottom: 2px solid {PALETTE["accent"]};
            padding-bottom: 0.3rem;
            margin-top: 0.4rem;
            margin-bottom: 0.9rem;
        }}
        .sidebar-brand {{
            background: {PALETTE["primary"]};
            color: #ffffff;
            padding: 0.9rem 1rem;
            border-radius: 12px;
            text-align: center;
            margin-bottom: 0.8rem;
        }}
        .sidebar-brand h2 {{
            margin: 0;
            font-size: 1.15rem;
            color: #ffffff;
            font-weight: 800;
        }}
        .sidebar-brand span {{
            font-size: 0.75rem;
            color: {PALETTE["soft"]};
        }}
        .file-status {{
            background: #ffffff;
            border: 1.5px solid {PALETTE["secondary"]};
            border-radius: 10px;
            padding: 0.65rem 0.8rem;
            font-size: 0.82rem;
            color: {PALETTE["primary"]};
            margin-top: 1rem;
        }}
        .stButton > button, .stDownloadButton > button {{
            background-color: {PALETTE["primary"]} !important;
            color: #ffffff !important;
            border: 1px solid {PALETTE["secondary"]} !important;
            border-radius: 8px !important;
            font-weight: 600 !important;
        }}
        .stButton > button:hover, .stDownloadButton > button:hover {{
            background-color: {PALETTE["secondary"]} !important;
            border-color: {PALETTE["primary"]} !important;
        }}
    </style>
    """,
    unsafe_allow_html=True,
)

# ---------------------------------------------------------
# Estado de sesión
# ---------------------------------------------------------
DEFAULTS = {
    "pdf_hash": None,
    "pdf_name": None,
    "parsed": None,
    "regla_INGRESO": "primera",
    "regla_BREAK-OUT": "primera",
    "regla_BREAK-IN": "ultima",
    "regla_SALIDA": "ultima",
    "hora_entrada": time(8, 0),
    "hora_salida": time(16, 30),
    "corregir_mal_etiquetadas": True,
    "incluir_sin_registros": True,
    "usar_fallidos_respaldo": False,
}
for k, v in DEFAULTS.items():
    if k not in st.session_state:
        st.session_state[k] = v


def kpi_card(label: str, value: str | int, sub: str = "") -> None:
    sub_html = f'<div class="kpi-sub">{sub}</div>' if sub else ""
    st.markdown(
        f"""
        <div class="kpi-card">
            <div class="kpi-label">{label}</div>
            <div class="kpi-value">{value}</div>
            {sub_html}
        </div>
        """,
        unsafe_allow_html=True,
    )


def render_reglas_selector(key_prefix: str) -> None:
    st.markdown("#### Regla para elegir entre varias marcaciones válidas")
    st.caption(
        "Si un mismo evento tiene más de una marcación válida (OK) en el mismo día, solo se lleva una al Grid. "
        "Las demás no se borran: quedan registradas en Validación y Duplicados."
    )
    cols = st.columns(4)
    opts = ["primera", "ultima"]
    labels = {"primera": "Conservar la primera", "ultima": "Conservar la última"}
    for col, ev in zip(cols, EVENTOS_ORDEN):
        with col:
            val_actual = st.session_state[f"regla_{ev}"]
            elegida = st.radio(
                EVENTO_ETIQUETA[ev],
                options=opts,
                index=opts.index(val_actual),
                format_func=lambda x: labels[x],
                key=f"{key_prefix}_radio_{ev}",
            )
            st.session_state[f"regla_{ev}"] = elegida


def _params_tuple() -> tuple:
    h_ent = st.session_state["hora_entrada"]
    h_sal = st.session_state["hora_salida"]
    return (
        st.session_state["pdf_hash"],
        h_ent.hour * 60 + h_ent.minute,
        h_sal.hour * 60 + h_sal.minute,
        st.session_state["regla_INGRESO"],
        st.session_state["regla_BREAK-OUT"],
        st.session_state["regla_BREAK-IN"],
        st.session_state["regla_SALIDA"],
        st.session_state["corregir_mal_etiquetadas"],
        st.session_state["incluir_sin_registros"],
        st.session_state["usar_fallidos_respaldo"],
    )


def obtener_procesamiento() -> dict | None:
    if st.session_state["parsed"] is None:
        return None
    p = _params_tuple()
    return cached_procesar_marcaciones(*p, _df_raw=st.session_state["parsed"]["registros"])


def _style_grid_row(row: pd.Series) -> list[str]:
    est = row.get("Estado", "")
    obs = str(row.get("Observaciones", ""))
    if "Reclasificado:" in obs and est == "Completa":
        return [f"background-color: {PALETTE['soft']}; color: {PALETTE['text']};"] * len(row)
    if est == "Completa":
        return ["background-color: #dcfce7; color: #14532d;"] * len(row)
    if est == "Incompleta":
        return ["background-color: #fef3c7; color: #78350f;"] * len(row)
    return ["background-color: #f1f5f9; color: #475569;"] * len(row)


def _style_tiempo_row(row: pd.Series) -> list[str]:
    ec = row.get("Estado cálculo", "")
    if ec == "Definitivo":
        return ["background-color: #dcfce7; color: #14532d;"] * len(row)
    if ec == "No definitivo":
        return ["background-color: #fef3c7; color: #78350f;"] * len(row)
    return ["background-color: #f1f5f9; color: #475569;"] * len(row)


def _style_novedad_row(row: pd.Series) -> list[str]:
    sev = row.get("Severidad", "")
    if sev == "rojo":
        return ["background-color: #fee2e2; color: #7f1d1d;"] * len(row)
    if sev == "amarillo":
        return ["background-color: #fef3c7; color: #78350f;"] * len(row)
    if sev == "azul":
        return [f"background-color: {PALETTE['soft']}; color: {PALETTE['primary']};"] * len(row)
    return ["background-color: #f1f5f9; color: #475569;"] * len(row)


# ---------------------------------------------------------
# BARRA LATERAL (Menú de 7 módulos + Parámetros)
# ---------------------------------------------------------
with st.sidebar:
    st.markdown(
        """
        <div class="sidebar-brand">
            <h2>🕒 MARCA-GRID</h2>
            <span>Control de Asistencia • v1.1</span>
        </div>
        """,
        unsafe_allow_html=True,
    )

    MENU_OPCIONES = [
        "📊 Dashboard",
        "📄 Cargar PDF",
        "🗂️ Grid de jornadas",
        "✅ Validación",
        "⏱️ Tiempo adicional",
        "🔍 Consulta",
        "📥 Exportar Excel",
    ]
    modulo = st.radio("Navegación", MENU_OPCIONES, label_visibility="collapsed")

    st.markdown("---")
    st.markdown("**⚙️ Parámetros de jornada**")
    st.session_state["hora_entrada"] = st.time_input(
        "Hora de entrada oficial", value=st.session_state["hora_entrada"], step=300
    )
    st.session_state["hora_salida"] = st.time_input(
        "Hora de salida oficial", value=st.session_state["hora_salida"], step=300
    )
    st.session_state["corregir_mal_etiquetadas"] = st.checkbox(
        "Corregir marcas mal etiquetadas",
        value=st.session_state["corregir_mal_etiquetadas"],
        help="Detecta y corrige errores del reloj biométrico (ej. BREAK-OUT a las 07:29 → INGRESO; SALIDA en horario de almuerzo → BREAK-IN).",
    )
    st.session_state["incluir_sin_registros"] = st.checkbox(
        "Incluir días laborables sin marcas",
        value=st.session_state["incluir_sin_registros"],
        help="Muestra días de lunes a viernes sin marcaciones como 'Sin registros' (feriados o permisos).",
    )
    st.session_state["usar_fallidos_respaldo"] = st.checkbox(
        "Usar 'Fallido' como respaldo",
        value=st.session_state["usar_fallidos_respaldo"],
        help="Si está desactivado, las marcas 'Fallido' nunca ingresan al Grid y se reportan solo en Validación.",
    )

    if st.session_state["pdf_name"]:
        st.markdown(
            f"""
            <div class="file-status">
                <strong>Archivo en memoria:</strong><br/>{st.session_state["pdf_name"]}
            </div>
            """,
            unsafe_allow_html=True,
        )
    else:
        st.markdown(
            """
            <div class="file-status">
                <strong>Estado:</strong><br/>Sin archivo cargado
            </div>
            """,
            unsafe_allow_html=True,
        )

# ---------------------------------------------------------
# BANNER SUPERIOR
# ---------------------------------------------------------
meta_sub = "Sistema inteligente de extracción, validación y análisis de marcaciones laborales."
if st.session_state["parsed"]:
    m = st.session_state["parsed"]["metadata"]
    meta_sub = (
        f"Funcionario: {m.get('empleado', 'N/D')}  •  "
        f"Horario oficial: {st.session_state['hora_entrada'].strftime('%H:%M')} – "
        f"{st.session_state['hora_salida'].strftime('%H:%M')}"
    )

st.markdown(
    f"""
    <div class="hero-banner">
        <h1>🕒 MARCA-GRID</h1>
        <p>{meta_sub}</p>
    </div>
    """,
    unsafe_allow_html=True,
)


def aviso_sin_archivo() -> None:
    st.info(
        "📂 Aún no has cargado ningún archivo PDF. Ve al módulo **📄 Cargar PDF** en el menú lateral "
        "y sube el reporte de marcaciones biométricas para comenzar."
    )


# =========================================================
# MÓDULO 1: DASHBOARD
# =========================================================
if modulo == "📊 Dashboard":
    st.markdown('<h2 class="section-title">Panel general de marcaciones</h2>', unsafe_allow_html=True)
    proc = obtener_procesamiento()
    if proc is None:
        aviso_sin_archivo()
    else:
        k = proc["kpis"]
        meta = st.session_state["parsed"]["metadata"]

        c1, c2, c3, c4 = st.columns(4)
        with c1:
            kpi_card("Fechas en el Grid", k["fechas_en_grid"], f"{k['dias_con_registros']} con marcas • {k['dias_sin_registros']} sin marcas")
        with c2:
            kpi_card("Marcaciones del PDF", k["total_marcaciones_pdf"], f"{k['marcaciones_ok']} OK • {k['marcaciones_no_validas_total']} no válidas")
        with c3:
            kpi_card("Jornadas completas", k["jornadas_completas"], f"{k['jornadas_incompletas']} incompletas • {k['reclasificadas']} reclasificadas")
        with c4:
            kpi_card(
                "Suplementarias (Definitivas)",
                k["suplementarias_definitivo_hhmm"],
                f"{k['suplementarias_definitivo_dec']} h • Total incl. ref.: {k['suplementarias_total_hhmm']}",
            )

        c5, c6, c7, c8 = st.columns(4)
        with c5:
            kpi_card("Marcaciones en el Grid", k["marcaciones_en_grid"], "Eventos únicos depurados")
        with c6:
            kpi_card("Duplicados / No elegidas", k["duplicados_total"], f"{k['duplicados_exactos']} exactos • {k['validas_no_elegidas']} por regla")
        with c7:
            kpi_card("Días con atraso", k["dias_con_atraso"], f"Total acumulado: {mins_to_hhmm(k['total_atraso_min'])}")
        with c8:
            kpi_card("Novedades registradas", k["total_novedades"], f"{meta.get('total_paginas', 0)} páginas analizadas")

        st.markdown("#### Horas suplementarias por mes (horas decimales)")
        df_mes = proc["resumen_mensual"]
        if not df_mes.empty:
            chart_df = df_mes.set_index("anio_mes")[["total_horas_dec"]].rename(
                columns={"total_horas_dec": "Horas suplementarias"}
            )
            st.bar_chart(chart_df, color=PALETTE["secondary"], height=320)

        with st.expander("📋 Datos institucionales extraídos del PDF", expanded=False):
            st.json(meta)


# =========================================================
# MÓDULO 2: CARGAR PDF
# =========================================================
elif modulo == "📄 Cargar PDF":
    st.markdown('<h2 class="section-title">Carga de reporte PDF de marcaciones</h2>', unsafe_allow_html=True)
    uploaded = st.file_uploader(
        "Arrastra el archivo PDF de marcaciones aquí o haz clic en el botón para seleccionarlo",
        type=["pdf"],
        help="Compatible con reportes generales de marcaciones biométricas (INGRESO, BREAK-OUT, BREAK-IN, SALIDA).",
    )

    if uploaded is not None:
        raw_bytes = uploaded.getvalue()
        file_hash = hashlib.md5(raw_bytes).hexdigest()
        if file_hash != st.session_state["pdf_hash"]:
            with st.spinner("Extrayendo marcaciones página por página..."):
                parsed = cached_parse_pdf(raw_bytes)
            st.session_state["pdf_hash"] = file_hash
            st.session_state["pdf_name"] = uploaded.name
            st.session_state["parsed"] = parsed
            st.rerun()

    if st.session_state["parsed"] is not None:
        parsed = st.session_state["parsed"]
        meta = parsed["metadata"]
        df_raw = parsed["registros"]
        df_ign = parsed["ignoradas"]

        st.success(
            f"✅ Archivo **{st.session_state['pdf_name']}** en caché: "
            f"**{len(df_raw)}** marcaciones extraídas en **{meta['total_paginas']}** páginas "
            f"({len(df_ign)} líneas de encabezado/pie ignoradas)."
        )

        col_m1, col_m2, col_m3 = st.columns(3)
        with col_m1:
            kpi_card("Funcionario", meta.get("codigo_empleado", "—"), meta.get("nombre_empleado", "No identificado"))
        with col_m2:
            kpi_card("Páginas leídas", meta.get("total_paginas", 0), f"Fecha reporte: {meta.get('fecha_reporte', '—')}")
        with col_m3:
            kpi_card("Marcaciones extraídas", len(df_raw), f"Líneas ignoradas: {len(df_ign)}")

        tab1, tab2 = st.tabs(["📋 Registros extraídos del PDF", "🧹 Líneas ignoradas (encabezados y pies)"])
        with tab1:
            df_show = df_raw[[
                "id_registro", "empleado", "pagina", "linea", "fecha", "hora_str",
                "equipo", "tipo_original", "evento", "resultado", "resultado_cat", "texto_original",
            ]].rename(columns={"hora_str": "hora"})
            st.dataframe(df_show, use_container_width=True, hide_index=True, height=440)
        with tab2:
            st.dataframe(df_ign, use_container_width=True, hide_index=True, height=380)
    else:
        st.markdown(
            """
            <div class="legend-bar">
                <strong>¿Qué hace este módulo?</strong> Lee automáticamente cada página del PDF, identifica
                el funcionario, descarta encabezados/números de página y estructura todas las marcaciones
                originales para su validación y cálculo de horas suplementarias.
            </div>
            """,
            unsafe_allow_html=True,
        )


# =========================================================
# MÓDULO 3: GRID DE JORNADAS
# =========================================================
elif modulo == "🗂️ Grid de jornadas":
    st.markdown('<h2 class="section-title">Grid de jornadas</h2>', unsafe_allow_html=True)
    st.caption("Una fila por fecha con los cuatro eventos de la jornada laboral.")

    proc = obtener_procesamiento()
    if proc is None:
        aviso_sin_archivo()
    else:
        render_reglas_selector("grid")
        k = proc["kpis"]

        c1, c2, c3, c4, c5 = st.columns(5)
        with c1:
            kpi_card("Fechas en el Grid", k["fechas_en_grid"])
        with c2:
            kpi_card("Marcaciones en Grid", k["marcaciones_en_grid"])
        with c3:
            kpi_card("Jornadas completas", k["jornadas_completas"])
        with c4:
            kpi_card("Jornadas incompletas", k["jornadas_incompletas"])
        with c5:
            kpi_card("Sin registros", k["dias_sin_registros"])

        st.markdown(
            """
            <div class="legend-bar">
                <strong>Leyenda de colores:</strong> &nbsp;
                🟢 <strong>Verde:</strong> Jornada completa &nbsp;|&nbsp;
                🔵 <strong>Celeste:</strong> Completa con reclasificación automática &nbsp;|&nbsp;
                🟡 <strong>Amarillo:</strong> Jornada incompleta &nbsp;|&nbsp;
                ⚪ <strong>Gris:</strong> Día laborable sin registros
            </div>
            """,
            unsafe_allow_html=True,
        )

        df_grid = proc["grid"]
        estados_disp = sorted(df_grid["estado_jornada"].unique().tolist())
        sel_estados = st.multiselect("Filtrar por estado de la jornada (vacío = todos)", estados_disp)
        if sel_estados:
            df_grid = df_grid[df_grid["estado_jornada"].isin(sel_estados)]

        df_view = pd.DataFrame({
            "Fecha": df_grid["fecha"].map(lambda d: d.strftime("%d/%m/%Y")),
            "Día": df_grid["dia"],
            "Ingreso": df_grid["ingreso_str"],
            "Salida almuerzo": df_grid["salida_almuerzo_str"],
            "Entrada almuerzo": df_grid["entrada_almuerzo_str"],
            "Salida jornada": df_grid["salida_jornada_str"],
            "Almuerzo": df_grid["tiempo_almuerzo_str"],
            "Atraso": df_grid["atraso_str"],
            "Suplementarias": df_grid["suplementario_str"],
            "Marcaciones PDF": df_grid["marcaciones_pdf"],
            "Estado": df_grid["estado_jornada"],
            "Observaciones": df_grid["observaciones"],
        })

        styled_grid = df_view.style.apply(_style_grid_row, axis=1)
        st.dataframe(styled_grid, use_container_width=True, hide_index=True, height=480)

        st.markdown("---")
        st.markdown("#### Detalle por fecha individual")
        fechas_opciones = proc["grid"]["fecha"].tolist()
        fecha_to_dia = dict(zip(proc["grid"]["fecha"], proc["grid"]["dia"]))
        fecha_sel = st.selectbox(
            "Fecha a consultar (puedes escribir para buscar)",
            options=fechas_opciones,
            format_func=lambda d: f"{d.strftime('%d/%m/%Y')} — {fecha_to_dia.get(d, '')}",
        )
        row_sel = proc["grid"][proc["grid"]["fecha"] == fecha_sel].iloc[0]
        st.markdown(f"**{fecha_sel.strftime('%d/%m/%Y')} • {row_sel['dia']} — {row_sel['estado_jornada']}**")

        d1, d2, d3, d4 = st.columns(4)
        with d1:
            kpi_card("Ingreso", row_sel["ingreso_str"] or "—")
        with d2:
            kpi_card("Salida almuerzo", row_sel["salida_almuerzo_str"] or "—")
        with d3:
            kpi_card("Entrada almuerzo", row_sel["entrada_almuerzo_str"] or "—")
        with d4:
            kpi_card("Salida jornada", row_sel["salida_jornada_str"] or "—")

        if row_sel["observaciones"]:
            st.warning(f"📌 Observaciones del día: {row_sel['observaciones']}")
        else:
            st.success("✅ Sin novedades: jornada completa y limpia.")

        reg_dia = proc["registros_clasificados"][proc["registros_clasificados"]["fecha"] == fecha_sel]
        if not reg_dia.empty:
            st.caption("Registros originales de esa fecha (incluidos los descartados o reclasificados):")
            st.dataframe(
                reg_dia[[
                    "id_registro", "fecha", "hora_str", "equipo", "tipo_original",
                    "tipo_aplicado", "resultado_cat", "estado", "situacion", "pagina", "linea",
                ]].rename(columns={"hora_str": "hora"}),
                use_container_width=True,
                hide_index=True,
            )


# =========================================================
# MÓDULO 4: VALIDACIÓN
# =========================================================
elif modulo == "✅ Validación":
    st.markdown('<h2 class="section-title">Validación y auditoría de registros</h2>', unsafe_allow_html=True)
    proc = obtener_procesamiento()
    if proc is None:
        aviso_sin_archivo()
    else:
        tab_nov, tab_jor, tab_reg = st.tabs(["⚠️ Novedades", "📅 Resumen de jornadas", "📑 Registros clasificados"])

        with tab_nov:
            df_nov = proc["novedades"]
            if df_nov.empty:
                st.success("No se detectaron novedades en el archivo.")
            else:
                tipos_nov = sorted(df_nov["tipo"].unique().tolist())
                sel_tipos = st.multiselect("Filtrar por tipo de novedad (vacío = todas)", tipos_nov)
                if sel_tipos:
                    df_nov = df_nov[df_nov["tipo"].isin(sel_tipos)]
                df_nov_v = pd.DataFrame({
                    "Fecha": df_nov["fecha"].map(lambda d: d.strftime("%d/%m/%Y")),
                    "Día": df_nov["dia"],
                    "Tipo": df_nov["tipo"],
                    "Severidad": df_nov["severidad"],
                    "Detalle": df_nov["detalle"],
                    "ID Registro": df_nov["id_registro"],
                })
                st.dataframe(
                    df_nov_v.style.apply(_style_novedad_row, axis=1),
                    use_container_width=True,
                    hide_index=True,
                    height=460,
                )

        with tab_jor:
            render_reglas_selector("val")
            k = proc["kpis"]
            aux_ok = (
                k["total_marcaciones_pdf"]
                - k["marcaciones_en_grid"]
                - k["validas_no_elegidas"]
                - k["duplicados_exactos"]
                - k["marcaciones_no_validas_total"]
            )
            st.success(
                f"Conciliación exacta: **{k['total_marcaciones_pdf']}** marcaciones = "
                f"**{k['marcaciones_en_grid']}** en el Grid + **{k['validas_no_elegidas']}** válidas no elegidas + "
                f"**{k['duplicados_exactos']}** duplicados exactos + **{k['marcaciones_no_validas_total']}** no válidas "
                f"({k['marcaciones_fallidas']} Fallido + {k['marcaciones_no_puso_ded']} No puso Ded) + "
                f"**{aux_ok}** evento(s) auxiliar(es)."
            )

            r1c1, r1c2, r1c3, r1c4 = st.columns(4)
            with r1c1:
                kpi_card("Días con registros", k["dias_con_registros"])
            with r1c2:
                kpi_card("Marcaciones OK", k["marcaciones_ok"])
            with r1c3:
                kpi_card("Marcaciones Fallido", k["marcaciones_fallidas"])
            with r1c4:
                kpi_card("No puso Ded", k["marcaciones_no_puso_ded"])

            r2c1, r2c2, r2c3, r2c4 = st.columns(4)
            with r2c1:
                kpi_card("Duplicados exactos", k["duplicados_exactos"])
            with r2c2:
                kpi_card("Días >1 marca válida", k["dias_mas_de_una_valida"])
            with r2c3:
                kpi_card("Reclasificadas", k["reclasificadas"])
            with r2c4:
                kpi_card("Horario inconsistente", k["dias_horario_inconsistente"])

        with tab_reg:
            df_rc = proc["registros_clasificados"]
            sits = sorted(df_rc["situacion"].unique().tolist())
            sel_sits = st.multiselect("Filtrar por situación (vacío = todas)", sits)
            if sel_sits:
                df_rc = df_rc[df_rc["situacion"].isin(sel_sits)]
            st.dataframe(
                df_rc[[
                    "id_registro", "fecha", "hora_str", "equipo", "tipo_original",
                    "tipo_aplicado", "resultado_cat", "estado", "situacion", "id_original", "pagina", "linea",
                ]].rename(columns={"hora_str": "hora"}),
                use_container_width=True,
                hide_index=True,
                height=460,
            )


# =========================================================
# MÓDULO 5: TIEMPO ADICIONAL / HORAS SUPLEMENTARIAS
# =========================================================
elif modulo == "⏱️ Tiempo adicional":
    st.markdown('<h2 class="section-title">Cálculo de horas suplementarias</h2>', unsafe_allow_html=True)
    h_sal_txt = st.session_state["hora_salida"].strftime("%H:%M")
    st.caption(
        f"Tiempo posterior = MAX(0, Salida jornada − {h_sal_txt}). Las jornadas completas se contabilizan como "
        "Definitivas; las incompletas con salida válida aparecen como Referenciales para revisión."
    )

    proc = obtener_procesamiento()
    if proc is None:
        aviso_sin_archivo()
    else:
        k = proc["kpis"]
        c1, c2, c3, c4 = st.columns(4)
        with c1:
            kpi_card("Suplementarias Definitivas", k["suplementarias_definitivo_hhmm"], f"{k['suplementarias_definitivo_dec']} horas")
        with c2:
            kpi_card("Total (Def. + Ref.)", k["suplementarias_total_hhmm"], f"{k['suplementarias_total_dec']} horas")
        with c3:
            kpi_card("Días con suplementarias", k["dias_con_suplementarias"], f"Salida posterior a {h_sal_txt}")
        with c4:
            kpi_card("Atrasos acumulados", mins_to_hhmm(k["total_atraso_min"]), f"{k['dias_con_atraso']} días > {st.session_state['hora_entrada'].strftime('%H:%M')}")

        df_t = proc["tiempo_adicional"]
        sel_ec = st.multiselect(
            "Filtrar por estado del cálculo (vacío = todos)",
            sorted(df_t["estado_calculo"].unique().tolist()),
        )
        if sel_ec:
            df_t = df_t[df_t["estado_calculo"].isin(sel_ec)]

        df_t_view = pd.DataFrame({
            "Fecha": df_t["fecha"].map(lambda d: d.strftime("%d/%m/%Y")),
            "Día": df_t["dia"],
            "Ingreso": df_t["ingreso"],
            "Salida jornada": df_t["salida_jornada"],
            "Estado cálculo": df_t["estado_calculo"],
            "Tiempo definitivo": df_t["tiempo_posterior"],
            "Tiempo referencial": df_t["tiempo_referencial"],
            "Horas dec.": df_t["suplementario_dec"],
            "Acum. definitivo": df_t["acumulado_definitivo"],
            "Motivo": df_t["motivo"],
        })
        st.dataframe(
            df_t_view.style.apply(_style_tiempo_row, axis=1),
            use_container_width=True,
            hide_index=True,
            height=430,
        )

        st.markdown("#### Resumen mensual")
        df_m = proc["resumen_mensual"]
        st.dataframe(
            df_m[[
                "anio_mes", "dias_con_registros", "dias_con_suplementarias",
                "definitivo_hhmm", "referencial_hhmm", "total_hhmm", "total_horas_dec",
            ]].rename(columns={
                "anio_mes": "Mes",
                "dias_con_registros": "Días con reg.",
                "dias_con_suplementarias": "Días c/ supl.",
                "definitivo_hhmm": "Definitivo (hh:mm)",
                "referencial_hhmm": "Referencial (hh:mm)",
                "total_hhmm": "Total (hh:mm)",
                "total_horas_dec": "Total (Horas)",
            }),
            use_container_width=True,
            hide_index=True,
        )


# =========================================================
# MÓDULO 6: CONSULTA
# =========================================================
elif modulo == "🔍 Consulta":
    st.markdown('<h2 class="section-title">Consulta avanzada</h2>', unsafe_allow_html=True)
    st.caption("Búsqueda por rango de fechas en jornadas depuradas y registros originales.")

    proc = obtener_procesamiento()
    if proc is None:
        aviso_sin_archivo()
    else:
        fechas_all = proc["grid"]["fecha"]
        f_min, f_max = fechas_all.min(), fechas_all.max()

        rango = st.date_input(
            "Rango de fechas a consultar (para una sola fecha, selecciona inicio y fin iguales)",
            value=(f_min, f_max),
            min_value=f_min,
            max_value=f_max,
            format="DD/MM/YYYY",
        )
        if isinstance(rango, tuple) and len(rango) == 2:
            f_ini, f_fin = rango
        elif isinstance(rango, tuple) and len(rango) == 1:
            f_ini = f_fin = rango[0]
        else:
            f_ini = f_fin = rango

        tab_cj, tab_cr = st.tabs(["🗂️ Jornadas", "📋 Registros originales"])
        with tab_cj:
            solo_obs = st.checkbox("Mostrar solo jornadas con observaciones")
            df_q = proc["grid"][(proc["grid"]["fecha"] >= f_ini) & (proc["grid"]["fecha"] <= f_fin)]
            if solo_obs:
                df_q = df_q[df_q["observaciones"] != ""]
            st.caption(f"Mostrando **{len(df_q)}** jornadas entre {f_ini.strftime('%d/%m/%Y')} y {f_fin.strftime('%d/%m/%Y')}.")
            df_qv = pd.DataFrame({
                "Fecha": df_q["fecha"].map(lambda d: d.strftime("%d/%m/%Y")),
                "Día": df_q["dia"],
                "Ingreso": df_q["ingreso_str"],
                "Salida almuerzo": df_q["salida_almuerzo_str"],
                "Entrada almuerzo": df_q["entrada_almuerzo_str"],
                "Salida jornada": df_q["salida_jornada_str"],
                "Suplementarias": df_q["suplementario_str"],
                "Estado": df_q["estado_jornada"],
                "Observaciones": df_q["observaciones"],
            })
            st.dataframe(df_qv.style.apply(_style_grid_row, axis=1), use_container_width=True, hide_index=True, height=420)

        with tab_cr:
            df_rc = proc["registros_clasificados"]
            df_rq = df_rc[(df_rc["fecha"] >= f_ini) & (df_rc["fecha"] <= f_fin)]
            fc1, fc2 = st.columns(2)
            with fc1:
                sel_tipo = st.multiselect("Tipo de registro (vacío = todos)", sorted(df_rq["tipo_original"].unique().tolist()))
            with fc2:
                sel_res = st.multiselect("Resultado (vacío = todos)", sorted(df_rq["resultado_cat"].unique().tolist()))

            rev = st.radio(
                "Revisión rápida",
                ["Todas las marcaciones", "Solo duplicadas / no elegidas", "Solo fallidas", "Solo reclasificadas"],
                horizontal=True,
            )
            if sel_tipo:
                df_rq = df_rq[df_rq["tipo_original"].isin(sel_tipo)]
            if sel_res:
                df_rq = df_rq[df_rq["resultado_cat"].isin(sel_res)]
            if rev == "Solo duplicadas / no elegidas":
                df_rq = df_rq[df_rq["situacion"].isin(["Duplicado exacto", "Válida no elegida"])]
            elif rev == "Solo fallidas":
                df_rq = df_rq[~df_rq["es_ok"]]
            elif rev == "Solo reclasificadas":
                df_rq = df_rq[df_rq["reclasificado"]]

            st.caption(f"Mostrando **{len(df_rq)}** de {len(df_rc)} marcaciones totales.")
            st.dataframe(
                df_rq[[
                    "id_registro", "fecha", "hora_str", "equipo", "tipo_original",
                    "tipo_aplicado", "resultado_cat", "estado", "situacion", "pagina", "linea",
                ]].rename(columns={"hora_str": "hora"}),
                use_container_width=True,
                hide_index=True,
                height=420,
            )


# =========================================================
# MÓDULO 7: EXPORTAR EXCEL
# =========================================================
elif modulo == "📥 Exportar Excel":
    st.markdown('<h2 class="section-title">Exportar reporte en Excel (.xlsx)</h2>', unsafe_allow_html=True)
    proc = obtener_procesamiento()
    if proc is None:
        aviso_sin_archivo()
    else:
        render_reglas_selector("exp")
        k = proc["kpis"]

        st.markdown("#### Contenido del libro Excel (6 hojas estilizadas)")
        e1, e2, e3 = st.columns(3)
        with e1:
            kpi_card("1. GRID GENERAL", k["fechas_en_grid"], "Fechas con fórmulas dinámicas")
            kpi_card("4. MARCACIONES FALLIDAS", k["marcaciones_no_validas_total"], "Fallido y No puso Ded")
        with e2:
            kpi_card("2. MARCACIONES ORIGINALES", k["total_marcaciones_pdf"], "Trazabilidad completa del PDF")
            kpi_card("5. HORAS SUPLEMENTARIAS", k["dias_con_registros"], "Detalle + resumen mensual + gráfico")
        with e3:
            kpi_card("3. DUPLICADOS", k["duplicados_total"], "Exactos y no elegidos por regla")
            kpi_card("6. OBSERVACIONES", k["total_novedades"], "Novedades y reclasificaciones")

        p = _params_tuple()
        excel_bytes = cached_generar_excel(
            *p,
            _metadata=st.session_state["parsed"]["metadata"],
            _resultado=proc,
        )
        base_name = (st.session_state["pdf_name"] or "reporte").rsplit(".", 1)[0]
        out_name = f"MARCA_GRID_{base_name}.xlsx"

        st.download_button(
            label="📥 Descargar archivo Excel (.xlsx)",
            data=excel_bytes,
            file_name=out_name,
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        )
