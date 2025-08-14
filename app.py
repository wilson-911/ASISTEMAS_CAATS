\
import streamlit as st
import pandas as pd
import numpy as np
import plotly.express as px
from io import BytesIO
from datetime import datetime, time, timedelta

# ------------------------------------------------------------
# Configuración de la página
# ------------------------------------------------------------
st.set_page_config(
    page_title="Auditoría de Sistemas",
    page_icon="🛡️",
    layout="wide"
)

st.title("🛡️ Aplicación de Auditoría de Sistemas")
st.caption("Sube un Excel o CSV, selecciona las hojas/columnas y ejecuta pruebas: "
           "facturas duplicadas, montos fuera de umbral, registros fuera de horario, "
           "cambios sin ticket, y backups fallidos.")

# ------------------------------------------------------------
# Utilidades
# ------------------------------------------------------------
def _is_excel(filename: str) -> bool:
    return filename.lower().endswith((".xlsx", ".xls"))

def _is_csv(filename: str) -> bool:
    return filename.lower().endswith(".csv")

@st.cache_data(show_spinner=False)
def cargar_archivo(uploaded_file):
    try:
        if _is_excel(uploaded_file.name):
            xls = pd.ExcelFile(uploaded_file)
            hojas = {}
            for sheet in xls.sheet_names:
                try:
                    hojas[sheet] = xls.parse(sheet)
                except Exception as e:
                    st.warning(f"No se pudo leer la hoja '{sheet}': {e}")
            return hojas
        elif _is_csv(uploaded_file.name):
            return {"CSV": pd.read_csv(uploaded_file)}
        else:
            st.error("Formato no soportado. Usa .xlsx, .xls o .csv")
            return {}
    except Exception as e:
        st.error(f"Error al cargar el archivo: {e}")
        return {}

def to_datetime_safe(series):
    return pd.to_datetime(series, errors="coerce")

def to_numeric_safe(series):
    return pd.to_numeric(series, errors="coerce")

def download_excel_button(sheets_dict: dict, filename: str, label: str):
    output = BytesIO()
    with pd.ExcelWriter(output, engine="xlsxwriter") as writer:
        for sheet_name, df in sheets_dict.items():
            # Limitar nombre hoja a 31 caracteres (restricción de Excel)
            safe_name = sheet_name[:31] if sheet_name else "Hoja"
            df.to_excel(writer, index=False, sheet_name=safe_name if safe_name else "Resultados")
    st.download_button(label=label, data=output.getvalue(),
                       file_name=filename,
                       mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")

def empty_or_na(s):
    if s is None:
        return True
    if isinstance(s, float) and np.isnan(s):
        return True
    if isinstance(s, str) and s.strip() == "":
        return True
    return False

# ------------------------------------------------------------
# Funciones de auditoría
# ------------------------------------------------------------
def prueba_facturas_duplicadas(df, col_factura, cols_opcionales=None):
    subset = [col_factura] + (cols_opcionales or [])
    dup = df[df.duplicated(subset=subset, keep=False)].copy()
    dup["__duplicado_conjunto__"] = dup[subset].astype(str).agg("|".join, axis=1)
    return dup.sort_values(subset)

def prueba_montos_fuera_umbral(df, col_monto, umbral):
    monto = to_numeric_safe(df[col_monto])
    out = df[monto > umbral].copy()
    out["__monto__"] = monto.loc[out.index]
    return out.sort_values("__monto__", ascending=False)

def prueba_registros_fuera_horario(df, col_fecha, hora_ini:int, hora_fin:int, solo_habiles: bool):
    fechas = to_datetime_safe(df[col_fecha])
    fuera = df.copy()
    fuera["__fecha__"] = fechas
    fuera["__hora__"] = fechas.dt.hour
    mask = (fuera["__hora__"] < hora_ini) | (fuera["__hora__"] > hora_fin)
    if solo_habiles:
        mask = mask | (fuera["__fecha__"].dt.dayofweek >= 5)  # 5=Sábado, 6=Domingo
    res = fuera[mask].copy()
    return res.sort_values("__fecha__")

def prueba_cambios_sin_ticket(df, col_fecha, col_responsable, col_descripcion, col_ticket, regex_ticket):
    # Ticket vacío o nulo
    base = df.copy()
    base["__fecha__"] = to_datetime_safe(base[col_fecha]) if col_fecha else pd.NaT
    base["__tiene_ticket__"] = base[col_ticket].astype(str).str.contains(regex_ticket, na=False, regex=True) if col_ticket else False
    sin_ticket = base[(~base["__tiene_ticket__"]) | base[col_ticket].isna() | (base[col_ticket].astype(str).str.strip() == "")].copy()
    cols = [c for c in [col_fecha, col_responsable, col_descripcion, col_ticket] if c]
    return sin_ticket[cols + ["__tiene_ticket__"]].sort_values(col_fecha if col_fecha else cols[0])

def prueba_backups_fallidos(df, col_fecha, col_estado, col_ultima, col_mensaje, estados_exito, max_dias_sin_backup:int):
    base = df.copy()
    if col_fecha:
        base["__fecha__"] = to_datetime_safe(base[col_fecha])
    if col_ultima:
        base["__ultima__"] = to_datetime_safe(base[col_ultima])
    base["__estado_ok__"] = base[col_estado].astype(str).str.lower().isin([e.lower() for e in estados_exito]) if col_estado else False

    # Fallos explícitos
    fallidos = base[~base["__estado_ok__"]].copy()

    # Desactualizados: última ejecución muy antigua
    if col_ultima:
        limite = pd.Timestamp.now() - pd.Timedelta(days=max_dias_sin_backup)
        desactualizados = base[(base["__ultima__"].notna()) & (base["__ultima__"] < limite)].copy()
    else:
        desactualizados = pd.DataFrame(columns=base.columns)

    # Unir y limpiar
    res = pd.concat([fallidos, desactualizados], axis=0).drop_duplicates()
    cols = [c for c in [col_fecha, col_estado, col_ultima, col_mensaje] if c]
    extra = [c for c in ["__estado_ok__"] if c in res.columns]
    if "__fecha__" in res.columns:
        res = res.sort_values("__fecha__")
    return res[cols + extra] if cols else res

# ------------------------------------------------------------
# Sidebar - carga y configuración general
# ------------------------------------------------------------
with st.sidebar:
    st.header("⚙️ Configuración")
    uploaded = st.file_uploader("📂 Cargar archivo (.xlsx/.xls/.csv)", type=["xlsx", "xls", "csv"])
    st.markdown("---")
    st.subheader("Parámetros generales")
    hora_ini = st.number_input("Hora inicio (0-23)", min_value=0, max_value=23, value=8)
    hora_fin = st.number_input("Hora fin (0-23)", min_value=0, max_value=23, value=18)
    solo_habiles = st.checkbox("Marcar registros de fin de semana", value=True)
    umbral_monto = st.number_input("Umbral de monto", min_value=0.0, value=1000.0, step=100.0, help="Transacciones mayores a este valor se marcarán.")
    st.markdown("---")
    st.caption("Consejo: Asigna las hojas adecuadas para cada prueba en la sección principal.")

if not uploaded:
    st.info("Carga un archivo para comenzar.")
    st.stop()

hojas = cargar_archivo(uploaded)
if not hojas:
    st.stop()

st.success(f"Archivo cargado. Hojas disponibles: {', '.join(list(hojas.keys())[:10])}{'...' if len(hojas)>10 else ''}")

# ------------------------------------------------------------
# Tabs de pruebas
# ------------------------------------------------------------
tab_dup, tab_umbral, tab_fuera_horario, tab_cambios, tab_backups = st.tabs([
    "🧾 Facturas Duplicadas",
    "💸 Montos Fuera de Umbral",
    "⏰ Registros Fuera de Horario",
    "🧩 Cambios sin Ticket",
    "💾 Backups Fallidos"
])

# ---------- Facturas Duplicadas ----------
with tab_dup:
    st.subheader("🧾 Detección de facturas duplicadas")
    hoja_dup = st.selectbox("Hoja/tabla para analizar", list(hojas.keys()), key="hoja_dup")
    df_dup = hojas[hoja_dup].copy()
    st.dataframe(df_dup.head(), use_container_width=True)

    col_fact = st.selectbox("Columna identificador de factura", options=df_dup.columns, key="col_fact")
    cols_extra = st.multiselect("Columnas adicionales para considerar (opcional, ej. monto, fecha)", options=[c for c in df_dup.columns if c != col_fact], key="cols_extra")

    if st.button("Ejecutar - Facturas Duplicadas"):
        res_dup = prueba_facturas_duplicadas(df_dup, col_factura=col_fact, cols_opcionales=cols_extra)
        st.metric("Registros duplicados encontrados", len(res_dup))
        st.dataframe(res_dup, use_container_width=True)
        if not res_dup.empty:
            fig = px.histogram(res_dup, x=col_fact, title="Frecuencia de facturas duplicadas")
            st.plotly_chart(fig, use_container_width=True)
            st.download_button("Descargar CSV (duplicadas)",
                               data=res_dup.to_csv(index=False).encode("utf-8"),
                               file_name="facturas_duplicadas.csv",
                               mime="text/csv")

# ---------- Montos Fuera de Umbral ----------
with tab_umbral:
    st.subheader("💸 Transacciones con monto superior al umbral")
    hoja_umbral = st.selectbox("Hoja/tabla para analizar", list(hojas.keys()), key="hoja_umbral")
    df_umbral = hojas[hoja_umbral].copy()
    st.dataframe(df_umbral.head(), use_container_width=True)

    col_monto = st.selectbox("Columna de monto", options=df_umbral.columns, key="col_monto")
    if st.button("Ejecutar - Monto Fuera de Umbral"):
        res_umbral = prueba_montos_fuera_umbral(df_umbral, col_monto=col_monto, umbral=umbral_monto)
        st.metric("Registros sobre el umbral", len(res_umbral))
        st.dataframe(res_umbral, use_container_width=True)
        if not res_umbral.empty:
            fig = px.histogram(res_umbral, x=col_monto, title="Distribución de montos sobre umbral")
            st.plotly_chart(fig, use_container_width=True)
            st.download_button("Descargar CSV (monto fuera de umbral)",
                               data=res_umbral.to_csv(index=False).encode("utf-8"),
                               file_name="montos_fuera_de_umbral.csv",
                               mime="text/csv")

# ---------- Registros Fuera de Horario ----------
with tab_fuera_horario:
    st.subheader("⏰ Registros fuera del horario laboral")
    hoja_time = st.selectbox("Hoja/tabla para analizar", list(hojas.keys()), key="hoja_time")
    df_time = hojas[hoja_time].copy()
    st.dataframe(df_time.head(), use_container_width=True)

    col_fecha = st.selectbox("Columna de fecha/hora", options=df_time.columns, key="col_fecha")

    if st.button("Ejecutar - Registros fuera de horario"):
        res_time = prueba_registros_fuera_horario(df_time, col_fecha=col_fecha,
                                                  hora_ini=int(hora_ini), hora_fin=int(hora_fin),
                                                  solo_habiles=solo_habiles)
        st.metric("Registros fuera de horario (incl. fines de semana marcados)", len(res_time))
        st.dataframe(res_time, use_container_width=True)
        if not res_time.empty:
            fig = px.histogram(res_time, x="__hora__", title="Horas con actividad fuera de rango")
            st.plotly_chart(fig, use_container_width=True)
            st.download_button("Descargar CSV (fuera de horario)",
                               data=res_time.to_csv(index=False).encode("utf-8"),
                               file_name="registros_fuera_de_horario.csv",
                               mime="text/csv")

# ---------- Cambios sin Ticket ----------
with tab_cambios:
    st.subheader("🧩 Gestión de cambios sin ticket válido")
    hoja_change = st.selectbox("Hoja/tabla de cambios", list(hojas.keys()), key="hoja_change")
    df_change = hojas[hoja_change].copy()
    st.dataframe(df_change.head(), use_container_width=True)

    col_fecha_c = st.selectbox("Columna de fecha (opcional)", options=["(sin fecha)"] + list(df_change.columns), key="col_fecha_c")
    col_fecha_c = None if col_fecha_c == "(sin fecha)" else col_fecha_c
    col_resp = st.selectbox("Columna de responsable (opcional)", options=["(sin responsable)"] + list(df_change.columns), key="col_resp")
    col_resp = None if col_resp == "(sin responsable)" else col_resp
    col_desc = st.selectbox("Columna de descripción (opcional)", options=["(sin descripción)"] + list(df_change.columns), key="col_desc")
    col_desc = None if col_desc == "(sin descripción)" else col_desc
    col_ticket = st.selectbox("Columna de ticket", options=df_change.columns, key="col_ticket")
    regex_ticket = st.text_input("Regex válido de ticket", value=r"^(INC|CHG|PRB)-?\d{4,}$",
                                 help="Patrón para validar IDs (ej. INC-1234, CHG5678). Ajusta según tu mesa de ayuda.")

    if st.button("Ejecutar - Cambios sin ticket"):
        res_change = prueba_cambios_sin_ticket(df_change,
                                               col_fecha=col_fecha_c,
                                               col_responsable=col_resp,
                                               col_descripcion=col_desc,
                                               col_ticket=col_ticket,
                                               regex_ticket=regex_ticket)
        st.metric("Cambios sin ticket válido", len(res_change))
        st.dataframe(res_change, use_container_width=True)
        if not res_change.empty:
            fig = px.histogram(res_change, x=col_ticket, title="Cambios por valor de ticket (incluye vacíos/no válidos)")
            st.plotly_chart(fig, use_container_width=True)
            st.download_button("Descargar CSV (cambios sin ticket)",
                               data=res_change.to_csv(index=False).encode("utf-8"),
                               file_name="cambios_sin_ticket.csv",
                               mime="text/csv")

# ---------- Backups Fallidos ----------
with tab_backups:
    st.subheader("💾 Monitoreo de backups fallidos o desactualizados")
    hoja_bkp = st.selectbox("Hoja/tabla de backups", list(hojas.keys()), key="hoja_bkp")
    df_bkp = hojas[hoja_bkp].copy()
    st.dataframe(df_bkp.head(), use_container_width=True)

    col_fecha_b = st.selectbox("Columna de fecha de evento (opcional)", options=["(sin fecha)"] + list(df_bkp.columns), key="col_fecha_b")
    col_fecha_b = None if col_fecha_b == "(sin fecha)" else col_fecha_b
    col_estado = st.selectbox("Columna de estado/resultado", options=df_bkp.columns, key="col_estado")
    col_ultima = st.selectbox("Columna de última ejecución (opcional)", options=["(sin última)"] + list(df_bkp.columns), key="col_ultima")
    col_ultima = None if col_ultima == "(sin última)" else col_ultima
    col_msg = st.selectbox("Columna de mensaje/log (opcional)", options=["(sin mensaje)"] + list(df_bkp.columns), key="col_msg")
    col_msg = None if col_msg == "(sin mensaje)" else col_msg

    estados_ok = st.text_input("Estados considerados 'éxito' (separados por coma)", value="success,ok,completed,done").split(",")
    estados_ok = [e.strip() for e in estados_ok if e.strip()]
    max_dias = st.number_input("Máx. días sin backup", min_value=1, value=3, step=1,
                               help="Si 'última ejecución' supera este umbral, se marca como desactualizado.")

    if st.button("Ejecutar - Backups fallidos"):
        res_bkp = prueba_backups_fallidos(df_bkp,
                                          col_fecha=col_fecha_b,
                                          col_estado=col_estado,
                                          col_ultima=col_ultima,
                                          col_mensaje=col_msg,
                                          estados_exito=estados_ok,
                                          max_dias_sin_backup=int(max_dias))
        st.metric("Backups fallidos o desactualizados", len(res_bkp))
        st.dataframe(res_bkp, use_container_width=True)
        if not res_bkp.empty:
            x_axis = col_estado if col_estado else (col_msg if col_msg else res_bkp.columns[0])
            fig = px.histogram(res_bkp, x=x_axis, title="Distribución de estados/mensajes en fallos")
            st.plotly_chart(fig, use_container_width=True)
            st.download_button("Descargar CSV (backups fallidos)",
                               data=res_bkp.to_csv(index=False).encode("utf-8"),
                               file_name="backups_fallidos.csv",
                               mime="text/csv")

# ------------------------------------------------------------
# Exportación consolidada
# ------------------------------------------------------------
st.markdown("---")
st.subheader("📦 Exportación consolidada (opcional)")

# Permite re-ejecutar rápido todas las pruebas con la configuración actual para exportar
if st.button("Generar archivo Excel con todas las pruebas (usando las selecciones actuales)"):
    # Para evitar errores si no se presionaron los botones de cada tab, recalculamos aquí
    try:
        res_dup = prueba_facturas_duplicadas(hojas[st.session_state.get("hoja_dup", list(hojas.keys())[0])],
                                             col_factura=st.session_state.get("col_fact"),
                                             cols_opcionales=st.session_state.get("cols_extra", []))
    except Exception:
        res_dup = pd.DataFrame()

    try:
        res_umbral = prueba_montos_fuera_umbral(hojas[st.session_state.get("hoja_umbral", list(hojas.keys())[0])],
                                                col_monto=st.session_state.get("col_monto"),
                                                umbral=st.session_state.get("umbral_monto", 1000.0) if "umbral_monto" in st.session_state else 1000.0)
    except Exception:
        res_umbral = pd.DataFrame()

    try:
        res_time = prueba_registros_fuera_horario(hojas[st.session_state.get("hoja_time", list(hojas.keys())[0])],
                                                  col_fecha=st.session_state.get("col_fecha"),
                                                  hora_ini=int(st.session_state.get("hora_ini", 8)) if "hora_ini" in st.session_state else int(8),
                                                  hora_fin=int(st.session_state.get("hora_fin", 18)) if "hora_fin" in st.session_state else int(18),
                                                  solo_habiles=bool(st.session_state.get("solo_habiles", True)))
    except Exception:
        res_time = pd.DataFrame()

    try:
        res_change = prueba_cambios_sin_ticket(hojas[st.session_state.get("hoja_change", list(hojas.keys())[0])],
                                               col_fecha=st.session_state.get("col_fecha_c"),
                                               col_responsable=st.session_state.get("col_resp"),
                                               col_descripcion=st.session_state.get("col_desc"),
                                               col_ticket=st.session_state.get("col_ticket"),
                                               regex_ticket=st.session_state.get("regex_ticket", r"^(INC|CHG|PRB)-?\d{4,}$)"))
    except Exception:
        res_change = pd.DataFrame()

    try:
        estados_ok = [e.strip() for e in str(st.session_state.get("estados_ok", "success,ok,completed,done")).split(",") if e.strip()]
        res_bkp = prueba_backups_fallidos(hojas[st.session_state.get("hoja_bkp", list(hojas.keys())[0])],
                                          col_fecha=st.session_state.get("col_fecha_b"),
                                          col_estado=st.session_state.get("col_estado"),
                                          col_ultima=st.session_state.get("col_ultima"),
                                          col_mensaje=st.session_state.get("col_msg"),
                                          estados_exito=estados_ok,
                                          max_dias_sin_backup=int(st.session_state.get("max_dias", 3)))
    except Exception:
        res_bkp = pd.DataFrame()

    archivos = {
        "Duplicadas": res_dup,
        "Montos_Fuera_Umbral": res_umbral,
        "Fuera_Horario": res_time,
        "Cambios_Sin_Ticket": res_change,
        "Backups_Fallidos": res_bkp,
    }
    download_excel_button(archivos, "resultados_auditoria_sistemas.xlsx", "📥 Descargar Excel consolidado")

st.caption("Hecho con ❤️ en Streamlit · Sugerencias: ajusta los nombres de columnas y patrones a tu realidad de datos.")
