import io
from datetime import date
import pandas as pd
import streamlit as st
from openpyxl.styles import PatternFill, Font, Alignment

st.set_page_config(
    page_title="Control de Devoluciones de Rutas",
    page_icon="🚚",
    layout="wide",
)

# --- ESTILOS VISUALES ---
st.markdown("""
    <style>
    .stTabs [data-baseweb="tab-list"] { gap: 8px; }
    .stTabs [data-baseweb="tab"] {
        font-weight: 600;
        padding: 10px 20px;
        border-radius: 6px 6px 0 0;
    }
    </style>
""", unsafe_allow_html=True)

st.title("🚚 Control de Devoluciones de Rutas")
st.caption("Recuento digital de **producto lleno** y **envases vacíos** al regreso de reparto.")

# --- BARRA LATERAL: CONFIGURACIÓN ---
with st.sidebar:
    st.header("⚙️ Datos de la Ruta")
    fecha_recuento = st.date_input("Fecha", value=date.today())
    ruta_sel = st.selectbox("Ruta de reparto", ["Ruta1", "Ruta2", "Ruta3"])

    st.divider()
    st.subheader("📂 Archivo de Referencias")
    uploaded_file = st.file_uploader(
        "Sube el Excel del sistema (opcional)",
        type=["xlsx", "xls"],
        help="Si no subes uno, usará 'producto y envases.xlsx' del repositorio.",
    )


@st.cache_data
def cargar_referencias(file_bytes_or_path):
    df = pd.read_excel(file_bytes_or_path, sheet_name=0)
    df.columns = [str(c).strip() for c in df.columns]

    # Normalizar tipos
    df["Codigo"] = df["Codigo"].astype(str).str.strip()
    df["Descripcion"] = df["Descripcion"].astype(str).str.strip()
    df["Tamaño"] = df["Tamaño"].astype(str).str.strip()
    df["Cantidad"] = pd.to_numeric(df["Cantidad"], errors="coerce").fillna(0).astype(int)

    # Clasificación automática: Vacío (Envases) vs Lleno (Producto)
    es_envase = (
        df["Descripcion"].str.contains(r"\bENV", case=False, na=False)
        | df["Tamaño"].str.contains(r"ENV", case=False, na=False)
    )
    df["Tipo"] = es_envase.map({True: "Vacío", False: "Lleno"})
    return df


try:
    origen = uploaded_file if uploaded_file is not None else "producto y envases.xlsx"
    df_base = cargar_referencias(origen)
except Exception as e:
    st.error(f"No se pudo cargar el archivo Excel: {e}")
    st.info("Sube `producto y envases.xlsx` en la barra lateral para comenzar.")
    st.stop()

# Clave de sesión única por fecha y ruta para no perder datos al cambiar de pestaña
session_key = f"recuento_{fecha_recuento}_{ruta_sel}"
if session_key not in st.session_state:
    df_init = df_base[["Codigo", "Descripcion", "Tamaño", "Tipo", "Cantidad"]].copy()
    df_init.rename(columns={"Cantidad": "Sistema"}, inplace=True)
    df_init["Recuento"] = 0
    df_init["Notas"] = ""
    st.session_state[session_key] = df_init

df_actual = st.session_state[session_key]


def render_pestana(tipo: str, key_prefix: str):
    st.subheader(f"Registro de {tipo} — {ruta_sel} ({fecha_recuento.strftime('%d/%m/%Y')})")

    df_sub = df_actual[df_actual["Tipo"] == tipo].copy()

    col1, col2 = st.columns([2, 1])
    with col1:
        buscar = st.text_input(
            "🔍 Buscar por código, descripción o tamaño",
            key=f"search_{key_prefix}_{session_key}",
            placeholder="Ej: BARRIL, EG409002, CABREIROA...",
        )
    with col2:
        tamanos = ["Todos"] + sorted(df_sub["Tamaño"].unique().tolist())
        filtro_tam = st.selectbox(
            "Filtrar por tamaño",
            tamanos,
            key=f"tam_{key_prefix}_{session_key}",
        )

    mask = pd.Series(True, index=df_sub.index)
    if buscar:
        b = buscar.strip()
        mask &= (
            df_sub["Codigo"].str.contains(b, case=False, na=False)
            | df_sub["Descripcion"].str.contains(b, case=False, na=False)
            | df_sub["Tamaño"].str.contains(b, case=False, na=False)
        )
    if filtro_tam != "Todos":
        mask &= df_sub["Tamaño"] == filtro_tam

    vista = df_sub[mask][["Codigo", "Descripcion", "Tamaño", "Sistema", "Recuento", "Notas"]].copy()
    vista["Diferencia"] = vista["Recuento"] - vista["Sistema"]

    edited = st.data_editor(
        vista,
        hide_index=True,
        use_container_width=True,
        height=460,
        disabled=["Codigo", "Descripcion", "Tamaño", "Sistema", "Diferencia"],
        column_config={
            "Codigo": st.column_config.TextColumn("Código", width="small"),
            "Descripcion": st.column_config.TextColumn("Descripción", width="large"),
            "Tamaño": st.column_config.TextColumn("Tamaño", width="medium"),
            "Sistema": st.column_config.NumberColumn("Sistema", format="%d", width="small"),
            "Recuento": st.column_config.NumberColumn("Entrada / Recuento", min_value=0, step=1, format="%d", width="small"),
            "Diferencia": st.column_config.NumberColumn("Dif.", format="%+d", width="small"),
            "Notas": st.column_config.TextColumn("Observaciones", width="medium"),
        },
        key=f"editor_{key_prefix}_{session_key}",
    )

    # Guardar cambios de vuelta en session_state
    for _, row in edited.iterrows():
        idx = st.session_state[session_key].index[
            st.session_state[session_key]["Codigo"] == row["Codigo"]
        ]
        st.session_state[session_key].loc[idx, "Recuento"] = int(row["Recuento"])
        st.session_state[session_key].loc[idx, "Notas"] = str(row["Notas"])

    # Métricas rápidas de la pestaña
    total_sist = int(df_sub["Sistema"].sum())
    total_rec = int(df_sub["Recuento"].sum())
    con_entrada = int((df_sub["Recuento"] > 0).sum())

    m1, m2, m3 = st.columns(3)
    m1.metric("Referencias con entrada", f"{con_entrada} / {len(df_sub)}")
    m2.metric("Total Unidades (Sistema)", total_sist)
    m3.metric("Total Recuento (Entrada)", total_rec, delta=total_rec - total_sist)


def generar_excel(df_export: pd.DataFrame, ruta: str, fecha: date) -> bytes:
    df_out = df_export.copy()
    df_out["Diferencia"] = df_out["Recuento"] - df_out["Sistema"]
    df_out["Estado"] = df_out["Diferencia"].apply(
        lambda d: "OK" if d == 0 else ("SOBRA" if d > 0 else "FALTA")
    )
    df_out.insert(0, "Fecha", fecha.strftime("%Y-%m-%d"))
    df_out.insert(1, "Ruta", ruta)

    buffer = io.BytesIO()
    with pd.ExcelWriter(buffer, engine="openpyxl") as writer:
        # Hoja 1: Solo lo que tuvo movimiento (Recuento > 0)
        df_mov = df_out[df_out["Recuento"] > 0]
        df_mov.to_excel(writer, index=False, sheet_name="Resumen_Entradas")

        # Hoja 2: Lleno completo
        df_out[df_out["Tipo"] == "Lleno"].to_excel(writer, index=False, sheet_name="Lleno")

        # Hoja 3: Vacío completo
        df_out[df_out["Tipo"] == "Vacío"].to_excel(writer, index=False, sheet_name="Vacio")

        # Formato visual básico con colores
        header_fill = PatternFill(start_color="1F4E78", end_color="1F4E78", fill_type="solid")
        header_font = Font(color="FFFFFF", bold=True)
        for ws in writer.sheets.values():
            for cell in ws[1]:
                cell.fill = header_fill
                cell.font = header_font
                cell.alignment = Alignment(horizontal="center")
            for col in ws.columns:
                max_len = max(len(str(c.value or "")) for c in col) + 2
                ws.column_dimensions[col[0].column_letter].width = min(max_len, 42)

    return buffer.getvalue()


# --- PESTAÑAS PRINCIPALES ---
tab_lleno, tab_vacio, tab_resumen = st.tabs([
    "📦 Producto Lleno",
    "🫙 Envases Vacíos",
    "📊 Resumen y Exportar",
])

with tab_lleno:
    render_pestana("Lleno", "lleno")

with tab_vacio:
    render_pestana("Vacío", "vacio")

with tab_resumen:
    st.subheader(f"Resumen de {ruta_sel} — {fecha_recuento.strftime('%d/%m/%Y')}")

    df_mov = df_actual[df_actual["Recuento"] > 0].copy()
    if df_mov.empty:
        st.info("Todavía no has anotado ninguna unidad en **Producto Lleno** ni en **Envases Vacíos**.")
    else:
        df_mov["Diferencia"] = df_mov["Recuento"] - df_mov["Sistema"]
        st.dataframe(
            df_mov[["Tipo", "Codigo", "Descripcion", "Tamaño", "Sistema", "Recuento", "Diferencia", "Notas"]],
            hide_index=True,
            use_container_width=True,
        )

    c1, c2 = st.columns([1, 1])
    with c1:
        excel_bytes = generar_excel(df_actual, ruta_sel, fecha_recuento)
        st.download_button(
            label="📥 Descargar Informe en Excel",
            data=excel_bytes,
            file_name=f"Devolucion_{ruta_sel}_{fecha_recuento.strftime('%Y-%m-%d')}.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            type="primary",
        )
    with c2:
        if st.button("🔄 Poner recuento a cero (esta ruta y fecha)"):
            st.session_state[session_key]["Recuento"] = 0
            st.session_state[session_key]["Notas"] = ""
            st.rerun()