import io
import re
from datetime import date
import pandas as pd
import streamlit as st
from pypdf import PdfReader
from openpyxl.styles import PatternFill, Font, Alignment

st.set_page_config(
    page_title="Control de Devoluciones de Rutas",
    page_icon="🚚",
    layout="wide",
)

st.title("🚚 Control de Devoluciones de Rutas (PDF)")
st.caption("Sube el **PDF de Control de Almacén** por la mañana y registra al regreso el **producto lleno** y los **envases vacíos**.")

CODE_RE = re.compile(r"\b(EG[A-Z0-9]+)\b")


def parsear_pdf_ruta(pdf_bytes: bytes) -> dict:
    reader = PdfReader(io.BytesIO(pdf_bytes))
    texto_total = "\n".join(page.extract_text(extraction_mode="layout") or "" for page in reader.pages)

    # Extraer cabecera
    def buscar(patron, default=""):
        m = re.search(patron, texto_total, re.IGNORECASE)
        return m.group(1).strip() if m else default

    meta = {
        "fecha_salida": buscar(r"Fecha de salida:\s*([0-9/]+)"),
        "hora_salida": buscar(r"Hora de salida:\s*(\d+)"),
        "ruta": re.sub(r"\s+", " ", buscar(r"Ruta:\s*(.+?)(?=\s{2,}|Repartidores:|\n)", "RUTA 1")),
        "n_carga": buscar(r"Nº Carga:\s*(\S+)"),
        "vehiculo": buscar(r"Vehículo\s*:\s*(\S+)"),
        "repartidor": buscar(r"Repartidores:\s*\n?\s*(.+?)(?=\n|$)"),
    }

    # Separar bloque de productos llenos y bloque de envases
    partes = re.split(r"TOTAL PRODUCTOS\s*:", texto_total, maxsplit=1)
    bloque_prod = partes[0]
    bloque_env = partes[1].split("TOTAL ENVASES", 1)[0] if len(partes) > 1 else ""

    filas = []
    tamano_actual = "GENERAL"

    # 1) Parsear productos llenos
    for linea in bloque_prod.splitlines():
        s = linea.strip()
        if not s:
            continue

        m_tam = re.search(r"Total Tamaño\s+(.+?)\s+\d+\s*/\s*\d+", s)
        if m_tam:
            tamano_actual = re.sub(r"\s+", " ", m_tam.group(1)).strip()
            continue

        m_cod = CODE_RE.search(s)
        if not m_cod or "Alm." in s or "Cód. Artículo" in s:
            continue

        codigo = m_cod.group(1)
        # Buscar cantidades tipo "19 / 0" o "3/1"
        cantidades = re.findall(r"(\d+)\s*/\s*(\d+)", s)
        if not cantidades:
            continue

        # En el informe, el total de salida suele ir antes del código o al final
        total_salida = int(cantidades[0][0])
        desc_raw = s[m_cod.end():]
        desc_limpia = re.sub(r"\d+\s*/\s*\d+", "", desc_raw)
        desc_limpia = re.sub(r"_+", "", desc_limpia)
        desc_limpia = re.sub(r"\s{2,}", " ", desc_limpia).strip()

        # Si el código quedó pegado al final de una línea anterior, evitar vacíos
        if not desc_limpia:
            desc_limpia = codigo

        filas.append({
            "Tipo": "Lleno",
            "Codigo": codigo,
            "Descripcion": desc_limpia,
            "Tamaño": tamano_actual,
            "Salida": total_salida,
            "Devolucion": 0,
            "Notas": "",
        })

    # 2) Parsear envases vacíos
    for linea in bloque_env.splitlines():
        s = linea.strip()
        m_cod = CODE_RE.search(s)
        if not m_cod:
            continue
        codigo = m_cod.group(1)
        resto = s[m_cod.end():].strip()
        m_cant = re.search(r"(\d+)\s*(?:_+|$)", resto)
        salida_env = int(m_cant.group(1)) if m_cant else 0
        desc_env = re.sub(r"_+", "", resto[:m_cant.start()] if m_cant else resto).strip()
        desc_env = re.sub(r"\s{2,}", " ", desc_env)

        filas.append({
            "Tipo": "Vacío",
            "Codigo": codigo,
            "Descripcion": desc_env or codigo,
            "Tamaño": "ENVASES",
            "Salida": salida_env,
            "Devolucion": 0,
            "Notas": "",
        })

    df = pd.DataFrame(filas).drop_duplicates(subset=["Tipo", "Codigo"], keep="first").reset_index(drop=True)
    return {"meta": meta, "df": df}


# --- SUBIDA DEL PDF ---
with st.sidebar:
    st.header("📄 Parte de Ruta (PDF)")
    pdf_file = st.file_uploader("Sube el PDF de salida", type=["pdf"])
    ruta_override = st.selectbox("Ruta (si quieres forzar)", ["Auto", "Ruta1", "Ruta2", "Ruta3"])

if pdf_file is None:
    st.info("Sube un PDF como `ContAlm...RUTA1...pdf` en la barra lateral para cargar la salida del día.")
    st.stop()

session_key = f"pdf_{pdf_file.name}_{ruta_override}"
if session_key not in st.session_state:
    parsed = parsear_pdf_ruta(pdf_file.getvalue())
    if parsed["df"].empty:
        st.error("No se pudieron extraer artículos del PDF. Revisa si el PDF tiene texto o es escaneado.")
        st.stop()
    st.session_state[session_key] = parsed

data = st.session_state[session_key]
meta = data["meta"]
df_actual = data["df"]

# Cabecera visual de la ruta
c1, c2, c3, c4, c5 = st.columns(5)
ruta_mostrar = meta["ruta"] if ruta_override == "Auto" else ruta_override
c1.metric("Ruta", ruta_mostrar or "—")
c2.metric("Fecha salida", meta["fecha_salida"] or "—")
c3.metric("Nº Carga", meta["n_carga"] or "—")
c4.metric("Vehículo", meta["vehiculo"] or "—")
c5.metric("Repartidor", meta["repartidor"] or "—")


def render_pestana(tipo: str, key_prefix: str):
    df_sub = df_actual[df_actual["Tipo"] == tipo].copy()
    buscar = st.text_input("🔍 Buscar código o artículo", key=f"buscar_{key_prefix}_{session_key}")

    if buscar:
        mask = (
            df_sub["Codigo"].str.contains(buscar, case=False, na=False)
            | df_sub["Descripcion"].str.contains(buscar, case=False, na=False)
            | df_sub["Tamaño"].str.contains(buscar, case=False, na=False)
        )
        df_sub = df_sub[mask]

    vista = df_sub[["Codigo", "Descripcion", "Tamaño", "Salida", "Devolucion", "Notas"]].copy()
    vista["Consumido_Est."] = vista["Salida"] - vista["Devolucion"]

    edited = st.data_editor(
        vista,
        hide_index=True,
        use_container_width=True,
        height=440,
        disabled=["Codigo", "Descripcion", "Tamaño", "Salida", "Consumido_Est."],
        column_config={
            "Salida": st.column_config.NumberColumn("Salida (PDF)", format="%d"),
            "Devolucion": st.column_config.NumberColumn("Entrada / Dev.", min_value=0, step=1, format="%d"),
            "Consumido_Est.": st.column_config.NumberColumn("Entregado (est.)", format="%d"),
        },
        key=f"editor_{key_prefix}_{session_key}",
    )

    for _, row in edited.iterrows():
        idx = st.session_state[session_key]["df"].index[
            (st.session_state[session_key]["df"]["Tipo"] == tipo)
            & (st.session_state[session_key]["df"]["Codigo"] == row["Codigo"])
        ]
        st.session_state[session_key]["df"].loc[idx, "Devolucion"] = int(row["Devolucion"])
        st.session_state[session_key]["df"].loc[idx, "Notas"] = str(row["Notas"])

    m1, m2, m3 = st.columns(3)
    m1.metric("Total Salida", int(df_sub["Salida"].sum()))
    m2.metric("Total Devolución", int(df_sub["Devolucion"].sum()))
    m3.metric("Diferencia (Dev - Sal)", int(df_sub["Devolucion"].sum() - df_sub["Salida"].sum()))


def generar_excel_cuadre(df_in: pd.DataFrame, meta_in: dict, ruta_lbl: str) -> bytes:
    df_out = df_in.copy()
    df_out["Entregado_Est"] = df_out["Salida"] - df_out["Devolucion"]
    df_out.insert(0, "Carga", meta_in.get("n_carga", ""))
    df_out.insert(0, "Ruta", ruta_lbl)
    df_out.insert(0, "Fecha", meta_in.get("fecha_salida", ""))

    buf = io.BytesIO()
    with pd.ExcelWriter(buf, engine="openpyxl") as writer:
        df_out[df_out["Tipo"] == "Lleno"].to_excel(writer, index=False, sheet_name="Lleno")
        df_out[df_out["Tipo"] == "Vacío"].to_excel(writer, index=False, sheet_name="Vacio")
        df_out[(df_out["Devolucion"] > 0) | (df_out["Notas"] != "")].to_excel(
            writer, index=False, sheet_name="Devoluciones_Registradas"
        )
        fill = PatternFill("solid", fgColor="1F4E78")
        font = Font(color="FFFFFF", bold=True)
        for ws in writer.sheets.values():
            for cell in ws[1]:
                cell.fill = fill
                cell.font = font
                cell.alignment = Alignment(horizontal="center")
            for col in ws.columns:
                ws.column_dimensions[col[0].column_letter].width = min(
                    max(len(str(c.value or "")) for c in col) + 2, 42
                )
    return buf.getvalue()


tab_lleno, tab_vacio, tab_export = st.tabs(["📦 Producto Lleno", "🫙 Envases Vacíos", "📊 Cuadre y Exportar"])

with tab_lleno:
    render_pestana("Lleno", "lleno")

with tab_vacio:
    render_pestana("Vacío", "vacio")

with tab_export:
    df_dev = df_actual[df_actual["Devolucion"] > 0]
    if df_dev.empty:
        st.info("Aún no has registrado devoluciones en ninguna pestaña.")
    else:
        st.dataframe(df_dev, hide_index=True, use_container_width=True)

    st.download_button(
        "📥 Descargar Cuadre Excel",
        data=generar_excel_cuadre(df_actual, meta, ruta_mostrar),
        file_name=f"Cuadre_{ruta_mostrar.replace(' ', '')}_{meta.get('n_carga', 'ruta')}.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        type="primary",
    )
