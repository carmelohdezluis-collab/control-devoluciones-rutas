import io
import re
import pdfplumber
import pandas as pd
import streamlit as st
from openpyxl.styles import PatternFill, Font, Alignment, Border, Side

st.set_page_config(
    page_title="Control de Devoluciones de Rutas",
    page_icon="🚚",
    layout="wide",
)

st.markdown(
    """
    <style>
    .stTabs [data-baseweb="tab-list"] { gap: 8px; }
    .stTabs [data-baseweb="tab"] {
        font-weight: 600;
        padding: 10px 20px;
        border-radius: 6px 6px 0 0;
    }
    </style>
    """,
    unsafe_allow_html=True,
)

st.title("🚚 Control de Devoluciones de Rutas")
st.caption(
    "Sube los **PDF o Excel de las 3 rutas** de una vez y selecciona cuál quieres revisar "
    "sin perder el recuento de las demás."
)

CODE_RE = re.compile(r"^EG[A-Z0-9]+$")


def parsear_pdf_ruta(pdf_bytes: bytes, fallback_nombre: str) -> dict:
    filas_lleno = []
    filas_vacio = []
    modo_envases = False
    meta = {}

    with pdfplumber.open(io.BytesIO(pdf_bytes)) as pdf:
        p0_words = pdf.pages[0].extract_words(keep_blank_chars=False)
        txt0 = " ".join(w["text"] for w in p0_words)
        m_fecha = re.search(r"Fecha de salida:\s*([0-9/]+)", txt0)
        m_hora = re.search(r"Hora de salida:\s*(\d+)", txt0)
        m_ruta = re.search(r"Ruta:\s*(RUTA\s*\d+)", txt0)
        m_carga = re.search(r"Nº\s*Carga:\s*(\S+)", txt0)
        m_veh = re.search(r"Vehículo\s*:\s*(\S+)", txt0)
        m_rep = re.search(r"Repartidores:\s*\d+\s+([A-ZÁÉÍÓÚÑ]+)", txt0)

        ruta_detectada = re.sub(r"\s+", "", m_ruta.group(1)) if m_ruta else fallback_nombre
        meta = {
            "fecha_salida": m_fecha.group(1) if m_fecha else "",
            "hora_salida": m_hora.group(1) if m_hora else "",
            "ruta": ruta_detectada,
            "n_carga": m_carga.group(1) if m_carga else "",
            "vehiculo": m_veh.group(1) if m_veh else "",
            "repartidor": m_rep.group(1) if m_rep else "",
        }

        for page in pdf.pages:
            words = page.extract_words(keep_blank_chars=False)

            y_total_prod = None
            y_total_env = None
            totales_tamano = []

            lineas = []
            for w in sorted(words, key=lambda x: (x["top"], x["x0"])):
                for l in lineas:
                    if abs(w["top"] - l["top"]) <= 4:
                        l["words"].append(w)
                        break
                else:
                    lineas.append({"top": w["top"], "words": [w]})

            for l in lineas:
                txt = " ".join(w["text"] for w in sorted(l["words"], key=lambda x: x["x0"]))
                if "TOTAL PRODUCTOS:" in txt:
                    y_total_prod = l["top"]
                if "TOTAL ENVASES" in txt:
                    y_total_env = l["top"]
                if "Total Tamaño" in txt:
                    m_t = re.search(r"Total Tamaño\s+(.+?)(?:\s+\d+\s*/\s*\d+)?$", txt)
                    if m_t:
                        totales_tamano.append((l["top"], m_t.group(1).strip()))

            cod_words = sorted(
                [w for w in words if CODE_RE.match(w["text"])],
                key=lambda x: x["top"],
            )

            for i, cw in enumerate(cod_words):
                codigo = cw["text"]
                top = cw["top"]
                next_top = cod_words[i + 1]["top"] if i + 1 < len(cod_words) else top + 24
                ventana_max = min(top + 18, next_top - 1)

                if y_total_prod is not None and top > y_total_prod:
                    modo_envases = True
                if y_total_env is not None and top > y_total_env:
                    continue

                cercanas = [
                    w for w in words
                    if (w["top"] >= top - 4) and (w["top"] <= ventana_max)
                ]

                if not modo_envases:
                    tam = "GENERAL"
                    for ty, tname in sorted(totales_tamano):
                        if ty >= top - 2:
                            tam = tname
                            break

                    desc_ws = [
                        w["text"] for w in sorted(cercanas, key=lambda x: (x["top"], x["x0"]))
                        if 140 <= w["x0"] <= 335 and not w["text"].startswith("___")
                    ]
                    total_ws = [
                        w["text"] for w in sorted(cercanas, key=lambda x: (x["top"], x["x0"]))
                        if 445 <= w["x0"] <= 495
                    ]
                    uds_ws = [
                        w["text"] for w in sorted(cercanas, key=lambda x: (x["top"], x["x0"]))
                        if 335 < w["x0"] < 445 and w["text"] != "/"
                    ]

                    m_tot = re.match(r"(\d+)/(\d+)", "".join(total_ws))
                    if m_tot:
                        salida = int(m_tot.group(1))
                    else:
                        salida = int(uds_ws[0]) if uds_ws and uds_ws[0].isdigit() else 0

                    filas_lleno.append({
                        "Tipo": "Lleno",
                        "Codigo": codigo,
                        "Descripcion": " ".join(desc_ws).strip() or codigo,
                        "Tamaño": tam,
                        "Salida": salida,
                        "Devolucion": 0,
                        "Notas": "",
                    })
                else:
                    desc_ws = [
                        w["text"] for w in sorted(cercanas, key=lambda x: (x["top"], x["x0"]))
                        if 110 <= w["x0"] <= 360 and not w["text"].startswith("___")
                    ]
                    cant_ws = [
                        w["text"] for w in sorted(cercanas, key=lambda x: (x["top"], x["x0"]))
                        if 370 <= w["x0"] <= 430 and w["text"].isdigit()
                    ]
                    filas_vacio.append({
                        "Tipo": "Vacío",
                        "Codigo": codigo,
                        "Descripcion": " ".join(desc_ws).strip() or codigo,
                        "Tamaño": "ENVASES",
                        "Salida": int(cant_ws[0]) if cant_ws else 0,
                        "Devolucion": 0,
                        "Notas": "",
                    })

    df = (
        pd.DataFrame(filas_lleno + filas_vacio)
        .drop_duplicates(subset=["Tipo", "Codigo"], keep="first")
        .reset_index(drop=True)
    )
    return {"meta": meta, "df": df}


def parsear_excel_ruta(excel_bytes: bytes, fallback_nombre: str) -> dict:
    df = pd.read_excel(io.BytesIO(excel_bytes), sheet_name=0)
    df.columns = [str(c).strip() for c in df.columns]

    codigo_col = next((c for c in df.columns if c.lower() in ("codigo", "código", "cod. artículo", "cod_articulo")), df.columns[0])
    desc_col = next((c for c in df.columns if c.lower() in ("descripcion", "descripción", "artículo", "articulo")), df.columns[1])
    tam_col = next((c for c in df.columns if c.lower() in ("tamaño", "tamano", "familia")), None)
    cant_col = next((c for c in df.columns if c.lower() in ("cantidad", "salida", "total")), None)
    ruta_col = next((c for c in df.columns if c.lower() == "ruta"), None)
    fecha_col = next((c for c in df.columns if c.lower() == "fecha"), None)

    ruta_detectada = (
        str(df[ruta_col].dropna().iloc[0]).strip()
        if ruta_col and not df[ruta_col].dropna().empty
        else fallback_nombre
    )
    fecha_detectada = (
        str(df[fecha_col].dropna().iloc[0])[:10]
        if fecha_col and not df[fecha_col].dropna().empty
        else ""
    )

    filas = []
    for _, r in df.iterrows():
        codigo = str(r.get(codigo_col, "")).strip()
        desc = str(r.get(desc_col, "")).strip()
        if not codigo or codigo.lower() == "nan":
            continue
        tam = str(r.get(tam_col, "GENERAL")).strip() if tam_col else "GENERAL"
        salida = int(pd.to_numeric(r.get(cant_col, 0), errors="coerce") or 0) if cant_col else 0
        es_envase = bool(
            re.search(r"\bENV", desc, re.IGNORECASE)
            or re.search(r"ENV", tam, re.IGNORECASE)
        )
        filas.append({
            "Tipo": "Vacío" if es_envase else "Lleno",
            "Codigo": codigo,
            "Descripcion": desc or codigo,
            "Tamaño": tam or ("ENVASES" if es_envase else "GENERAL"),
            "Salida": salida,
            "Devolucion": 0,
            "Notas": "",
        })

    meta = {
        "fecha_salida": fecha_detectada,
        "hora_salida": "",
        "ruta": ruta_detectada,
        "n_carga": "",
        "vehiculo": "",
        "repartidor": "",
    }
    return {"meta": meta, "df": pd.DataFrame(filas).reset_index(drop=True)}


def cargar_archivo_ruta(archivo) -> dict:
    nombre = archivo.name
    ext = nombre.rsplit(".", 1)[-1].lower()
    raw = archivo.getvalue()
    if ext == "pdf":
        return parsear_pdf_ruta(raw, nombre)
    return parsear_excel_ruta(raw, nombre)


# --- BARRA LATERAL: SUBIDA MÚLTIPLE ---
with st.sidebar:
    st.header("📂 Partes de Ruta")
    archivos = st.file_uploader(
        "Sube los archivos de las rutas (PDF o Excel)",
        type=["pdf", "xlsx", "xls"],
        accept_multiple_files=True,
    )

    if archivos:
        st.divider()
        if st.button("🔄 Resetear recuentos cargados"):
            st.session_state.pop("rutas_data", None)
            st.rerun()

if not archivos:
    st.info("Sube uno o varios archivos (por ejemplo, **Ruta1**, **Ruta2** y **Ruta3**) en la barra lateral.")
    st.stop()

if "rutas_data" not in st.session_state:
    st.session_state["rutas_data"] = {}

# Sincronizar archivos subidos (manteniendo recuentos ya hechos si siguen presentes)
claves_actuales = set()
for f in archivos:
    clave = f"{f.name}__{f.size}"
    claves_actuales.add(clave)
    if clave not in st.session_state["rutas_data"]:
        parsed = cargar_archivo_ruta(f)
        if parsed["df"].empty:
            st.warning(f"No se pudieron leer artículos de `{f.name}`.")
            continue
        etiqueta = parsed["meta"].get("ruta") or f.name
        # Evitar etiquetas duplicadas si suben dos archivos con el mismo nombre de ruta
        etiquetas_existentes = [v["etiqueta"] for v in st.session_state["rutas_data"].values()]
        if etiqueta in etiquetas_existentes:
            etiqueta = f"{etiqueta} ({f.name})"
        parsed["etiqueta"] = etiqueta
        st.session_state["rutas_data"][clave] = parsed

# Quitar rutas que el usuario haya eliminado del uploader
for clave in list(st.session_state["rutas_data"].keys()):
    if clave not in claves_actuales:
        del st.session_state["rutas_data"][clave]

rutas_dict = st.session_state["rutas_data"]
if not rutas_dict:
    st.error("Ninguno de los archivos cargados contiene artículos válidos.")
    st.stop()

# Selector de ruta activa (con resumen de unidades devueltas por ruta)
opciones_claves = list(rutas_dict.keys())

def formato_ruta(clave: str) -> str:
    entry = rutas_dict[clave]
    dev_total = int(entry["df"]["Devolucion"].sum())
    carga = entry["meta"].get("n_carga", "")
    sufijo_carga = f" · Carga {carga}" if carga else ""
    return f"{entry['etiqueta']}{sufijo_carga}  ({dev_total} dev.)"

clave_activa = st.selectbox(
    "🗺️ Selecciona la ruta que quieres revisar",
    options=opciones_claves,
    format_func=formato_ruta,
)

data_activa = rutas_dict[clave_activa]
meta = data_activa["meta"]
df_actual = data_activa["df"]
ruta_mostrar = data_activa["etiqueta"]

# Cabecera
c1, c2, c3, c4, c5 = st.columns(5)
c1.metric("Ruta", ruta_mostrar or "—")
c2.metric("Fecha salida", meta.get("fecha_salida") or "—")
c3.metric("Nº Carga", meta.get("n_carga") or "—")
c4.metric("Vehículo", meta.get("vehiculo") or "—")
c5.metric("Repartidor", meta.get("repartidor") or "—")


def render_pestana(tipo: str, key_prefix: str):
    df_sub = df_actual[df_actual["Tipo"] == tipo].copy()

    col_b, col_t = st.columns([2, 1])
    with col_b:
        buscar = st.text_input(
            "🔍 Buscar código, artículo o tamaño",
            key=f"buscar_{key_prefix}_{clave_activa}",
            placeholder="Ej: BARRIL, EG700202, CABREIROA...",
        )
    with col_t:
        tamanos = ["Todos"] + sorted(df_sub["Tamaño"].unique().tolist())
        filtro_tam = st.selectbox(
            "Tamaño",
            tamanos,
            key=f"tam_{key_prefix}_{clave_activa}",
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

    vista = df_sub[mask][["Codigo", "Descripcion", "Tamaño", "Salida", "Devolucion", "Notas"]].copy()
    vista["Consumido_Est."] = vista["Salida"] - vista["Devolucion"]

    edited = st.data_editor(
        vista,
        hide_index=True,
        use_container_width=True,
        height=440,
        disabled=["Codigo", "Descripcion", "Tamaño", "Salida", "Consumido_Est."],
        column_config={
            "Codigo": st.column_config.TextColumn("Código", width="small"),
            "Descripcion": st.column_config.TextColumn("Artículo", width="large"),
            "Tamaño": st.column_config.TextColumn("Tamaño", width="medium"),
            "Salida": st.column_config.NumberColumn("Salida", format="%d", width="small"),
            "Devolucion": st.column_config.NumberColumn(
                "Entrada / Dev.", min_value=0, step=1, format="%d", width="small"
            ),
            "Consumido_Est.": st.column_config.NumberColumn("Entregado (est.)", format="%d", width="small"),
            "Notas": st.column_config.TextColumn("Observaciones", width="medium"),
        },
        key=f"editor_{key_prefix}_{clave_activa}",
    )

    for _, row in edited.iterrows():
        idx = st.session_state["rutas_data"][clave_activa]["df"].index[
            (st.session_state["rutas_data"][clave_activa]["df"]["Tipo"] == tipo)
            & (st.session_state["rutas_data"][clave_activa]["df"]["Codigo"] == row["Codigo"])
        ]
        st.session_state["rutas_data"][clave_activa]["df"].loc[idx, "Devolucion"] = int(row["Devolucion"])
        st.session_state["rutas_data"][clave_activa]["df"].loc[idx, "Notas"] = str(row["Notas"])

    total_sal = int(df_sub["Salida"].sum())
    total_dev = int(df_sub["Devolucion"].sum())
    m1, m2, m3 = st.columns(3)
    m1.metric("Total Salida", total_sal)
    m2.metric("Total Devolución", total_dev)
    m3.metric("Diferencia (Dev - Sal)", total_dev - total_sal)


def escribir_hoja_resumen(wb, titulo_hoja: str, df_dev: pd.DataFrame, meta_in: dict, ruta_lbl: str):
    ws = wb.create_sheet(title=titulo_hoja[:31])
    ws.views.sheetView[0].showGridLines = False

    NAVY = "1F4E78"
    LIGHT_BG = "F4F6F9"
    BORDER_COLOR = "D0D7DE"
    LLENO_BG = "E8F4FD"
    LLENO_TXT = "1B5E8A"
    VACIO_BG = "FEF3E2"
    VACIO_TXT = "9A5B00"
    TOTAL_BG = "E2E8F0"

    thin = Side(style="thin", color=BORDER_COLOR)
    border_box = Border(left=thin, right=thin, top=thin, bottom=thin)
    border_bottom = Border(bottom=Side(style="medium", color=NAVY))

    ws.merge_cells("A1:H1")
    ws["A1"] = f"🚚 Resumen de Devoluciones — {ruta_lbl} (Carga {meta_in.get('n_carga', '')})"
    ws["A1"].font = Font(name="Calibri", size=16, bold=True, color="FFFFFF")
    ws["A1"].fill = PatternFill("solid", fgColor=NAVY)
    ws["A1"].alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws.row_dimensions[1].height = 36

    ws.row_dimensions[2].height = 10
    tarjetas = [
        ("A", "B", "Ruta", ruta_lbl),
        ("C", "C", "Fecha salida", meta_in.get("fecha_salida", "")),
        ("D", "D", "Nº Carga", meta_in.get("n_carga", "")),
        ("E", "F", "Vehículo", meta_in.get("vehiculo", "")),
        ("G", "H", "Repartidor", meta_in.get("repartidor", "")),
    ]
    ws.row_dimensions[3].height = 18
    ws.row_dimensions[4].height = 24
    for col_ini, col_fin, label, val in tarjetas:
        if col_ini != col_fin:
            ws.merge_cells(f"{col_ini}3:{col_fin}3")
            ws.merge_cells(f"{col_ini}4:{col_fin}4")
        c_lbl = ws[f"{col_ini}3"]
        c_val = ws[f"{col_ini}4"]
        c_lbl.value = label
        c_lbl.font = Font(name="Calibri", size=9, bold=True, color="64748B")
        c_lbl.alignment = Alignment(horizontal="left", vertical="bottom", indent=1)
        c_val.value = val
        c_val.font = Font(name="Calibri", size=13, bold=True, color="1E293B")
        c_val.alignment = Alignment(horizontal="left", vertical="top", indent=1)

        c_start = ws[f"{col_ini}3"].column
        c_end = ws[f"{col_fin}3"].column
        for r in (3, 4):
            for c in range(c_start, c_end + 1):
                cell = ws.cell(row=r, column=c)
                cell.fill = PatternFill("solid", fgColor=LIGHT_BG)
                cell.border = Border(
                    left=thin if c == c_start else None,
                    right=thin if c == c_end else None,
                    top=thin if r == 3 else None,
                    bottom=thin if r == 4 else None,
                )

    ws.row_dimensions[5].height = 14

    headers = ["Tipo", "Código", "Descripción", "Tamaño", "Salida", "Devolución", "Notas", "Entregado (est.)"]
    ws.row_dimensions[6].height = 24
    for col_idx, h in enumerate(headers, start=1):
        cell = ws.cell(row=6, column=col_idx, value=h)
        cell.font = Font(name="Calibri", size=10, bold=True, color="FFFFFF")
        cell.fill = PatternFill("solid", fgColor="334155")
        cell.alignment = Alignment(
            horizontal="center" if col_idx in (1, 2, 5, 6, 8) else "left",
            vertical="center",
        )
        cell.border = border_bottom

    row_idx = 7
    for _, r in df_dev.iterrows():
        ws.row_dimensions[row_idx].height = 21
        es_lleno = r["Tipo"] == "Lleno"
        valores = [
            r["Tipo"],
            r["Codigo"],
            r["Descripcion"],
            r["Tamaño"],
            int(r["Salida"]),
            int(r["Devolucion"]),
            r["Notas"],
            f"=E{row_idx}-F{row_idx}",
        ]
        for col_idx, val in enumerate(valores, start=1):
            cell = ws.cell(row=row_idx, column=col_idx, value=val)
            cell.font = Font(name="Calibri", size=10, color="1E293B")
            cell.border = border_box
            if col_idx == 1:
                cell.fill = PatternFill("solid", fgColor=LLENO_BG if es_lleno else VACIO_BG)
                cell.font = Font(name="Calibri", size=10, bold=True, color=LLENO_TXT if es_lleno else VACIO_TXT)
                cell.alignment = Alignment(horizontal="center", vertical="center")
            elif col_idx == 2:
                cell.alignment = Alignment(horizontal="center", vertical="center")
            elif col_idx in (5, 6, 8):
                cell.alignment = Alignment(horizontal="right", vertical="center")
                cell.number_format = "#,##0"
                if col_idx == 6:
                    cell.font = Font(name="Calibri", size=10, bold=True, color="0F172A")
            else:
                cell.alignment = Alignment(horizontal="left", vertical="center")
                if row_idx % 2 == 0:
                    cell.fill = PatternFill("solid", fgColor="F8FAFC")
        row_idx += 1

    if not df_dev.empty:
        ws.row_dimensions[row_idx].height = 24
        ws.merge_cells(f"A{row_idx}:D{row_idx}")
        ws[f"A{row_idx}"] = "TOTAL DEVUELTO"
        ws[f"A{row_idx}"].font = Font(name="Calibri", size=10, bold=True, color="0F172A")
        ws[f"A{row_idx}"].alignment = Alignment(horizontal="right", vertical="center")

        for col_idx, col_ltr in [(5, "E"), (6, "F"), (8, "H")]:
            c = ws.cell(row=row_idx, column=col_idx, value=f"=SUM({col_ltr}7:{col_ltr}{row_idx - 1})")
            c.font = Font(name="Calibri", size=10, bold=True, color="0F172A")
            c.number_format = "#,##0"
            c.alignment = Alignment(horizontal="right", vertical="center")

        for col_idx in range(1, 9):
            cell = ws.cell(row=row_idx, column=col_idx)
            cell.fill = PatternFill("solid", fgColor=TOTAL_BG)
            cell.border = Border(
                top=Side(style="medium", color=NAVY),
                bottom=Side(style="double", color=NAVY),
                left=thin if col_idx == 1 else None,
                right=thin if col_idx == 8 else None,
            )

    f_row = row_idx + 3
    ws.merge_cells(f"A{f_row}:C{f_row}")
    ws.merge_cells(f"F{f_row}:H{f_row}")
    ws[f"A{f_row}"] = "Conforme almacén: _______________________"
    ws[f"F{f_row}"] = "Conforme repartidor: _______________________"
    for cell in (ws[f"A{f_row}"], ws[f"F{f_row}"]):
        cell.font = Font(name="Calibri", size=10, color="475569")

    anchos = {"A": 10, "B": 13, "C": 38, "D": 18, "E": 10, "F": 12, "G": 22, "H": 16}
    for col_ltr, w in anchos.items():
        ws.column_dimensions[col_ltr].width = w

    ws.page_setup.orientation = ws.ORIENTATION_LANDSCAPE
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 1
    ws.sheet_properties.pageSetUpPr.fitToPage = True


def generar_excel_cuadre(df_in: pd.DataFrame, meta_in: dict, ruta_lbl: str) -> bytes:
    df_dev = df_in[(df_in["Devolucion"] > 0) | (df_in["Notas"].str.strip() != "")].copy()
    buf = io.BytesIO()
    with pd.ExcelWriter(buf, engine="openpyxl") as writer:
        wb = writer.book
        escribir_hoja_resumen(wb, "Resumen_Devoluciones", df_dev, meta_in, ruta_lbl)
        if "Sheet" in wb.sheetnames:
            del wb["Sheet"]
    return buf.getvalue()


def generar_excel_todas_rutas(rutas_map: dict) -> bytes:
    buf = io.BytesIO()
    with pd.ExcelWriter(buf, engine="openpyxl") as writer:
        wb = writer.book
        for entry in rutas_map.values():
            df_dev = entry["df"][
                (entry["df"]["Devolucion"] > 0) | (entry["df"]["Notas"].str.strip() != "")
            ].copy()
            escribir_hoja_resumen(wb, entry["etiqueta"], df_dev, entry["meta"], entry["etiqueta"])
        if "Sheet" in wb.sheetnames:
            del wb["Sheet"]
    return buf.getvalue()


tab_lleno, tab_vacio, tab_export = st.tabs([
    "📦 Producto Lleno",
    "🫙 Envases Vacíos",
    "📊 Cuadre y Exportar",
])

with tab_lleno:
    render_pestana("Lleno", "lleno")

with tab_vacio:
    render_pestana("Vacío", "vacio")

with tab_export:
    st.subheader(f"Resumen de Devoluciones — {ruta_mostrar}")
    df_dev = df_actual[(df_actual["Devolucion"] > 0) | (df_actual["Notas"].str.strip() != "")].copy()

    if df_dev.empty:
        st.info("Aún no has registrado devoluciones ni observaciones en esta ruta.")
    else:
        df_dev["Entregado_Est"] = df_dev["Salida"] - df_dev["Devolucion"]
        st.dataframe(df_dev, hide_index=True, use_container_width=True)

    col_e1, col_e2 = st.columns(2)
    with col_e1:
        st.download_button(
            "📥 Descargar Excel (esta ruta)",
            data=generar_excel_cuadre(df_actual, meta, ruta_mostrar),
            file_name=f"Cuadre_{ruta_mostrar.replace(' ', '')}_{meta.get('n_carga', 'ruta')}.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            type="primary",
        )
    with col_e2:
        if len(rutas_dict) > 1:
            st.download_button(
                "📚 Descargar Excel (todas las rutas)",
                data=generar_excel_todas_rutas(rutas_dict),
                file_name="Cuadre_Todas_Las_Rutas.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            )
