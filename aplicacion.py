import streamlit as st
import pdfplumber
import pandas as pd
import re
import unicodedata
from io import BytesIO
from docx import Document

# ─────────────────────────────────────────────
# CONFIG STREAMLIT
# ─────────────────────────────────────────────

st.set_page_config(
    page_title="Automatizador SENA",
    page_icon="📋",
    layout="wide"
)

# ─────────────────────────────────────────────
# ESTILOS CSS (SOLO ESTÉTICA)
# ─────────────────────────────────────────────

st.markdown("""
<style>

html, body, [class*="css"] {
    font-family: 'Segoe UI', sans-serif;
}

/* Fondo general */
.stApp {
    background: linear-gradient(135deg, #f3fff5 0%, #ffffff 100%);
}

/* Título principal */
.titulo-principal {
    font-size: 48px;
    font-weight: 800;
    color: #00843D;
    text-align: center;
    margin-bottom: 5px;
}

/* Subtitulo */
.subtitulo {
    text-align: center;
    color: #4f4f4f;
    font-size: 18px;
    margin-bottom: 30px;
}

/* Tarjetas */
.bloque {
    background: white;
    padding: 25px;
    border-radius: 18px;
    box-shadow: 0 4px 15px rgba(0,0,0,0.08);
    border: 1px solid #e5e5e5;
}

/* Botones */
.stButton > button {
    width: 100%;
    background: linear-gradient(90deg, #00843D, #00A651);
    color: white;
    border: none;
    border-radius: 12px;
    padding: 14px;
    font-size: 17px;
    font-weight: bold;
    transition: 0.3s;
}

.stButton > button:hover {
    transform: scale(1.02);
    background: linear-gradient(90deg, #006c32, #008f45);
}

/* Uploaders */
[data-testid="stFileUploader"] {
    background: #ffffff;
    border-radius: 15px;
    padding: 10px;
    border: 2px dashed #00A651;
}

/* Métricas */
.metric-card {
    background: white;
    border-radius: 16px;
    padding: 20px;
    text-align: center;
    box-shadow: 0 4px 10px rgba(0,0,0,0.05);
}

/* Línea */
hr {
    border: none;
    height: 2px;
    background: linear-gradient(to right, #00A651, transparent);
}

</style>
""", unsafe_allow_html=True)

# ─────────────────────────────────────────────
# HEADER VISUAL
# ─────────────────────────────────────────────

col_logo1, col_logo2, col_logo3 = st.columns([2,2,1])

with col_logo2:
    st.image(
        "https://upload.wikimedia.org/wikipedia/commons/8/83/Sena_Colombia_logo.svg",
        width=180
    )

st.markdown(
    '<div class="titulo-principal">FRIJOLITO CIAA ⚙️</div>',
    unsafe_allow_html=True
)

st.markdown(
    '''
    <div class="subtitulo">
    Sistema inteligente de automatización documental SENA<br>
    </div>
    ''',
    unsafe_allow_html=True
)

st.write("---")

# ─────────────────────────────────────────────
# FUNCIONES AUXILIARES
# ─────────────────────────────────────────────

def normalizar(texto):
    if not texto:
        return ""

    texto = unicodedata.normalize('NFD', texto)

    texto = ''.join(
        c for c in texto
        if unicodedata.category(c) != 'Mn'
    )

    texto = re.sub(r'\s+', ' ', texto)

    return texto.upper().strip()


# ─────────────────────────────────────────────
# EXTRAER NOMBRE PDF
# ─────────────────────────────────────────────

def extraer_nombre_pdf(archivo_pdf):

    try:

        archivo_pdf.seek(0)

        with pdfplumber.open(archivo_pdf) as pdf:

            texto_completo = ""

            for pagina in pdf.pages[:2]:
                texto_completo += (pagina.extract_text() or "") + " "

        texto_norm = normalizar(texto_completo)

        # ─────────────────────────────
        # FORMATO 1
        # ─────────────────────────────

        match1 = re.search(
            r'\bCONTRATISTA\s+([A-ZÁÉÍÓÚÑ ]{8,80}?)\s+(?:FECHA|OBJETO|VALOR|INICIO)',
            texto_norm
        )

        if match1:
            return re.sub(r'\s+', ' ', match1.group(1)).strip()

        # ─────────────────────────────
        # FORMATO 2
        # ─────────────────────────────

        match2 = re.search(
            r'([A-ZÁÉÍÓÚÑ ]{8,80})\s*,?\s*IDENTIFICAD[OA]\s+CON',
            texto_norm
        )

        if match2:
            nombre = re.sub(r'\s+', ' ', match2.group(1)).strip()
            return nombre

        # ─────────────────────────────
        # FORMATO 3
        # ─────────────────────────────

        match3 = re.search(
            r'([A-ZÁÉÍÓÚÑ][a-záéíóúñA-ZÁÉÍÓÚÑ]+(?: [A-ZÁÉÍÓÚÑ][a-záéíóúñA-ZÁÉÍÓÚÑ]+){1,5}),?\s+identificad[oa]\s+con',
            texto_completo,
            re.IGNORECASE
        )

        if match3:
            return normalizar(match3.group(1))

        return None

    except Exception:
        return None


# ─────────────────────────────────────────────
# EXTRAER TABLA PDF
# ─────────────────────────────────────────────

def extraer_tabla_obligaciones_pdf(archivo_pdf):

    STOP_KEYWORDS = [
        '¿EL CONTRATISTA',
        'CONCLUSIONES',
        'RECOMENDACIONES',
        'VERIFICACION',
        'DESPLAZAMIENTO'
    ]

    filas_crudas = []

    header = None
    header_encontrado = False

    try:

        archivo_pdf.seek(0)

        with pdfplumber.open(archivo_pdf) as pdf:

            for pagina in pdf.pages:

                tablas = pagina.extract_tables()

                for tabla in tablas:

                    if not tabla:
                        continue

                    primera_celda = str(tabla[0][0] or "").strip()

                    es_encabezado = (
                        re.match(r'^N[rRoO°º\.]+\s*$', primera_celda) is not None
                        or primera_celda in ("Nro.", "No.", "Nro", "No", "N°", "Nº")
                        or (
                            len(tabla[0]) >= 2
                            and 'BLIGACION' in normalizar(str(tabla[0][1] or ''))
                        )
                    )

                    if es_encabezado and not header_encontrado:

                        header = tabla[0]
                        header_encontrado = True

                        for fila in tabla[1:]:

                            r0 = normalizar(str(fila[0] or ""))

                            if any(normalizar(kw) in r0 for kw in STOP_KEYWORDS):
                                break

                            filas_crudas.append(fila)

                        continue

                    if header_encontrado:

                        r0 = normalizar(str(tabla[0][0] or ""))

                        if any(normalizar(kw) in r0 for kw in STOP_KEYWORDS):
                            continue

                        if (
                            str(tabla[0][0] or "").strip() == ''
                            or str(tabla[0][0] or "").strip().isdigit()
                        ):

                            for fila in tabla:

                                rv = normalizar(str(fila[0] or ""))

                                if any(normalizar(kw) in rv for kw in STOP_KEYWORDS):
                                    break

                                filas_crudas.append(fila)

        if not header or not filas_crudas:
            return None

        obligaciones = []
        obligacion_actual = None

        for fila in filas_crudas:

            nro = str(fila[0] or "").strip()

            col1 = str(fila[1] or "").strip() if len(fila) > 1 else ""
            col2 = str(fila[2] or "").strip() if len(fila) > 2 else ""
            col3 = str(fila[3] or "").strip() if len(fila) > 3 else ""

            if nro.isdigit():

                if obligacion_actual:
                    obligaciones.append(obligacion_actual)

                obligacion_actual = [nro, col1, col2, col3]

            else:

                if obligacion_actual:

                    if col1:
                        obligacion_actual[1] += " " + col1

                    if col2:
                        obligacion_actual[2] += " " + col2

                    if col3:
                        obligacion_actual[3] += " " + col3

        if obligacion_actual:
            obligaciones.append(obligacion_actual)

        return [header] + obligaciones

    except Exception:
        return None


# ─────────────────────────────────────────────
# CONSTRUIR MAPA WORD
# ─────────────────────────────────────────────

def construir_mapa_word(doc):

    tablas = doc.tables

    mapa = {}

    i = 0

    while i < len(tablas):

        try:

            tabla = tablas[i]

            if len(tabla.rows) < 2:
                i += 1
                continue

            texto_inicio = normalizar(
                " ".join(
                    c.text
                    for fila in tabla.rows[:5]
                    for c in fila.cells
                )
            )

            if "CONTRATANTE" not in texto_inicio:
                i += 1
                continue

            nombre = ""

            for fila in tabla.rows:

                try:

                    if len(fila.cells) < 2:
                        continue

                    col0 = normalizar(fila.cells[0].text)

                    if "CONTRATISTA" in col0:

                        nombre = normalizar(fila.cells[1].text)

                        break

                except:
                    continue

            if not nombre:
                i += 1
                continue

            siguiente_persona = len(tablas)

            for j in range(i + 1, len(tablas)):

                try:

                    t2 = tablas[j]

                    if len(t2.rows) < 2:
                        continue

                    txt = normalizar(
                        " ".join(
                            c.text
                            for fila in t2.rows[:3]
                            for c in fila.cells
                        )
                    )

                    if "CONTRATANTE" in txt:

                        siguiente_persona = j
                        break

                except:
                    continue

            tablas_obligaciones = []

            for j in range(i + 1, siguiente_persona):

                try:

                    t = tablas[j]

                    if len(t.rows) == 0:
                        continue

                    texto_tabla = normalizar(
                        " ".join(
                            c.text
                            for fila in t.rows[:5]
                            for c in fila.cells
                        )
                    )

                    EXCLUIR = [
                        'CONTRATISTA APORTA',
                        'JUDICIALES',
                        'VIGENCIA',
                        'COBRADO',
                        'PLANILLA',
                        'AMPARO',
                        'SALUD',
                        'PENSION',
                        'ARL'
                    ]

                    if any(e in texto_tabla for e in EXCLUIR):
                        continue

                    es_tabla_obligacion = False

                    if (
                        "OBLIGACION" in texto_tabla
                        or "ACCIONES" in texto_tabla
                        or "EVIDENCIAS" in texto_tabla
                    ):

                        es_tabla_obligacion = True

                    else:

                        for fila in t.rows[:5]:

                            try:

                                if len(fila.cells) == 0:
                                    continue

                                txt0 = normalizar(fila.cells[0].text)

                                if re.fullmatch(r'(1[0-3]|[1-9])', txt0):

                                    es_tabla_obligacion = True
                                    break

                            except:
                                continue

                    if es_tabla_obligacion:
                        tablas_obligaciones.append(j)

                except:
                    continue

            if tablas_obligaciones:
                mapa[nombre] = tablas_obligaciones

            i = siguiente_persona

        except Exception:
            i += 1
            continue

    return mapa


# ─────────────────────────────────────────────
# REEMPLAZAR TABLAS
# ─────────────────────────────────────────────

def reemplazar_tablas_obligaciones(doc, indices_tablas_word, datos_pdf):

    tablas = doc.tables

    tabla_destino = tablas[indices_tablas_word[0]]

    idx_enc = 0

    for i, fila in enumerate(tabla_destino.rows):

        texto = normalizar(
            " ".join(c.text for c in fila.cells)
        )

        if (
            "OBLIGACION" in texto
            or "ACCIONES" in texto
            or "EVIDENCIAS" in texto
        ):
            idx_enc = i
            break

    filas_borrar = list(range(idx_enc + 1, len(tabla_destino.rows)))

    for fi in reversed(filas_borrar):

        tabla_destino._element.remove(
            tabla_destino.rows[fi]._tr
        )

    for fila_pdf in datos_pdf[1:]:

        nueva_fila = tabla_destino.add_row().cells

        for j in range(min(len(fila_pdf), len(nueva_fila))):

            nueva_fila[j].text = str(fila_pdf[j] or "")

    for idx in reversed(indices_tablas_word[1:]):

        try:

            tabla_extra = tablas[idx]

            tabla_extra._element.getparent().remove(
                tabla_extra._element
            )

        except:
            pass


# ─────────────────────────────────────────────
# INTERFAZ
# ─────────────────────────────────────────────

st.markdown('<div class="bloque">', unsafe_allow_html=True)

col1, col2 = st.columns(2)

with col1:

    archivos_pdf = st.file_uploader(
        "📄 Subir PDFs",
        type=["pdf"],
        accept_multiple_files=True
    )

with col2:

    archivo_word = st.file_uploader(
        "📋 Subir Word combinado",
        type=["docx"]
    )

st.markdown('</div>', unsafe_allow_html=True)

st.write("---")

# ─────────────────────────────────────────────
# PROCESAR
# ─────────────────────────────────────────────

if archivos_pdf and archivo_word:

    st.markdown("""
    <div class="metric-card">
        <h3 style='color:#00843D;'>✅ Archivos cargados correctamente</h3>
        <p>Listo para iniciar procesamiento automático</p>
    </div>
    """, unsafe_allow_html=True)

    st.write("")

    if st.button("🚀 Procesar documentos"):

        reporte = []

        procesados = 0
        errores = 0

        no_encontrados = []

        doc = Document(archivo_word)

        mapa_word = construir_mapa_word(doc)

        progreso = st.progress(0)

        total = len(archivos_pdf)

        for idx, pdf in enumerate(archivos_pdf):

            try:

                nombre = extraer_nombre_pdf(pdf)

                if not nombre:

                    reporte.append({
                        "PDF": pdf.name,
                        "Estado": "ERROR",
                        "Detalle": "No se encontró nombre"
                    })

                    errores += 1

                    progreso.progress((idx + 1) / total)

                    continue

                tabla_pdf = extraer_tabla_obligaciones_pdf(pdf)

                if not tabla_pdf:

                    reporte.append({
                        "PDF": pdf.name,
                        "Estado": "ERROR",
                        "Detalle": "No se encontró tabla PDF"
                    })

                    errores += 1

                    progreso.progress((idx + 1) / total)

                    continue

                if nombre not in mapa_word:

                    reporte.append({
                        "PDF": pdf.name,
                        "Estado": "ERROR",
                        "Detalle": f"No encontrado en Word: {nombre}"
                    })

                    no_encontrados.append(nombre)

                    errores += 1

                    progreso.progress((idx + 1) / total)

                    continue

                indices = mapa_word[nombre]

                reemplazar_tablas_obligaciones(
                    doc,
                    indices,
                    tabla_pdf
                )

                procesados += 1

                reporte.append({
                    "PDF": pdf.name,
                    "Estado": "OK",
                    "Detalle": f"{nombre} | tablas eliminadas: {len(indices)}"
                })

            except Exception as e:

                errores += 1

                reporte.append({
                    "PDF": pdf.name,
                    "Estado": "ERROR",
                    "Detalle": str(e)
                })

            progreso.progress((idx + 1) / total)

        # ─────────────────────────────
        # GUARDAR WORD
        # ─────────────────────────────

        output = BytesIO()

        doc.save(output)

        output.seek(0)

        st.write("---")

        col_ok, col_err = st.columns(2)

        with col_ok:
            st.success(f"✅ Procesados correctamente: {procesados}")

        with col_err:
            st.error(f"❌ Errores encontrados: {errores}")

        df = pd.DataFrame(reporte)

        st.subheader("📊 Reporte")

        st.dataframe(df, use_container_width=True)

        if no_encontrados:

            st.write("---")

            st.error("⚠ Personas no encontradas:")

            for p in no_encontrados:
                st.write(f"• {p}")

        st.write("---")

        st.download_button(
            label="⬇ Descargar Word Final",
            data=output,
            file_name="INFORME_FINAL.docx",
            mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document"
        )

else:

    st.info(
        "📂 Sube los PDFs y el Word combinado para comenzar."
    )