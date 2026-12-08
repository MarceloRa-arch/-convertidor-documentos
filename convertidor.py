import streamlit as st
import pymupdf4llm
import pypandoc
import tempfile
import zipfile
import io
import os
from datetime import date
from docx import Document
from docx.shared import Pt, RGBColor, Inches
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import nsdecls, qn
from docx.enum.table import WD_TABLE_ALIGNMENT, WD_ALIGN_VERTICAL
from docx.enum.text import WD_ALIGN_PARAGRAPH

# Asegurar que el motor de Pandoc esté disponible
try:
    pypandoc.get_pandoc_version()
except OSError:
    pypandoc.download_pandoc()


def aplicar_bordes_tabla(table, color="BFBFBF"):
    """Agrega bordes limpios a toda la tabla mediante XML."""
    tblPr = table._tbl.tblPr
    borders = parse_xml(
        f'<w:tblBorders {nsdecls("w")}>'
        f'  <w:top w:val="single" w:sz="6" w:space="0" w:color="{color}"/>'
        f'  <w:bottom w:val="single" w:sz="6" w:space="0" w:color="{color}"/>'
        f'  <w:left w:val="single" w:sz="6" w:space="0" w:color="{color}"/>'
        f'  <w:right w:val="single" w:sz="6" w:space="0" w:color="{color}"/>'
        f'  <w:insideH w:val="single" w:sz="4" w:space="0" w:color="{color}"/>'
        f'  <w:insideV w:val="single" w:sz="4" w:space="0" w:color="{color}"/>'
        f'</w:tblBorders>'
    )
    tblPr.append(borders)


def quitar_bordes_tabla(table):
    """Elimina todos los bordes de una tabla (usado en la carátula)."""
    tblPr = table._tbl.tblPr
    borders = parse_xml(
        f'<w:tblBorders {nsdecls("w")}>'
        f'  <w:top w:val="none" w:sz="0" w:space="0" w:color="auto"/>'
        f'  <w:bottom w:val="none" w:sz="0" w:space="0" w:color="auto"/>'
        f'  <w:left w:val="none" w:sz="0" w:space="0" w:color="auto"/>'
        f'  <w:right w:val="none" w:sz="0" w:space="0" w:color="auto"/>'
        f'  <w:insideH w:val="none" w:sz="0" w:space="0" w:color="auto"/>'
        f'  <w:insideV w:val="none" w:sz="0" w:space="0" w:color="auto"/>'
        f'</w:tblBorders>'
    )
    tblPr.append(borders)


def agregar_margenes_celda(cell, top=100, bottom=100, left=140, right=140):
    """Agrega espacio interno (padding) a cada celda para mejorar la legibilidad."""
    tcPr = cell._tc.get_or_add_tcPr()
    tcMar = OxmlElement("w:tcMar")
    for lado, valor in [("top", top), ("bottom", bottom), ("left", left), ("right", right)]:
        nodo = OxmlElement(f"w:{lado}")
        nodo.set(qn("w:w"), str(valor))
        nodo.set(qn("w:type"), "dxa")
        tcMar.append(nodo)
    tcPr.append(tcMar)


def colorear_celda(cell, color_hex):
    """Aplica color de fondo a una celda."""
    shading = parse_xml(f'<w:shd {nsdecls("w")} w:fill="{color_hex}"/>')
    cell._tc.get_or_add_tcPr().append(shading)


def formatear_tablas_word(ruta_docx):
    """Ordena y da formato profesional a todas las tablas del contenido Word."""
    doc = Document(ruta_docx)

    for table in doc.tables:
        table.alignment = WD_TABLE_ALIGNMENT.CENTER
        table.autofit = True
        aplicar_bordes_tabla(table, color="C5D0DC")

        for i, row in enumerate(table.rows):
            trPr = row._tr.get_or_add_trPr()
            trPr.append(OxmlElement("w:cantSplit"))

            if i == 0:
                trPr.append(OxmlElement("w:tblHeader"))

            for cell in row.cells:
                agregar_margenes_celda(cell)

                if i == 0:
                    colorear_celda(cell, "1F4E79")
                    for p in cell.paragraphs:
                        for run in p.runs:
                            run.bold = True
                            run.font.color.rgb = RGBColor(255, 255, 255)
                            run.font.size = Pt(10)
                else:
                    if i % 2 == 0:
                        colorear_celda(cell, "F2F6FA")
                    for p in cell.paragraphs:
                        for run in p.runs:
                            run.font.size = Pt(10)

    doc.save(ruta_docx)


def agregar_caratula_word(ruta_docx, datos, logo_izq_bytes=None, logo_der_bytes=None):
    """Inserta una carátula personalizable al inicio del documento Word."""
    doc = Document(ruta_docx)
    body = doc.element.body
    primer_elemento = body[0] if len(body) > 0 else None
    elementos_caratula = []

    def crear_parrafo_centrado(texto, size=12, bold=True, space_before=0, space_after=6):
        p = doc.add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p.paragraph_format.space_before = Pt(space_before)
        p.paragraph_format.space_after = Pt(space_after)
        run = p.add_run(texto)
        run.bold = bold
        run.font.name = "Times New Roman"
        run.font.size = Pt(size)
        run.font.color.rgb = RGBColor(0, 0, 0)
        elementos_caratula.append(p._p)
        return p

    # 1. Encabezado institucional
    crear_parrafo_centrado(datos["universidad"], size=12, bold=True, space_before=6, space_after=6)
    crear_parrafo_centrado(datos["escuela"], size=12, bold=True, space_before=0, space_after=18)

    # 2. Logos lado a lado (tabla invisible de 1x2)
    if logo_izq_bytes or logo_der_bytes:
        tbl_logos = doc.add_table(rows=1, cols=2)
        tbl_logos.alignment = WD_TABLE_ALIGNMENT.CENTER
        quitar_bordes_tabla(tbl_logos)

        celda_izq, celda_der = tbl_logos.rows[0].cells
        celda_izq.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
        celda_der.vertical_alignment = WD_ALIGN_VERTICAL.CENTER

        if logo_izq_bytes:
            p_izq = celda_izq.paragraphs[0]
            p_izq.alignment = WD_ALIGN_PARAGRAPH.CENTER
            p_izq.add_run().add_picture(io.BytesIO(logo_izq_bytes), width=Inches(1.8))

        if logo_der_bytes:
            p_der = celda_der.paragraphs[0]
            p_der.alignment = WD_ALIGN_PARAGRAPH.CENTER
            p_der.add_run().add_picture(io.BytesIO(logo_der_bytes), width=Inches(1.8))

        elementos_caratula.append(tbl_logos._tbl)

    # 3. Título del trabajo
    crear_parrafo_centrado(datos["titulo"], size=12, bold=True, space_before=28, space_after=24)

    # 4. Tabla de datos académicos (sin bordes)
    filas_datos = [
        ("Asignatura", datos["asignatura"], True),
        ("Semestre académico", datos["semestre"], False),
        ("Ciclo", datos["ciclo"], False),
        ("Docente", datos["docente"], False),
        ("Estudiante(s)", datos["estudiantes"], False),
        ("Fecha", datos["fecha"], False),
    ]

    tbl_info = doc.add_table(rows=len(filas_datos), cols=2)
    tbl_info.alignment = WD_TABLE_ALIGNMENT.CENTER
    quitar_bordes_tabla(tbl_info)

    for idx, (etiqueta, valor, valor_en_negrita) in enumerate(filas_datos):
        c_etiq, c_val = tbl_info.rows[idx].cells
        c_etiq.width = Inches(2.2)
        c_val.width = Inches(3.3)
        agregar_margenes_celda(c_etiq, top=80, bottom=80, left=100, right=100)
        agregar_margenes_celda(c_val, top=80, bottom=80, left=100, right=100)

        p_e = c_etiq.paragraphs[0]
        p_e.paragraph_format.space_after = Pt(2)
        r_e = p_e.add_run(etiqueta)
        r_e.bold = True
        r_e.font.name = "Times New Roman"
        r_e.font.size = Pt(11)

        p_v = c_val.paragraphs[0]
        p_v.paragraph_format.space_after = Pt(2)
        r_v = p_v.add_run(valor)
        r_v.bold = valor_en_negrita
        r_v.font.name = "Times New Roman"
        r_v.font.size = Pt(11)

    elementos_caratula.append(tbl_info._tbl)

    # 5. Salto de página al final de la carátula
    p_salto = doc.add_paragraph()
    p_salto.add_run().add_break()  # Salto de página (WD_BREAK.PAGE)
    p_salto.runs[0]._r.clear()
    br = OxmlElement("w:br")
    br.set(qn("w:type"), "page")
    p_salto.runs[0]._r.append(br)
    elementos_caratula.append(p_salto._p)

    # Mover toda la carátula al principio del documento
    if primer_elemento is not None:
        for el in elementos_caratula:
            primer_elemento.addprevious(el)

    doc.save(ruta_docx)


def buscar_archivo_md(carpeta_raiz):
    """Busca el primer archivo .md dentro de una carpeta descomprimida (ignorando __MACOSX)."""
    for root, dirs, files in os.walk(carpeta_raiz):
        dirs[:] = [d for d in dirs if not d.startswith("__MACOSX") and not d.startswith(".")]
        for file in sorted(files):
            if file.lower().endswith(".md") and not file.startswith("._"):
                return os.path.join(root, file)
    return None


def cargar_logo_local(nombre_archivo):
    """Carga un logo local si existe junto a convertidor.py."""
    ruta = os.path.join(os.path.dirname(os.path.abspath(__file__)), nombre_archivo)
    if os.path.exists(ruta):
        with open(ruta, "rb") as f:
            return f.read()
    return None


st.set_page_config(page_title="Herramientas de Documentos", page_icon="🔄", layout="centered")

# --- MENÚ LATERAL ---
st.sidebar.title("⚙️ Menú de Herramientas")
opcion = st.sidebar.radio(
    "Selecciona el convertidor:",
    ["PDF a Markdown (con imágenes)", "Markdown a Word"]
)

st.sidebar.markdown("---")
st.sidebar.info("Desarrollado con Streamlit, PyMuPDF4LLM, Pandoc y python-docx.")

# --- HERRAMIENTA 1: PDF a Markdown con imágenes ---
if opcion == "PDF a Markdown (con imágenes)":
    st.title("📄 PDF a Markdown con Imágenes")
    st.write("Extrae el texto y las imágenes de un PDF en un paquete ZIP listo para usar.")

    archivo_pdf = st.file_uploader("Sube tu archivo PDF", type=["pdf"])
    incluir_imagenes = st.checkbox("Extraer y adjuntar imágenes del PDF", value=True)

    if archivo_pdf is not None:
        nombre_base = os.path.splitext(archivo_pdf.name)[0]

        with tempfile.TemporaryDirectory() as tmp_dir:
            ruta_pdf = os.path.join(tmp_dir, archivo_pdf.name)
            with open(ruta_pdf, "wb") as f:
                f.write(archivo_pdf.read())

            with st.spinner("Convirtiendo el documento y extrayendo imágenes..."):
                if incluir_imagenes:
                    carpeta_imagenes = os.path.join(tmp_dir, "imagenes")
                    os.makedirs(carpeta_imagenes, exist_ok=True)

                    md_text = pymupdf4llm.to_markdown(
                        ruta_pdf,
                        write_images=True,
                        image_path=carpeta_imagenes,
                        image_format="png"
                    )

                    md_text = md_text.replace(carpeta_imagenes, "imagenes")
                    md_text = md_text.replace(carpeta_imagenes.replace("\\", "/"), "imagenes")

                    zip_buffer = io.BytesIO()
                    imagenes_extraidas = sorted(os.listdir(carpeta_imagenes))

                    with zipfile.ZipFile(zip_buffer, "w", zipfile.ZIP_DEFLATED) as zf:
                        zf.writestr(f"{nombre_base}.md", md_text.encode("utf-8"))
                        for img in imagenes_extraidas:
                            ruta_img = os.path.join(carpeta_imagenes, img)
                            zf.write(ruta_img, arcname=os.path.join("imagenes", img))

                    zip_buffer.seek(0)

                    st.success(f"¡Conversión exitosa! Se extrajeron {len(imagenes_extraidas)} imágenes.")
                    st.download_button(
                        label="⬇️ Descargar paquete (.zip con Markdown e imágenes)",
                        data=zip_buffer,
                        file_name=f"{nombre_base}_markdown.zip",
                        mime="application/zip"
                    )
                else:
                    md_text = pymupdf4llm.to_markdown(ruta_pdf)
                    st.success("¡Conversión exitosa!")
                    st.download_button(
                        label="⬇️ Descargar archivo Markdown (.md)",
                        data=md_text,
                        file_name=f"{nombre_base}.md",
                        mime="text/markdown"
                    )

                with st.expander("Ver vista previa del Markdown"):
                    st.code(md_text, language="markdown")

# --- HERRAMIENTA 2: Markdown a Word (con ZIP, tablas y carátula editable) ---
elif opcion == "Markdown a Word":
    st.title("📝 Markdown a Word")
    st.write("Sube un archivo `.md` o un paquete `.zip` (con su carpeta de imágenes) para generar un Word con carátula y tablas formateadas.")

    archivo_subido = st.file_uploader("Selecciona tu archivo (.md o .zip)", type=["md", "zip"])

    col_opt1, col_opt2 = st.columns(2)
    with col_opt1:
        mejorar_tablas = st.checkbox("Aplicar formato profesional a las tablas", value=True)
    with col_opt2:
        incluir_caratula = st.checkbox("Agregar carátula al inicio", value=True)

    datos_caratula = {}
    logo_izq_bytes = cargar_logo_local("logo_uac.png")
    logo_der_bytes = cargar_logo_local("logo_sistemas.png")

    if incluir_caratula:
        with st.expander("🎓 Editar datos de la carátula", expanded=True):
            datos_caratula["universidad"] = st.text_input(
                "Universidad y Facultad",
                value="UNIVERSIDAD ANDINA DEL CUSCO FACULTAD DE INGENIERÍA Y ARQUITECTURA"
            )
            datos_caratula["escuela"] = st.text_input(
                "Escuela Profesional",
                value="ESCUELA PROFESIONAL DE INGENIERÍA DE SISTEMAS"
            )
            datos_caratula["titulo"] = st.text_input(
                "Título del trabajo",
                value="GUÍA DE APLICACIÓN N.º 13 — RESUELTA"
            )

            c1, c2 = st.columns(2)
            with c1:
                datos_caratula["asignatura"] = st.text_input("Asignatura", value="Matemática Discreta")
                datos_caratula["semestre"] = st.text_input("Semestre académico", value="2026-II")
                datos_caratula["ciclo"] = st.text_input("Ciclo", value="IV")
            with c2:
                datos_caratula["docente"] = st.text_input("Docente", value="Yessenia Bernales Guzmán")
                meses = ["ENE", "FEB", "MAR", "ABR", "MAY", "JUN", "JUL", "AGO", "SEP", "OCT", "NOV", "DIC"]
                hoy = date.today()
                fecha_default = f"{hoy.day} {meses[hoy.month - 1]} {hoy.year}"
                datos_caratula["fecha"] = st.text_input("Fecha", value=fecha_default)

            datos_caratula["estudiantes"] = st.text_area(
                "Estudiante(s) (uno por línea)",
                value="Marcelo Benjhamin Rios Arce\nWilly Antony Salas Cohaguila",
                height=80
            )

            st.markdown("**Logos de la carátula** *(opcional si ya guardaste `logo_uac.png` y `logo_sistemas.png` en la carpeta)*")
            cl1, cl2 = st.columns(2)
            with cl1:
                up_izq = st.file_uploader("Logo izquierdo (UAC)", type=["png", "jpg", "jpeg"], key="logo_izq")
                if up_izq is not None:
                    logo_izq_bytes = up_izq.read()
                elif logo_izq_bytes:
                    st.caption("✅ `logo_uac.png` cargado automáticamente.")
            with cl2:
                up_der = st.file_uploader("Logo derecho (Escuela)", type=["png", "jpg", "jpeg"], key="logo_der")
                if up_der is not None:
                    logo_der_bytes = up_der.read()
                elif logo_der_bytes:
                    st.caption("✅ `logo_sistemas.png` cargado automáticamente.")

    if archivo_subido is not None:
        if st.button("🚀 Convertir a Word", type="primary"):
            nombre_base = os.path.splitext(archivo_subido.name)[0]
            es_zip = archivo_subido.name.lower().endswith(".zip")

            with tempfile.TemporaryDirectory() as tmp_dir:
                if es_zip:
                    ruta_zip = os.path.join(tmp_dir, archivo_subido.name)
                    with open(ruta_zip, "wb") as f:
                        f.write(archivo_subido.read())

                    with zipfile.ZipFile(ruta_zip, "r") as zf:
                        zf.extractall(tmp_dir)

                    ruta_md = buscar_archivo_md(tmp_dir)
                    if not ruta_md:
                        st.error("No se encontró ningún archivo `.md` dentro del ZIP.")
                        st.stop()

                    nombre_base = os.path.splitext(os.path.basename(ruta_md))[0]
                    directorio_md = os.path.dirname(ruta_md)
                    rutas_recursos = f"{directorio_md}{os.pathsep}{tmp_dir}"
                else:
                    ruta_md = os.path.join(tmp_dir, archivo_subido.name)
                    with open(ruta_md, "wb") as f:
                        f.write(archivo_subido.read())
                    rutas_recursos = tmp_dir

                ruta_docx = os.path.join(tmp_dir, f"{nombre_base}.docx")

                with st.spinner("Generando documento de Word..."):
                    pypandoc.convert_file(
                        ruta_md,
                        "docx",
                        format="markdown+pipe_tables+grid_tables+multiline_tables+simple_tables",
                        outputfile=ruta_docx,
                        extra_args=[f"--resource-path={rutas_recursos}"]
                    )

                    # Primero formatear las tablas del contenido (para no afectar la carátula)
                    if mejorar_tablas:
                        formatear_tablas_word(ruta_docx)

                    # Luego insertar la carátula al principio del documento
                    if incluir_caratula:
                        agregar_caratula_word(
                            ruta_docx,
                            datos_caratula,
                            logo_izq_bytes=logo_izq_bytes,
                            logo_der_bytes=logo_der_bytes
                        )

                    with open(ruta_docx, "rb") as f:
                        docx_data = f.read()

                st.success("¡Documento listo!")
                st.download_button(
                    label="⬇️ Descargar archivo Word (.docx)",
                    data=docx_data,
                    file_name=f"{nombre_base}.docx",
                    mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document"
                )
