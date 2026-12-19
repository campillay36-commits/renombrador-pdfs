import io
import os
import re
import zipfile
import openpyxl
import streamlit as st

st.set_page_config(page_title="Renombrador de PDFs", page_icon="📄", layout="centered")

st.title("📄 Renombrador de PDFs con Control de Errores")
st.write("Sube tu archivo Excel y los PDFs (sueltos o en un .zip) para renombrarlos según su Repertorio.")

archivo_excel = st.file_uploader("1. Seleccionar archivo Excel (.xlsx)", type=["xlsx"])
archivos_subidos = st.file_uploader(
    "2. Seleccionar PDFs o un archivo .ZIP con los PDFs",
    type=["pdf", "zip"],
    accept_multiple_files=True
)

if st.button("📥 RENOMBRAR ARCHIVOS", type="primary", use_container_width=True):
    if not archivo_excel or not archivos_subidos:
        st.warning("⚠️ Por favor, sube el archivo Excel y al menos un PDF o archivo ZIP.")
    else:
        try:
            wb = openpyxl.load_workbook(archivo_excel, data_only=True)
            ws = wb.active

            encabezados = [str(cell.value).strip() if cell.value is not None else "" for cell in ws[1]]
            idx_op = None
            idx_rep = None

            for i, nombre_col in enumerate(encabezados):
                col_lower = nombre_col.lower()
                if "operacion" in col_lower or "operación" in col_lower:
                    idx_op = i
                if "repertorio" in col_lower:
                    idx_rep = i

            if idx_op is None or idx_rep is None:
                st.error("❌ Error de Columnas: No se encontraron las columnas 'Operación' y 'Repertorio' en la primera fila.")
                st.stop()

            mapa_renombrado = {}
            for row in ws.iter_rows(min_row=2, values_only=True):
                val_op = row[idx_op]
                val_rep = row[idx_rep]
                if val_op is not None and val_rep is not None:
                    op_str = re.sub(r'\.0$', '', str(val_op).strip())
                    rep_str = re.sub(r'\.0$', '', str(val_rep).strip())
                    if op_str and rep_str and op_str.lower() != "none" and rep_str.lower() != "none":
                        mapa_renombrado[op_str] = rep_str

            # Extraer todos los PDFs (ya sean sueltos o dentro de un ZIP)
            lista_pdfs = []
            for item in archivos_subidos:
                if item.name.lower().endswith(".pdf"):
                    lista_pdfs.append((item.name, item.read()))
                elif item.name.lower().endswith(".zip"):
                    with zipfile.ZipFile(item, "r") as zf:
                        for nombre_interno in zf.namelist():
                            if nombre_interno.lower().endswith(".pdf") and not nombre_interno.startswith("__MACOSX"):
                                nombre_base = os.path.basename(nombre_interno)
                                if nombre_base:
                                    lista_pdfs.append((nombre_base, zf.read(nombre_interno)))

            if not lista_pdfs:
                st.warning("⚠️ No se encontraron archivos PDF válidos en lo que subiste.")
                st.stop()

            operaciones_encontradas_en_pdf = set()
            conteo_renombrados = 0
            nombres_usados = set()

            zip_buffer = io.BytesIO()
            with zipfile.ZipFile(zip_buffer, "w", zipfile.ZIP_DEFLATED) as zip_salida:
                for nombre_archivo, contenido_bytes in lista_pdfs:
                    numeros_en_nombre = re.findall(r'\d+', nombre_archivo)
                    repertorio_encontrado = None
                    operacion_detectada = None

                    for num_pdf in numeros_en_nombre:
                        num_pdf_limpio = str(int(num_pdf)) if num_pdf.isdigit() else num_pdf

                        if num_pdf in mapa_renombrado:
                            repertorio_encontrado = mapa_renombrado[num_pdf]
                            operacion_detectada = num_pdf
                            break
                        elif num_pdf_limpio in mapa_renombrado:
                            repertorio_encontrado = mapa_renombrado[num_pdf_limpio]
                            operacion_detectada = num_pdf_limpio
                            break

                    if repertorio_encontrado:
                        nuevo_nombre = f"{repertorio_encontrado}.pdf"
                        if nuevo_nombre in nombres_usados:
                            nombre_sin_ext, ext = os.path.splitext(nuevo_nombre)
                            contador = 1
                            while f"{nombre_sin_ext}_{contador}{ext}" in nombres_usados:
                                contador += 1
                            nuevo_nombre = f"{nombre_sin_ext}_{contador}{ext}"

                        nombres_usados.add(nuevo_nombre)
                        zip_salida.writestr(nuevo_nombre, contenido_bytes)
                        conteo_renombrados += 1
                        operaciones_encontradas_en_pdf.add(operacion_detectada)

            todas_las_operaciones_excel = set(mapa_renombrado.keys())
            operaciones_faltantes = todas_las_operaciones_excel - operaciones_encontradas_en_pdf

            if operaciones_faltantes:
                lista_faltantes = sorted(list(operaciones_faltantes))
                st.warning(
                    f"⚠️ Se renombraron **{conteo_renombrados}** archivos, pero faltan **{len(lista_faltantes)}** operaciones del Excel:"
                )
                st.code("\n".join(lista_faltantes))
            else:
                st.success(
                    f"✅ ¡Perfecto! Se renombraron los **{conteo_renombrados}** archivos PDF. Coincidencia total: 100%."
                )

            if conteo_renombrados > 0:
                st.download_button(
                    label="⬇️ DESCARGAR PDFs RENOMBRADOS (.ZIP)",
                    data=zip_buffer.getvalue(),
                    file_name="PDFs_Renombrados.zip",
                    mime="application/zip",
                    use_container_width=True
                )

        except Exception as e:
            st.error(f"❌ Ocurrió un error inesperado: {str(e)}")
