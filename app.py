import streamlit as st
import os
import re
import zipfile
import shutil
import pdfplumber
import fitz  # PyMuPDF
import pandas as pd
import openpyxl
from datetime import datetime
import pytesseract
from PIL import Image
import io

# Configuración visual de la página web
st.set_page_config(page_title="Organizador de Facturas", page_icon="🧾", layout="centered")

st.title("🧾 Organizador Avanzado de Facturas")
st.subheader("Control de Proveedores - Carmona")
st.write("Sube tus PDFs y tu plantilla para ordenarlos por fecha y rellenar tu Excel automáticamente.")

# Filtros de exclusión configurados
NOMBRES_PROPIOS = ["HÉCTOR CARMONA", "HECTOR CARMONA", "CRISTÓBAL CARMONA", "CRISTOBAL CARMONA"]
CIFS_A_EXCLUIR = ["77755195S", "74435481Y"]

def extraer_texto_de_pdf(pdf_bytes):
    texto = ""
    with pdfplumber.open(io.BytesIO(pdf_bytes)) as pdf:
        for pagina in pdf.pages:
            texto_pag = pagina.extract_text()
            if texto_pag:
                texto += texto_pag + "\n"
                
    if len(texto.strip()) < 50:
        try:
            doc = fitz.open(stream=pdf_bytes, filetype="pdf")
            for pagina in doc:
                pix = pagina.get_pixmap(matrix=fitz.Matrix(2, 2))
                imagen_data = pix.tobytes("png")
                img = Image.open(io.BytesIO(imagen_data))
                texto += pytesseract.image_to_string(img, lang='spa') + "\n"
            doc.close()
        except Exception as e:
            st.error(f"Error al procesar una factura escaneada: {e}")
            
    return texto

def procesar_datos_factura(texto):
    lineas = texto.split('\n')
    
    patron_fecha = re.search(r'(\d{2}[-/]\d{2}[-/]\d{4})', texto)
    fecha_factura = None
    if patron_fecha:
        try:
            fecha_factura = datetime.strptime(patron_fecha.group(1).replace('-', '/'), '%d/%m/%Y')
        except ValueError:
            pass
    if not fecha_factura:
        fecha_factura = datetime(1970, 1, 1)

    empresa_detectada = "No encontrado"
    for nombre in NOMBRES_PROPIOS:
        if nombre.lower() in texto.lower():
            empresa_detectada = "HÉCTOR CARMONA" if "hector" in nombre.lower() else "CRISTÓBAL CARMONA"
            break

    cif_final = "No encontrado"
    patron_cif_general = r'([ABCDEFGHJKLMNPQRSUVW]\d{8}|\d{8}[A-Z])'
    todos_cifs = re.findall(patron_cif_general, texto, re.IGNORECASE)
    for c in todos_cifs:
        if c.upper() not in CIFS_A_EXCLUIR:
            cif_final = c.upper()
            break

    num_factura_proveedor = "No encontrado"
    for linea in lineas:
        if re.search(r'(factura|nº|numero|num\.|fact\.)', linea, re.IGNORECASE) and not re.search(r'(fecha|total|vencimiento|cliente)', linea, re.IGNORECASE):
            match_num = re.search(r'(?:factura|nº|n|num|fact|número)[:.\s\-]*([A-Z0-9/\-_]+)', linea, re.IGNORECASE)
            if match_num:
                cand = match_num.group(1).strip()
                if len(cand) > 2 and not cand.isdigit() and '/' in cand or len(cand) >= 3:
                    num_factura_proveedor = cand
                    break

    patron_base = re.search(r'(?:Base Imponible|Base|Neto|Suma Base).*?(\d+[\.,]\d{2})', texto, re.IGNORECASE)
    base_imponible = patron_base.group(1) if patron_base else "0,00"

    return {
        "fecha": fecha_factura,
        "empresa": empresa_detectada,
        "cif": cif_final,
        "num_fact_prov": num_factura_proveedor,
        "base_imponible": base_imponible
    }

# --- DISEÑO DE LA WEB ---
plantilla_subida = st.file_uploader("1️⃣ Sube tu archivo 'plantilla.xlsx'", type=["xlsx"])
pdfs_subidos = st.file_uploader("2️⃣ Sube todas tus facturas PDF (puedes arrastrar varias juntas)", type=["pdf"], accept_multiple_files=True)
numero_inicial = st.number_input("3️⃣ Introduce el número correlativo inicial:", min_value=1, value=100, step=1)

if st.button("🚀 Procesar Facturas y Rellenar Excel"):
    if not plantilla_subida:
        st.error("Por favor, sube primero tu archivo 'plantilla.xlsx'.")
    elif not pdfs_subidos:
        st.error("Por favor, sube al menos una factura PDF.")
    else:
        with st.spinner("Leyendo facturas y aplicando ojo artificial (OCR) si es necesario..."):
            facturas_procesadas = []
            for pdf_archivo in pdfs_subidos:
                pdf_bytes = pdf_archivo.read()
                texto_extraido = extraer_texto_de_pdf(pdf_bytes)
                datos = procesar_datos_factura(texto_extraido)
                datos["nombre_original"] = pdf_archivo.name
                datos["contenido"] = pdf_bytes
                facturas_procesadas.append(datos)
                
            facturas_procesadas.sort(key=lambda x: x["fecha"])
            
            wb = openpyxl.load_workbook(io.BytesIO(plantilla_subida.read()))
            hoja = wb.active
            fila_actual = 2
            numero_actual = int(numero_inicial)
            
            carpeta_salida = "Facturas_Renombradas"
            if os.path.exists(carpeta_salida):
                shutil.rmtree(carpeta_salida)
            os.makedirs(carpeta_salida, exist_ok=True)
            
            for factura in facturas_procesadas:
                nuevo_nombre_archivo = f"{numero_actual}.pdf"
                nombre_excel_limpio = str(numero_actual)
                
                with open(os.path.join(carpeta_salida, nuevo_nombre_archivo), "wb") as f_out:
                    f_out.write(factura["contenido"])
                
                fecha_str = factura["fecha"].strftime('%d/%m/%Y') if factura["fecha"] != datetime(1970, 1, 1) else "No encontrada"
                
                hoja.cell(row=fila_actual, column=1, value=nombre_excel_limpio)
                hoja.cell(row=fila_actual, column=2, value=factura["empresa"])
                hoja.cell(row=fila_actual, column=4, value=fecha_str)
                hoja.cell(row=fila_actual, column=6, value=factura["num_fact_prov"])
                hoja.cell(row=fila_actual, column=7, value=factura["cif"])
                hoja.cell(row=fila_actual, column=9, value=factura["base_imponible"])
                
                fila_actual += 1
                numero_actual += 1
                
            excel_data = io.BytesIO()
            wb.save(excel_data)
            excel_data.seek(0)
            
            zip_buffer = io.BytesIO()
            with zipfile.ZipFile(zip_buffer, 'w', zipfile.ZIP_DEFLATED) as zipf:
                zipf.writestr("Listado_Facturas.xlsx", excel_data.getvalue())
                for raiz, dirs, archivos_salida in os.walk(carpeta_salida):
                    for archivo_salida in archivos_salida:
                        ruta_completa = os.path.join(raiz, archivo_salida)
                        zipf.write(ruta_completa, os.path.join(carpeta_salida, archivo_salida))
            
            zip_buffer.seek(0)
            st.success("¡Todo procesado correctamente! 🎉")
            st.download_button(
                label="📥 DESCARGAR ARCHIVO COMPRIMIDO (.ZIP)",
                data=zip_buffer,
                file_name="Facturas_Y_Listado_Completo.zip",
                mime="application/zip"
            )
            shutil.rmtree(carpeta_salida)
