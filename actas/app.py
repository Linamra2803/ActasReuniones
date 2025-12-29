from flask import Flask, render_template, request, send_file, redirect, after_this_request
import uuid
import qrcode
import base64
from io import BytesIO
from docx import Document
from docx.shared import Inches
from docx2pdf import convert
import pythoncom
import os
import tempfile
import shutil
import time

app = Flask(__name__)

# Base de datos temporal en memoria
reuniones = {}

@app.route('/')
def index():
    return render_template("index.html")


# CREAR REUNIÓN
@app.route('/crear_reunion', methods=['POST'])
def crear_reunion():
    titulo = request.form.get("titulo")
    fecha = request.form.get("fecha")
    tiempo = request.form.get("tiempo")
    lugar = request.form.get("lugar")

    reunion_id = str(uuid.uuid4())

    reuniones[reunion_id] = {
        "titulo": titulo,
        "fecha": fecha,
        "tiempo": tiempo,
        "lugar": lugar,
        "temas": "",
        "desarrollo": "",
        "asistentes": []
    }

    host = request.host
    url = f"http://{host}/reunion/{reunion_id}"

    buffer = BytesIO()
    img = qrcode.make(url)
    img.save(buffer, format="PNG")
    qr_base64 = base64.b64encode(buffer.getvalue()).decode()

    return render_template(
        "qr_generado.html",
        titulo=titulo,
        fecha=fecha,
        tiempo=tiempo,
        lugar=lugar,
        reunion_id=reunion_id,
        qr_base64=qr_base64,
        url=url
    )

# VER REUNIÓN / FORMULARIO
@app.route('/reunion/<reunion_id>')
def ver_reunion(reunion_id):
    reunion = reuniones.get(reunion_id)

    if not reunion:
        return "Reunión no encontrada", 404

    return render_template(
        "acta_formulario.html",
        reunion=reunion,
        titulo=reunion["titulo"],
        reunion_id=reunion_id,
        asistentes=reunion["asistentes"]
    )

# REGISTRAR ASISTENCIA
@app.route('/registrar_asistencia/<reunion_id>', methods=['POST'])
def registrar_asistencia(reunion_id):
    reunion = reuniones.get(reunion_id)

    if not reunion:
        return "Reunión no encontrada", 404

    reunion["asistentes"].append({
        "nombre": request.form.get("nombre"),
        "entidad": request.form.get("entidad"),
        "area": request.form.get("area"),
        "cargo": request.form.get("cargo"),
        "telefono": request.form.get("telefono"),
        "correo": request.form.get("correo"),
        "firma": request.form.get("firma")
    })

    return redirect(f"/reunion/{reunion_id}")

# GUARDAR TEMAS Y DESARROLLO
@app.route('/guardar_info_reunion/<reunion_id>', methods=['POST'])
def guardar_info_reunion(reunion_id):
    reunion = reuniones.get(reunion_id)

    if not reunion:
        return "Reunión no encontrada", 404

    reunion["temas"] = request.form.get("temas")
    reunion["desarrollo"] = request.form.get("desarrollo")

    return redirect(f"/reunion/{reunion_id}")


# REEMPLAZO DE MARCADORES EN WORD
def reemplazar_en_parrafos(parrafos, marcador, texto):
    for p in parrafos:
        if marcador in p.text:
            for run in p.runs:
                if marcador in run.text:
                    run.text = run.text.replace(marcador, texto)

def reemplazar_en_tablas(tablas, marcador, texto):
    for tabla in tablas:
        for fila in tabla.rows:
            for celda in fila.cells:
                reemplazar_en_parrafos(celda.paragraphs, marcador, texto)
                if celda.tables:
                    reemplazar_en_tablas(celda.tables, marcador, texto)

def reemplazar(documento, marcador, texto):
    reemplazar_en_parrafos(documento.paragraphs, marcador, texto)
    reemplazar_en_tablas(documento.tables, marcador, texto)

    for section in documento.sections:
        header = section.header
        reemplazar_en_parrafos(header.paragraphs, marcador, texto)
        reemplazar_en_tablas(header.tables, marcador, texto)


def convertir_docx_a_pdf(entrada, salida):
    pythoncom.CoInitialize()

    try:
        convert(entrada, salida)
    finally:
        pythoncom.CoUninitialize()
        os.system("taskkill /IM WINWORD.EXE /F")  


# GENERAR ACTA WORD
def generar_acta_word(info_reunion, asistentes):
    documento = Document("GAD-FO-025.docx")

    reemplazar(documento, "[objetivo]", info_reunion["titulo"])
    reemplazar(documento, "[fecha]", info_reunion["fecha"])
    reemplazar(documento, "[hora]", info_reunion["tiempo"])
    reemplazar(documento, "[lugar]", info_reunion["lugar"])
    reemplazar(documento, "[temas]", info_reunion["temas"])
    reemplazar(documento, "[desarrollo]", info_reunion["desarrollo"])

    tabla_asistencia = None
    for table in documento.tables:
        for row in table.rows:
            for cell in row.cells:
                if "[asistencia]" in cell.text:
                    tabla_asistencia = table
                    cell.text = ""
                    break

    for asist in asistentes:
        nueva = tabla_asistencia.add_row().cells
        nueva[0].text = asist["nombre"]
        nueva[1].text = asist["entidad"]
        nueva[2].text = asist["area"]
        nueva[3].text = asist["cargo"]
        nueva[4].text = asist["telefono"]
        nueva[5].text = asist["correo"]

        firma = asist["firma"]
        if firma and "," in firma:
            try:
                firma_bytes = base64.b64decode(firma.split(",")[1])
                stream = BytesIO(firma_bytes)
                run = nueva[6].add_paragraph().add_run()
                run.add_picture(stream, width=Inches(1.2))
            except:
                nueva[6].text = "Error"
        else:
            nueva[6].text = "—"

    temp_dir = tempfile.mkdtemp()

    docx_path = os.path.join(temp_dir, "acta.docx")
    pdf_path = os.path.join(temp_dir, "acta.pdf")

    documento.save(docx_path)

    convertir_docx_a_pdf(docx_path, pdf_path)

    return pdf_path, temp_dir

# DESCARGAR ACTA
@app.route("/descargar_acta/<reunion_id>")
def descargar_acta(reunion_id):

    reunion = reuniones.get(reunion_id)
    if not reunion:
        return "Reunión no encontrada", 404

    archivo_pdf, temp_dir = generar_acta_word(reunion, reunion["asistentes"])

    @after_this_request
    def limpiar(response):
        try:
            time.sleep(2)
            shutil.rmtree(temp_dir, ignore_errors=True)
        except Exception as e:
            print("Error limpiando temporales:", e)
        return response

    return send_file(
        archivo_pdf,
        as_attachment=True,
        download_name=f"Acta_{reunion['fecha']}.pdf"
    )

if __name__ == "__main__":
    app.run(use_reloader=False, host="0.0.0.0")

