import io
import json
import os
import secrets
from datetime import date
from functools import wraps
from pathlib import Path
from uuid import uuid4

from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.shared import Inches
from flask import Flask, jsonify, render_template, request, send_file, session
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill
import psycopg
from psycopg.rows import dict_row
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.table import Table, TableStyleInfo


app = Flask(__name__)
app.secret_key = os.environ.get("SECRET_KEY") or secrets.token_hex(32)

USUARIO_LOGIN = os.environ.get("APP_LOGIN_USER", "Operacionesatg")
CONTRASENA_LOGIN = os.environ.get("APP_LOGIN_PASS", "0p3r4cIoNez2026")

BASE_DIR = Path(__file__).resolve().parent
RUTA_LOCAL = BASE_DIR / "datos.json"
RUTA_LOGO = BASE_DIR / "static" / "logo_atg.png"
DATABASE_URL = os.environ.get("DATABASE_URL", "").strip()


def login_requerido_api(f):
    @wraps(f)
    def decorada(*args, **kwargs):
        if not session.get("autenticado"):
            return jsonify({"error": "No autorizado. Inicia sesión primero."}), 401
        return f(*args, **kwargs)
    return decorada


def normalizar_enlaces(enlaces):
    limpios = []
    if not isinstance(enlaces, list):
        return limpios
    for item in enlaces:
        if not isinstance(item, dict):
            continue
        url = (item.get("url") or "").strip()
        if not (url.startswith("https://") or url.startswith("http://")):
            continue
        titulo = (item.get("titulo") or "").strip() or "OneDrive"
        limpios.append({"titulo": titulo, "url": url})
    return limpios


def normalizar_herramienta(h):
    if isinstance(h, str):
        nombre = h.strip()
        return {
            "nombre": nombre,
            "estado": "",
            "responsable": "",
            "comentario": "",
            "fecha": "",
            "ultima_revision": "",
        }
    if not isinstance(h, dict):
        return None
    nombre = (h.get("nombre") or "").strip()
    if not nombre:
        return None
    estado = (h.get("estado") or "").strip()
    if estado not in {"Completo", "Incompleto", "En mal estado"}:
        estado = ""
    responsable = (h.get("responsable") or "").strip()
    if estado == "Completo" or not estado:
        responsable = ""
    elif responsable not in {"Técnico", "ATG"}:
        responsable = "Técnico"
    comentario = (h.get("comentario") or "").strip()
    fecha_raw = (h.get("fecha") or h.get("ultima_revision") or "").strip()
    return {
        "nombre": nombre,
        "estado": estado,
        "responsable": responsable,
        "comentario": comentario,
        "fecha": fecha_raw,
        "ultima_revision": fecha_raw,
    }


def normalizar_tecnico(t):
    if not isinstance(t, dict):
        return None
    tid = (t.get("id") or "").strip() or uuid4().hex[:8]
    nombre = (t.get("nombre") or "").strip()
    if not nombre:
        return None
    herramientas = []
    for h in t.get("herramientas") or []:
        nh = normalizar_herramienta(h)
        if nh:
            herramientas.append(nh)
    return {
        "id": tid,
        "nombre": nombre,
        "onedrive_links": normalizar_enlaces(t.get("onedrive_links")),
        "herramientas": herramientas,
    }


def normalizar_lista(datos):
    if isinstance(datos, dict):
        datos = datos.get("tecnicos") or []
    if not isinstance(datos, list):
        return []
    salida = []
    for t in datos:
        nt = normalizar_tecnico(t)
        if nt:
            salida.append(nt)
    return salida


def get_pg_conn():
    return psycopg.connect(DATABASE_URL, row_factory=dict_row)


def asegurar_tabla_pg():
    with get_pg_conn() as conn:
        with conn.cursor() as cur:
            cur.execute(
                """
                CREATE TABLE IF NOT EXISTS estado_inventario (
                    id INTEGER PRIMARY KEY,
                    datos_json TEXT NOT NULL
                )
                """
            )
            cur.execute(
                """
                INSERT INTO estado_inventario (id, datos_json)
                VALUES (1, '[]')
                ON CONFLICT (id) DO NOTHING
                """
            )
        conn.commit()


def leer_archivo_local():
    if not RUTA_LOCAL.exists():
        return []
    try:
        return normalizar_lista(json.loads(RUTA_LOCAL.read_text(encoding="utf-8")))
    except Exception:
        return []


def cargar_datos():
    if DATABASE_URL:
        asegurar_tabla_pg()
        with get_pg_conn() as conn:
            with conn.cursor() as cur:
                cur.execute("SELECT datos_json FROM estado_inventario WHERE id = 1")
                fila = cur.fetchone()
                datos_pg = []
                if fila:
                    try:
                        datos_pg = normalizar_lista(json.loads(fila["datos_json"]))
                    except Exception:
                        datos_pg = []
                if datos_pg:
                    return datos_pg
                datos_archivo = leer_archivo_local()
                if datos_archivo:
                    return guardar_datos(datos_archivo)
                return []
    return leer_archivo_local()


def guardar_datos(lista_tecnicos):
    limpios = normalizar_lista(lista_tecnicos)
    if DATABASE_URL:
        payload = json.dumps(limpios, ensure_ascii=False)
        asegurar_tabla_pg()
        with get_pg_conn() as conn:
            with conn.cursor() as cur:
                cur.execute(
                    """
                    INSERT INTO estado_inventario (id, datos_json)
                    VALUES (1, %s)
                    ON CONFLICT (id) DO UPDATE SET datos_json = EXCLUDED.datos_json
                    """,
                    (payload,),
                )
            conn.commit()
    else:
        payload_local = json.dumps({"tecnicos": limpios}, indent=2, ensure_ascii=False)
        RUTA_LOCAL.write_text(payload_local, encoding="utf-8")
    return limpios


def _xml_fila_sin_corte(row):
    trPr = row._tr.get_or_add_trPr()
    trPr.append(OxmlElement("w:cantSplit"))


def _xml_encabezado_tabla(row):
    trPr = row._tr.get_or_add_trPr()
    trPr.append(OxmlElement("w:tblHeader"))


@app.route("/")
def index():
    return render_template(
        "index.html",
        autenticado=bool(session.get("autenticado")),
        hoy=date.today().isoformat(),
    )


@app.post("/api/login")
def api_login():
    datos = request.get_json(silent=True) or {}
    usuario = (datos.get("usuario") or "").strip()
    contrasena = datos.get("contrasena") or ""

    if secrets.compare_digest(usuario, USUARIO_LOGIN) and secrets.compare_digest(
        contrasena, CONTRASENA_LOGIN
    ):
        session["autenticado"] = True
        session["usuario_login"] = usuario
        return jsonify({"ok": True})

    return jsonify({"error": "Usuario o contraseña incorrectos."}), 401


@app.post("/api/logout")
def api_logout():
    session.clear()
    return jsonify({"ok": True})


@app.get("/api/tecnicos")
@login_requerido_api
def api_listar_tecnicos():
    return jsonify(cargar_datos())


@app.post("/api/tecnicos")
@login_requerido_api
def api_crear_tecnico():
    datos = request.get_json(silent=True) or {}
    nombre = (datos.get("nombre") or "").strip()
    if not nombre:
        return jsonify({"error": "El nombre del técnico es obligatorio."}), 400

    lista = cargar_datos()
    nuevo = {
        "id": uuid4().hex[:8],
        "nombre": nombre,
        "onedrive_links": normalizar_enlaces(datos.get("onedrive_links")),
        "herramientas": [],
    }
    lista.append(nuevo)
    return jsonify(guardar_datos(lista)), 201


@app.put("/api/tecnicos/<tid>")
@login_requerido_api
def api_actualizar_tecnico(tid):
    datos = request.get_json(silent=True) or {}
    nombre = (datos.get("nombre") or "").strip()
    if not nombre:
        return jsonify({"error": "El nombre del técnico es obligatorio."}), 400

    lista = cargar_datos()
    for t in lista:
        if t["id"] == tid:
            t["nombre"] = nombre
            if "onedrive_links" in datos:
                t["onedrive_links"] = normalizar_enlaces(datos.get("onedrive_links"))
            return jsonify(guardar_datos(lista))

    return jsonify({"error": "Técnico no encontrado."}), 404


@app.delete("/api/tecnicos/<tid>")
@login_requerido_api
def api_eliminar_tecnico(tid):
    lista = cargar_datos()
    nueva = [t for t in lista if t["id"] != tid]
    if len(nueva) == len(lista):
        return jsonify({"error": "Técnico no encontrado."}), 404
    return jsonify(guardar_datos(nueva))


@app.post("/api/tecnicos/<tid>/herramientas")
@login_requerido_api
def api_agregar_herramienta(tid):
    datos = request.get_json(silent=True) or {}
    nombre = (datos.get("nombre") or "").strip()
    if not nombre:
        return jsonify({"error": "El nombre de la herramienta es obligatorio."}), 400

    lista = cargar_datos()
    for t in lista:
        if t["id"] == tid:
            t["herramientas"].append(
                {
                    "nombre": nombre,
                    "estado": "",
                    "responsable": "",
                    "comentario": "",
                    "fecha": "",
                    "ultima_revision": "",
                }
            )
            return jsonify(guardar_datos(lista)), 201

    return jsonify({"error": "Técnico no encontrado."}), 404

@app.put("/api/tecnicos/<tid>/herramientas/<int:pos>")
@login_requerido_api
def api_renombrar_herramienta(tid, pos):
    datos = request.get_json(silent=True) or {}
    nuevo_nombre = (datos.get("nombre") or "").strip()
    if not nuevo_nombre:
        return jsonify({"error": "El nombre de la herramienta es obligatorio."}), 400

    lista = cargar_datos()
    for t in lista:
        if t["id"] == tid:
            if pos < 0 or pos >= len(t["herramientas"]):
                return jsonify({"error": "Herramienta no encontrada."}), 404
            t["herramientas"][pos]["nombre"] = nuevo_nombre
            return jsonify(guardar_datos(lista))

    return jsonify({"error": "Técnico no encontrado."}), 404

@app.delete("/api/tecnicos/<tid>/herramientas/<int:pos>")
@login_requerido_api
def api_eliminar_herramienta(tid, pos):
    lista = cargar_datos()
    for t in lista:
        if t["id"] == tid:
            if pos < 0 or pos >= len(t["herramientas"]):
                return jsonify({"error": "Herramienta no encontrada."}), 404
            t["herramientas"].pop(pos)
            return jsonify(guardar_datos(lista))

    return jsonify({"error": "Técnico no encontrado."}), 404


@app.put("/api/tecnicos/<tid>/herramientas/<int:pos>/estado")
@login_requerido_api
def api_actualizar_estado_herramienta(tid, pos):
    datos = request.get_json(silent=True) or {}
    estado = (datos.get("estado") or "").strip()
    if estado not in {"", "Completo", "Incompleto", "En mal estado"}:
        return jsonify({"error": "Estado no válido."}), 400

    responsable = (datos.get("responsable") or "").strip()
    if estado in {"Incompleto", "En mal estado"}:
        if responsable not in {"Técnico", "ATG"}:
            return jsonify({"error": "Selecciona un responsable (Técnico o ATG)."}), 400
    else:
        responsable = ""

    comentario = (datos.get("comentario") or "").strip()
    fecha = (datos.get("fecha") or "").strip() or date.today().isoformat()

    lista = cargar_datos()
    for t in lista:
        if t["id"] == tid:
            if pos < 0 or pos >= len(t["herramientas"]):
                return jsonify({"error": "Herramienta no encontrada."}), 404
            fecha_final = fecha if estado else ""
            t["herramientas"][pos]["estado"] = estado
            t["herramientas"][pos]["responsable"] = responsable
            t["herramientas"][pos]["comentario"] = comentario
            t["herramientas"][pos]["fecha"] = fecha_final
            t["herramientas"][pos]["ultima_revision"] = fecha_final
            return jsonify(guardar_datos(lista))

    return jsonify({"error": "Técnico no encontrado."}), 404


@app.post("/api/tecnicos/<tid>/checklist")
@login_requerido_api
def api_guardar_checklist(tid):
    datos = request.get_json(silent=True) or {}
    fecha = (datos.get("fecha") or "").strip() or date.today().isoformat()
    items = datos.get("items") or []
    if not isinstance(items, list):
        return jsonify({"error": "Formato de checklist inválido."}), 400

    lista = cargar_datos()
    for t in lista:
        if t["id"] == tid:
            for item in items:
                if not isinstance(item, dict):
                    continue
                pos = item.get("pos")
                if not isinstance(pos, int) or pos < 0 or pos >= len(t["herramientas"]):
                    continue
                estado = (item.get("estado") or "").strip()
                if estado not in {"Completo", "Incompleto", "En mal estado"}:
                    continue
                responsable = "" if estado == "Completo" else (item.get("responsable") or "").strip()
                if estado != "Completo" and responsable not in {"Técnico", "ATG"}:
                    responsable = "Técnico"
                comentario = (item.get("comentario") or "").strip()
                t["herramientas"][pos]["estado"] = estado
                t["herramientas"][pos]["responsable"] = responsable
                t["herramientas"][pos]["comentario"] = comentario
                t["herramientas"][pos]["fecha"] = fecha
                t["herramientas"][pos]["ultima_revision"] = fecha

            return jsonify(guardar_datos(lista))

    return jsonify({"error": "Técnico no encontrado."}), 404


@app.post("/generar")
@login_requerido_api
def generar_word():
    datos = request.get_json(silent=True) or {}
    tecnico = (datos.get("tecnico") or "Técnico").strip()
    fecha = (datos.get("fecha") or date.today().isoformat()).strip()
    items = datos.get("items") or []

    doc = Document()

    for sec in doc.sections:
        sec.top_margin = Inches(0.6)
        sec.bottom_margin = Inches(0.6)
        sec.left_margin = Inches(0.65)
        sec.right_margin = Inches(0.65)

    tabla_enc = doc.add_table(rows=1, cols=2)
    tabla_enc.autofit = False
    celda_izq, celda_der = tabla_enc.rows[0].cells
    celda_izq.width = Inches(3.6)
    celda_der.width = Inches(3.6)

    if RUTA_LOGO.exists():
        p_logo = celda_izq.paragraphs[0]
        p_logo.add_run().add_picture(str(RUTA_LOGO), width=Inches(1.6))

    p_info = celda_der.paragraphs[0]
    p_info.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    p_info.add_run("CONTROL DE HERRAMIENTAS\n").bold = True
    p_info.add_run(f"Técnico: {tecnico}\nFecha: {fecha}")

    doc.add_paragraph("")

    encabezados = ["No.", "Herramienta", "Estado", "Responsable", "Comentario"]
    anchos = [Inches(0.45), Inches(2.65), Inches(1.15), Inches(1.05), Inches(1.9)]

    tabla = doc.add_table(rows=1, cols=len(encabezados))
    tabla.style = "Table Grid"
    tabla.autofit = False

    _xml_encabezado_tabla(tabla.rows[0])
    _xml_fila_sin_corte(tabla.rows[0])

    for idx, texto in enumerate(encabezados):
        celda = tabla.rows[0].cells[idx]
        celda.width = anchos[idx]
        run = celda.paragraphs[0].add_run(texto)
        run.bold = True

    for i, item in enumerate(items, start=1):
        row = tabla.add_row()
        _xml_fila_sin_corte(row)
        fila = row.cells
        valores = [
            str(i),
            str(item.get("herramienta") or ""),
            str(item.get("estado") or ""),
            str(item.get("responsable") or "-"),
            str(item.get("comentario") or ""),
        ]
        for idx, val in enumerate(valores):
            fila[idx].width = anchos[idx]
            fila[idx].text = val

    p_sep = doc.add_paragraph("")
    p_sep.paragraph_format.keep_with_next = True

    tabla_firmas = doc.add_table(rows=1, cols=2)
    tabla_firmas.autofit = False
    _xml_fila_sin_corte(tabla_firmas.rows[0])

    c_op, c_tec = tabla_firmas.rows[0].cells
    c_op.width = Inches(3.6)
    c_tec.width = Inches(3.6)

    p_op = c_op.paragraphs[0]
    p_op.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_op.add_run("\n\n_______________________________\n")
    p_op.add_run("Firma de Operaciones").bold = True

    p_tec = c_tec.paragraphs[0]
    p_tec.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_tec.add_run("\n\n_______________________________\n")
    p_tec.add_run(f"Firma de Técnico\n({tecnico})").bold = True

    buf = io.BytesIO()
    doc.save(buf)
    buf.seek(0)
    nombre_archivo = f"Herramientas_{tecnico.replace(' ', '_')}_{fecha}.docx"
    return send_file(
        buf,
        as_attachment=True,
        download_name=nombre_archivo,
        mimetype="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
    )


@app.get("/reposiciones/excel")
@login_requerido_api
def descargar_reposiciones_excel():
    lista = cargar_datos()

    filas_tecnico = []
    filas_atg = []
    filas_todas = []

    for t in lista:
        tecnico_nombre = t.get("nombre") or ""
        for h in t.get("herramientas") or []:
            if h.get("estado") in {"Incompleto", "En mal estado"}:
                resp = "ATG" if h.get("responsable") == "ATG" else "Técnico"
                fila = [
                    resp,
                    tecnico_nombre,
                    h.get("nombre") or "",
                    h.get("estado") or "",
                    h.get("fecha") or h.get("ultima_revision") or "",
                    h.get("comentario") or "",
                ]
                filas_todas.append(fila)
                if resp == "ATG":
                    filas_atg.append(fila)
                else:
                    filas_tecnico.append(fila)

    wb = Workbook()
    ws = wb.active
    ws.title = "Reposiciones"
    ws.views.sheetView[0].showGridLines = True

    encabezados = ["Responsable", "Técnico", "Herramienta", "Estado", "Fecha", "Comentario"]
    estilo_titulo = Font(size=12, bold=True, color="FFFFFF")
    relleno_titulo = PatternFill(start_color="2F3A45", end_color="2F3A45", fill_type="solid")
    estilo_vacio = Font(italic=True, color="6B7680")

    def agregar_bloque_tabla(titulo_seccion, nombre_tabla, filas_datos, fila_inicio):
        ws.cell(row=fila_inicio, column=1, value=titulo_seccion)
        celda_titulo = ws.cell(row=fila_inicio, column=1)
        celda_titulo.font = estilo_titulo
        for col_idx in range(1, len(encabezados) + 1):
            ws.cell(row=fila_inicio, column=col_idx).fill = relleno_titulo

        fila_header = fila_inicio + 1
        ws.append(encabezados)

        datos_a_escribir = filas_datos if filas_datos else [["-", "-", "Sin registros pendientes", "-", "-", "-"]]
        for fila in datos_a_escribir:
            ws.append(fila)

        fila_fin = fila_header + len(datos_a_escribir)
        rango = f"A{fila_header}:{get_column_letter(len(encabezados))}{fila_fin}"

        tabla = Table(displayName=nombre_tabla, ref=rango)
        estilo = TableStyleInfo(
            name="TableStyleMedium2",
            showFirstColumn=False,
            showLastColumn=False,
            showRowStripes=True,
            showColumnStripes=False,
        )
        tabla.tableStyleInfo = estilo
        ws.add_table(tabla)

        if not filas_datos:
            for c in ws[fila_fin]:
                c.font = estilo_vacio

        return fila_fin + 3

    fila_actual = 1
    fila_actual = agregar_bloque_tabla(
        "RESPONSABLE: TÉCNICO",
        "Tabla_Responsable_Tecnico",
        filas_tecnico,
        fila_actual,
    )
    fila_actual = agregar_bloque_tabla(
        "RESPONSABLE: ATG",
        "Tabla_Responsable_ATG",
        filas_atg,
        fila_actual,
    )
    agregar_bloque_tabla(
        "TODAS LAS HERRAMIENTAS",
        "Tabla_Todas_Reposiciones",
        filas_todas,
        fila_actual,
    )

    for col in ws.columns:
        max_len = 0
        for c in col:
            valor_str = str(c.value or "")
            if valor_str.startswith("TABLA "):
                continue
            if len(valor_str) > max_len:
                max_len = len(valor_str)
        letra_col = get_column_letter(col[0].column)
        ws.column_dimensions[letra_col].width = min(max(max_len + 4, 15), 48)

    buf = io.BytesIO()
    wb.save(buf)
    buf.seek(0)
    nombre_archivo = f"Reposiciones_{date.today().isoformat()}.xlsx"
    return send_file(
        buf,
        as_attachment=True,
        download_name=nombre_archivo,
        mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    )


if __name__ == "__main__":
    app.run(host="0.0.0.0", port=int(os.environ.get("PORT", 5000)), debug=True)