import io
import json
import os
import threading
import uuid
from datetime import date, datetime
from pathlib import Path

from docx import Document
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Pt
from flask import Flask, abort, jsonify, render_template, request, send_file
from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill
from werkzeug.exceptions import HTTPException

try:
    import psycopg
except ImportError:
    psycopg = None

app = Flask(__name__)
DATOS_LOCAL = Path(__file__).parent / "datos_local.json"
DATOS_JSON_INICIAL = Path(__file__).parent / "datos.json"
LOGO_PATH = Path(__file__).parent / "static" / "logo_atg.png"
CANDADO = threading.Lock()

DATABASE_URL = (os.environ.get("DATABASE_URL") or "").strip()

ESTADOS_VALIDOS = {"Completo", "Incompleto", "En mal estado"}
ESTADOS_REPOSICION = {"Incompleto", "En mal estado"}
RESPONSABLES_VALIDOS = {"", "Técnico", "ATG"}


# ---------- Almacenamiento y normalización (PostgreSQL / JSON) ----------

def normalizar_herramienta(h):
    if isinstance(h, str):
        return {
            "nombre": h,
            "estado": None,
            "responsable": "",
            "comentario": "",
            "ultima_revision": None,
        }
    estado = h.get("estado")
    if estado not in ESTADOS_VALIDOS:
        estado = None
    resp = h.get("responsable") or ""
    if resp not in RESPONSABLES_VALIDOS:
        resp = ""
    return {
        "nombre": (h.get("nombre") or "").strip(),
        "estado": estado,
        "responsable": "" if estado == "Completo" else resp,
        "comentario": (h.get("comentario") or "").strip(),
        "ultima_revision": h.get("ultima_revision"),
    }


def normalizar_enlaces_onedrive(enlaces):
    if not isinstance(enlaces, list):
        return []
    limpios = []
    for item in enlaces:
        if not isinstance(item, dict):
            continue
        url = (item.get("url") or "").strip()
        titulo = (item.get("titulo") or "").strip() or "OneDrive"
        if url.lower().startswith(("https://", "http://")):
            limpios.append({"titulo": titulo, "url": url})
    return limpios


def normalizar_lista_tecnicos(tecnicos):
    limpios = []
    modificado = False
    for t in tecnicos or []:
        if not isinstance(t, dict):
            modificado = True
            continue
        item = dict(t)
        if "id" not in item or not item["id"]:
            item["id"] = uuid.uuid4().hex[:8]
            modificado = True
        item["nombre"] = (item.get("nombre") or "").strip()
        herr_raw = item.get("herramientas") or []
        herr_norm = [normalizar_herramienta(h) for h in herr_raw]
        if herr_norm != herr_raw:
            modificado = True
        item["herramientas"] = herr_norm

        enlaces_raw = item.get("onedrive_links")
        enlaces_norm = normalizar_enlaces_onedrive(enlaces_raw)
        if enlaces_raw != enlaces_norm:
            modificado = True
        item["onedrive_links"] = enlaces_norm
        limpios.append(item)
    return limpios, modificado


def _asegurar_tabla_pg(conn):
    with conn.cursor() as cur:
        cur.execute(
            """
            CREATE TABLE IF NOT EXISTS inventario_estado (
                id INTEGER PRIMARY KEY,
                payload JSONB NOT NULL,
                actualizado_en TIMESTAMPTZ NOT NULL DEFAULT NOW()
            )
            """
        )
        cur.execute("SELECT payload FROM inventario_estado WHERE id = 1")
        fila = cur.fetchone()
        if fila is None:
            semilla = []
            if DATOS_JSON_INICIAL.exists():
                with open(DATOS_JSON_INICIAL, encoding="utf-8") as f:
                    semilla = json.load(f).get("tecnicos", [])
            semilla_norm, _ = normalizar_lista_tecnicos(semilla)
            cur.execute(
                "INSERT INTO inventario_estado (id, payload) VALUES (1, %s::jsonb)",
                (json.dumps({"tecnicos": semilla_norm}, ensure_ascii=False),),
            )


def _leer_local():
    archivo = DATOS_LOCAL if DATOS_LOCAL.exists() else DATOS_JSON_INICIAL
    if not archivo.exists():
        return [], False
    with open(archivo, encoding="utf-8") as f:
        tecnicos = json.load(f).get("tecnicos", [])
    return normalizar_lista_tecnicos(tecnicos)


def _guardar_local(tecnicos):
    temporal = DATOS_LOCAL.with_suffix(".tmp")
    with open(temporal, "w", encoding="utf-8") as f:
        json.dump({"tecnicos": tecnicos}, f, ensure_ascii=False, indent=2)
    temporal.replace(DATOS_LOCAL)


def guardar(tecnicos):
    if DATABASE_URL:
        if psycopg is None:
            raise RuntimeError("Falta instalar psycopg[binary] para conectarse a PostgreSQL.")
        with psycopg.connect(DATABASE_URL) as conn:
            _asegurar_tabla_pg(conn)
            with conn.cursor() as cur:
                cur.execute(
                    """
                    UPDATE inventario_estado
                    SET payload = %s::jsonb, actualizado_en = NOW()
                    WHERE id = 1
                    """,
                    (json.dumps({"tecnicos": tecnicos}, ensure_ascii=False),),
                )
            conn.commit()
        return
    _guardar_local(tecnicos)


def leer():
    if DATABASE_URL:
        if psycopg is None:
            raise RuntimeError("Falta instalar psycopg[binary] para conectarse a PostgreSQL.")
        with psycopg.connect(DATABASE_URL) as conn:
            _asegurar_tabla_pg(conn)
            with conn.cursor() as cur:
                cur.execute("SELECT payload FROM inventario_estado WHERE id = 1")
                fila = cur.fetchone()
            raw = fila[0] if fila and fila[0] else {}
            if isinstance(raw, str):
                raw = json.loads(raw)
            tecnicos, modificado = normalizar_lista_tecnicos(raw.get("tecnicos", []))
            if modificado:
                with conn.cursor() as cur:
                    cur.execute(
                        """
                        UPDATE inventario_estado
                        SET payload = %s::jsonb, actualizado_en = NOW()
                        WHERE id = 1
                        """,
                        (json.dumps({"tecnicos": tecnicos}, ensure_ascii=False),),
                    )
                conn.commit()
            return tecnicos

    tecnicos, modificado = _leer_local()
    if modificado:
        _guardar_local(tecnicos)
    return tecnicos


def buscar(tecnicos, tid):
    for t in tecnicos:
        if t["id"] == tid:
            return t
    abort(404, "Técnico no encontrado")


def obtener_herramienta(tecnicos, tid, pos):
    herramientas = buscar(tecnicos, tid)["herramientas"]
    if not 0 <= pos < len(herramientas):
        abort(404, "Herramienta no encontrada")
    return herramientas, pos


def nombre_recibido(campo="nombre", mensaje="Escribe un nombre antes de continuar"):
    nombre = ((request.get_json(silent=True) or {}).get(campo) or "").strip()
    if not nombre:
        abort(400, mensaje)
    return nombre


@app.errorhandler(HTTPException)
def error_json(e):
    return jsonify(error=e.description), e.code


# ---------- Páginas y API de inventario ----------

@app.route("/")
def index():
    return render_template("index.html", hoy=date.today().isoformat())


@app.get("/api/tecnicos")
def listar_tecnicos():
    with CANDADO:
        return jsonify(leer())


@app.post("/api/tecnicos")
def agregar_tecnico():
    nombre = nombre_recibido("nombre", "Escribe un nombre antes de agregar")
    with CANDADO:
        tecnicos = leer()
        if any(t["nombre"].lower() == nombre.lower() for t in tecnicos):
            abort(409, f"Ya existe un técnico llamado {nombre}")
        tecnicos.append({
            "id": uuid.uuid4().hex[:8],
            "nombre": nombre,
            "herramientas": [],
            "onedrive_links": [],
        })
        guardar(tecnicos)
    return jsonify(tecnicos)


@app.put("/api/tecnicos/<tid>")
def editar_tecnico(tid):
    data = request.get_json(silent=True) or {}
    nombre = (data.get("nombre") or "").strip()
    if not nombre:
        abort(400, "El nombre del técnico no puede estar vacío")

    tiene_enlaces = "onedrive_links" in data
    enlaces_validos = []
    if tiene_enlaces:
        if not isinstance(data.get("onedrive_links"), list):
            abort(400, "Formato de enlaces de OneDrive inválido")
        for item in data["onedrive_links"]:
            if not isinstance(item, dict):
                abort(400, "Formato de enlace de OneDrive inválido")
            url = (item.get("url") or "").strip()
            titulo = (item.get("titulo") or "").strip() or "OneDrive"
            if not url.lower().startswith(("https://", "http://")):
                abort(400, f"El enlace '{titulo}' debe comenzar con http:// o https://")
            enlaces_validos.append({"titulo": titulo, "url": url})

    with CANDADO:
        tecnicos = leer()
        tecnico = buscar(tecnicos, tid)
        if any(t["id"] != tid and t["nombre"].lower() == nombre.lower() for t in tecnicos):
            abort(409, f"Ya existe un técnico llamado {nombre}")
        tecnico["nombre"] = nombre
        if tiene_enlaces:
            tecnico["onedrive_links"] = enlaces_validos
        guardar(tecnicos)
    return jsonify(tecnicos)


@app.delete("/api/tecnicos/<tid>")
def eliminar_tecnico(tid):
    with CANDADO:
        tecnicos = leer()
        buscar(tecnicos, tid)
        tecnicos = [t for t in tecnicos if t["id"] != tid]
        guardar(tecnicos)
    return jsonify(tecnicos)


@app.post("/api/tecnicos/<tid>/herramientas")
def agregar_herramienta(tid):
    nombre = nombre_recibido("nombre", "Escribe el nombre de la herramienta")
    with CANDADO:
        tecnicos = leer()
        buscar(tecnicos, tid)["herramientas"].append({
            "nombre": nombre,
            "estado": None,
            "responsable": "",
            "comentario": "",
            "ultima_revision": None,
        })
        guardar(tecnicos)
    return jsonify(tecnicos)


@app.put("/api/tecnicos/<tid>/herramientas/<int:pos>")
def editar_herramienta(tid, pos):
    nombre = nombre_recibido("nombre", "El nombre de la herramienta no puede estar vacío")
    with CANDADO:
        tecnicos = leer()
        herramientas, idx = obtener_herramienta(tecnicos, tid, pos)
        herramientas[idx]["nombre"] = nombre
        guardar(tecnicos)
    return jsonify(tecnicos)


@app.patch("/api/tecnicos/<tid>/herramientas/<int:pos>/estado")
def actualizar_estado_herramienta(tid, pos):
    data = request.get_json(silent=True) or {}
    estado = data.get("estado")
    if estado is not None and estado != "" and estado not in ESTADOS_VALIDOS:
        abort(400, "Estado no válido")
    if estado == "":
        estado = None

    responsable = (data.get("responsable") or "").strip()
    if responsable not in RESPONSABLES_VALIDOS:
        abort(400, "Responsable no válido")

    tiene_comentario = "comentario" in data
    comentario = (data.get("comentario") or "").strip()
    fecha = (data.get("fecha") or date.today().isoformat()).strip()

    with CANDADO:
        tecnicos = leer()
        herramientas, idx = obtener_herramienta(tecnicos, tid, pos)
        herramientas[idx]["estado"] = estado
        herramientas[idx]["responsable"] = "" if estado in (None, "Completo") else responsable
        if tiene_comentario:
            herramientas[idx]["comentario"] = comentario
        herramientas[idx]["ultima_revision"] = fecha if estado else None
        guardar(tecnicos)
    return jsonify(tecnicos)


@app.post("/api/tecnicos/<tid>/checklist")
def guardar_checklist(tid):
    data = request.get_json(silent=True) or {}
    items = data.get("items")
    if not isinstance(items, list):
        abort(400, "Formato de checklist inválido")
    fecha = (data.get("fecha") or date.today().isoformat()).strip()

    with CANDADO:
        tecnicos = leer()
        herramientas = buscar(tecnicos, tid)["herramientas"]
        for item in items:
            pos = item.get("pos")
            if isinstance(pos, int) and 0 <= pos < len(herramientas):
                estado = item.get("estado")
                if estado not in ESTADOS_VALIDOS:
                    abort(400, f"Estado inválido en herramienta #{pos + 1}")
                resp = (item.get("responsable") or "").strip()
                if resp not in RESPONSABLES_VALIDOS:
                    abort(400, f"Responsable inválido en herramienta #{pos + 1}")
                if estado != "Completo" and not resp:
                    abort(400, f"Falta responsable en herramienta #{pos + 1}")
                comentario = (item.get("comentario") or "").strip()
                herramientas[pos]["estado"] = estado
                herramientas[pos]["responsable"] = "" if estado == "Completo" else resp
                herramientas[pos]["comentario"] = comentario
                herramientas[pos]["ultima_revision"] = fecha
        guardar(tecnicos)
    return jsonify(tecnicos)


@app.delete("/api/tecnicos/<tid>/herramientas/<int:pos>")
def quitar_herramienta(tid, pos):
    with CANDADO:
        tecnicos = leer()
        herramientas, idx = obtener_herramienta(tecnicos, tid, pos)
        herramientas.pop(idx)
        guardar(tecnicos)
    return jsonify(tecnicos)


# ---------- Exportación de Reposiciones a Excel ----------

def _rellenar_hoja_reposiciones(ws, titulo_hoja, filas):
    ws.title = titulo_hoja
    encabezados = ["No.", "Herramienta", "Responsable", "Pertenece a (Técnico)", "Estado", "Última revisión", "Comentario"]

    ws.merge_cells("A1:G1")
    ws["A1"] = f"Reposiciones — {titulo_hoja}"
    ws["A1"].font = Font(name="Calibri", size=14, bold=True, color="2F3A45")
    ws["A1"].alignment = Alignment(horizontal="left", vertical="center")
    ws.row_dimensions[1].height = 24

    relleno_hdr = PatternFill(start_color="2F3A45", end_color="2F3A45", fill_type="solid")
    fuente_hdr = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
    ws.row_dimensions[2].height = 22

    for col_idx, texto in enumerate(encabezados, start=1):
        celda = ws.cell(row=2, column=col_idx, value=texto)
        celda.fill = relleno_hdr
        celda.font = fuente_hdr
        celda.alignment = Alignment(horizontal="center" if col_idx in (1, 5, 6) else "left", vertical="center")

    if not filas:
        ws.cell(row=3, column=1, value="—")
        ws.cell(row=3, column=2, value="Sin herramientas pendientes en esta categoría.")
    else:
        for idx, item in enumerate(filas, start=1):
            fila_excel = idx + 2
            ws.cell(row=fila_excel, column=1, value=idx).alignment = Alignment(horizontal="center", vertical="center")
            ws.cell(row=fila_excel, column=2, value=item["herramienta"]).alignment = Alignment(vertical="center")
            ws.cell(row=fila_excel, column=3, value=item["responsable_mostrar"]).alignment = Alignment(vertical="center")
            ws.cell(row=fila_excel, column=4, value=item["tecnico"]).alignment = Alignment(vertical="center")
            ws.cell(row=fila_excel, column=5, value=item["estado"]).alignment = Alignment(horizontal="center", vertical="center")
            ws.cell(row=fila_excel, column=6, value=item["ultima_revision"] or "—").alignment = Alignment(horizontal="center", vertical="center")
            ws.cell(row=fila_excel, column=7, value=item["comentario"] or "—").alignment = Alignment(vertical="center")

    anchos = {
        "A": 8,
        "B": 36,
        "C": 24,
        "D": 24,
        "E": 18,
        "F": 16,
        "G": 34,
    }
    for col_letra, ancho in anchos.items():
        ws.column_dimensions[col_letra].width = ancho


@app.get("/api/reposiciones/excel")
def exportar_reposiciones_excel():
    with CANDADO:
        tecnicos = leer()

    para_tecnicos = []
    para_atg = []

    for t in tecnicos:
        nombre_tec = t.get("nombre", "")
        for h in t.get("herramientas") or []:
            if h.get("estado") not in ESTADOS_REPOSICION:
                continue
            registro = {
                "herramienta": h.get("nombre", ""),
                "tecnico": nombre_tec,
                "estado": h.get("estado", ""),
                "ultima_revision": h.get("ultima_revision") or "",
                "comentario": h.get("comentario") or "",
            }
            if h.get("responsable") == "ATG":
                registro["responsable_mostrar"] = "ATG"
                para_atg.append(registro)
            else:
                registro["responsable_mostrar"] = nombre_tec
                para_tecnicos.append(registro)

    wb = Workbook()
    _rellenar_hoja_reposiciones(wb.active, "Técnicos", para_tecnicos)
    _rellenar_hoja_reposiciones(wb.create_sheet(), "ATG", para_atg)

    buffer = io.BytesIO()
    wb.save(buffer)
    buffer.seek(0)
    hoy_str = date.today().isoformat()
    return send_file(
        buffer,
        as_attachment=True,
        download_name=f"Reposiciones_{hoy_str}.xlsx",
        mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    )


# ---------- Generación del Word ----------

def _sin_bordes_tabla(tabla):
    tblPr = tabla._tbl.tblPr
    borders = OxmlElement("w:tblBorders")
    for borde in ("top", "left", "bottom", "right", "insideH", "insideV"):
        el = OxmlElement(f"w:{borde}")
        el.set(qn("w:val"), "none")
        borders.append(el)
    tblPr.append(borders)


@app.post("/generar")
def generar():
    data = request.get_json(silent=True) or {}
    tecnico = (data.get("tecnico") or "").strip()
    items = data.get("items") or []
    if not tecnico or not items:
        abort(400, "Faltan datos")
    fecha = data.get("fecha") or date.today().isoformat()
    fecha_txt = datetime.strptime(fecha, "%Y-%m-%d").strftime("%d/%m/%Y")

    doc = Document()
    doc.styles["Normal"].font.name = "Arial"
    doc.styles["Normal"].font.size = Pt(10.5)
    seccion = doc.sections[0]
    seccion.left_margin = seccion.right_margin = Cm(1.8)

    encabezado = seccion.header
    p_inicial = encabezado.paragraphs[0]
    p_inicial.paragraph_format.space_after = Pt(0)

    tabla_hdr = encabezado.add_table(rows=1, cols=2, width=Cm(17.4))
    tabla_hdr.autofit = False
    tabla_hdr.alignment = WD_TABLE_ALIGNMENT.CENTER
    _sin_bordes_tabla(tabla_hdr)

    celda_logo, celda_datos = tabla_hdr.rows[0].cells
    celda_logo.width = Cm(6.4)
    celda_datos.width = Cm(11.0)

    p_logo = celda_logo.paragraphs[0]
    p_logo.alignment = WD_ALIGN_PARAGRAPH.LEFT
    p_logo.paragraph_format.space_after = Pt(0)
    if LOGO_PATH.exists():
        p_logo.add_run().add_picture(str(LOGO_PATH), width=Cm(5.2))

    p_tec = celda_datos.paragraphs[0]
    p_tec.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    p_tec.paragraph_format.space_after = Pt(2)
    r_tec_lbl = p_tec.add_run("Técnico: ")
    r_tec_lbl.bold = True
    p_tec.add_run(tecnico)

    p_fec = celda_datos.add_paragraph()
    p_fec.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    p_fec.paragraph_format.space_after = Pt(0)
    r_fec_lbl = p_fec.add_run("Fecha: ")
    r_fec_lbl.bold = True
    p_fec.add_run(fecha_txt)

    p_inicial._element.getparent().remove(p_inicial._element)

    titulo = doc.add_paragraph()
    titulo.alignment = WD_ALIGN_PARAGRAPH.CENTER
    r = titulo.add_run("Control de herramientas")
    r.bold = True
    r.font.size = Pt(14)

    tabla = doc.add_table(rows=1, cols=5)
    tabla.style = "Table Grid"
    tabla.autofit = False
    tabla.alignment = WD_TABLE_ALIGNMENT.CENTER
    for celda, texto in zip(
        tabla.rows[0].cells,
        ["No.", "Herramienta", "Estado", "Responsable", "Comentario"],
    ):
        celda.paragraphs[0].add_run(texto).bold = True
    for i, item in enumerate(items, start=1):
        fila = tabla.add_row().cells
        fila[0].text = str(i)
        fila[1].text = item.get("herramienta", "")
        fila[2].text = item.get("estado", "")
        fila[3].text = item.get("responsable") or "—"
        fila[4].text = (item.get("comentario") or "").strip() or "—"
    for fila in tabla.rows:
        for celda, ancho in zip(fila.cells, [Cm(1.1), Cm(6.2), Cm(3.1), Cm(2.7), Cm(4.3)]):
            celda.width = ancho

    for _ in range(4):
        doc.add_paragraph()
    firmas = doc.add_table(rows=2, cols=2)
    firmas.alignment = WD_TABLE_ALIGNMENT.CENTER
    for col, texto in enumerate(["Firma Técnico", "Firma Operaciones"]):
        linea = firmas.cell(0, col).paragraphs[0]
        linea.alignment = WD_ALIGN_PARAGRAPH.CENTER
        linea.add_run("_" * 30)
        etiqueta = firmas.cell(1, col).paragraphs[0]
        etiqueta.alignment = WD_ALIGN_PARAGRAPH.CENTER
        etiqueta.add_run(texto).bold = True

    buffer = io.BytesIO()
    doc.save(buffer)
    buffer.seek(0)
    return send_file(
        buffer,
        as_attachment=True,
        download_name=f"Herramientas_{tecnico.replace(' ', '_')}_{fecha}.docx",
        mimetype="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
    )


if __name__ == "__main__":
    puerto = int(os.environ.get("PORT", 5000))
    app.run(host="0.0.0.0", port=puerto, debug=True)