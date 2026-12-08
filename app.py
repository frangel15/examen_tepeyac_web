
from flask import Flask, render_template, request
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.utils import get_column_letter
from datetime import datetime
from pathlib import Path
from threading import Lock
import sqlite3
import os

app = Flask(__name__)
app.config["MAX_CONTENT_LENGTH"] = 2 * 1024 * 1024

BASE_DIR = Path(__file__).resolve().parent
EXCEL_FILE = Path(os.environ.get("EXCEL_FILE", BASE_DIR / "resultados_examen.xlsx"))
DB_FILE = BASE_DIR / "control_envios.sqlite3"
excel_lock = Lock()


def client_ip():
    # En la red local, Flask recibe la IP privada del equipo del alumno.
    return request.remote_addr or "desconocida"


def init_database():
    with sqlite3.connect(DB_FILE) as db:
        db.execute("""CREATE TABLE IF NOT EXISTS envios (
            ip TEXT PRIMARY KEY,
            nombre TEXT NOT NULL,
            fecha TEXT NOT NULL,
            calificacion REAL NOT NULL,
            tipo TEXT NOT NULL
        )""")


def already_submitted(ip):
    init_database()
    with sqlite3.connect(DB_FILE) as db:
        return db.execute("SELECT 1 FROM envios WHERE ip = ?", (ip,)).fetchone() is not None

# Examen adaptado a opción múltiple. Cada reactivo vale 1 punto.
QUESTIONS = [
    ("¿Qué es Scratch?", [
        "Un programa para navegar por Internet.",
        "Una plataforma que permite crear proyectos y animaciones mediante bloques de programación.",
        "Un sistema operativo.",
        "Un programa para escribir documentos."
    ], 1),
    ("¿Qué son los bloques de programación en Scratch?", [
        "Imágenes que se utilizan como fondo.",
        "Fotografías que se agregan a los proyectos.",
        "Instrucciones que indican a los personajes qué acciones realizar.",
        "Archivos que se utilizan para conectarse a Internet."
    ], 2),
    ("¿Qué es un sprite en Scratch?", [
        "Un personaje u objeto que podemos programar.",
        "Una conexión de Internet.",
        "Una herramienta para guardar documentos.",
        "Un tipo de computadora."
    ], 0),
    ("¿Para qué sirve el escenario en Scratch?", [
        "Para escribir contraseñas.",
        "Para conectar la computadora a Internet.",
        "Para almacenar programas externos.",
        "Para mostrar el espacio donde aparecen los personajes y ocurren las acciones."
    ], 3),
    ("¿Qué es Internet?", [
        "Un programa para dibujar.",
        "Una red mundial que conecta dispositivos y permite compartir información.",
        "Un tipo de memoria USB.",
        "Un dispositivo para imprimir."
    ], 1),
    ("¿Cuál de las siguientes actividades podemos realizar utilizando Internet?", [
        "Consultar información y comunicarnos con otras personas.",
        "Aumentar físicamente el tamaño de la pantalla.",
        "Reparar automáticamente una computadora.",
        "Cambiar el procesador de un equipo."
    ], 0),
    ("¿Qué programa utilizamos para visitar páginas web?", [
        "Calculadora.",
        "Paint.",
        "Navegador web.",
        "Bloc de notas."
    ], 2),
    ("¿Qué es un servidor?", [
        "Un personaje de un videojuego.",
        "Un dispositivo que únicamente sirve para imprimir.",
        "Un programa para editar fotografías.",
        "Un equipo o sistema que proporciona información y servicios a otros dispositivos."
    ], 3),
    ("¿Qué sucede cuando visitamos una página web?", [
        "El navegador solicita información a un servidor para mostrar el contenido de la página.",
        "La computadora crea automáticamente un videojuego.",
        "El servidor apaga el navegador.",
        "La página se imprime automáticamente."
    ], 0),
    ("¿Cuál es un ejemplo de un servicio que utiliza servidores para funcionar?", [
        "Un lápiz.",
        "YouTube.",
        "Una libreta.",
        "Una regla."
    ], 1),
    ("En Scratch podemos crear animaciones y programar personajes utilizando bloques.", [
        "Verdadero", "Falso"
    ], 0),
    ("Los bloques de Scratch solamente sirven para decorar el escenario.", [
        "Verdadero", "Falso"
    ], 1),
    ("Internet permite compartir información y comunicarnos con personas de diferentes lugares.", [
        "Verdadero", "Falso"
    ], 0),
    ("Un servidor proporciona información o servicios a otros dispositivos conectados.", [
        "Verdadero", "Falso"
    ], 0),
    ("Para utilizar Internet siempre es necesario tener una computadora de escritorio.", [
        "Verdadero", "Falso"
    ], 1),
    ("¿Qué es Scratch?", [
        "Un navegador para visitar páginas web.",
        "Una plataforma para crear proyectos mediante bloques de programación.",
        "Un equipo que proporciona servicios.",
        "Una red mundial de dispositivos."
    ], 1),
    ("¿Qué es un sprite?", [
        "Una página de Internet.",
        "Un programa para escribir textos.",
        "Un personaje u objeto que podemos programar.",
        "Una conexión entre servidores."
    ], 2),
    ("¿Qué es Internet?", [
        "Un programa que permite visitar páginas.",
        "Un personaje que aparece en Scratch.",
        "Un equipo que almacena páginas web.",
        "Una red mundial que conecta dispositivos para compartir información."
    ], 3),
    ("¿Qué es un navegador web?", [
        "Un programa que permite visitar páginas de Internet.",
        "Un personaje u objeto programable.",
        "Una plataforma para crear proyectos con bloques.",
        "Un equipo que proporciona información."
    ], 0),
    ("¿Qué es un servidor?", [
        "Una red mundial de computadoras.",
        "Un equipo o sistema que proporciona información y servicios a otros dispositivos.",
        "Un programa para dibujar.",
        "Un personaje de Scratch."
    ], 1),
    ("¿Para qué sirve Scratch y qué tipo de proyectos podemos crear con él?", [
        "Para navegar por Internet y enviar correos.",
        "Para escribir documentos y hacer cálculos.",
        "Para crear proyectos, juegos y animaciones mediante bloques de programación.",
        "Para reparar computadoras."
    ], 2),
    ("¿Cuáles son dos actividades que puedes realizar utilizando Internet?", [
        "Consultar información y comunicarte con otras personas.",
        "Cambiar físicamente el tamaño de una pantalla y reparar un procesador.",
        "Imprimir sin impresora y aumentar la memoria.",
        "Crear electricidad y fabricar dispositivos."
    ], 0),
    ("¿Cuál es la diferencia entre Internet y un navegador web?", [
        "Son exactamente lo mismo.",
        "Internet es un programa y el navegador es una computadora.",
        "Internet es una red mundial; el navegador es un programa para visitar páginas web.",
        "El navegador conecta físicamente los cables de Internet."
    ], 2),
    ("¿Por qué se necesitan servidores para reproducir un video en YouTube?", [
        "Porque los servidores proporcionan los datos del video para que el dispositivo pueda reproducirlo.",
        "Porque los servidores aumentan el brillo de la pantalla.",
        "Porque los servidores convierten el video en un documento de texto.",
        "Porque los servidores sustituyen los audífonos."
    ], 0),
    ("¿Qué podría suceder si los servidores de una página web dejaran de funcionar?", [
        "La computadora se convertiría en una impresora.",
        "La página podría dejar de cargar o no estar disponible.",
        "Internet desaparecería de todos los dispositivos.",
        "El navegador se transformaría en un videojuego."
    ], 1),
]

LETTERS = ["A", "B", "C", "D"]

def ensure_workbook():
    if EXCEL_FILE.exists():
        return
    wb = Workbook()
    ws = wb.active
    ws.title = "Respuestas"
    headers = ["Fecha y hora", "Nombre del alumno", "Grado", "Grupo"] + [
        f"P{i+1}" for i in range(len(QUESTIONS))
    ] + ["Aciertos", "Total", "Calificación"]
    ws.append(headers)
    style_sheet(ws)
    wb.save(EXCEL_FILE)

def style_sheet(ws):
    ws.freeze_panes = "E2"
    ws.auto_filter.ref = ws.dimensions
    for cell in ws[1]:
        cell.font = Font(bold=True, color="FFFFFF")
        cell.fill = PatternFill("solid", fgColor="243B64")
        cell.alignment = Alignment(horizontal="center", vertical="center")
    ws.row_dimensions[1].height = 30
    widths = {1: 21, 2: 28, 3: 12, 4: 10}
    for col, width in widths.items():
        ws.column_dimensions[get_column_letter(col)].width = width
    for col in range(5, 5 + len(QUESTIONS)):
        ws.column_dimensions[get_column_letter(col)].width = 9
    for col in range(5 + len(QUESTIONS), 8 + len(QUESTIONS)):
        ws.column_dimensions[get_column_letter(col)].width = 14

@app.route("/", methods=["GET"])
def index():
    ip = client_ip()
    if already_submitted(ip):
        return render_template("result.html", error="Este equipo ya registró un examen. No es posible realizar un segundo envío desde la misma dirección IP."), 403
    return render_template("exam.html", questions=QUESTIONS, letters=LETTERS)

@app.route("/enviar", methods=["POST"])
def submit():
    ip = client_ip()
    name = request.form.get("student_name", "").strip()
    grade = request.form.get("grade", "").strip()
    group = request.form.get("group", "").strip()
    automatic = request.form.get("auto_submit", "") == "1"
    if not name or not grade or not group:
        return render_template("result.html", error="Completa tu nombre, grado y grupo."), 400

    answers = []
    correct = 0
    for i, question in enumerate(QUESTIONS):
        raw = request.form.get(f"q{i}")
        if raw is None or raw == "":
            if automatic:
                answers.append("")
                continue
            return render_template("result.html", error=f"Falta responder la pregunta {i+1}. Regresa al examen y complétala."), 400
        try:
            selected = int(raw)
        except (TypeError, ValueError):
            return render_template("result.html", error="Se recibió una respuesta no válida."), 400
        if selected < 0 or selected >= len(question[1]):
            return render_template("result.html", error="Se recibió una respuesta no válida."), 400
        answers.append(LETTERS[selected] if len(question[1]) == 4 else ("V" if selected == 0 else "F"))
        if selected == question[2]:
            correct += 1

    total = len(QUESTIONS)
    score = round(correct / total * 10, 2)
    now = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    tipo = "Automático (salió de la página)" if automatic else "Manual"

    # El bloqueo y la clave única por IP evitan dos registros simultáneos.
    with excel_lock, sqlite3.connect(DB_FILE, timeout=30) as db:
        db.execute("BEGIN IMMEDIATE")
        if db.execute("SELECT 1 FROM envios WHERE ip = ?", (ip,)).fetchone():
            db.rollback()
            return render_template("result.html", error="Este equipo ya registró un examen. No se aceptan segundos envíos desde la misma dirección IP."), 403
        try:
            ensure_workbook()
            wb = load_workbook(EXCEL_FILE)
            ws = wb["Respuestas"]
            if ws.max_row == 1 and ws.max_column == 1 and ws["A1"].value is None:
                ws.delete_rows(1)
            # Agrega las columnas nuevas sin borrar los resultados anteriores.
            if ws.cell(1, ws.max_column).value != "Dirección IP":
                ws.cell(1, ws.max_column + 1, "Dirección IP")
                ws.cell(1, ws.max_column + 2, "Tipo de envío")
            row = [now, name, grade, group] + answers + [correct, total, score, ip, tipo]
            ws.append(row)
            for cell in ws[ws.max_row]:
                cell.alignment = Alignment(vertical="center")
            style_sheet(ws)
            wb.save(EXCEL_FILE)
            db.execute("INSERT INTO envios (ip, nombre, fecha, calificacion, tipo) VALUES (?, ?, ?, ?, ?)",
                       (ip, name, now, score, tipo))
            db.commit()
        except Exception:
            db.rollback()
            raise

    return render_template("result.html", score=score, correct=correct, total=total)

@app.route("/descargar")
def download():
    from flask import send_file
    ensure_workbook()
    return send_file(EXCEL_FILE, as_attachment=True, download_name="resultados_examen.xlsx")

if __name__ == "__main__":
    init_database()
    ensure_workbook()
    app.run(host="0.0.0.0", port=int(os.environ.get("PORT", 5000)), debug=False, threaded=True)
