from flask import Flask, render_template, request, redirect, url_for, session, flash, send_file, jsonify
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.utils import get_column_letter
from pathlib import Path
from werkzeug.security import generate_password_hash, check_password_hash
from werkzeug.utils import secure_filename
from datetime import datetime
from threading import Lock
import sqlite3, os, json, secrets, re, io, unicodedata

app = Flask(__name__)
app.secret_key = os.environ.get("SECRET_KEY") or secrets.token_hex(32)
app.config["MAX_CONTENT_LENGTH"] = 4 * 1024 * 1024
BASE_DIR = Path(__file__).resolve().parent
DB_FILE = BASE_DIR / "examenes.sqlite3"
EXCEL_FILE = BASE_DIR / "resultados_examen.xlsx"
excel_lock = Lock()
LETTERS = ["A", "B", "C", "D"]

def db():
    conn = sqlite3.connect(DB_FILE, timeout=30)
    conn.row_factory = sqlite3.Row
    return conn

def init_db():
    with db() as con:
        con.execute("CREATE TABLE IF NOT EXISTS settings (key TEXT PRIMARY KEY, value TEXT NOT NULL)")
        con.execute("""CREATE TABLE IF NOT EXISTS exams (
            id INTEGER PRIMARY KEY AUTOINCREMENT, slug TEXT UNIQUE NOT NULL,
            title TEXT NOT NULL, description TEXT DEFAULT '', questions TEXT NOT NULL,
            active INTEGER NOT NULL DEFAULT 1, created_at TEXT NOT NULL, updated_at TEXT NOT NULL)""")
        con.execute("""CREATE TABLE IF NOT EXISTS attempts (
            id INTEGER PRIMARY KEY AUTOINCREMENT, exam_id INTEGER NOT NULL,
            ip TEXT NOT NULL, name TEXT NOT NULL, grade TEXT, group_name TEXT,
            submitted_at TEXT NOT NULL, score REAL NOT NULL, correct INTEGER NOT NULL,
            total INTEGER NOT NULL, kind TEXT NOT NULL, answers TEXT NOT NULL,
            FOREIGN KEY(exam_id) REFERENCES exams(id))""")
        con.execute("""CREATE TABLE IF NOT EXISTS ip_locks (
            ip TEXT PRIMARY KEY, blocked_until REAL NOT NULL, submitted_at TEXT NOT NULL)""")
        # Elimina restricciones antiguas por examen/grupo sin borrar intentos.
        table_sql = con.execute(
            "SELECT sql FROM sqlite_master WHERE type='table' AND name='attempts'"
        ).fetchone()["sql"] or ""
        if "UNIQUE(" in table_sql.replace(" ", "").upper():
            # Si una ejecución anterior quedó interrumpida, elimina la tabla temporal incompleta.
            # Los datos originales permanecen en attempts y se vuelven a copiar desde allí.
            con.execute("DROP TABLE IF EXISTS attempts_new")
            con.execute("""CREATE TABLE attempts_new (
                id INTEGER PRIMARY KEY AUTOINCREMENT, exam_id INTEGER NOT NULL,
                ip TEXT NOT NULL, name TEXT NOT NULL, grade TEXT, group_name TEXT,
                submitted_at TEXT NOT NULL, score REAL NOT NULL, correct INTEGER NOT NULL,
                total INTEGER NOT NULL, kind TEXT NOT NULL, answers TEXT NOT NULL,
                FOREIGN KEY(exam_id) REFERENCES exams(id))""")
            con.execute("""INSERT INTO attempts_new
                (id, exam_id, ip, name, grade, group_name, submitted_at, score,
                 correct, total, kind, answers)
                SELECT id, exam_id, ip, name, grade, group_name, submitted_at,
                       score, correct, total, kind, answers FROM attempts""")
            con.execute("DROP TABLE attempts")
            con.execute("ALTER TABLE attempts_new RENAME TO attempts")

def get_setting(key):
    with db() as con:
        row = con.execute("SELECT value FROM settings WHERE key=?", (key,)).fetchone()
        return row["value"] if row else None

def teacher_required():
    return session.get("teacher") is True

def ip_address():
    return request.remote_addr or "desconocida"

def ip_lock_remaining(ip=None):
    with db() as con:
        row = con.execute("SELECT blocked_until FROM ip_locks WHERE ip=?", (ip or ip_address(),)).fetchone()
    if not row:
        return 0
    return max(0, int(row["blocked_until"] - datetime.now().timestamp()))

def ensure_results():
    headers = ["Fecha y hora", "Examen", "Nombre del alumno", "Grado", "Grupo",
               "Aciertos", "Total", "Calificación", "Dirección IP", "Tipo de envío", "Respuestas"]
    if not EXCEL_FILE.exists():
        wb = Workbook()
        ws = wb.active
        ws.title = "Resultados"
        ws.append(headers)
        style_sheet(ws)
        wb.save(EXCEL_FILE)
        return
    # Conserva hojas antiguas (por ejemplo, "Respuestas") y agrega la nueva hoja.
    wb = load_workbook(EXCEL_FILE)
    if "Resultados" not in wb.sheetnames:
        ws = wb.create_sheet("Resultados")
        ws.append(headers)
        style_sheet(ws)
        wb.save(EXCEL_FILE)
    else:
        ws = wb["Resultados"]
        if ws.max_row == 1 and ws.max_column == 1 and ws["A1"].value is None:
            ws.append(headers)
            style_sheet(ws)
            wb.save(EXCEL_FILE)

def style_sheet(ws):
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = ws.dimensions
    for c in ws[1]:
        c.font = Font(bold=True, color="FFFFFF")
        c.fill = PatternFill("solid", fgColor="243B64")
        c.alignment = Alignment(horizontal="center", vertical="center")
    ws.row_dimensions[1].height = 30
    for i, width in enumerate([21, 28, 28, 12, 10, 12, 10, 15, 18, 28, 55], 1):
        ws.column_dimensions[get_column_letter(i)].width = width

def valid_questions(questions):
    if not isinstance(questions, list) or not questions:
        raise ValueError("El examen debe incluir al menos una pregunta.")
    clean = []
    for n, q in enumerate(questions, 1):
        text = str(q.get("question", "")).strip()
        opts = q.get("options", [])
        correct = str(q.get("correct", "")).strip().upper()
        kind = str(q.get("type", "multiple")).lower()
        if not text:
            raise ValueError(f"La pregunta {n} no tiene enunciado.")
        if kind == "true_false":
            opts = ["Verdadero", "Falso"]
            if correct not in ("V", "F"):
                raise ValueError(f"La respuesta correcta de la pregunta {n} debe ser V o F.")
        else:
            kind = "multiple"
            if not isinstance(opts, list) or len(opts) not in (2, 3, 4) or any(not str(x).strip() for x in opts):
                raise ValueError(f"La pregunta {n} debe tener entre 2 y 4 opciones completas.")
            if correct not in LETTERS[:len(opts)]:
                raise ValueError(f"La respuesta correcta de la pregunta {n} debe ser una letra válida (A-D).")
        clean.append({"question": text, "type": kind, "options": [str(x).strip() for x in opts], "correct": correct})
    return clean

def parse_xlsx(file):
    wb = load_workbook(file, data_only=True, read_only=True)
    ws = wb.active
    headers = {str(c.value).strip().lower(): i for i, c in enumerate(ws[1]) if c.value is not None}
    required = ["pregunta", "tipo", "correcta"]
    if any(h not in headers for h in required):
        raise ValueError("Faltan encabezados obligatorios: Pregunta, Tipo y Correcta. Descarga la plantilla.")
    questions = []
    for row in ws.iter_rows(min_row=2, values_only=True):
        if not row or not row[headers["pregunta"]]:
            continue
        def cell(key):
            return row[headers[key]] if key in headers and headers[key] < len(row) else None
        kind = str(cell("tipo") or "opcion_multiple").strip().lower().replace(" ", "_")
        if kind in ("verdadero/falso", "verdadero-falso", "verdadero_falso", "vf", "true_false", "true/false"):
            kind = "true_false"
            correct = str(cell("correcta") or "").strip().upper()
            correct = {"VERDADERO":"V", "FALSO":"F"}.get(correct, correct)
            options = ["Verdadero", "Falso"]
        else:
            kind = "multiple"
            options = [str(cell(f"opcion {letter.lower()}") or "").strip() for letter in LETTERS]
            options = [x for x in options if x]
            correct = str(cell("correcta") or "").strip().upper()
        questions.append({"question": str(cell("pregunta")).strip(), "type": kind,
                          "options": options, "correct": correct})
    wb.close()
    return valid_questions(questions)

def make_slug(title):
    base = re.sub(r"[^a-z0-9]+", "-", title.lower()).strip("-")[:35] or "examen"
    return f"{base}-{secrets.token_hex(3)}"

@app.route("/", methods=["GET"])
def home():
    if teacher_required():
        return redirect(url_for("dashboard"))
    return render_template("home.html", setup=not bool(get_setting("password_hash")))

@app.route("/configurar-maestro", methods=["GET", "POST"])
def setup_teacher():
    if get_setting("password_hash"):
        return redirect(url_for("teacher_login"))
    if request.method == "POST":
        password = request.form.get("password", "")
        if len(password) < 8:
            flash("La contraseña debe tener al menos 8 caracteres.", "error")
        else:
            with db() as con:
                con.execute("INSERT OR REPLACE INTO settings(key,value) VALUES('password_hash',?)",
                            (generate_password_hash(password),))
            session["teacher"] = True
            return redirect(url_for("dashboard"))
    return render_template("setup.html")

@app.route("/maestro/login", methods=["GET", "POST"])
def teacher_login():
    if request.method == "POST":
        stored = get_setting("password_hash")
        if stored and check_password_hash(stored, request.form.get("password", "")):
            session["teacher"] = True
            return redirect(url_for("dashboard"))
        flash("Contraseña incorrecta.", "error")
    return render_template("login.html")

@app.route("/maestro/salir")
def teacher_logout():
    session.clear()
    return redirect(url_for("home"))

@app.route("/maestro")
def dashboard():
    if not teacher_required(): return redirect(url_for("teacher_login"))
    with db() as con:
        exams = con.execute("""SELECT e.*, COUNT(a.id) AS submissions FROM exams e
                            LEFT JOIN attempts a ON a.exam_id=e.id GROUP BY e.id
                            ORDER BY e.created_at DESC""").fetchall()
    return render_template("dashboard.html", exams=exams)

@app.route("/maestro/examen/<int:exam_id>/calificaciones")
def exam_grades(exam_id):
    if not teacher_required(): return redirect(url_for("teacher_login"))
    with db() as con:
        exam = con.execute("SELECT * FROM exams WHERE id=?", (exam_id,)).fetchone()
        if not exam: return "Examen no encontrado", 404
        attempts = con.execute("""SELECT id, name, grade, group_name, submitted_at, score, correct, total, kind
                                  FROM attempts WHERE exam_id=?
                                  ORDER BY id ASC""", (exam_id,)).fetchall()
    def alphabetical_key(attempt):
        name = (attempt["name"] or "").casefold().replace("ñ", "n~")
        return "".join(ch for ch in unicodedata.normalize("NFD", name) if unicodedata.category(ch) != "Mn")
    attempts = sorted(attempts, key=alphabetical_key)
    return render_template("grades.html", exam=exam, attempts=attempts)

@app.route("/maestro/intento/<int:attempt_id>")
def review_attempt(attempt_id):
    if not teacher_required(): return redirect(url_for("teacher_login"))
    with db() as con:
        attempt = con.execute("""SELECT a.*, e.title AS exam_title, e.questions
                                 FROM attempts a JOIN exams e ON e.id=a.exam_id
                                 WHERE a.id=?""", (attempt_id,)).fetchone()
    if not attempt: return "Intento no encontrado", 404
    questions = json.loads(attempt["questions"])
    answers = json.loads(attempt["answers"])
    review = []
    for index, question in enumerate(questions):
        selected = answers[index] if index < len(answers) else "Sin responder"
        if question["type"] == "true_false":
            correct_text = "Verdadero" if question["correct"] == "V" else "Falso"
            selected_text = ("Verdadero" if selected == "V" else "Falso") if selected in ("V", "F") else "Sin responder"
        else:
            correct_index = LETTERS.index(question["correct"])
            correct_text = "{}. {}".format(question["correct"], question["options"][correct_index])
            if selected in LETTERS[:len(question["options"])] :
                selected_index = LETTERS.index(selected)
                selected_text = "{}. {}".format(selected, question["options"][selected_index])
            else:
                selected_text = "Sin responder"
        review.append({"number": index + 1, "question": question["question"],
                       "selected": selected_text, "correct": correct_text,
                       "is_correct": selected == question["correct"]})
    return render_template("review_attempt.html", attempt=attempt, review=review)

@app.route("/maestro/examen/nuevo", methods=["GET", "POST"])
def new_exam():
    if not teacher_required(): return redirect(url_for("teacher_login"))
    if request.method == "POST":
        try:
            title = request.form.get("title", "").strip()
            if not title: raise ValueError("Escribe el nombre del examen.")
            upload = request.files.get("file")
            if not upload or not upload.filename.lower().endswith(".xlsx"):
                raise ValueError("Selecciona un archivo Excel .xlsx.")
            questions = parse_xlsx(upload)
            now = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
            with db() as con:
                con.execute("INSERT INTO exams(slug,title,description,questions,created_at,updated_at) VALUES(?,?,?,?,?,?)",
                            (make_slug(title), title, request.form.get("description","").strip(),
                             json.dumps(questions, ensure_ascii=False), now, now))
            flash(f"Examen creado con {len(questions)} preguntas.", "success")
            return redirect(url_for("dashboard"))
        except Exception as exc:
            flash(str(exc), "error")
    return render_template("upload.html")

@app.route("/maestro/examen/<int:exam_id>/editar", methods=["GET", "POST"])
def edit_exam(exam_id):
    if not teacher_required(): return redirect(url_for("teacher_login"))
    with db() as con:
        exam = con.execute("SELECT * FROM exams WHERE id=?", (exam_id,)).fetchone()
    if not exam: return "Examen no encontrado", 404
    if request.method == "POST":
        try:
            title = request.form.get("title", "").strip()
            questions = valid_questions(json.loads(request.form.get("questions_json", "[]")))
            if not title: raise ValueError("Escribe el nombre del examen.")
            with db() as con:
                con.execute("UPDATE exams SET title=?, description=?, questions=?, updated_at=? WHERE id=?",
                            (title, request.form.get("description","").strip(),
                             json.dumps(questions, ensure_ascii=False), datetime.now().strftime("%Y-%m-%d %H:%M:%S"), exam_id))
            flash("Cambios guardados. Los nuevos intentos utilizarán la versión actualizada.", "success")
            return redirect(url_for("dashboard"))
        except Exception as exc:
            flash(str(exc), "error")
    return render_template("edit.html", exam=exam, questions_json=json.dumps(json.loads(exam["questions"]), ensure_ascii=False, indent=2))

@app.route("/maestro/examen/<int:exam_id>/estado", methods=["POST"])
def toggle_exam(exam_id):
    if not teacher_required(): return redirect(url_for("teacher_login"))
    with db() as con:
        con.execute("UPDATE exams SET active=CASE active WHEN 1 THEN 0 ELSE 1 END WHERE id=?", (exam_id,))
    return redirect(url_for("dashboard"))

@app.route("/maestro/plantilla")
def template_xlsx():
    if not teacher_required(): return redirect(url_for("teacher_login"))
    wb = Workbook()
    ws = wb.active
    ws.title = "Preguntas"
    ws.append(["Pregunta", "Tipo", "Opcion A", "Opcion B", "Opcion C", "Opcion D", "Correcta"])
    ws.append(["¿Qué es el CPU?", "opcion_multiple", "Procesador", "Monitor", "Teclado", "Impresora", "A"])
    ws.append(["¿Internet es una red mundial?", "verdadero_falso", "Verdadero", "Falso", "", "", "V"])
    style_sheet(ws)
    stream = io.BytesIO()
    wb.save(stream); stream.seek(0)
    return send_file(stream, as_attachment=True, download_name="plantilla_examenes.xlsx",
                     mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")

@app.route("/examen/<slug>", methods=["GET"])
def take_exam(slug):
    with db() as con:
        exam = con.execute("SELECT * FROM exams WHERE slug=?", (slug,)).fetchone()
        # La validación del grupo se realiza al enviar, cuando ya se conocen grado y grupo.
        attempt = None
    if not exam: return render_template("result.html", error="El enlace del examen no existe."), 404
    if not exam["active"]: return render_template("result.html", error="Este examen está cerrado por el maestro."), 403
    remaining = ip_lock_remaining()
    if remaining:
        return render_template("result.html", locked=True, remaining_seconds=remaining), 429
    return render_template("exam.html", exam=exam, questions=json.loads(exam["questions"]))

@app.route("/examen/<slug>/estado-envio", methods=["GET"])
def exam_submission_status(slug):
    with db() as con:
        exam = con.execute("SELECT id FROM exams WHERE slug=?", (slug,)).fetchone()
    if not exam:
        return jsonify({"error": "Examen no encontrado"}), 404
    remaining = ip_lock_remaining()
    response = jsonify({"submitted": remaining > 0, "remaining_seconds": remaining})
    response.headers["Cache-Control"] = "no-store, no-cache, must-revalidate, max-age=0"
    return response

@app.route("/examen/<slug>/bloqueado", methods=["GET"])
def exam_locked(slug):
    with db() as con:
        exam = con.execute("SELECT id FROM exams WHERE slug=?", (slug,)).fetchone()
    if not exam:
        return render_template("result.html", error="El enlace del examen no existe."), 404
    remaining = ip_lock_remaining()
    if remaining <= 0:
        return redirect(url_for("take_exam", slug=slug))
    return render_template("result.html", locked=True, remaining_seconds=remaining), 200

@app.route("/examen/<slug>/enviar", methods=["POST"])
def submit_exam(slug):
    with db() as con:
        exam = con.execute("SELECT * FROM exams WHERE slug=?", (slug,)).fetchone()
    if not exam: return "Examen no encontrado", 404
    if not exam["active"]: return render_template("result.html", error="Este examen está cerrado."), 403
    questions = json.loads(exam["questions"])
    automatic = request.form.get("auto_submit") == "1"
    name = request.form.get("student_name","").strip()
    grade = request.form.get("grade","").strip()
    group = request.form.get("group","").strip()
    # El envío automático por cambio de pestaña también debe quedar registrado
    # aunque el alumno todavía no haya completado sus datos personales.
    if automatic:
        name = name or "No proporcionado (envío automático)"
        grade = grade or "No proporcionado"
        group = group or "No proporcionado"
    elif not name or not grade or not group:
        return render_template("result.html", error="Completa tu nombre, grado y grupo."), 400
    selected, correct, answers = [], 0, []
    for i, q in enumerate(questions):
        raw = request.form.get(f"q{i}")
        if raw is None:
            if automatic: selected.append(None); answers.append("Sin responder"); continue
            return render_template("result.html", error=f"Falta responder la pregunta {i+1}."), 400
        try: value = int(raw)
        except ValueError: return render_template("result.html", error="Respuesta no válida."), 400
        if value < 0 or value >= len(q["options"]): return render_template("result.html", error="Respuesta no válida."), 400
        selected.append(value)
        letter = ("V" if value == 0 else "F") if q["type"] == "true_false" else LETTERS[value]
        answers.append(letter)
        if letter == q["correct"]: correct += 1
    total = len(questions); score = round(correct / total * 10, 2)
    now_dt = datetime.now()
    now = now_dt.strftime("%Y-%m-%d %H:%M:%S")
    kind = "Automático" if automatic else "Manual"
    ip = ip_address()
    blocked_until = now_dt.timestamp() + 1800
    with excel_lock, db() as con:
        lock = con.execute("SELECT blocked_until FROM ip_locks WHERE ip=?", (ip,)).fetchone()
        if lock and lock["blocked_until"] > now_dt.timestamp():
            return render_template("result.html", locked=True,
                remaining_seconds=int(lock["blocked_until"] - now_dt.timestamp())), 429
        con.execute("""INSERT INTO ip_locks(ip,blocked_until,submitted_at) VALUES(?,?,?)
                    ON CONFLICT(ip) DO UPDATE SET blocked_until=excluded.blocked_until,
                    submitted_at=excluded.submitted_at""", (ip, blocked_until, now))
        con.execute("INSERT INTO attempts(exam_id,ip,name,grade,group_name,submitted_at,score,correct,total,kind,answers) VALUES(?,?,?,?,?,?,?,?,?,?,?)",
                    (exam["id"],ip,name,grade,group,now,score,correct,total,kind,json.dumps(answers,ensure_ascii=False)))
        ensure_results()
        wb = load_workbook(EXCEL_FILE); ws = wb["Resultados"]
        ws.append([now, exam["title"], name, grade, group, correct, total, score, ip, kind, ", ".join(answers)])
        style_sheet(ws); wb.save(EXCEL_FILE)
    return render_template("result.html", score=score, correct=correct, total=total,
                           locked=True, remaining_seconds=1800)

@app.route("/maestro/resultados")
def download_results():
    if not teacher_required(): return redirect(url_for("teacher_login"))
    ensure_results()
    return send_file(EXCEL_FILE, as_attachment=True, download_name="resultados_examen.xlsx")

@app.route("/descargar")
def old_download():
    return redirect(url_for("teacher_login"))

@app.errorhandler(413)
def too_large(_):
    return "El archivo supera el límite de 4 MB.", 413

if __name__ == "__main__":
    init_db()
    ensure_results()
    app.run(host="0.0.0.0", port=int(os.environ.get("PORT",5000)), debug=False, threaded=True)
