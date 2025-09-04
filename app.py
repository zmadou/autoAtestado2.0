from flask import Flask, request, jsonify
import os
import datetime
import threading

from autoatestado import processar_atestados  # usa sua automação

# App + estáticos
app = Flask(__name__, static_folder="static", static_url_path="/static")

# Pasta de uploads
UPLOAD_FOLDER = "uploads"
os.makedirs(UPLOAD_FOLDER, exist_ok=True)
app.config["UPLOAD_FOLDER"] = UPLOAD_FOLDER


# =========================
# HOME
# =========================
@app.route("/")
def index():
    return app.send_static_file("index.html")


# =========================
# UPLOAD DE PLANILHA
# =========================
@app.route("/upload", methods=["POST"])
def upload_file():
    if "file" not in request.files:
        return jsonify({"ok": False, "error": "No file part"}), 400
    f = request.files["file"]
    if f.filename == "":
        return jsonify({"ok": False, "error": "No selected file"}), 400

    filename = f.filename
    path = os.path.join(app.config["UPLOAD_FOLDER"], filename)
    f.save(path)
    return jsonify({"ok": True, "filename": filename})


# =========================
# CONTROLE DA AUTOMAÇÃO /api/*
# =========================
is_running = False
is_paused = False
resume_event = threading.Event(); resume_event.set()
stop_event = threading.Event()
worker_thread = None
status_msgs = []  # histórico de mensagens

def emit(msg: str):
    timestamp = datetime.datetime.now().strftime("%H:%M:%S")
    line = f"{timestamp} | {msg}"
    print(line)
    status_msgs.append(line)
    if len(status_msgs) > 1000:
        status_msgs.pop(0)

def _worker(user, password, excel_filename):
    global is_running, is_paused
    try:
        excel_path = os.path.join(app.config["UPLOAD_FOLDER"], excel_filename)
        if not os.path.exists(excel_path):
            emit(f"❌ Planilha não encontrada: {excel_path}")
            return

        emit(f"Iniciando automação real… user={user}, excel={excel_filename}")
        processar_atestados(
            user=user,
            password=password,
            excel_path=excel_path,
            status_cb=emit,
            resume_event=resume_event,
            stop_event=stop_event
        )
        emit("✅ Automação finalizada.")
    finally:
        is_running = False
        is_paused = False
        stop_event.clear()
        resume_event.set()

@app.route("/api/start", methods=["POST"])
def api_start():
    global is_running, is_paused, worker_thread
    data = request.get_json(silent=True) or {}
    user = data.get("user", "").strip()
    password = data.get("password", "").strip()
    excel = data.get("excel", "atestados.xlsx").strip()

    if not user or not password:
        return jsonify({"ok": False, "error": "Usuário e senha são obrigatórios."}), 400
    if is_running:
        return jsonify({"ok": False, "error": "Já está em execução."}), 409

    is_running = True
    is_paused = False
    stop_event.clear(); resume_event.set()

    worker_thread = threading.Thread(target=_worker, args=(user, password, excel), daemon=True)
    worker_thread.start()
    emit("Thread iniciada.")
    return jsonify({"ok": True})

@app.route("/api/pause", methods=["POST"])
def api_pause():
    global is_paused
    if not is_running:
        return jsonify({"ok": False, "error": "Não está em execução."}), 409
    if is_paused:
        return jsonify({"ok": False, "error": "Já está pausado."}), 409
    resume_event.clear(); is_paused = True
    emit("⏸️ Pausado.")
    return jsonify({"ok": True})

@app.route("/api/resume", methods=["POST"])
def api_resume():
    global is_paused
    if not is_running:
        return jsonify({"ok": False, "error": "Não está em execução."}), 409
    resume_event.set(); is_paused = False
    emit("▶️ Retomando…")
    return jsonify({"ok": True})

@app.route("/api/stop", methods=["POST"])
def api_stop():
    if not is_running:
        return jsonify({"ok": False, "error": "Não está em execução."}), 409
    stop_event.set(); resume_event.set()
    emit("⏹️ Parada solicitada.")
    return jsonify({"ok": True})

@app.route("/api/status", methods=["GET"])
def api_status():
    return jsonify({
        "running": is_running,
        "paused": is_paused,
        "messages": status_msgs[-300:],
    })

if __name__ == "__main__":
    # Rode: py app.py
    app.run(debug=True, port=5000)
