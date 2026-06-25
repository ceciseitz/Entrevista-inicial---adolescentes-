from flask import Flask, render_template, request, jsonify, send_file
from pathlib import Path
from datetime import datetime
from openpyxl import Workbook, load_workbook
import json

app = Flask(__name__)
BASE_DIR = Path(__file__).resolve().parent
DATA_DIR = BASE_DIR / "data"
DATA_DIR.mkdir(exist_ok=True)
CONFIG_PATH = DATA_DIR / "config.json"
DEFAULT_EXCEL_NAME = "entrevistas_rpg.xlsx"

HEADERS = [
    "fecha", "nombre", "pronombres", "edad", "mood_inicial",
    "fortalezas", "dificultades", "personas_importantes", "lo_que_me_mueve",
    "autoestima", "energia", "concentracion", "animo", "ansiedad", "sueno", "felicidad", "enojo",
    "casa_mejor", "casa_dificil", "casa_siento", "casa_cambio",
    "escuela_mejor", "escuela_dificil", "escuela_siento", "escuela_cambio",
    "amistades_mejor", "amistades_dificil", "amistades_siento", "amistades_cambio",
    "internet_mejor", "internet_dificil", "internet_siento", "internet_cambio",
    "cabeza_mejor", "cabeza_dificil", "cabeza_siento", "cabeza_cambio",
    "cuerpo_mejor", "cuerpo_dificil", "cuerpo_siento", "cuerpo_cambio",
    "recarga", "drena",
    "mito_demasiado", "mito_empezar_tareas", "mito_pensar_hablar", "mito_distraigo",
    "mito_comparo", "mito_no_encajo", "mito_cumplidos", "mito_lograr", "mito_frustro", "mito_autocritica",
    "mision_confianza", "mision_concentracion", "mision_organizacion", "mision_sueno",
    "mision_relaciones", "mision_emociones", "mision_autotrato", "mision_escuela",
    "mision_especial"
]


def load_config():
    if CONFIG_PATH.exists():
        try:
            return json.loads(CONFIG_PATH.read_text(encoding="utf-8"))
        except json.JSONDecodeError:
            return {}
    return {}


def save_config(config):
    CONFIG_PATH.write_text(json.dumps(config, ensure_ascii=False, indent=2), encoding="utf-8")


def get_save_dir():
    config = load_config()
    configured = config.get("save_dir")
    if configured:
        path = Path(configured).expanduser()
        try:
            path.mkdir(parents=True, exist_ok=True)
            return path
        except OSError:
            pass
    DATA_DIR.mkdir(exist_ok=True)
    return DATA_DIR


def get_excel_path():
    return get_save_dir() / DEFAULT_EXCEL_NAME


def ensure_workbook():
    excel_path = get_excel_path()
    excel_path.parent.mkdir(parents=True, exist_ok=True)
    if not excel_path.exists():
        wb = Workbook()
        ws = wb.active
        ws.title = "Entrevistas"
        ws.append(HEADERS)
        wb.save(excel_path)
    return excel_path


@app.route("/")
def index():
    return render_template("index.html")


@app.route("/settings")
def settings():
    save_dir = get_save_dir()
    excel_path = get_excel_path()
    return jsonify({
        "ok": True,
        "save_dir": str(save_dir),
        "excel": str(excel_path),
        "using_default": save_dir == DATA_DIR,
    })


@app.route("/choose-folder", methods=["POST"])
def choose_folder():
    try:
        import tkinter as tk
        from tkinter import filedialog

        root = tk.Tk()
        root.withdraw()
        root.attributes("-topmost", True)
        selected = filedialog.askdirectory(title="Elegir carpeta para guardar las entrevistas")
        root.destroy()

        if not selected:
            return jsonify({"ok": False, "message": "No se seleccionó ninguna carpeta."})

        save_dir = Path(selected).expanduser()
        save_dir.mkdir(parents=True, exist_ok=True)
        config = load_config()
        config["save_dir"] = str(save_dir)
        save_config(config)

        return jsonify({
            "ok": True,
            "message": "Carpeta de guardado actualizada.",
            "save_dir": str(save_dir),
            "excel": str(get_excel_path()),
        })
    except Exception as exc:
        return jsonify({
            "ok": False,
            "message": f"No se pudo abrir el selector de carpeta: {exc}",
        }), 500


@app.route("/save", methods=["POST"])
def save():
    excel_path = ensure_workbook()
    payload = request.get_json(force=True) or {}
    wb = load_workbook(excel_path)
    ws = wb.active
    row = []
    for h in HEADERS:
        if h == "fecha":
            row.append(datetime.now().strftime("%Y-%m-%d %H:%M:%S"))
        else:
            value = payload.get(h, "")
            if isinstance(value, list):
                value = "; ".join(value)
            row.append(value)
    ws.append(row)
    wb.save(excel_path)
    return jsonify({"ok": True, "message": "Entrevista guardada", "excel": str(excel_path), "save_dir": str(excel_path.parent)})


@app.route("/download")
def download():
    excel_path = ensure_workbook()
    return send_file(excel_path, as_attachment=True)


if __name__ == "__main__":
    app.run(debug=True)
