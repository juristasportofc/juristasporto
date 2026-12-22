from flask import Flask, render_template, send_from_directory
import openpyxl

app = Flask(__name__)

TEAM_NAME = "Juristas Porto Futebol Clube"
TEAM_COLORS = {
    "blue":   "#003366",
    "black":  "#0A0A0A",
    "white":  "#FFFFFF",
}

XLSX_PATH = r"C:\Users\Pedro Mata\Desktop\Juristas Site\Equipa_estrutura.xlsx"
CALENDARIO_PATH = r"C:\Users\Pedro Mata\Desktop\Juristas Site\Calendário.xlsx"
PHOTOS_PATH = r"C:\Users\Pedro Mata\Desktop\Juristas Site\Fotos Equipa"
GALERIA_PATH = r"C:\Users\Pedro Mata\Desktop\Juristas Site\Galeria"

PT_WEEKDAYS = {
    "Monday": "Segunda-feira",
    "Tuesday": "Terça-feira",
    "Wednesday": "Quarta-feira",
    "Thursday": "Quinta-feira",
    "Friday": "Sexta-feira",
    "Saturday": "Sábado",
    "Sunday": "Domingo",
}


def load_players():
    import os
    wb = openpyxl.load_workbook(XLSX_PATH)
    ws = wb.active
    rows = list(ws.iter_rows(values_only=True))
    if len(rows) < 2:
        return []
    header_idx = None
    for i, row in enumerate(rows):
        if any(cell is not None and str(cell).strip() for cell in row):
            header_idx = i
            break
    if header_idx is None:
        return []
    header = [str(h).strip() if h else "" for h in rows[header_idx]]
    players = []

    # Build a lookup of available player photos (case-insensitive, accent-insensitive)
    photo_lookup = {}
    if os.path.isdir(PHOTOS_PATH):
        for fname in os.listdir(PHOTOS_PATH):
            base = os.path.splitext(fname)[0]
            photo_lookup[_norm(base)] = fname

    for row in rows[header_idx + 1:]:
        if not any(row):
            continue
        data = dict(zip(header, row))
        name = data.get("Nome") or ""
        if not name:
            continue
        photo_fname = photo_lookup.get(_norm(str(name)))
        players.append({
            "name": str(name).strip(),
            "joined": data.get("Ano de entrada na equipa"),
            "number_blue": data.get("N.º - equipamento preto e azul"),
            "number_white": data.get("N.º - equipamento branco listado"),
            "photo": photo_fname,
        })
    return players


def _norm(s):
    """Normalize a string for matching: lowercase, strip accents."""
    import unicodedata
    s = str(s).strip().lower()
    s = unicodedata.normalize("NFD", s)
    s = "".join(c for c in s if unicodedata.category(c) != "Mn")
    return s.replace(" ", "").replace("-", "").replace("_", "")


def load_matches():
    wb = openpyxl.load_workbook(CALENDARIO_PATH)
    ws = wb.active
    rows = list(ws.iter_rows(values_only=True))
    if len(rows) < 2:
        return []
    header_idx = None
    for i, row in enumerate(rows):
        if any(cell is not None and str(cell).strip() for cell in row):
            if any("Data" in str(cell) for cell in row if cell):
                header_idx = i
                break
    if header_idx is None:
        return []
    header = [str(h).strip() if h else "" for h in rows[header_idx]]
    matches = []
    for row in rows[header_idx + 1:]:
        if not any(row):
            continue
        data = dict(zip(header, row))
        date = data.get("Data")
        home = data.get("Equipa da casa") or ""
        visitor = data.get("Equipa visitante") or ""
        if not date or (not home and not visitor):
            continue
        home = str(home).strip()
        visitor = str(visitor).strip()
        is_home = "Juristas" in home
        venue = "Casa" if is_home else "Fora"
        opponent = visitor if is_home else home
        if not opponent:
            continue
        matches.append({
            "date": date.strftime("%d/%m"),
            "day": PT_WEEKDAYS[date.strftime("%A")],
            "year": date.year,
            "time": "15:00",
            "venue": venue,
            "opponent": opponent,
        })
    return matches


PLAYERS = load_players()
PLAYERS_FIRST8 = PLAYERS[:8]
PLAYERS_REST = PLAYERS[8:]
MATCHES = load_matches()
MATCHES_2026 = [m for m in MATCHES if m["year"] == 2026]
MATCHES_2027 = [m for m in MATCHES if m["year"] == 2027]
MATCHES_2026_FIRST8 = MATCHES_2026[:8]
MATCHES_2026_REST = MATCHES_2026[8:]
MATCHES_2027_FIRST8 = MATCHES_2027[:8]
MATCHES_2027_REST = MATCHES_2027[8:]


@app.route("/")
def index():
    return render_template(
        "index.html",
        team_name=TEAM_NAME,
        colors=TEAM_COLORS,
        players_first8=PLAYERS_FIRST8,
        players_rest=PLAYERS_REST,
        players_count=len(PLAYERS),
        matches_2026_first8=MATCHES_2026_FIRST8,
        matches_2026_rest=MATCHES_2026_REST,
        matches_2026_count=len(MATCHES_2026),
        matches_2027_first8=MATCHES_2027_FIRST8,
        matches_2027_rest=MATCHES_2027_REST,
        matches_2027_count=len(MATCHES_2027),
        gallery_files_first8=GALLERY_FILES_FIRST8,
        gallery_files_rest=GALLERY_FILES_REST,
        gallery_files_count=len(GALLERY_FILES),
    )


@app.route("/contacto")
def contacto():
    return render_template("contacto.html", team_name=TEAM_NAME, colors=TEAM_COLORS)


@app.route("/fotos/<path:filename>")
def serve_photo(filename):
    return send_from_directory(PHOTOS_PATH, filename)


@app.route("/galeria-files/<path:filename>")
def serve_galeria_file(filename):
    return send_from_directory(GALERIA_PATH, filename)


def load_gallery_files():
    import os
    files = []
    if os.path.isdir(GALERIA_PATH):
        for fname in sorted(os.listdir(GALERIA_PATH)):
            ext = os.path.splitext(fname)[1].lower()
            if ext in (".jpg", ".jpeg", ".png", ".gif", ".webp"):
                files.append(fname)
    return files


GALLERY_FILES = load_gallery_files()
GALLERY_FILES_FIRST8 = GALLERY_FILES[:8]
GALLERY_FILES_REST = GALLERY_FILES[8:]


if __name__ == "__main__":
    app.run(debug=True)
