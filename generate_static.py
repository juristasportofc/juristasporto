import openpyxl, os, unicodedata

BASE = r"C:\Users\Pedro Mata\Desktop\Juristas Site"

def norm(s):
    s = str(s).strip().lower()
    s = unicodedata.normalize("NFD", s)
    s = "".join(c for c in s if unicodedata.category(c) != "Mn")
    return s.replace(" ", "").replace("-", "").replace("_", "")

# --- Players ---
wb = openpyxl.load_workbook(os.path.join(BASE, "Equipa_estrutura.xlsx"))
ws = wb.active
rows = list(ws.iter_rows(values_only=True))
header_idx = None
for i, row in enumerate(rows):
    if any(cell is not None and str(cell).strip() for cell in row):
        header_idx = i; break
header = [str(h).strip() if h else "" for h in rows[header_idx]]
photo_lookup = {}
photo_dir = os.path.join(BASE, "fotos-equipa")
if os.path.isdir(photo_dir):
    for f in os.listdir(photo_dir):
        photo_lookup[norm(os.path.splitext(f)[0])] = f

players = []
for row in rows[header_idx+1:]:
    if not any(row): continue
    data = dict(zip(header, row))
    name = data.get("Nome") or ""
    if not name: continue
    pname = norm(str(name))
    players.append({
        "name": str(name).strip(),
        "joined": data.get("Ano de entrada na equipa"),
        "nb": data.get("N.º - equipamento preto e azul"),
        "nw": data.get("N.º - equipamento branco listado"),
        "photo": photo_lookup.get(pname),
    })

# --- Matches ---
PT_WEEKDAYS = {"Monday":"Segunda-feira","Tuesday":"Terça-feira","Wednesday":"Quarta-feira","Thursday":"Quinta-feira","Friday":"Sexta-feira","Saturday":"Sábado","Sunday":"Domingo"}
wb = openpyxl.load_workbook(os.path.join(BASE, "Calendário.xlsx"))
ws = wb.active
rows = list(ws.iter_rows(values_only=True))
header_idx = None
for i, row in enumerate(rows):
    if any(cell is not None and str(cell).strip() for cell in row):
        if any("Data" in str(cell) for cell in row if cell):
            header_idx = i; break
header = [str(h).strip() if h else "" for h in rows[header_idx]]
matches = []
for row in rows[header_idx+1:]:
    if not any(row): continue
    data = dict(zip(header, row))
    date = data.get("Data"); home = str(data.get("Equipa da casa") or "").strip(); visitor = str(data.get("Equipa visitante") or "").strip()
    if not date or (not home and not visitor): continue
    is_home = "Juristas" in home
    venue = "Casa" if is_home else "Fora"
    opponent = visitor if is_home else home
    if not opponent: continue
    matches.append({
        "date": date.strftime("%d/%m"),
        "day": PT_WEEKDAYS[date.strftime("%A")],
        "year": date.year,
        "time": "15:00",
        "venue": venue,
        "opponent": opponent,
    })

matches_2026 = [m for m in matches if m["year"]==2026]
matches_2027 = [m for m in matches if m["year"]==2027]

# --- Gallery ---
galeria_dir = os.path.join(BASE, "galeria")
gallery_files = []
if os.path.isdir(galeria_dir):
    for f in sorted(os.listdir(galeria_dir)):
        ext = os.path.splitext(f)[1].lower()
        if ext in (".jpg",".jpeg",".png",".gif",".webp"):
            gallery_files.append(f)

# ---------- Build HTML ----------
def esc(s):
    return str(s).replace("&","&amp;").replace("<","&lt;").replace(">","&gt;").replace('"',"&quot;")

player_cards_first8 = ""
player_cards_rest = ""
for p in players[:8]:
    bg = f"background-image: linear-gradient(rgba(0,0,0,0.55), rgba(0,0,0,0.55)), url('fotos-equipa/{esc(p['photo'])}'); background-size: cover; background-position: center;" if p['photo'] else ""
    nw = f"<span class='number-white'>Branco: {esc(p['nw'])}</span>" if p['nw'] and str(p['nw']) != str(p['nb']) else ""
    player_cards_first8 += f"""<div class="player-card" style="{bg}">
        <span class="number">Nº {esc(p['nb'])}</span>
        <span class="name">{esc(p['name'])}</span>
        <span class="joined">Entrada: {esc(p['joined'])}</span>
        {nw}
    </div>"""
for p in players[8:]:
    bg = f"background-image: linear-gradient(rgba(0,0,0,0.55), rgba(0,0,0,0.55)), url('fotos-equipa/{esc(p['photo'])}'); background-size: cover; background-position: center;" if p['photo'] else ""
    nw = f"<span class='number-white'>Branco: {esc(p['nw'])}</span>" if p['nw'] and str(p['nw']) != str(p['nb']) else ""
    player_cards_rest += f"""<div class="player-card hidden" style="{bg}">
        <span class="number">Nº {esc(p['nb'])}</span>
        <span class="name">{esc(p['name'])}</span>
        <span class="joined">Entrada: {esc(p['joined'])}</span>
        {nw}
    </div>"""

match_cards_2026_first8 = ""
match_cards_2026_rest = ""
for m in matches_2026[:8]:
    match_cards_2026_first8 += f"""<div class="match-card">
        <div class="match-date"><span class="match-day">{esc(m['date'])} — {esc(m['day'])}</span><span class="match-time">{esc(m['time'])}</span></div>
        <div class="match-teams"><span class="match-home">{esc(m['opponent'])}</span><span class="match-venue">{esc(m['venue'])}</span></div>
    </div>"""
for m in matches_2026[8:]:
    match_cards_2026_rest += f"""<div class="match-card hidden">
        <div class="match-date"><span class="match-day">{esc(m['date'])} — {esc(m['day'])}</span><span class="match-time">{esc(m['time'])}</span></div>
        <div class="match-teams"><span class="match-home">{esc(m['opponent'])}</span><span class="match-venue">{esc(m['venue'])}</span></div>
    </div>"""

match_cards_2027_first8 = ""
match_cards_2027_rest = ""
for m in matches_2027[:8]:
    match_cards_2027_first8 += f"""<div class="match-card">
        <div class="match-date"><span class="match-day">{esc(m['date'])} — {esc(m['day'])}</span><span class="match-time">{esc(m['time'])}</span></div>
        <div class="match-teams"><span class="match-home">{esc(m['opponent'])}</span><span class="match-venue">{esc(m['venue'])}</span></div>
    </div>"""
for m in matches_2027[8:]:
    match_cards_2027_rest += f"""<div class="match-card hidden">
        <div class="match-date"><span class="match-day">{esc(m['date'])} — {esc(m['day'])}</span><span class="match-time">{esc(m['time'])}</span></div>
        <div class="match-teams"><span class="match-home">{esc(m['opponent'])}</span><span class="match-venue">{esc(m['venue'])}</span></div>
    </div>"""

photo_items_first8 = ""
photo_items_rest = ""
for f in gallery_files[:8]:
    photo_items_first8 += f"""<div class="photo-item"><img src="galeria/{esc(f)}" alt="{esc(f)}" class="gallery-img" onclick="openLightbox(this)"><p class="photo-caption">{esc(f)}</p></div>"""
for f in gallery_files[8:]:
    photo_items_rest += f"""<div class="photo-item hidden"><img src="galeria/{esc(f)}" alt="{esc(f)}" class="gallery-img" onclick="openLightbox(this)"><p class="photo-caption">{esc(f)}</p></div>"""

toggle_players_btn = f"<button type='button' id='toggle-players' class='btn' style='margin:20px auto;display:block;'>Ver mais jogadores</button>" if len(players)>8 else ""
toggle_matches_2026_btn = f"<button type='button' id='toggle-matches-2026' class='btn' style='margin:20px auto;display:block;'>Ver mais jogos</button>" if len(matches_2026)>8 else ""
toggle_matches_2027_btn = f"<button type='button' id='toggle-matches-2027' class='btn' style='margin:20px auto;display:block;'>Ver mais jogos</button>" if len(matches_2027)>8 else ""
toggle_photos_btn = f"<button type='button' id='toggle-photos' class='btn' style='margin:20px auto;display:block;'>Ver mais fotos</button>" if len(gallery_files)>8 else ""

css = """
* { margin: 0; padding: 0; box-sizing: border-box; }
:root { --blue: #003366; --black: #0A0A0A; --white: #FFFFFF; --gray: #f5f5f5; }
html { scroll-behavior: smooth; }
body { font-family: Arial, Helvetica, sans-serif; background: var(--white); color: var(--black); line-height: 1.6; }
.container { max-width: 1100px; margin: 0 auto; padding: 0 20px; }
/* Header */
.site-header { background: var(--blue); color: var(--white); padding: 20px 0; text-align: center; }
.header-inner { position: relative; min-height: 200px; }
.logo-left { text-align: center; padding-top: 20px; }
.logo-link { display: inline-block; }
.site-header .logo { width: 220px; height: auto; display: block; margin: 0 auto 15px; background: var(--blue); border-radius: 8px; transition: transform 0.2s; }
.logo-link:hover .logo { transform: scale(1.05); }
.club-name { font-size: 1.8rem; margin-bottom: 6px; }
.tagline { font-size: 0.95rem; max-width: 700px; margin: 0 auto; opacity: 0.9; }
.social { display: flex; gap: 12px; align-items: center; position: absolute; top: 20px; right: 0; }
.social a img { width: 40px; height: 40px; display: block; border-radius: 6px; transition: opacity 0.2s; }
.social a:hover img { opacity: 0.8; }
/* Topbar / Navigation */
.topbar { background: var(--blue); }
.topbar-inner { padding: 0 20px; }
.nav-links { display: flex; justify-content: space-between; flex-wrap: wrap; gap: 20px; width: 100%; list-style: none; }
.nav-links a { color: var(--white); text-decoration: none; font-weight: bold; font-size: 1.125rem; padding: 12px 0; display: block; transition: color 0.2s; }
.nav-links a:hover { color: #ffd700; }
/* Background / Hero */
.background { background: linear-gradient(rgba(10,10,10,0.75), rgba(10,10,10,0.75)), url("static/images/background.jpeg") center/cover no-repeat; color: var(--white); text-align: center; padding: 220px 0; }
.background .container { transform: translateY(150px); }
.background h2 { font-size: 3.5rem; margin-bottom: 10px; }
/* About */
.about { padding: 60px 0; background: var(--gray); }
.about h2 { text-align: center; margin-bottom: 40px; color: var(--blue); font-size: 2rem; }
.about-grid { display: grid; grid-template-columns: 1fr 1fr; gap: 40px; align-items: start; }
.about-text p { margin-bottom: 15px; font-size: 1rem; color: #333; }
.about-stats { display: flex; flex-direction: column; gap: 20px; }
.stat { background: var(--blue); color: var(--white); padding: 20px; border-radius: 8px; text-align: center; }
.stat-number { display: block; font-size: 2rem; font-weight: bold; }
.stat-label { font-size: 0.9rem; opacity: 0.9; }
/* Players */
.players { padding: 50px 0; text-align: center; }
.players h2 { margin-bottom: 30px; color: var(--blue); font-size: 2rem; }
.player-grid { display: grid; grid-template-columns: repeat(auto-fit, minmax(200px, 1fr)); gap: 20px; }
.player-card { background: var(--black); color: var(--white); padding: 25px; border-radius: 8px; transition: transform 0.2s, box-shadow 0.2s; display: flex; flex-direction: column; justify-content: flex-end; text-shadow: 0 1px 3px rgba(0,0,0,0.8); }
.player-card:hover { transform: translateY(-5px); box-shadow: 0 10px 25px rgba(0,0,0,0.3); }
.player-card .number { font-size: 2rem; font-weight: bold; color: var(--white); display: block; margin-bottom: 4px; text-shadow: 0 1px 3px rgba(0,0,0,0.6); }
.player-card .name { font-size: 1.25rem; font-weight: bold; color: var(--white); margin-top: 8px; display: block; text-shadow: 0 1px 3px rgba(0,0,0,0.8); }
.player-card .joined { font-size: 0.85rem; opacity: 0.9; display: block; margin-top: 4px; }
.player-card .number-white { font-size: 0.85rem; opacity: 0.8; display: block; margin-top: 4px; color: var(--white); }
/* Matches */
.matches { padding: 50px 0; text-align: center; background: var(--gray); }
.matches h2 { margin-bottom: 30px; color: var(--blue); font-size: 2rem; }
.match-list { display: grid; grid-template-columns: repeat(auto-fit, minmax(250px, 1fr)); gap: 20px; }
.match-card { background: var(--white); border: 2px solid var(--blue); border-radius: 8px; padding: 20px; transition: background 0.2s; }
.match-card:hover { background: #f0f4f8; }
.match-date { margin-bottom: 10px; }
.match-day { display: block; font-size: 1.5rem; font-weight: bold; color: var(--blue); }
.match-time { font-size: 0.95rem; color: #666; }
.match-teams { font-size: 1.1rem; font-weight: bold; }
.match-venue { display: block; font-size: 0.85rem; font-weight: normal; color: #666; margin-top: 4px; }
/* Tabs */
.tab-bar { display: flex; gap: 10px; justify-content: center; flex-wrap: wrap; margin-bottom: 20px; }
.tab-btn { background: var(--blue); color: var(--white); border: none; padding: 10px 20px; border-radius: 6px; font-weight: bold; cursor: pointer; transition: background 0.2s; }
.tab-btn:hover { background: #002244; }
.tab-btn.active { background: #ffd700; color: var(--black); }
.tab-content { display: none; }
.tab-content.active { display: block; }
/* Galeria */
.galeria { padding: 60px 0; background: var(--gray); }
.galeria h2 { text-align: center; margin-bottom: 30px; color: var(--blue); font-size: 2rem; }
.gallery-tabs { display: flex; justify-content: center; gap: 10px; margin-bottom: 30px; flex-wrap: wrap; }
.gallery-tab { background: var(--blue); color: var(--white); border: none; padding: 10px 20px; border-radius: 6px; font-weight: bold; cursor: pointer; transition: background 0.2s; }
.gallery-tab:hover { background: #002244; }
.gallery-tab.active { background: #ffd700; color: var(--black); }
.photo-grid, .video-grid { display: grid; grid-template-columns: repeat(auto-fit, minmax(200px, 1fr)); gap: 20px; }
.photo-item { background: var(--black); border-radius: 8px; overflow: hidden; aspect-ratio: 1; position: relative; }
.photo-item img { width: 100%; height: 100%; object-fit: cover; display: block; transition: transform 0.2s; }
.photo-item:hover img { transform: scale(1.05); }
.photo-caption { text-align: center; margin-top: 8px; font-size: 0.9rem; color: #333; }
.video-item { background: var(--black); border-radius: 8px; aspect-ratio: 16 / 9; display: flex; align-items: center; justify-content: center; color: var(--white); font-size: 1.1rem; }
.video-placeholder { text-align: center; }
.video-note { text-align: center; margin-top: 20px; color: #666; font-size: 0.95rem; }
/* Lightbox */
.lightbox { display: none; position: fixed; z-index: 9999; padding-top: 60px; left: 0; top: 0; width: 100%; height: 100%; background-color: rgba(0,0,0,0.9); justify-content: center; align-items: center; }
.lightbox-content { max-width: 90%; max-height: 80vh; object-fit: contain; border-radius: 6px; box-shadow: 0 0 30px rgba(0,0,0,0.8); }
.lightbox-close { position: absolute; top: 20px; right: 30px; color: #fff; font-size: 40px; font-weight: bold; cursor: pointer; z-index: 10001; }
.lightbox-close:hover { color: #ffd700; }
.lightbox-caption { display: none; color: #fff; text-align: center; padding: 15px 0; font-size: 1rem; }
/* Footer */
.site-footer { background: var(--black); color: var(--white); text-align: center; padding: 30px 0; margin-top: 50px; }
.footer-social-text { margin-bottom: 10px; font-size: 0.95rem; opacity: 0.8; }
.footer-social a { color: #ffd700; text-decoration: none; margin: 0 6px; }
.footer-social a:hover { text-decoration: underline; }
/* Hidden */
.hidden { display: none !important; }
/* Responsive */
@media (max-width: 768px) {
  .header-inner { min-height: auto; padding: 20px 0; }
  .social { position: static; justify-content: center; margin-top: 15px; }
  .nav-links { justify-content: center; gap: 15px; }
  .about-grid { grid-template-columns: 1fr; }
  .background h2 { font-size: 2.5rem; }
  .about h2, .players h2, .matches h2 { font-size: 1.75rem; }
  .gallery-tabs { gap: 6px; }
  .gallery-tab { padding: 8px 14px; font-size: 0.9rem; }
}
@media (max-width: 480px) {
  .logo { width: 160px; }
  .social a img { width: 32px; height: 32px; }
}
"""

html = f"""<!DOCTYPE html>
<html lang="pt-PT">
<head>
    <meta charset="UTF-8">
    <meta name="viewport" content="width=device-width, initial-scale=1.0">
    <title>Juristas Porto Futebol Clube</title>
    <style>{css}</style>
</head>
<body>
    <header class="site-header">
        <div class="container header-inner">
            <div class="logo-left">
                <a href="#" class="logo-link">
                    <img src="static/images/sem-titulo.png" alt="Juristas Porto Futebol Clube logo" class="logo">
                </a>
                <h1 class="club-name">Juristas Porto Futebol Clube</h1>
                <p class="tagline">Equipa desportiva constituída por licenciados em Direito. A vencer há mais de 25 anos.</p>
            </div>
            <div class="social">
                <a href="https://www.instagram.com/juristasporto/" target="_blank" rel="noopener" aria-label="Instagram">
                    <img src="static/images/instagram-icon.png" alt="Instagram">
                </a>
                <a href="https://www.facebook.com/profile.php?id=100063702412139" target="_blank" rel="noopener" aria-label="Facebook">
                    <img src="static/images/facebook-icon.png" alt="Facebook">
                </a>
            </div>
        </div>
    </header>

    <div class="topbar">
        <div class="container topbar-inner">
            <div class="nav-links">
                <a href="#">Página Principal</a>
                <a href="#equipa">Equipa</a>
                <a href="#calendario">Calendário de Jogos</a>
                <a href="#sobre">Sobre o Clube</a>
                <a href="#galeria">Galeria</a>
                <a href="contacto.html">Contacto</a>
            </div>
        </div>
    </div>

    <main>
        <section class="background" id="inicio">
            <div class="container">
                <h2>Bem-vindo ao Juristas Porto Futebol Clube</h2>
            </div>
        </section>

        <section class="about" id="sobre">
            <div class="container">
                <h2>Sobre o Clube</h2>
                <div class="about-grid">
                    <div class="about-text">
                        <p>O Juristas Porto Futebol Clube foi fundado com o objetivo de unir a paixão pelo futebol com o rigor jurídico. Somos uma equipa composta maioritariamente por licenciados em Direito, que levam para o campo os valores da justiça, da disciplina e do fair play.</p>
                        <p>Com mais de 25 anos de história, vencemos dentro e fora de campo, sempre com o espírito de equipa e o compromisso com a excelência.</p>
                    </div>
                    <div class="about-stats">
                        <div class="stat"><span class="stat-number">25+</span><span class="stat-label">anos de história</span></div>
                        <div class="stat"><span class="stat-number">100%</span><span class="stat-label">licenciados em Direito</span></div>
                        <div class="stat"><span class="stat-number">4</span><span class="stat-label">presenças em mundiais</span></div>
                    </div>
                </div>
            </div>
        </section>

        <section class="players" id="equipa">
            <div class="container">
                <h2>Equipa</h2>
                <div class="player-grid" id="player-grid-all">
                    {player_cards_first8}
                    {player_cards_rest}
                </div>
                {toggle_players_btn}
            </div>
        </section>

        <section class="matches" id="calendario">
            <div class="container">
                <h2>Calendário de Jogos</h2>
                <div class="tab-bar">
                    <button type="button" class="tab-btn active" data-tab="2026">Jogos 2026</button>
                    <button type="button" class="tab-btn" data-tab="2027">Jogos 2027</button>
                </div>
                <div class="tab-content active" id="tab-2026">
                    <div class="match-list" id="match-grid-2026">
                        {match_cards_2026_first8}
                        {match_cards_2026_rest}
                    </div>
                    {toggle_matches_2026_btn}
                </div>
                <div class="tab-content hidden" id="tab-2027">
                    <div class="match-list" id="match-grid-2027">
                        {match_cards_2027_first8}
                        {match_cards_2027_rest}
                    </div>
                    {toggle_matches_2027_btn}
                </div>
            </div>
        </section>

        <section class="galeria" id="galeria">
            <div class="container">
                <h2>Galeria</h2>
                <div class="gallery-tabs">
                    <button type="button" class="gallery-tab active" data-gallery="fotos">Fotos</button>
                    <button type="button" class="gallery-tab" data-gallery="videos">Vídeos</button>
                </div>
                <div class="gallery-content active" id="gallery-fotos">
                    <div class="photo-grid" id="photo-grid-fotos">
                        {photo_items_first8}
                        {photo_items_rest}
                    </div>
                    {toggle_photos_btn}
                </div>
                <div class="gallery-content hidden" id="gallery-videos">
                    <div class="video-grid">
                        <div class="video-item"><p class="video-placeholder">🎥 Vídeo da equipa em breve</p></div>
                        <div class="video-item"><p class="video-placeholder">🎥 Momentos de jogo em breve</p></div>
                        <div class="video-item"><p class="video-placeholder">🎥 Treinos em breve</p></div>
                    </div>
                    <p class="video-note">Subscreva o nosso canal para acompanhar os vídeos da equipa.</p>
                </div>
            </div>
        </section>
    </main>

    <footer class="site-footer">
        <div class="container">
            <p>&copy; Juristas Porto Futebol Clube. Todos os direitos reservados.</p>
            <p class="footer-social-text">Siga-nos:</p>
            <div class="footer-social">
                <a href="https://www.instagram.com/juristasporto/" target="_blank" rel="noopener">Instagram</a>
                <span>|</span>
                <a href="https://www.facebook.com/profile.php?id=100063702412139" target="_blank" rel="noopener">Facebook</a>
            </div>
        </div>
    </footer>

    <div class="lightbox" id="lightbox">
        <span class="lightbox-close" id="lightbox-close">&times;</span>
        <img class="lightbox-content" id="lightbox-img">
        <div class="lightbox-caption" id="lightbox-caption"></div>
    </div>

    <script>
        var btn = document.getElementById('toggle-players');
        var hiddenCards = document.querySelectorAll('#player-grid-all .player-card.hidden');
        if (btn && hiddenCards.length) {{
            btn.addEventListener('click', function () {{
                var showing = !hiddenCards[0].classList.contains('hidden');
                hiddenCards.forEach(function (card) {{ card.classList.toggle('hidden'); }});
                btn.textContent = showing ? 'Ver mais jogadores' : 'Ver menos jogadores';
            }});
        }}

        function setupMatchToggle(year) {{
            var btn = document.getElementById('toggle-matches-' + year);
            var hiddenCards = document.querySelectorAll('#match-grid-' + year + ' .match-card.hidden');
            if (btn && hiddenCards.length) {{
                btn.addEventListener('click', function () {{
                    var showing = !hiddenCards[0].classList.contains('hidden');
                    hiddenCards.forEach(function (card) {{ card.classList.toggle('hidden'); }});
                    btn.textContent = showing ? 'Ver mais jogos' : 'Ver menos jogos';
                }});
            }}
        }}
        setupMatchToggle('2026');
        setupMatchToggle('2027');

        var tabBtns = document.querySelectorAll('.tab-btn');
        var tabContents = document.querySelectorAll('.tab-content');
        tabBtns.forEach(function (b) {{
            b.addEventListener('click', function () {{
                var tab = b.getAttribute('data-tab');
                tabBtns.forEach(function (x) {{ x.classList.remove('active'); }});
                tabContents.forEach(function (c) {{ c.classList.remove('active'); c.classList.add('hidden'); }});
                b.classList.add('active');
                var content = document.getElementById('tab-' + tab);
                content.classList.remove('hidden'); content.classList.add('active');
            }});
        }});

        var galleryTabs = document.querySelectorAll('.gallery-tab');
        var galleryContents = document.querySelectorAll('.gallery-content');
        galleryTabs.forEach(function (b) {{
            b.addEventListener('click', function () {{
                var tab = b.getAttribute('data-gallery');
                galleryTabs.forEach(function (x) {{ x.classList.remove('active'); }});
                galleryContents.forEach(function (c) {{ c.classList.remove('active'); c.classList.add('hidden'); }});
                b.classList.add('active');
                var content = document.getElementById('gallery-' + tab);
                content.classList.remove('hidden'); content.classList.add('active');
            }});
        }});

        var btnPhotos = document.getElementById('toggle-photos');
        var hiddenPhotos = document.querySelectorAll('#photo-grid-fotos .photo-item.hidden');
        if (btnPhotos && hiddenPhotos.length) {{
            btnPhotos.addEventListener('click', function () {{
                var showing = !hiddenPhotos[0].classList.contains('hidden');
                hiddenPhotos.forEach(function (card) {{ card.classList.toggle('hidden'); }});
                btnPhotos.textContent = showing ? 'Ver mais fotos' : 'Ver menos fotos';
            }});
        }}

        var lightbox = document.getElementById('lightbox');
        var lightboxImg = document.getElementById('lightbox-img');
        var lightboxClose = document.getElementById('lightbox-close');
        function openLightbox(img) {{
            lightboxImg.src = img.src;
            lightbox.style.display = 'flex';
            document.body.style.overflow = 'hidden';
        }}
        lightboxClose.addEventListener('click', function () {{
            lightbox.style.display = 'none'; document.body.style.overflow = '';
        }});
        lightbox.addEventListener('click', function (e) {{
            if (e.target === lightbox) {{
                lightbox.style.display = 'none'; document.body.style.overflow = '';
            }}
        }});
    </script>
</body>
</html>"""

out = os.path.join(BASE, "index.html")
with open(out, "w", encoding="utf-8") as f:
    f.write(html)
print(f"Wrote {out} ({len(html)} chars)")
print(f"Players: {len(players)}, Matches 2026: {len(matches_2026)}, Matches 2027: {len(matches_2027)}, Gallery files: {len(gallery_files)}")
