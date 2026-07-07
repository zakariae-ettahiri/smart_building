"""Generate a premium PFE soutenance PowerPoint for Smart Building.

Usage:
    pip install python-pptx
    python docs/presentation/generate_presentation.py
"""

from datetime import datetime
from pathlib import Path

from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import MSO_AUTO_SIZE, PP_ALIGN
from pptx.util import Inches, Pt


REPO_ROOT = Path(__file__).resolve().parents[2]
OUTPUT_PATH = Path(__file__).with_name("soutenance_smart_building_pfe.pptx")
CAPTURES_DIR = REPO_ROOT / "captures"
TOTAL_SLIDES = 15

SLIDE_W = Inches(13.333)
SLIDE_H = Inches(7.5)

NAVY = RGBColor(7, 32, 73)
BLUE = RGBColor(14, 83, 170)
CYAN = RGBColor(19, 184, 216)
ORANGE = RGBColor(245, 130, 32)
GREEN = RGBColor(34, 156, 95)
INK = RGBColor(24, 33, 48)
MUTED = RGBColor(97, 112, 132)
PALE = RGBColor(246, 249, 253)
PALE_BLUE = RGBColor(232, 244, 255)
LINE = RGBColor(220, 228, 238)
WHITE = RGBColor(255, 255, 255)

FONT_TITLE = "Aptos Display"
FONT_BODY = "Aptos"

CAPTURES = {
    "architecture": CAPTURES_DIR / "architecture_générale.png",
    "pipeline": CAPTURES_DIR / "pipeline_donnees.png",
    "dashboard": CAPTURES_DIR / "dashbord_building.png",
    "room": CAPTURES_DIR / "room_details_capteur.png",
    "anomaly": CAPTURES_DIR / "affiche_anomaly.png",
    "forecast": CAPTURES_DIR / "result_forcast.png",
}


def set_background(slide, color=WHITE):
    fill = slide.background.fill
    fill.solid()
    fill.fore_color.rgb = color


def solid(shape, color, line_color=None):
    shape.fill.solid()
    shape.fill.fore_color.rgb = color
    if line_color is None:
        shape.line.fill.background()
    else:
        shape.line.color.rgb = line_color


def add_text(slide, text, left, top, width, height, size=18, color=INK, bold=False, align=PP_ALIGN.LEFT):
    box = slide.shapes.add_textbox(Inches(left), Inches(top), Inches(width), Inches(height))
    frame = box.text_frame
    frame.clear()
    frame.word_wrap = True
    frame.auto_size = MSO_AUTO_SIZE.TEXT_TO_FIT_SHAPE
    paragraph = frame.paragraphs[0]
    paragraph.alignment = align
    run = paragraph.add_run()
    run.text = text
    run.font.name = FONT_TITLE if bold else FONT_BODY
    run.font.size = Pt(size)
    run.font.bold = bold
    run.font.color.rgb = color
    return box


def add_lines(slide, lines, left, top, width, height, size=16, color=MUTED, gap=7):
    box = slide.shapes.add_textbox(Inches(left), Inches(top), Inches(width), Inches(height))
    frame = box.text_frame
    frame.clear()
    frame.word_wrap = True
    for index, line in enumerate(lines[:4]):
        paragraph = frame.paragraphs[0] if index == 0 else frame.add_paragraph()
        paragraph.text = line
        paragraph.font.name = FONT_BODY
        paragraph.font.size = Pt(size)
        paragraph.font.color.rgb = color
        paragraph.space_after = Pt(gap)
    return box


def add_footer(slide, number):
    add_text(slide, "Smart Building Monitoring System", 0.65, 7.08, 3.8, 0.22, size=8.5, color=MUTED)
    add_text(slide, f"{number:02d}/{TOTAL_SLIDES:02d}", 12.0, 7.08, 0.65, 0.22, size=8.5, color=MUTED, align=PP_ALIGN.RIGHT)


def add_header(slide, number, title, kicker=None, accent=CYAN):
    add_text(slide, f"{number:02d}", 0.62, 0.28, 0.42, 0.25, size=11, color=accent, bold=True)
    add_text(slide, title, 1.04, 0.22, 9.8, 0.58, size=31, color=NAVY, bold=True)
    line = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(1.05), Inches(0.92), Inches(1.25), Inches(0.045))
    solid(line, accent)
    if kicker:
        add_text(slide, kicker, 1.05, 1.03, 8.6, 0.24, size=10.5, color=MUTED)
    add_footer(slide, number)


def add_frame(slide, left, top, width, height, fill=WHITE, line=LINE):
    shape = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(left), Inches(top), Inches(width), Inches(height))
    solid(shape, fill, line)
    return shape


def add_image(slide, key, label, left, top, width, height, caption=None):
    add_frame(slide, left, top, width, height, WHITE, LINE)
    pad = 0.08
    caption_h = 0.28 if caption else 0
    image_left = left + pad
    image_top = top + pad
    image_width = width - 2 * pad
    image_height = height - 2 * pad - caption_h
    path = CAPTURES[key]
    if path.exists():
        slide.shapes.add_picture(str(path), Inches(image_left), Inches(image_top), width=Inches(image_width), height=Inches(image_height))
    else:
        add_placeholder(slide, label, image_left, image_top, image_width, image_height)
    if caption:
        add_text(slide, caption, left + 0.18, top + height - 0.26, width - 0.36, 0.15, size=8.5, color=MUTED, align=PP_ALIGN.CENTER)


def add_placeholder(slide, label, left, top, width, height):
    box = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(left), Inches(top), Inches(width), Inches(height))
    solid(box, PALE_BLUE, CYAN)
    add_text(slide, "Capture manquante", left + 0.25, top + height / 2 - 0.22, width - 0.5, 0.18, size=15, color=NAVY, bold=True, align=PP_ALIGN.CENTER)
    add_text(slide, label, left + 0.25, top + height / 2 + 0.05, width - 0.5, 0.18, size=9, color=MUTED, align=PP_ALIGN.CENTER)


def add_pill(slide, text, left, top, width, color=PALE_BLUE, text_color=NAVY):
    shape = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(left), Inches(top), Inches(width), Inches(0.34))
    solid(shape, color, color)
    add_text(slide, text, left + 0.08, top + 0.065, width - 0.16, 0.14, size=8.8, color=text_color, bold=True, align=PP_ALIGN.CENTER)


def add_big_number(slide, value, label, left, top, accent=CYAN):
    add_text(slide, value, left, top, 1.65, 0.36, size=26, color=accent, bold=True, align=PP_ALIGN.CENTER)
    add_text(slide, label, left - 0.12, top + 0.45, 1.9, 0.24, size=9.2, color=MUTED, align=PP_ALIGN.CENTER)


def add_arrow(slide, left, top, width, height, color=CYAN):
    arrow = slide.shapes.add_shape(MSO_SHAPE.RIGHT_ARROW, Inches(left), Inches(top), Inches(width), Inches(height))
    solid(arrow, color, color)


def add_vertical_marker(slide, left, top, height, color=CYAN):
    marker = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(left), Inches(top), Inches(0.06), Inches(height))
    solid(marker, color)


def slide_title(prs):
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    set_background(slide, PALE)

    left_band = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, 0, 0, Inches(3.25), SLIDE_H)
    solid(left_band, NAVY)
    cyan_bar = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(3.25), 0, Inches(0.09), SLIDE_H)
    solid(cyan_bar, CYAN)
    circle = slide.shapes.add_shape(MSO_SHAPE.OVAL, Inches(0.64), Inches(0.58), Inches(1.04), Inches(1.04))
    solid(circle, CYAN, CYAN)
    add_text(slide, "SB", 0.64, 0.89, 1.04, 0.2, size=19, color=WHITE, bold=True, align=PP_ALIGN.CENTER)
    add_text(slide, "PFE\n2026", 0.72, 6.2, 1.1, 0.42, size=13, color=WHITE, bold=True)

    add_text(slide, "Smart Building", 4.05, 1.55, 7.8, 0.62, size=42, color=NAVY, bold=True)
    add_text(slide, "Monitoring System", 4.05, 2.18, 7.8, 0.62, size=42, color=BLUE, bold=True)
    add_text(slide, "Plateforme data-driven de monitoring intelligent des bâtiments", 4.08, 3.05, 7.3, 0.28, size=17, color=MUTED)

    add_frame(slide, 4.08, 4.08, 7.75, 1.04, WHITE, LINE)
    add_text(slide, "Collecter • Stocker • Analyser • Alerter • Prévoir", 4.28, 4.39, 7.35, 0.28, size=18, color=NAVY, bold=True, align=PP_ALIGN.CENTER)
    add_pill(slide, "MQTT", 4.12, 5.62, 0.82, CYAN, WHITE)
    add_pill(slide, "TimescaleDB", 5.12, 5.62, 1.25, PALE_BLUE, NAVY)
    add_pill(slide, "Agents métier", 6.56, 5.62, 1.30, PALE_BLUE, NAVY)
    add_pill(slide, "Machine Learning", 8.05, 5.62, 1.55, ORANGE, WHITE)
    add_pill(slide, "Dashboard", 9.78, 5.62, 1.05, PALE_BLUE, NAVY)
    add_footer(slide, 1)


def slide_context(prs):
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    set_background(slide)
    add_header(slide, 2, "Contexte : pourquoi Smart Building ?", "Des bâtiments instrumentés qui produisent des flux continus.")
    add_text(slide, "Le besoin", 0.95, 1.75, 2.2, 0.35, size=22, color=NAVY, bold=True)
    add_lines(slide, ["Superviser en temps réel", "Comprendre rapidement l’état du bâtiment", "Passer de la donnée brute à l’action"], 0.98, 2.45, 4.15, 1.15, size=18, color=INK, gap=9)
    add_big_number(slide, "24/7", "monitoring", 1.0, 5.05, CYAN)
    add_big_number(slide, "IoT", "capteurs", 3.0, 5.05, BLUE)
    add_big_number(slide, "ML", "analyse", 5.0, 5.05, ORANGE)
    visual = slide.shapes.add_shape(MSO_SHAPE.OVAL, Inches(7.45), Inches(1.75), Inches(3.35), Inches(3.35))
    solid(visual, PALE_BLUE, PALE_BLUE)
    add_text(slide, "Bâtiment\nintelligent", 8.05, 2.86, 2.2, 0.45, size=24, color=NAVY, bold=True, align=PP_ALIGN.CENTER)
    for x, y, label in [(7.0, 1.9, "T°"), (10.68, 2.0, "CO₂"), (7.35, 5.0, "Lux"), (10.35, 4.85, "Eau")]:
        node = slide.shapes.add_shape(MSO_SHAPE.OVAL, Inches(x), Inches(y), Inches(0.7), Inches(0.7))
        solid(node, WHITE, CYAN)
        add_text(slide, label, x, y + 0.23, 0.7, 0.16, size=10.5, color=NAVY, bold=True, align=PP_ALIGN.CENTER)


def slide_problem(prs):
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    set_background(slide, PALE)
    add_header(slide, 3, "Problématique", "Les limites du monitoring classique dans un bâtiment connecté.", ORANGE)
    problems = [
        ("Données dispersées", "formats, unités et fréquences différentes"),
        ("Réaction tardive", "alertes difficiles à prioriser"),
        ("Peu d’anticipation", "absence de prévision exploitable"),
        ("Interface technique", "lecture lente pour l’opérateur"),
    ]
    for index, (title, text) in enumerate(problems):
        y = 1.72 + index * 1.05
        add_vertical_marker(slide, 0.95, y + 0.04, 0.58, ORANGE if index == 1 else CYAN)
        add_text(slide, title, 1.16, y, 3.1, 0.24, size=18, color=NAVY, bold=True)
        add_text(slide, text, 1.16, y + 0.34, 4.1, 0.18, size=12.5, color=MUTED)
    add_frame(slide, 6.55, 1.65, 5.2, 3.95, WHITE, LINE)
    add_text(slide, "Question de soutenance", 6.95, 2.05, 3.0, 0.26, size=15, color=ORANGE, bold=True)
    add_text(slide, "Comment transformer des flux IoT continus en supervision intelligente, simple et exploitable ?", 6.95, 2.78, 4.25, 0.82, size=24, color=NAVY, bold=True)
    add_arrow(slide, 8.0, 4.62, 1.6, 0.32, ORANGE)


def slide_objectives(prs):
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    set_background(slide)
    add_header(slide, 4, "Objectifs du projet", "Construire une chaîne complète de la donnée à la décision.")
    stages = [("Collecter", "MQTT"), ("Organiser", "Bâtiment / salle / capteur"), ("Fiabiliser", "Normaliser + valider"), ("Analyser", "Agents + ML"), ("Présenter", "Interface opérateur")]
    x = 0.85
    for index, (title, sub) in enumerate(stages):
        add_text(slide, f"0{index + 1}", x, 2.1, 0.55, 0.22, size=13, color=CYAN, bold=True)
        add_text(slide, title, x, 2.55, 1.75, 0.28, size=20, color=NAVY, bold=True)
        add_text(slide, sub, x, 3.05, 1.72, 0.35, size=11.5, color=MUTED)
        if index < 4:
            add_arrow(slide, x + 1.65, 2.72, 0.45, 0.16, PALE_BLUE)
        x += 2.43
    band = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0.0), Inches(5.28), SLIDE_W, Inches(0.9))
    solid(band, NAVY)
    add_text(slide, "Objectif final : une supervision intelligente, visuelle et orientée décision.", 1.35, 5.58, 10.6, 0.25, size=18, color=WHITE, bold=True, align=PP_ALIGN.CENTER)


def slide_solution(prs):
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    set_background(slide, PALE)
    add_header(slide, 5, "Solution proposée", "Trois piliers pour rendre le bâtiment exploitable.")
    pillars = [("IoT", "collecte MQTT", CYAN), ("Data", "stockage temporel", BLUE), ("Intelligence", "agents métier + ML", ORANGE)]
    for i, (title, desc, color) in enumerate(pillars):
        x = 1.2 + i * 3.85
        shape = slide.shapes.add_shape(MSO_SHAPE.OVAL, Inches(x), Inches(1.7), Inches(2.25), Inches(2.25))
        solid(shape, color, color)
        add_text(slide, title, x, 2.48, 2.25, 0.30, size=25, color=WHITE, bold=True, align=PP_ALIGN.CENTER)
        add_text(slide, desc, x - 0.25, 4.25, 2.75, 0.28, size=15, color=NAVY, bold=True, align=PP_ALIGN.CENTER)
        if i < 2:
            add_arrow(slide, x + 2.43, 2.68, 0.75, 0.24, LINE)
    add_text(slide, "Résultat : des alertes, anomalies et prévisions compréhensibles par l’opérateur.", 2.0, 5.72, 9.4, 0.25, size=17, color=MUTED, align=PP_ALIGN.CENTER)


def slide_architecture(prs):
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    set_background(slide)
    add_header(slide, 6, "Architecture générale", "Vue globale du système implémenté.")
    add_image(slide, "architecture", "architecture_générale.png", 0.72, 1.28, 11.9, 5.45)


def slide_pipeline(prs):
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    set_background(slide)
    add_header(slide, 7, "Pipeline de données", "Du message capteur à l’information exploitable.", CYAN)
    add_image(slide, "pipeline", "pipeline_donnees.png", 0.72, 1.28, 11.9, 5.45)


def slide_functional_model(prs):
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    set_background(slide, PALE)
    add_header(slide, 8, "Modèle fonctionnel", "Deux profils : configuration et exploitation.")
    add_text(slide, "Administrateur", 1.15, 1.78, 4.0, 0.35, size=25, color=NAVY, bold=True)
    add_lines(slide, ["Gère les utilisateurs", "Configure bâtiments / salles", "Déclare les capteurs", "Affecte les opérateurs"], 1.18, 2.55, 3.85, 1.35, size=16, color=INK)
    add_arrow(slide, 5.65, 3.15, 1.2, 0.30, CYAN)
    add_text(slide, "Opérateur", 7.15, 1.78, 4.0, 0.35, size=25, color=BLUE, bold=True)
    add_lines(slide, ["Visualise les bâtiments affectés", "Suit salles et capteurs", "Consulte alertes / anomalies", "Lance les prévisions"], 7.18, 2.55, 3.95, 1.35, size=16, color=INK)
    add_frame(slide, 2.55, 5.1, 8.2, 0.75, WHITE, LINE)
    add_text(slide, "Séparation claire entre paramétrage et supervision quotidienne.", 2.85, 5.34, 7.6, 0.18, size=15, color=NAVY, bold=True, align=PP_ALIGN.CENTER)


def slide_agents(prs):
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    set_background(slide)
    add_header(slide, 9, "Agents métier", "Des règles explicites pour transformer les mesures en alertes.", ORANGE)
    rules = [("Confort", "température / humidité"), ("Air", "CO₂ élevé"), ("Sécurité", "mouvement la nuit"), ("Énergie", "gaspillage sans présence"), ("Eau", "débit continu"), ("Lumière", "luminosité anormale")]
    for i, (name, desc) in enumerate(rules):
        x = 1.05 + (i % 3) * 4.0
        y = 1.7 + (i // 3) * 1.75
        add_text(slide, name, x, y, 2.3, 0.30, size=21, color=NAVY, bold=True)
        add_vertical_marker(slide, x - 0.18, y + 0.02, 0.65, ORANGE if i in [2, 3, 4] else CYAN)
        add_text(slide, desc, x, y + 0.48, 2.55, 0.22, size=12.5, color=MUTED)
    add_frame(slide, 2.15, 5.55, 9.0, 0.58, NAVY, NAVY)
    add_text(slide, "Les agents ajoutent le contexte métier avant l’analyse Machine Learning.", 2.45, 5.75, 8.4, 0.15, size=13.5, color=WHITE, bold=True, align=PP_ALIGN.CENTER)


def slide_anomaly(prs):
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    set_background(slide, PALE)
    add_header(slide, 10, "Détection d’anomalies", "One-Class SVM pour apprendre le comportement normal.", ORANGE)
    add_image(slide, "anomaly", "affiche_anomaly.png", 5.55, 1.35, 6.65, 4.95)
    add_text(slide, "Choix ML", 0.95, 1.75, 2.0, 0.28, size=24, color=NAVY, bold=True)
    add_lines(slide, ["Modèle retenu : One-Class SVM", "Variables : température, humidité, CO₂", "Score et statut affichés côté opérateur"], 0.98, 2.55, 3.9, 1.1, size=16, color=INK)
    add_pill(slide, "Anomalie", 1.0, 4.55, 1.1, ORANGE, WHITE)
    add_pill(slide, "Score", 2.28, 4.55, 0.85, PALE_BLUE, NAVY)
    add_pill(slide, "Capteur", 3.30, 4.55, 1.0, PALE_BLUE, NAVY)


def slide_forecast(prs):
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    set_background(slide)
    add_header(slide, 11, "Forecasting", "Prévoir les valeurs futures pour agir avant le problème.")
    add_image(slide, "forecast", "result_forcast.png", 0.82, 1.35, 7.25, 4.95)
    add_text(slide, "Prévision +1h", 8.55, 1.75, 2.7, 0.32, size=25, color=NAVY, bold=True)
    add_lines(slide, ["Modèle retenu : Linear Regression", "Cibles : température, humidité, CO₂", "Lags temporels + contexte salle"], 8.58, 2.6, 3.45, 1.05, size=16, color=INK)
    add_big_number(slide, "+1h", "horizon", 8.65, 4.82, ORANGE)
    add_big_number(slide, "5s", "pas temporel", 10.45, 4.82, CYAN)


def slide_stack(prs):
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    set_background(slide, PALE)
    add_header(slide, 12, "Implémentation technique", "Une stack cohérente pour IoT, data et intelligence.")
    groups = [("Backend", "Django / ORM / Templates"), ("IoT", "MQTT / Mosquitto / Paho"), ("Data", "PostgreSQL / TimescaleDB"), ("Async", "Redis / Celery / Celery Beat"), ("ML", "Scikit-learn / Pandas / NumPy")]
    y = 1.65
    for i, (title, tech) in enumerate(groups):
        add_text(slide, title, 1.1, y, 1.55, 0.26, size=18, color=NAVY if i != 4 else ORANGE, bold=True)
        add_text(slide, tech, 3.0, y + 0.02, 7.7, 0.22, size=14.5, color=INK)
        bar = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(1.1), Inches(y + 0.48), Inches(10.7), Inches(0.015))
        solid(bar, LINE)
        y += 0.88
    add_text(slide, "Principe : séparer acquisition, traitement, persistance et restitution.", 2.0, 6.08, 9.3, 0.22, size=15, color=MUTED, align=PP_ALIGN.CENTER)


def slide_interfaces(prs):
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    set_background(slide)
    add_header(slide, 13, "Interface opérateur", "Deux vues clés pour la supervision quotidienne.")
    add_image(slide, "dashboard", "dashbord_building.png", 0.68, 1.3, 5.9, 4.62, "Dashboard bâtiment")
    add_image(slide, "room", "room_details_capteur.png", 6.76, 1.3, 5.9, 4.62, "Supervision salle et capteurs")
    add_text(slide, "Vue synthétique + détail actionnable : l’opérateur comprend rapidement l’état du bâtiment.", 1.55, 6.28, 10.2, 0.23, size=15, color=NAVY, bold=True, align=PP_ALIGN.CENTER)


def slide_results(prs):
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    set_background(slide, PALE)
    add_header(slide, 14, "Résultats obtenus", "Une plateforme exploitable de bout en bout.", CYAN)
    add_big_number(slide, "MQTT", "collecte capteurs", 1.0, 1.85, CYAN)
    add_big_number(slide, "DB", "séries temporelles", 3.35, 1.85, BLUE)
    add_big_number(slide, "Agents", "alertes métier", 5.72, 1.85, ORANGE)
    add_big_number(slide, "ML", "anomalies + forecast", 8.25, 1.85, GREEN)
    add_lines(slide, ["Données normalisées et validées", "Alertes contextualisées par agents", "Anomalies et prévisions présentées à l’opérateur", "Interface claire pour l’exploitation"], 2.15, 4.25, 8.9, 1.1, size=17, color=INK)
    add_frame(slide, 2.4, 5.9, 8.55, 0.52, NAVY, NAVY)
    add_text(slide, "Le projet transforme un flux capteur en décision opérationnelle.", 2.68, 6.08, 8.0, 0.15, size=13.5, color=WHITE, bold=True, align=PP_ALIGN.CENTER)


def slide_conclusion(prs):
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    set_background(slide)
    add_header(slide, 15, "Conclusion et perspectives", "Bilan et ouverture du projet.")
    add_text(slide, "Conclusion", 1.0, 1.75, 2.2, 0.32, size=25, color=NAVY, bold=True)
    add_lines(slide, ["Une plateforme complète de supervision intelligente", "Une chaîne data-driven de bout en bout", "Une interface pensée pour l’opérateur"], 1.04, 2.55, 4.55, 1.15, size=17, color=INK)
    add_text(slide, "Perspectives", 7.15, 1.75, 2.4, 0.32, size=25, color=ORANGE, bold=True)
    add_lines(slide, ["Capteurs physiques", "Notifications temps réel", "Dashboards analytiques", "Optimisation énergétique"], 7.18, 2.55, 4.1, 1.3, size=17, color=INK)
    add_arrow(slide, 6.1, 3.15, 0.78, 0.26, CYAN)
    add_text(slide, "Merci", 5.0, 5.55, 3.4, 0.5, size=34, color=NAVY, bold=True, align=PP_ALIGN.CENTER)


def save_presentation_safely(prs, output_path):
    """Save the deck, with a Windows fallback when PowerPoint locks the file."""
    output_path.parent.mkdir(parents=True, exist_ok=True)
    try:
        prs.save(output_path)
        print(f"Présentation générée : {output_path}")
        return output_path
    except PermissionError:
        fallback_path = output_path.with_name(
            f"{output_path.stem}_{datetime.now().strftime('%Y%m%d_%H%M%S')}{output_path.suffix}"
        )
        prs.save(fallback_path)
        print(
            "Impossible d'écraser le fichier PowerPoint cible. "
            "Fermez le fichier s'il est ouvert dans PowerPoint, puis relancez le script.\n"
            f"Une copie a été générée ici : {fallback_path}"
        )
        return fallback_path


def build_presentation():
    prs = Presentation()
    prs.slide_width = SLIDE_W
    prs.slide_height = SLIDE_H

    slide_title(prs)
    slide_context(prs)
    slide_problem(prs)
    slide_objectives(prs)
    slide_solution(prs)
    slide_architecture(prs)
    slide_pipeline(prs)
    slide_functional_model(prs)
    slide_agents(prs)
    slide_anomaly(prs)
    slide_forecast(prs)
    slide_stack(prs)
    slide_interfaces(prs)
    slide_results(prs)
    slide_conclusion(prs)

    save_presentation_safely(prs, OUTPUT_PATH)


if __name__ == "__main__":
    build_presentation()
