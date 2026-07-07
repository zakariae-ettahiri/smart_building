"""Generate a modern Smart Building PFE soutenance PowerPoint deck.

Usage:
    pip install python-pptx
    python docs/presentation/generate_presentation.py
"""

from datetime import datetime
from pathlib import Path

from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import PP_ALIGN, MSO_AUTO_SIZE
from pptx.util import Inches, Pt


REPO_ROOT = Path(__file__).resolve().parents[2]
OUTPUT_PATH = Path(__file__).with_name("soutenance_smart_building_pfe.pptx")
CAPTURES_DIR = REPO_ROOT / "captures"
TOTAL_SLIDES = 15

SLIDE_W = Inches(13.333)
SLIDE_H = Inches(7.5)

NAVY = RGBColor(8, 35, 83)
BLUE = RGBColor(11, 61, 145)
SKY = RGBColor(47, 128, 237)
ICE = RGBColor(232, 242, 255)
PANEL = RGBColor(246, 248, 252)
LINE = RGBColor(218, 226, 238)
DARK = RGBColor(31, 41, 55)
MUTED = RGBColor(100, 116, 139)
WHITE = RGBColor(255, 255, 255)
SUCCESS = RGBColor(22, 163, 74)
WARNING = RGBColor(245, 158, 11)
DANGER = RGBColor(220, 38, 38)

FONT_HEAD = "Aptos Display"
FONT_BODY = "Aptos"

CAPTURES = {
    "architecture": CAPTURES_DIR / "architecture_générale.png",
    "pipeline": CAPTURES_DIR / "pipeline_donnees.png",
    "dashboard": CAPTURES_DIR / "dashbord_building.png",
    "room": CAPTURES_DIR / "room_details_capteur.png",
    "anomaly": CAPTURES_DIR / "affiche_anomaly.png",
    "forecast": CAPTURES_DIR / "result_forcast.png",
}


SLIDES = [
    "Titre du projet",
    "Contexte et besoin",
    "Problématique",
    "Objectifs du projet",
    "Solution proposée",
    "Architecture générale",
    "Pipeline de données",
    "Acteurs et rôles",
    "Agents métier + ML",
    "Détection d’anomalies",
    "Forecasting",
    "Implémentation technique",
    "Interfaces réalisées",
    "Résultats obtenus",
    "Conclusion et perspectives",
]


def rgb(hex_value):
    """Convert a hex color to an RGBColor."""
    value = hex_value.lstrip("#")
    return RGBColor(int(value[0:2], 16), int(value[2:4], 16), int(value[4:6], 16))


def set_background(slide, color=WHITE):
    fill = slide.background.fill
    fill.solid()
    fill.fore_color.rgb = color


def set_shape_fill(shape, color, line_color=None, transparency=0):
    shape.fill.solid()
    shape.fill.fore_color.rgb = color
    shape.fill.transparency = transparency
    if line_color is None:
        shape.line.fill.background()
    else:
        shape.line.color.rgb = line_color


def add_textbox(slide, text, left, top, width, height, size=18, color=DARK, bold=False, align=PP_ALIGN.LEFT):
    box = slide.shapes.add_textbox(Inches(left), Inches(top), Inches(width), Inches(height))
    frame = box.text_frame
    frame.clear()
    frame.word_wrap = True
    frame.auto_size = MSO_AUTO_SIZE.TEXT_TO_FIT_SHAPE
    paragraph = frame.paragraphs[0]
    paragraph.alignment = align
    run = paragraph.add_run()
    run.text = text
    run.font.name = FONT_HEAD if bold else FONT_BODY
    run.font.size = Pt(size)
    run.font.bold = bold
    run.font.color.rgb = color
    return box


def add_multiline_text(slide, lines, left, top, width, height, size=16, color=DARK, bullet=False):
    box = slide.shapes.add_textbox(Inches(left), Inches(top), Inches(width), Inches(height))
    frame = box.text_frame
    frame.clear()
    frame.word_wrap = True
    for idx, line in enumerate(lines):
        paragraph = frame.paragraphs[0] if idx == 0 else frame.add_paragraph()
        paragraph.text = line
        paragraph.font.name = FONT_BODY
        paragraph.font.size = Pt(size)
        paragraph.font.color.rgb = color
        paragraph.space_after = Pt(7)
        if bullet:
            paragraph.level = 0
    return box


def add_title(slide, title, subtitle=None):
    add_textbox(slide, title, 0.72, 0.28, 10.2, 0.48, size=27, color=NAVY, bold=True)
    accent = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0.72), Inches(0.88), Inches(1.15), Inches(0.05))
    set_shape_fill(accent, SKY)
    if subtitle:
        add_textbox(slide, subtitle, 0.72, 0.98, 9.7, 0.32, size=10.5, color=MUTED)


def add_footer(slide, number):
    line = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0.72), Inches(7.03), Inches(11.88), Inches(0.01))
    set_shape_fill(line, LINE)
    add_textbox(slide, "Smart Building Monitoring System", 0.72, 7.08, 4.3, 0.22, size=8.5, color=MUTED)
    add_textbox(slide, f"{number:02d}/{TOTAL_SLIDES:02d}", 11.78, 7.08, 0.8, 0.22, size=8.5, color=MUTED, align=PP_ALIGN.RIGHT)


def add_slide_shell(prs, number, title, subtitle=None):
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    set_background(slide)
    side = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, 0, 0, Inches(0.18), SLIDE_H)
    set_shape_fill(side, NAVY)
    dot = slide.shapes.add_shape(MSO_SHAPE.OVAL, Inches(12.2), Inches(0.23), Inches(0.34), Inches(0.34))
    set_shape_fill(dot, ICE, SKY)
    add_title(slide, title, subtitle)
    add_footer(slide, number)
    return slide


def add_card(slide, left, top, width, height, fill=PANEL, line=LINE, radius=True):
    shape_type = MSO_SHAPE.ROUNDED_RECTANGLE if radius else MSO_SHAPE.RECTANGLE
    card = slide.shapes.add_shape(shape_type, Inches(left), Inches(top), Inches(width), Inches(height))
    set_shape_fill(card, fill, line)
    return card


def add_icon_card(slide, icon, title, text, left, top, width, height, accent=SKY):
    add_card(slide, left, top, width, height)
    circle = slide.shapes.add_shape(MSO_SHAPE.OVAL, Inches(left + 0.22), Inches(top + 0.25), Inches(0.58), Inches(0.58))
    set_shape_fill(circle, accent)
    add_textbox(slide, icon, left + 0.22, top + 0.34, 0.58, 0.22, size=14, color=WHITE, bold=True, align=PP_ALIGN.CENTER)
    add_textbox(slide, title, left + 0.95, top + 0.22, width - 1.15, 0.30, size=15.5, color=NAVY, bold=True)
    add_textbox(slide, text, left + 0.95, top + 0.63, width - 1.15, height - 0.76, size=11.5, color=MUTED)


def add_metric_card(slide, value, label, left, top, width, accent=SKY):
    add_card(slide, left, top, width, 1.05, fill=WHITE, line=LINE)
    add_textbox(slide, value, left + 0.18, top + 0.16, width - 0.36, 0.34, size=21, color=accent, bold=True, align=PP_ALIGN.CENTER)
    add_textbox(slide, label, left + 0.18, top + 0.58, width - 0.36, 0.26, size=9.5, color=MUTED, align=PP_ALIGN.CENTER)


def add_tag(slide, label, left, top, width, color=ICE, text_color=BLUE):
    tag = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(left), Inches(top), Inches(width), Inches(0.34))
    set_shape_fill(tag, color, color)
    add_textbox(slide, label, left + 0.08, top + 0.07, width - 0.16, 0.16, size=8.8, color=text_color, bold=True, align=PP_ALIGN.CENTER)


def add_arrow(slide, left, top, width, height, color=SKY):
    arrow = slide.shapes.add_shape(MSO_SHAPE.RIGHT_ARROW, Inches(left), Inches(top), Inches(width), Inches(height))
    set_shape_fill(arrow, color, color)
    return arrow


def add_step(slide, number, title, caption, left, top, width=1.95, color=SKY):
    add_card(slide, left, top, width, 1.18, fill=WHITE, line=LINE)
    circle = slide.shapes.add_shape(MSO_SHAPE.OVAL, Inches(left + 0.13), Inches(top + 0.16), Inches(0.38), Inches(0.38))
    set_shape_fill(circle, color)
    add_textbox(slide, str(number), left + 0.13, top + 0.22, 0.38, 0.13, size=8.5, color=WHITE, bold=True, align=PP_ALIGN.CENTER)
    add_textbox(slide, title, left + 0.6, top + 0.15, width - 0.72, 0.22, size=10.8, color=NAVY, bold=True)
    add_textbox(slide, caption, left + 0.17, top + 0.58, width - 0.34, 0.35, size=8.6, color=MUTED, align=PP_ALIGN.CENTER)


def add_image_frame(slide, path, label, left, top, width, height, caption=None):
    add_card(slide, left, top, width, height, fill=WHITE, line=LINE)
    inner_left = left + 0.10
    inner_top = top + 0.10
    inner_width = width - 0.20
    inner_height = height - 0.20
    if caption:
        inner_height -= 0.34
    if path.exists():
        slide.shapes.add_picture(str(path), Inches(inner_left), Inches(inner_top), width=Inches(inner_width), height=Inches(inner_height))
    else:
        add_missing_capture(slide, label, inner_left, inner_top, inner_width, inner_height)
    if caption:
        add_textbox(slide, caption, left + 0.20, top + height - 0.32, width - 0.40, 0.16, size=8.5, color=MUTED, align=PP_ALIGN.CENTER)


def add_missing_capture(slide, label, left, top, width, height):
    box = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(left), Inches(top), Inches(width), Inches(height))
    set_shape_fill(box, ICE, SKY)
    add_textbox(slide, "Capture manquante", left + 0.2, top + height / 2 - 0.23, width - 0.4, 0.20, size=15, color=BLUE, bold=True, align=PP_ALIGN.CENTER)
    add_textbox(slide, label, left + 0.2, top + height / 2 + 0.06, width - 0.4, 0.20, size=9.5, color=MUTED, align=PP_ALIGN.CENTER)


def add_title_slide(prs):
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    set_background(slide, NAVY)

    panel = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0), Inches(0), Inches(3.15), SLIDE_H)
    set_shape_fill(panel, BLUE)
    ribbon = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0.36), Inches(0.48), Inches(0.08), Inches(6.55))
    set_shape_fill(ribbon, SKY)
    glow = slide.shapes.add_shape(MSO_SHAPE.OVAL, Inches(8.9), Inches(-1.25), Inches(4.3), Inches(4.3))
    set_shape_fill(glow, rgb("#1D4ED8"), rgb("#1D4ED8"), transparency=38)
    glow2 = slide.shapes.add_shape(MSO_SHAPE.OVAL, Inches(10.8), Inches(4.6), Inches(2.7), Inches(2.7))
    set_shape_fill(glow2, rgb("#38BDF8"), rgb("#38BDF8"), transparency=42)

    add_textbox(slide, "Projet de Fin d’Études", 0.62, 0.62, 2.15, 0.24, size=10, color=ICE, bold=True)
    add_textbox(slide, "Smart Building\nMonitoring System", 3.75, 1.55, 7.9, 1.25, size=43, color=WHITE, bold=True)
    add_textbox(slide, "Plateforme data-driven de supervision intelligente des bâtiments", 3.78, 3.10, 7.55, 0.32, size=18, color=ICE)

    add_card(slide, 3.78, 4.05, 7.8, 1.25, fill=rgb("#123B78"), line=rgb("#345C9E"))
    add_textbox(
        slide,
        "Collecter via MQTT • Stocker en séries temporelles • Analyser par agents métier et ML • Présenter simplement à l’opérateur",
        4.05,
        4.38,
        7.2,
        0.40,
        size=14.2,
        color=WHITE,
        bold=True,
        align=PP_ALIGN.CENTER,
    )
    for idx, label in enumerate(["MQTT", "TimescaleDB", "Agents", "ML", "Dashboard"]):
        add_tag(slide, label, 3.82 + idx * 1.22, 5.74, 1.02, color=ICE, text_color=BLUE)
    add_footer(slide, 1)


def add_context_slide(prs):
    slide = add_slide_shell(prs, 2, "Contexte et besoin", "Pourquoi une supervision intelligente des bâtiments ?")
    add_icon_card(slide, "IoT", "Capteurs omniprésents", "Température, humidité, CO₂, mouvement, lumière et eau produisent des flux continus.", 0.78, 1.62, 3.85, 1.75, SKY)
    add_icon_card(slide, "24/7", "Monitoring continu", "Les opérateurs doivent repérer rapidement les situations critiques ou inhabituelles.", 4.78, 1.62, 3.85, 1.75, BLUE)
    add_icon_card(slide, "AI", "Aide à la décision", "Les données brutes doivent devenir des alertes, anomalies et prévisions exploitables.", 8.78, 1.62, 3.85, 1.75, NAVY)
    add_metric_card(slide, "Temps réel", "Acquisition et supervision", 1.08, 4.35, 2.25, SKY)
    add_metric_card(slide, "Data-driven", "Décision guidée par données", 3.75, 4.35, 2.25, BLUE)
    add_metric_card(slide, "Simple", "Interface opérateur", 6.42, 4.35, 2.25, NAVY)
    add_metric_card(slide, "Préventif", "Détection & anticipation", 9.09, 4.35, 2.25, SUCCESS)


def add_problem_slide(prs):
    slide = add_slide_shell(prs, 3, "Problématique", "Transformer des flux IoT hétérogènes en décisions opérationnelles.")
    problems = [
        ("01", "Hétérogénéité", "Unités, types de capteurs et formats différents"),
        ("02", "Volume", "Mesures continues et séries temporelles"),
        ("03", "Réactivité", "Risque de détection tardive des anomalies"),
        ("04", "Lisibilité", "Besoin d’une interface non technique"),
    ]
    for idx, (num, title, caption) in enumerate(problems):
        left = 0.92 + idx * 3.0
        add_card(slide, left, 1.65, 2.55, 3.65, fill=WHITE, line=LINE)
        add_textbox(slide, num, left + 0.24, 1.95, 0.7, 0.38, size=18, color=SKY, bold=True)
        add_textbox(slide, title, left + 0.24, 2.63, 2.0, 0.28, size=17, color=NAVY, bold=True)
        add_textbox(slide, caption, left + 0.24, 3.15, 2.05, 0.85, size=12.5, color=MUTED)
        add_tag(slide, "à résoudre", left + 0.24, 4.55, 1.05, color=ICE, text_color=BLUE)
    add_arrow(slide, 5.55, 5.85, 2.15, 0.36, SKY)
    add_textbox(slide, "Question clé : comment superviser, détecter et anticiper simplement ?", 3.08, 6.20, 7.5, 0.22, size=13.2, color=NAVY, bold=True, align=PP_ALIGN.CENTER)


def add_objectives_slide(prs):
    slide = add_slide_shell(prs, 4, "Objectifs du projet", "Une chaîne complète de la donnée capteur à la décision.")
    objectives = [
        ("Collecter", "MQTT + sensor_code"),
        ("Structurer", "Bâtiment → étage → salle → capteur"),
        ("Fiabiliser", "Normalisation + validation"),
        ("Analyser", "Agents métier + Machine Learning"),
        ("Présenter", "Dashboard opérateur"),
    ]
    for idx, (title, caption) in enumerate(objectives):
        left = 0.72 + idx * 2.47
        add_step(slide, idx + 1, title, caption, left, 2.0, width=2.0, color=[SKY, BLUE, NAVY, SUCCESS, WARNING][idx])
        if idx < len(objectives) - 1:
            add_arrow(slide, left + 1.92, 2.39, 0.46, 0.18, ICE)
    add_card(slide, 1.25, 4.45, 10.85, 1.16, fill=ICE, line=rgb("#BFDBFE"))
    add_textbox(slide, "Objectif final", 1.55, 4.67, 1.65, 0.22, size=11, color=BLUE, bold=True)
    add_textbox(slide, "Passer d’un monitoring descriptif à une supervision intelligente, exploitable et anticipative.", 3.0, 4.61, 8.65, 0.34, size=17, color=NAVY, bold=True)


def add_solution_slide(prs):
    slide = add_slide_shell(prs, 5, "Solution proposée", "Une plateforme data-driven centrée sur l’opérateur.")
    add_card(slide, 0.9, 1.45, 3.45, 4.65, fill=WHITE, line=LINE)
    add_textbox(slide, "Données", 1.18, 1.83, 1.4, 0.25, size=17, color=NAVY, bold=True)
    add_multiline_text(slide, ["MQTT", "Normalisation", "Validation", "Séries temporelles"], 1.2, 2.35, 2.6, 1.6, size=13, color=MUTED)
    add_card(slide, 4.95, 1.45, 3.45, 4.65, fill=ICE, line=rgb("#BFDBFE"))
    add_textbox(slide, "Intelligence", 5.23, 1.83, 1.9, 0.25, size=17, color=NAVY, bold=True)
    add_multiline_text(slide, ["Agents métier", "Anomalies ML", "Forecasting +1h", "Alertes"], 5.25, 2.35, 2.6, 1.6, size=13, color=MUTED)
    add_card(slide, 9.0, 1.45, 3.45, 4.65, fill=WHITE, line=LINE)
    add_textbox(slide, "Interface", 9.28, 1.83, 1.6, 0.25, size=17, color=NAVY, bold=True)
    add_multiline_text(slide, ["Dashboard", "Détail salle", "Alertes visibles", "Prévisions à la demande"], 9.3, 2.35, 2.65, 1.6, size=13, color=MUTED)
    add_arrow(slide, 4.35, 3.45, 0.55, 0.28, SKY)
    add_arrow(slide, 8.42, 3.45, 0.55, 0.28, SKY)


def add_architecture_slide(prs):
    slide = add_slide_shell(prs, 6, "Architecture générale", "Vue logique : acquisition, stockage, intelligence et supervision.")
    layers = [
        ("Simulateurs capteurs", "Temp. • Humidité • CO₂ • Motion • Eau", 0.72, 1.55, 2.25, SKY),
        ("Broker MQTT", "Mosquitto", 3.24, 1.55, 1.75, BLUE),
        ("Django", "Client MQTT + Backend", 5.28, 1.55, 1.95, NAVY),
        ("PostgreSQL", "TimescaleDB", 7.55, 1.55, 1.85, SUCCESS),
        ("Intelligence", "Agents + ML", 9.72, 1.55, 1.6, WARNING),
        ("Opérateur", "Dashboard", 11.55, 1.55, 1.25, DANGER),
    ]
    for idx, (title, caption, left, top, width, color) in enumerate(layers):
        add_step(slide, idx + 1, title, caption, left, top, width=width, color=color)
        if idx < len(layers) - 1:
            add_arrow(slide, left + width + 0.07, top + 0.43, 0.34, 0.18, ICE)
    add_image_frame(slide, CAPTURES["architecture"], "architecture_générale.png", 1.0, 3.15, 11.35, 3.35, caption="Capture d’architecture générale du projet")


def add_pipeline_slide(prs):
    slide = add_slide_shell(prs, 7, "Pipeline de données", "Du message MQTT à la valeur exploitable dans le dashboard.")
    steps = [
        ("MQTT", "Réception"),
        ("Sensor", "Identification"),
        ("Norm.", "Unités"),
        ("Valid.", "Seuils"),
        ("DB", "Stockage"),
        ("Agents", "Alertes"),
        ("ML", "Anomalies"),
    ]
    for idx, (title, caption) in enumerate(steps):
        left = 0.62 + idx * 1.82
        add_step(slide, idx + 1, title, caption, left, 1.46, width=1.34, color=[SKY, BLUE, NAVY, SUCCESS, WARNING, DANGER, rgb("#7C3AED")][idx])
        if idx < len(steps) - 1:
            add_arrow(slide, left + 1.35, 1.91, 0.32, 0.16, ICE)
    add_image_frame(slide, CAPTURES["pipeline"], "pipeline_donnees.png", 1.15, 3.05, 11.05, 3.42, caption="Pipeline de traitement : collecte, nettoyage, stockage, analyse et restitution")


def add_roles_slide(prs):
    slide = add_slide_shell(prs, 8, "Acteurs et rôles", "Deux profils pour séparer configuration et exploitation.")
    add_card(slide, 1.15, 1.65, 5.05, 4.55, fill=WHITE, line=LINE)
    add_textbox(slide, "Administrateur", 1.55, 2.0, 2.0, 0.28, size=20, color=NAVY, bold=True)
    add_multiline_text(slide, ["Utilisateurs & rôles", "Bâtiments, étages, salles", "Capteurs & seuils", "Affectation opérateurs"], 1.55, 2.72, 3.7, 1.55, size=14, color=MUTED)
    add_tag(slide, "Configure", 1.55, 5.25, 1.25, color=ICE, text_color=BLUE)

    add_card(slide, 7.15, 1.65, 5.05, 4.55, fill=ICE, line=rgb("#BFDBFE"))
    add_textbox(slide, "Opérateur", 7.55, 2.0, 1.55, 0.28, size=20, color=NAVY, bold=True)
    add_multiline_text(slide, ["Bâtiments affectés", "Salles & capteurs", "Alertes & anomalies", "Prévisions à la demande"], 7.55, 2.72, 3.8, 1.55, size=14, color=MUTED)
    add_tag(slide, "Supervise", 7.55, 5.25, 1.25, color=WHITE, text_color=BLUE)
    add_arrow(slide, 6.32, 3.52, 0.6, 0.26, SKY)


def add_agents_slide(prs):
    slide = add_slide_shell(prs, 9, "Module intelligent : agents métier + ML", "Règles métier contextualisées et apprentissage automatique.")
    agents = [
        ("Confort", "Température & humidité", SKY),
        ("Air", "CO₂ élevé", BLUE),
        ("Sécurité", "Mouvement nocturne", DANGER),
        ("Énergie", "Gaspillage sans présence", WARNING),
        ("Eau", "Fuite possible", SUCCESS),
    ]
    for idx, (title, caption, color) in enumerate(agents):
        left = 0.9 + (idx % 3) * 4.05
        top = 1.55 + (idx // 3) * 1.7
        add_icon_card(slide, title[0], title, caption, left, top, 3.45, 1.28, color)
    add_card(slide, 5.0, 4.95, 3.45, 1.0, fill=NAVY, line=NAVY)
    add_textbox(slide, "ML", 5.25, 5.17, 0.75, 0.24, size=17, color=WHITE, bold=True)
    add_textbox(slide, "Anomalies + Forecasting", 6.0, 5.17, 2.05, 0.24, size=12.5, color=ICE, bold=True)
    add_arrow(slide, 4.4, 5.28, 0.45, 0.18, ICE)
    add_arrow(slide, 8.58, 5.28, 0.45, 0.18, ICE)


def add_anomaly_slide(prs):
    slide = add_slide_shell(prs, 10, "Détection d’anomalies", "Choix retenu : One-Class SVM pour apprendre le comportement normal.")
    add_card(slide, 0.85, 1.52, 4.2, 4.65, fill=WHITE, line=LINE)
    add_textbox(slide, "Modèles testés", 1.15, 1.85, 1.75, 0.24, size=16, color=NAVY, bold=True)
    for idx, label in enumerate(["Isolation Forest", "Local Outlier Factor", "One-Class SVM"]):
        color = SUCCESS if label == "One-Class SVM" else ICE
        text_color = WHITE if label == "One-Class SVM" else BLUE
        add_tag(slide, label, 1.15, 2.42 + idx * 0.58, 2.25, color=color, text_color=text_color)
    add_textbox(slide, "Pourquoi ce choix ?", 1.15, 4.35, 1.9, 0.20, size=13.5, color=NAVY, bold=True)
    add_multiline_text(slide, ["Apprentissage du normal", "Adapté aux séries capteurs", "Score exploitable côté interface"], 1.15, 4.78, 3.0, 0.9, size=11.5, color=MUTED)
    add_image_frame(slide, CAPTURES["anomaly"], "affiche_anomaly.png", 5.55, 1.52, 6.65, 4.65, caption="Affichage opérateur des anomalies détectées")


def add_forecast_slide(prs):
    slide = add_slide_shell(prs, 11, "Forecasting", "Prévision +1h pour aider l’opérateur à anticiper.")
    add_image_frame(slide, CAPTURES["forecast"], "result_forcast.png", 0.85, 1.48, 6.55, 4.72, caption="Résultat de forecasting depuis l’interface")
    add_card(slide, 7.85, 1.48, 4.35, 4.72, fill=ICE, line=rgb("#BFDBFE"))
    add_textbox(slide, "Linear Regression", 8.15, 1.88, 2.4, 0.28, size=19, color=NAVY, bold=True)
    add_metric_card(slide, "+1h", "Horizon de prédiction", 8.2, 2.55, 1.55, BLUE)
    add_metric_card(slide, "5s", "Régularisation", 10.05, 2.55, 1.55, SKY)
    add_multiline_text(slide, ["Variables cibles : température, humidité, CO₂", "Features : contexte salle + lags temporels", "Déclenchement : bouton opérateur"], 8.2, 4.1, 3.35, 1.05, size=11.5, color=MUTED)


def add_technical_slide(prs):
    slide = add_slide_shell(prs, 12, "Implémentation technique", "Stack applicative, IoT, données et intelligence.")
    tech_groups = [
        ("Backend", ["Django", "Django ORM", "Templates"], SKY),
        ("IoT", ["MQTT", "Mosquitto", "Paho"], BLUE),
        ("Données", ["PostgreSQL", "TimescaleDB"], SUCCESS),
        ("Async", ["Redis", "Celery", "Celery Beat"], WARNING),
        ("ML", ["Scikit-learn", "Pandas", "NumPy", "Joblib"], NAVY),
    ]
    for idx, (title, items, color) in enumerate(tech_groups):
        left = 0.88 + (idx % 3) * 4.0
        top = 1.5 + (idx // 3) * 2.0
        add_card(slide, left, top, 3.35, 1.55, fill=WHITE if idx % 2 == 0 else ICE, line=LINE)
        add_textbox(slide, title, left + 0.22, top + 0.22, 1.45, 0.22, size=15, color=color, bold=True)
        x = left + 0.22
        y = top + 0.68
        for item in items:
            add_tag(slide, item, x, y, min(1.25, 0.44 + len(item) * 0.065), color=rgb("#EEF2FF"), text_color=NAVY)
            x += min(1.35, 0.54 + len(item) * 0.065)
            if x > left + 2.15:
                x = left + 0.22
                y += 0.43


def add_interfaces_slide(prs):
    slide = add_slide_shell(prs, 13, "Interfaces réalisées", "Des écrans orientés exploitation, lisibles et actionnables.")
    add_image_frame(slide, CAPTURES["dashboard"], "dashbord_building.png", 0.75, 1.42, 5.9, 3.55, caption="Dashboard bâtiment")
    add_image_frame(slide, CAPTURES["room"], "room_details_capteur.png", 6.85, 1.42, 5.9, 3.55, caption="Détail salle et capteurs")
    add_metric_card(slide, "Vue", "Synthèse bâtiments", 1.15, 5.45, 2.0, SKY)
    add_metric_card(slide, "Détail", "Capteurs par salle", 3.65, 5.45, 2.0, BLUE)
    add_metric_card(slide, "Alertes", "Décision rapide", 6.15, 5.45, 2.0, DANGER)
    add_metric_card(slide, "Prévisions", "Action anticipée", 8.65, 5.45, 2.0, SUCCESS)


def add_results_slide(prs):
    slide = add_slide_shell(prs, 14, "Résultats obtenus", "Une plateforme fonctionnelle de monitoring intelligent.")
    results = [
        ("01", "Collecte MQTT", "Messages capteurs reçus et identifiés"),
        ("02", "Qualité donnée", "Normalisation, validation et stockage"),
        ("03", "Alertes métier", "Agents spécialisés opérationnels"),
        ("04", "ML exploitable", "Anomalies et prévisions visibles"),
    ]
    for idx, (num, title, caption) in enumerate(results):
        left = 0.95 + idx * 3.0
        add_card(slide, left, 1.62, 2.45, 3.25, fill=WHITE if idx % 2 == 0 else ICE, line=LINE)
        add_textbox(slide, num, left + 0.25, 1.93, 0.55, 0.28, size=16, color=SKY, bold=True)
        add_textbox(slide, title, left + 0.25, 2.58, 1.85, 0.30, size=15.5, color=NAVY, bold=True)
        add_textbox(slide, caption, left + 0.25, 3.12, 1.85, 0.56, size=11.5, color=MUTED)
        add_tag(slide, "validé", left + 0.25, 4.22, 0.9, color=rgb("#DCFCE7"), text_color=SUCCESS)
    add_card(slide, 2.0, 5.45, 9.35, 0.8, fill=NAVY, line=NAVY)
    add_textbox(slide, "Message clé : une chaîne complète, de la donnée brute à l’aide à la décision opérateur.", 2.25, 5.68, 8.85, 0.20, size=13.5, color=WHITE, bold=True, align=PP_ALIGN.CENTER)


def add_conclusion_slide(prs):
    slide = add_slide_shell(prs, 15, "Conclusion et perspectives", "Bilan de la solution et ouvertures possibles.")
    add_card(slide, 0.95, 1.55, 5.65, 4.6, fill=WHITE, line=LINE)
    add_textbox(slide, "Conclusion", 1.28, 1.9, 1.65, 0.30, size=20, color=NAVY, bold=True)
    add_multiline_text(slide, ["Plateforme complète de supervision intelligente", "Temps réel + agents métier + Machine Learning", "Interface opérateur claire et exploitable"], 1.3, 2.55, 4.55, 1.35, size=14, color=MUTED)
    add_card(slide, 6.95, 1.55, 5.35, 4.6, fill=ICE, line=rgb("#BFDBFE"))
    add_textbox(slide, "Perspectives", 7.28, 1.9, 1.75, 0.30, size=20, color=NAVY, bold=True)
    add_multiline_text(slide, ["Déploiement sur capteurs physiques", "Notifications temps réel", "Dashboards analytiques avancés", "Optimisation énergétique & maintenance prédictive"], 7.3, 2.55, 4.2, 1.8, size=14, color=MUTED)
    add_arrow(slide, 6.62, 3.55, 0.32, 0.22, SKY)


def save_presentation_safely(prs, output_path):
    """Save the presentation, with a Windows-friendly fallback if the file is locked.

    PowerPoint locks an opened .pptx on Windows. In that situation, overwriting the
    target path raises PermissionError. Instead of crashing, generate a timestamped
    copy next to the expected output and explain how to recover the canonical name.
    """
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

    add_title_slide(prs)
    add_context_slide(prs)
    add_problem_slide(prs)
    add_objectives_slide(prs)
    add_solution_slide(prs)
    add_architecture_slide(prs)
    add_pipeline_slide(prs)
    add_roles_slide(prs)
    add_agents_slide(prs)
    add_anomaly_slide(prs)
    add_forecast_slide(prs)
    add_technical_slide(prs)
    add_interfaces_slide(prs)
    add_results_slide(prs)
    add_conclusion_slide(prs)

    save_presentation_safely(prs, OUTPUT_PATH)


if __name__ == "__main__":
    build_presentation()
