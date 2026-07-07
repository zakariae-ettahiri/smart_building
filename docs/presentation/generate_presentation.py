"""Generate the Smart Building PFE soutenance PowerPoint presentation.

Usage:
    pip install python-pptx
    python docs/presentation/generate_presentation.py
"""

from pathlib import Path

from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import PP_ALIGN
from pptx.util import Inches, Pt


REPO_ROOT = Path(__file__).resolve().parents[2]
OUTPUT_PATH = Path(__file__).with_name("soutenance_smart_building_pfe.pptx")
CAPTURES_DIR = REPO_ROOT / "captures"

SLIDE_W = Inches(13.333)
SLIDE_H = Inches(7.5)

BLUE = RGBColor(11, 61, 145)
BLUE_2 = RGBColor(47, 128, 237)
DARK = RGBColor(31, 41, 55)
GRAY = RGBColor(107, 114, 128)
LIGHT = RGBColor(243, 246, 250)
WHITE = RGBColor(255, 255, 255)

CAPTURES = {
    "architecture": CAPTURES_DIR / "architecture_générale.png",
    "pipeline": CAPTURES_DIR / "pipeline_donnees.png",
    "dashboard": CAPTURES_DIR / "dashbord_building.png",
    "room": CAPTURES_DIR / "room_details_capteur.png",
    "anomaly": CAPTURES_DIR / "affiche_anomaly.png",
    "forecast": CAPTURES_DIR / "result_forcast.png",
}


def set_background(slide, color=WHITE):
    """Apply a solid background to a slide."""
    fill = slide.background.fill
    fill.solid()
    fill.fore_color.rgb = color


def add_accent_bar(slide):
    """Add a vertical blue accent bar used across the deck."""
    shape = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, 0, 0, Inches(0.16), SLIDE_H)
    shape.fill.solid()
    shape.fill.fore_color.rgb = BLUE
    shape.line.fill.background()


def add_title(slide, title):
    """Add the slide title."""
    box = slide.shapes.add_textbox(Inches(0.55), Inches(0.26), Inches(11.8), Inches(0.58))
    frame = box.text_frame
    frame.clear()
    paragraph = frame.paragraphs[0]
    run = paragraph.add_run()
    run.text = title
    run.font.name = "Aptos Display"
    run.font.size = Pt(30)
    run.font.bold = True
    run.font.color.rgb = BLUE


def add_footer(slide, number, total):
    """Add a discreet slide number footer."""
    box = slide.shapes.add_textbox(Inches(11.8), Inches(7.05), Inches(1.0), Inches(0.24))
    frame = box.text_frame
    frame.clear()
    paragraph = frame.paragraphs[0]
    paragraph.alignment = PP_ALIGN.RIGHT
    run = paragraph.add_run()
    run.text = f"{number}/{total}"
    run.font.name = "Aptos"
    run.font.size = Pt(10)
    run.font.color.rgb = GRAY


def add_bullets(slide, bullets, left=0.95, top=1.55, width=11.4, height=4.9, size=23):
    """Add concise bullets with generous spacing."""
    box = slide.shapes.add_textbox(Inches(left), Inches(top), Inches(width), Inches(height))
    frame = box.text_frame
    frame.clear()
    frame.word_wrap = True

    for idx, bullet in enumerate(bullets):
        paragraph = frame.paragraphs[0] if idx == 0 else frame.add_paragraph()
        paragraph.text = bullet
        paragraph.level = 0
        paragraph.space_after = Pt(13)
        paragraph.font.name = "Aptos"
        paragraph.font.size = Pt(size)
        paragraph.font.color.rgb = DARK


def add_content_panel(slide):
    """Add a light card-like content panel."""
    panel = slide.shapes.add_shape(
        MSO_SHAPE.ROUNDED_RECTANGLE,
        Inches(0.72),
        Inches(1.18),
        Inches(11.9),
        Inches(5.68),
    )
    panel.fill.solid()
    panel.fill.fore_color.rgb = LIGHT
    panel.line.color.rgb = RGBColor(226, 232, 240)
    return panel


def add_placeholder(slide, label, left, top, width, height):
    """Add a visual placeholder if a capture is missing."""
    shape = slide.shapes.add_shape(
        MSO_SHAPE.ROUNDED_RECTANGLE,
        Inches(left),
        Inches(top),
        Inches(width),
        Inches(height),
    )
    shape.fill.solid()
    shape.fill.fore_color.rgb = RGBColor(229, 236, 246)
    shape.line.color.rgb = BLUE_2

    box = slide.shapes.add_textbox(Inches(left + 0.2), Inches(top + height / 2 - 0.25), Inches(width - 0.4), Inches(0.5))
    frame = box.text_frame
    frame.clear()
    paragraph = frame.paragraphs[0]
    paragraph.alignment = PP_ALIGN.CENTER
    run = paragraph.add_run()
    run.text = f"Capture manquante\n{label}"
    run.font.name = "Aptos"
    run.font.size = Pt(18)
    run.font.color.rgb = BLUE
    run.font.bold = True


def add_picture_or_placeholder(slide, path, label, left, top, width, height):
    """Insert a capture when available, otherwise draw a placeholder."""
    if path.exists():
        slide.shapes.add_picture(str(path), Inches(left), Inches(top), width=Inches(width), height=Inches(height))
    else:
        add_placeholder(slide, label, left, top, width, height)


def add_standard_slide(prs, number, title, bullets):
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    set_background(slide)
    add_accent_bar(slide)
    add_title(slide, title)
    add_content_panel(slide)
    add_bullets(slide, bullets)
    add_footer(slide, number, 15)


def add_image_slide(prs, number, title, image_key, label):
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    set_background(slide)
    add_accent_bar(slide)
    add_title(slide, title)
    add_picture_or_placeholder(slide, CAPTURES[image_key], label, 0.82, 1.16, 11.75, 5.75)
    add_footer(slide, number, 15)


def add_side_image_slide(prs, number, title, bullets, image_key, label):
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    set_background(slide)
    add_accent_bar(slide)
    add_title(slide, title)
    add_bullets(slide, bullets, left=0.82, top=1.48, width=5.55, height=4.9, size=20)
    add_picture_or_placeholder(slide, CAPTURES[image_key], label, 6.75, 1.42, 5.55, 4.75)
    add_footer(slide, number, 15)


def add_interfaces_slide(prs, number):
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    set_background(slide)
    add_accent_bar(slide)
    add_title(slide, "Interfaces réalisées")
    add_picture_or_placeholder(slide, CAPTURES["dashboard"], "Dashboard bâtiment", 0.65, 1.20, 5.85, 2.85)
    add_picture_or_placeholder(slide, CAPTURES["room"], "Détail salle et capteurs", 6.82, 1.20, 5.85, 2.85)
    add_bullets(
        slide,
        [
            "Dashboard opérateur : vue synthétique des bâtiments",
            "Détail salle : capteurs, états, mesures, alertes et actions",
            "Interface orientée exploitation : claire, visuelle, exploitable",
        ],
        left=0.95,
        top=4.55,
        width=11.1,
        height=1.35,
        size=19,
    )
    add_footer(slide, number, 15)


def add_title_slide(prs, number):
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    set_background(slide, BLUE)

    band = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, 0, Inches(5.8), SLIDE_W, Inches(1.7))
    band.fill.solid()
    band.fill.fore_color.rgb = LIGHT
    band.line.fill.background()

    title = slide.shapes.add_textbox(Inches(0.78), Inches(1.65), Inches(11.8), Inches(1.1))
    frame = title.text_frame
    frame.clear()
    run = frame.paragraphs[0].add_run()
    run.text = "Smart Building Monitoring System"
    run.font.name = "Aptos Display"
    run.font.size = Pt(43)
    run.font.bold = True
    run.font.color.rgb = WHITE

    subtitle = slide.shapes.add_textbox(Inches(0.84), Inches(2.85), Inches(10.8), Inches(0.9))
    frame = subtitle.text_frame
    frame.clear()
    paragraph = frame.paragraphs[0]
    run = paragraph.add_run()
    run.text = "Plateforme data-driven de monitoring intelligent des bâtiments"
    run.font.name = "Aptos"
    run.font.size = Pt(23)
    run.font.color.rgb = WHITE

    message = slide.shapes.add_textbox(Inches(0.84), Inches(6.14), Inches(11.8), Inches(0.52))
    frame = message.text_frame
    frame.clear()
    paragraph = frame.paragraphs[0]
    run = paragraph.add_run()
    run.text = "Collecter les données capteurs via MQTT, les analyser par agents métier et ML, puis les présenter simplement à l’opérateur."
    run.font.name = "Aptos"
    run.font.size = Pt(17)
    run.font.color.rgb = DARK

    add_footer(slide, number, 15)


def build_presentation():
    prs = Presentation()
    prs.slide_width = SLIDE_W
    prs.slide_height = SLIDE_H

    add_title_slide(prs, 1)
    add_standard_slide(
        prs,
        2,
        "Contexte et besoin",
        [
            "Bâtiments de plus en plus instrumentés par des capteurs IoT",
            "Besoin de supervision centralisée, fiable et exploitable",
            "Passer du monitoring descriptif à l’aide à la décision",
        ],
    )
    add_standard_slide(
        prs,
        3,
        "Problématique",
        [
            "Données capteurs hétérogènes et continues",
            "Détection tardive des situations anormales",
            "Difficulté à anticiper l’évolution des variables clés",
            "Interfaces souvent trop techniques pour l’opérateur",
        ],
    )
    add_standard_slide(
        prs,
        4,
        "Objectifs du projet",
        [
            "Collecter les mesures IoT via MQTT",
            "Structurer bâtiments, étages, salles et capteurs",
            "Normaliser, valider et stocker les séries temporelles",
            "Détecter anomalies, générer alertes et prévoir les valeurs futures",
        ],
    )
    add_standard_slide(
        prs,
        5,
        "Solution proposée",
        [
            "Chaîne complète : capteurs → données → intelligence → interface",
            "Agents métier pour confort, sécurité, énergie, eau et qualité d’air",
            "Machine Learning pour anomalies et forecasting",
            "Interface opérateur simple, visuelle et exploitable",
        ],
    )
    add_image_slide(prs, 6, "Architecture générale", "architecture", "architecture_générale.png")
    add_image_slide(prs, 7, "Pipeline de données", "pipeline", "pipeline_donnees.png")
    add_standard_slide(
        prs,
        8,
        "Acteurs et rôles",
        [
            "Administrateur : configure utilisateurs, bâtiments, salles et capteurs",
            "Administrateur : affecte les opérateurs aux bâtiments",
            "Opérateur : supervise uniquement les bâtiments affectés",
            "Opérateur : consulte mesures, alertes, anomalies et prévisions",
        ],
    )
    add_standard_slide(
        prs,
        9,
        "Module intelligent : agents métier + ML",
        [
            "Agents métier : règles contextualisées par type de capteur",
            "Alertes : confort, air, sécurité, éclairage, eau, énergie",
            "ML : One-Class SVM pour anomalies sur température, humidité, CO₂",
            "Forecasting : prédictions +1h déclenchées par l’opérateur",
        ],
    )
    add_side_image_slide(
        prs,
        10,
        "Détection d’anomalies",
        [
            "Modèles testés dans l’approche ML",
            "Choix retenu : One-Class SVM",
            "Adapté à l’apprentissage des comportements normaux",
            "Résultat enregistré avec score et statut anomalie",
        ],
        "anomaly",
        "affiche_anomaly.png",
    )
    add_side_image_slide(
        prs,
        11,
        "Forecasting",
        [
            "Objectif : anticiper température, humidité et CO₂ à +1h",
            "Modèles testés pour la prédiction supervisée",
            "Choix retenu : Linear Regression",
            "Variables de contexte et lags temporels par salle",
        ],
        "forecast",
        "result_forcast.png",
    )
    add_standard_slide(
        prs,
        12,
        "Implémentation technique",
        [
            "Django : backend, ORM, vues et templates",
            "MQTT / Mosquitto / Paho : acquisition IoT",
            "PostgreSQL + TimescaleDB : stockage temporel",
            "Redis + Celery Beat : traitements asynchrones planifiés",
            "Scikit-learn : entraînement et inférence ML",
        ],
    )
    add_interfaces_slide(prs, 13)
    add_standard_slide(
        prs,
        14,
        "Résultats obtenus",
        [
            "Collecte MQTT fonctionnelle et structurée par sensor_code",
            "Normalisation, validation et stockage des mesures",
            "Alertes métier opérationnelles par agents spécialisés",
            "Anomalies ML affichées dans l’interface",
            "Forecasting déclenchable depuis la salle supervisée",
        ],
    )
    add_standard_slide(
        prs,
        15,
        "Conclusion et perspectives",
        [
            "Plateforme complète de supervision intelligente des bâtiments",
            "Valeur ajoutée : temps réel + agents métier + ML + interface opérateur",
            "Perspectives : capteurs physiques, notifications, dashboards avancés",
            "Ouverture : optimisation énergétique et maintenance prédictive",
        ],
    )

    OUTPUT_PATH.parent.mkdir(parents=True, exist_ok=True)
    prs.save(OUTPUT_PATH)
    print(f"Présentation générée : {OUTPUT_PATH}")


if __name__ == "__main__":
    build_presentation()
