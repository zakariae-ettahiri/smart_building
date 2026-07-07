# Génération de la présentation PFE Smart Building

La présentation PowerPoint n'est pas versionnée dans le dépôt, car le fichier `.pptx` est un fichier binaire.

## Prérequis

Installer la bibliothèque Python nécessaire :

```bash
pip install python-pptx
```

## Générer la présentation

Depuis la racine du dépôt, lancer :

```bash
python docs/presentation/generate_presentation.py
```

Le script génère localement le fichier suivant :

```text
docs/presentation/soutenance_smart_building_pfe.pptx
```

## Captures utilisées

Le script utilise automatiquement les captures présentes dans le dossier `captures/` :

- `captures/architecture_générale.png`
- `captures/pipeline_donnees.png`
- `captures/dashbord_building.png`
- `captures/room_details_capteur.png`
- `captures/affiche_anomaly.png`
- `captures/result_forcast.png`

Si une capture est absente, le script insère un placeholder à sa place afin que la génération reste possible.
