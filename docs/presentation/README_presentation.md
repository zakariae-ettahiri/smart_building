# Génération de la présentation PFE Smart Building

La présentation PowerPoint peut être générée localement à partir du script Python fourni.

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

Si une capture est absente, le script insère un placeholder afin que la génération reste possible.

## Animations recommandées

`python-pptx` ne gère pas correctement les animations PowerPoint avancées. Le script prépare donc une présentation propre et visuelle, puis les animations doivent être ajoutées manuellement dans PowerPoint.

Animations sobres recommandées :

- transition **Fondu** entre toutes les slides ;
- apparition progressive des bullet points ;
- apparition séquentielle des blocs dans les slides **Architecture** et **Pipeline** ;
- zoom léger ou fondu pour les captures d’écran ;
- aucune animation excessive afin de conserver un rendu académique et professionnel.

## Erreur `PermissionError` sous Windows

Si PowerPoint affiche déjà le fichier généré, Windows peut empêcher le script de l'écraser et provoquer une erreur de permission.

Solutions :

1. fermer `docs/presentation/soutenance_smart_building_pfe.pptx` dans PowerPoint ;
2. relancer la commande de génération ;
3. si le fichier est encore verrouillé, le script crée automatiquement une copie horodatée dans `docs/presentation/`.
