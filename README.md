---
title: DACmanage
emoji: "\U0001F4CA"
colorFrom: blue
colorTo: teal
sdk: docker
app_port: 7860
---

# DACmanage

Application Flask de suivi des données DAC : tableaux de bord, statuts de mise en œuvre, import Excel et export des données.

## Développement

Installer les dépendances : `pip install -r pyapp/requirements.txt`

Démarrer l’application localement : `python pyapp/app.py`

L’application est disponible sur http://127.0.0.1:8501.

## Comptes

- Administrateur : gestion des données et export
- Invité : consultation du tableau de bord
