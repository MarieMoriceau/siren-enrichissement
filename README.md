---
title: Enrichissement SIREN
emoji: 🏢
colorFrom: blue
colorTo: red
sdk: streamlit
sdk_version: 1.39.0
app_file: app.py
pinned: false
license: mit
short_description: Enrichir un Excel de sociétés FR avec leur SIREN officiel
---

# Enrichissement SIREN

Outil web pour enrichir un fichier Excel de sociétés françaises avec leurs identifiants officiels INSEE (SIREN, NAF, tranche d'effectif, état administratif).

Source des données : [recherche-entreprises.api.gouv.fr](https://recherche-entreprises.api.gouv.fr) — API publique gratuite de la DINUM, sans clé.

## Layout d'entrée attendu

| Colonne | Contenu                                              |
|---------|------------------------------------------------------|
| A       | ID unique (Pipedrive ID, ligne, peu importe)         |
| B       | Nom de la société (clé de recherche)                 |
| F       | Adresse (facultative — sert à désambiguïser le CP)   |

Première ligne = en-tête. Premier onglet = données.
