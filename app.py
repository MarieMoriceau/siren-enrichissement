#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Application Streamlit pour Hugging Face Space — enrichissement SIREN.
Utilise enrich_siren.py (même logique que le skill Cowork) en arrière-plan.
"""

import os
import tempfile
from concurrent.futures import ThreadPoolExecutor, as_completed

import streamlit as st
from openpyxl import load_workbook

from enrich_siren import (
    MAX_THREADS,
    empty_result,
    process_company,
    write_output,
)


# ----------------------------------------------------------------------------
# Lecture flexible : auto-détection du layout
# ----------------------------------------------------------------------------

def smart_read_rows(input_path):
    """
    Détecte le layout du fichier et renvoie (rows, layout_label).

    - 1 colonne unique  -> juste des noms, IDs auto-générés.
    - >=2 colonnes      -> layout Pipedrive (A=ID, B=Nom, F=Adresse).
    """
    wb = load_workbook(input_path, read_only=True, data_only=True)
    ws = wb.active
    max_col = ws.max_column or 1

    rows = []

    if max_col == 1:
        # Cas simple : 1 colonne = liste de noms
        for i, row in enumerate(ws.iter_rows(values_only=True), start=1):
            if i == 1:
                continue  # en-tête
            if not row or not row[0]:
                continue
            name = str(row[0]).strip()
            if not name:
                continue
            rows.append((f"row{i}", name, ""))
        layout = "1 colonne (noms seuls)"
    else:
        # Layout Pipedrive : A=ID, B=Nom, F=Adresse
        for i, row in enumerate(ws.iter_rows(values_only=True), start=1):
            if i == 1:
                continue
            if not row:
                continue
            pid = row[0] if len(row) > 0 else None
            name = row[1] if len(row) > 1 else None
            address = row[5] if len(row) > 5 else None
            if pid is None and not name:
                continue
            rows.append((
                str(pid) if pid is not None else f"row{i}",
                str(name or "").strip(),
                str(address or "").strip(),
            ))
        layout = f"{max_col} colonnes (A=ID, B=Nom, F=Adresse)"

    wb.close()
    return rows, layout

# ----------------------------------------------------------------------------
# Configuration de la page
# ----------------------------------------------------------------------------

st.set_page_config(
    page_title="Enrichissement SIREN",
    page_icon="🏢",
    layout="centered",
)

st.title("Enrichissement SIREN")

st.markdown(
    """
Déposez un export Excel de sociétés françaises (Pipedrive, HubSpot,
Salesforce…). Vous récupérez le même fichier enrichi avec : **SIREN
officiel, raison sociale INSEE, code NAF, tranche d'effectif et état
administratif** (actif / fermé).

**Layout attendu** — colonne A = ID, colonne B = Nom, colonne F =
Adresse (facultative). Première ligne = en-tête.

**Source** : [recherche-entreprises.api.gouv.fr](https://recherche-entreprises.api.gouv.fr) (DINUM, API publique gratuite, sans clé).
"""
)

# ----------------------------------------------------------------------------
# Upload et traitement
# ----------------------------------------------------------------------------

uploaded_file = st.file_uploader(
    "Fichier Excel à enrichir",
    type=["xlsx"],
    help="Format xlsx uniquement. Premier onglet, première ligne = en-tête.",
)

if uploaded_file is not None:
    st.caption(f"Fichier prêt : **{uploaded_file.name}** ({uploaded_file.size // 1024} KB)")

    if st.button("Lancer l'enrichissement", type="primary", use_container_width=True):

        # Sauvegarde dans un fichier temporaire (read_rows attend un chemin)
        tmp_in = tempfile.NamedTemporaryFile(delete=False, suffix=".xlsx")
        tmp_in.write(uploaded_file.getvalue())
        tmp_in.close()

        # --- Lecture --------------------------------------------------------
        try:
            with st.spinner("Lecture du fichier…"):
                rows, layout_label = smart_read_rows(tmp_in.name)
        except Exception as e:
            st.error(f"Impossible de lire le fichier : {e}")
            os.unlink(tmp_in.name)
            st.stop()

        total = len(rows)
        if total == 0:
            st.error(
                "Aucune ligne exploitable détectée. Vérifiez que la 1re ligne "
                "est bien un en-tête et que les noms ne sont pas vides."
            )
            os.unlink(tmp_in.name)
            st.stop()

        st.info(
            f"Layout détecté : **{layout_label}** — "
            f"**{total} sociétés** à interroger. Patientez sans fermer l'onglet."
        )

        # --- Enrichissement parallèle --------------------------------------
        results = {}
        progress_bar = st.progress(0.0, text="Démarrage…")

        def worker(item):
            pid, name, addr = item
            try:
                return pid, process_company(pid, name, addr)
            except Exception as e:
                r = empty_result(pid, name)
                r["error"] = str(e)
                return pid, r

        processed = 0
        with ThreadPoolExecutor(max_workers=MAX_THREADS) as pool:
            futures = [pool.submit(worker, item) for item in rows]
            for future in as_completed(futures):
                pid, result = future.result()
                results[pid] = result
                processed += 1
                if processed % 5 == 0 or processed == total:
                    progress_bar.progress(
                        processed / total,
                        text=f"{processed}/{total} interrogées…",
                    )

        progress_bar.empty()

        # --- Stats ----------------------------------------------------------
        found = sum(1 for r in results.values() if r.get("statut") == "Trouvé")
        variant = sum(
            1 for r in results.values() if r.get("statut") == "Trouvé via variante"
        )
        missing = sum(1 for r in results.values() if r.get("statut") == "Non trouvé")
        rate_match = (found + variant) / total * 100 if total else 0.0

        st.success(f"Terminé — {total} sociétés traitées.")

        c1, c2, c3, c4 = st.columns(4)
        c1.metric("Trouvé direct", found)
        c2.metric("Via variante", variant)
        c3.metric("Non trouvé", missing)
        c4.metric("Taux de match", f"{rate_match:.1f}%")

        # --- Génération du fichier de sortie -------------------------------
        out_dir = tempfile.mkdtemp()
        base = os.path.splitext(uploaded_file.name)[0]
        out_path = os.path.join(out_dir, f"{base}_siren.xlsx")
        with st.spinner("Génération du fichier Excel…"):
            write_output(out_path, results, rows)

        # --- Bouton de téléchargement --------------------------------------
        with open(out_path, "rb") as f:
            st.download_button(
                label="Télécharger le fichier enrichi",
                data=f.read(),
                file_name=f"{base}_siren.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                type="primary",
                use_container_width=True,
            )

        os.unlink(tmp_in.name)

st.divider()

st.caption(
    "Temps indicatif : ~5 sociétés/seconde. "
    "200 lignes ≈ 40 s · 1 000 lignes ≈ 3–4 min · 10 000 lignes ≈ 30 min. "
    "Vos fichiers ne sont pas conservés au-delà de la session."
)
