#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Enrichissement SIREN d'un export Pipedrive via
https://recherche-entreprises.api.gouv.fr (API publique, sans clé).

Colonnes attendues dans le fichier d'entrée :
    A = ID Pipedrive
    B = Nom de la société
    F = Adresse (facultative, utilisée pour extraire un code postal)

Dépendances : openpyxl uniquement (le reste est dans la stdlib).

Exemple :
    python enrich_siren.py input.xlsx output.xlsx
    python enrich_siren.py input.xlsx output.xlsx --checkpoint reprise.json
"""

import argparse
import json
import os
import re
import sys
import threading
import time
import unicodedata
import urllib.error
import urllib.parse
import urllib.request
from concurrent.futures import ThreadPoolExecutor, as_completed

from openpyxl import Workbook, load_workbook
from openpyxl.styles import Font
from openpyxl.utils import get_column_letter

# ----------------------------------------------------------------------------
# Configuration
# ----------------------------------------------------------------------------

API_URL = "https://recherche-entreprises.api.gouv.fr/search"
MAX_THREADS = 5
# Intervalle MINIMUM global entre deux appels API, tous threads confondus.
# 0.15 s -> ~6.6 req/s, on reste sous la limite de 7 req/s annoncée.
GLOBAL_PACE = 0.15
# Pace "par appel" demandé dans l'énoncé : on le tient grâce au limiter global.
CHECKPOINT_EVERY = 500
PROGRESS_EVERY = 100
TIMEOUT = 15
USER_AGENT = "SirenEnricher/1.0 (+python-urllib)"
# Score minimum pour valider un match (sinon on essaie les variantes / Non trouvé)
MIN_SCORE = 40

# Suffixes à retirer pour générer les variantes
SUFFIXES = [
    "corporate", "consulting", "consultants", "consulting", "partners",
    "conseil", "conseils", "group", "groupe", "associes", "associés",
    "avocats", "ventures", "strategy", "media", "digital",
    "technologies", "tech", "solutions", "labs", "studio",
    "europe", "france", "international", "app",
    # formes juridiques les plus fréquentes
    "sas", "sasu", "sarl", "eurl", "sa",
]

# ----------------------------------------------------------------------------
# Rate limiter global (partagé par tous les threads)
# ----------------------------------------------------------------------------

class RateLimiter:
    """Garantit un intervalle minimum entre deux appels API, tous threads confondus."""

    def __init__(self, min_interval: float):
        self.min_interval = min_interval
        self._lock = threading.Lock()
        self._next_allowed = 0.0

    def wait(self):
        with self._lock:
            now = time.monotonic()
            sleep_for = self._next_allowed - now
            if sleep_for > 0:
                time.sleep(sleep_for)
                now = time.monotonic()
            self._next_allowed = now + self.min_interval


rate_limiter = RateLimiter(GLOBAL_PACE)

# ----------------------------------------------------------------------------
# Normalisation et variantes de nom
# ----------------------------------------------------------------------------

def strip_accents(s: str) -> str:
    s = unicodedata.normalize("NFD", s)
    return "".join(c for c in s if unicodedata.category(c) != "Mn")


def normalize(s: str) -> str:
    if not s:
        return ""
    s = strip_accents(s).lower()
    s = re.sub(r"[^a-z0-9& ]+", " ", s)
    s = re.sub(r"\s+", " ", s).strip()
    return s


def tokens(s: str) -> set:
    return {t for t in normalize(s).split() if len(t) > 1}


def extract_cp(address: str):
    """Renvoie le premier code postal FR 5 chiffres trouvé dans l'adresse, sinon None."""
    if not address:
        return None
    m = re.search(r"\b(\d{5})\b", address)
    return m.group(1) if m else None


def split_camel(s: str) -> str:
    # "EquationSIE" -> "Equation SIE", "camelCase" -> "camel Case"
    return re.sub(r"(?<=[a-z0-9])(?=[A-Z])|(?<=[A-Z])(?=[A-Z][a-z])", " ", s)


def _strip_suffixes(name: str) -> str:
    clean = name
    low_suf = [s.lower() for s in SUFFIXES]
    changed = True
    while changed:
        changed = False
        for suf in low_suf:
            pat = r"\b" + re.escape(suf) + r"\b"
            new = re.sub(pat, "", clean, flags=re.IGNORECASE)
            new = re.sub(r"\s+", " ", new).strip(" -,.&")
            if new.lower() != clean.lower() and new:
                clean = new
                changed = True
    return clean


def build_variants(name: str):
    """
    Retourne une liste de variantes à tester, de la plus proche au plus tolérante.
    Premier élément = nom original.
    """
    variants = []
    seen = set()

    def add(v):
        if not v:
            return
        v = v.strip()
        key = v.lower()
        if v and key not in seen:
            seen.add(key)
            variants.append(v)

    add(name)
    add(name.replace("&", " et "))
    add(name.replace("&", " "))
    add(split_camel(name))
    add(split_camel(name.replace("&", " ")))

    stripped = _strip_suffixes(name)
    add(stripped)
    add(split_camel(stripped))

    words = [w for w in re.split(r"\s+", stripped) if len(w) > 1]
    if len(words) >= 2:
        add(" ".join(words[:2]))
    if words:
        # Premier mot seul : utile quand le reste est bruit ("Onoff App" -> "Onoff")
        add(words[0])

    return variants

# ----------------------------------------------------------------------------
# Appel API
# ----------------------------------------------------------------------------

def api_search(query: str, retries: int = 2):
    """Recherche directe sur l'API, avec léger retry sur 429 / erreurs réseau."""
    if not query or len(query) < 2:
        return []
    params = urllib.parse.urlencode({"q": query, "per_page": 10})
    url = f"{API_URL}?{params}"
    req = urllib.request.Request(url, headers={"User-Agent": USER_AGENT})

    for attempt in range(retries + 1):
        rate_limiter.wait()
        try:
            with urllib.request.urlopen(req, timeout=TIMEOUT) as resp:
                data = json.load(resp)
                return data.get("results", []) or []
        except urllib.error.HTTPError as e:
            if e.code == 429:
                time.sleep(2 + attempt * 3)   # back-off
                continue
            if 500 <= e.code < 600 and attempt < retries:
                time.sleep(1 + attempt)
                continue
            return []
        except (urllib.error.URLError, TimeoutError, ConnectionError):
            if attempt < retries:
                time.sleep(1 + attempt)
                continue
            return []
        except Exception:
            return []
    return []

# ----------------------------------------------------------------------------
# Scoring
# ----------------------------------------------------------------------------

def score_candidate(candidate: dict, target_name: str, target_cp: str = None) -> float:
    cname = (
        candidate.get("nom_complet")
        or candidate.get("nom_raison_sociale")
        or ""
    )
    score = 0.0

    # --- Similarité de nom (poids fort) --------------------------------------
    nt = normalize(target_name)
    nc = normalize(cname)
    if nt and nc:
        if nt == nc:
            score += 100
        elif nt in nc or nc in nt:
            score += 70
        else:
            t1, t2 = tokens(target_name), tokens(cname)
            if t1 and t2:
                inter = len(t1 & t2)
                union = len(t1 | t2)
                jaccard = inter / union if union else 0
                score += 60 * jaccard
                if inter == 0:
                    score -= 20  # pas un seul token commun -> très suspect

    # --- Données siège -------------------------------------------------------
    siege = candidate.get("siege") or {}
    siege_cp = (siege.get("code_postal") or "").strip()
    # l'API expose etat_administratif au top-level ET dans siege (selon versions)
    etat = (
        candidate.get("etat_administratif")
        or siege.get("etat_administratif")
        or ""
    ).upper()

    # --- Bonus / malus demandés ---------------------------------------------
    if target_cp and siege_cp and siege_cp == target_cp:
        score += 30
    if siege_cp.startswith("75") and etat == "A":
        score += 25
    if etat == "A":
        score += 15
    elif etat == "C":
        score -= 15  # malus renforcé : on préfère un match partiel actif à un exact fermé
    if not siege_cp:
        score -= 20  # siège sans CP = souvent branche étrangère

    return score


def pick_best(results, target_name, target_cp=None):
    if not results:
        return None, 0.0
    # Tri stable : en cas d'égalité de score, on conserve l'ordre API
    # (qui reflète déjà la pertinence calculée côté serveur).
    scored = [(i, score_candidate(r, target_name, target_cp), r)
              for i, r in enumerate(results)]
    scored.sort(key=lambda x: (-x[1], x[0]))
    return scored[0][2], scored[0][1]

# ----------------------------------------------------------------------------
# Traitement d'une société
# ----------------------------------------------------------------------------

def empty_result(pid, name):
    return {
        "id": pid, "nom": name,
        "siren": "", "nom_sirene": "",
        "statut": "Non trouvé",
        "etat_admin": "", "cp": "", "ville": "",
        "naf": "", "tranche_effectif": "",
        "nb_homonymes": 0, "score": 0.0,
    }


def build_result(pid, name, candidate, status, score, nb_homonymes):
    siege = candidate.get("siege") or {}
    # Code NAF : on prend en priorité celui du siège (plus pertinent métier),
    # sinon le top-level. L'API renvoie le format "62.01Z".
    naf = (siege.get("activite_principale")
           or candidate.get("activite_principale") or "")
    # Tranche effectif : INSEE expose un code (NN, 00, 01… 53) côté siège
    # principalement ; on le traduit en clair pour rester lisible.
    tranche_code = (siege.get("tranche_effectif_salarie")
                    or candidate.get("tranche_effectif_salarie") or "")
    return {
        "id": pid, "nom": name,
        "siren": candidate.get("siren", ""),
        "nom_sirene": candidate.get("nom_complet")
        or candidate.get("nom_raison_sociale") or "",
        "statut": status,
        "etat_admin": (candidate.get("etat_administratif")
                       or siege.get("etat_administratif") or ""),
        "cp": siege.get("code_postal") or "",
        "ville": siege.get("libelle_commune") or "",
        "naf": naf,
        "tranche_effectif": tranche_code,
        "nb_homonymes": nb_homonymes,
        "score": round(score, 1),
    }


def process_company(pid, name, address):
    if not name or len(name.strip()) < 2:
        return empty_result(pid, name)

    target_cp = extract_cp(address or "")
    variants = build_variants(name)

    best_cand = None
    best_score = -1e9
    best_nb = 0
    best_status = None

    for i, v in enumerate(variants):
        results = api_search(v)
        cand, sc = pick_best(results, name, target_cp)
        if cand and sc > best_score:
            best_cand, best_score, best_nb = cand, sc, len(results)
            best_status = "Trouvé" if i == 0 else "Trouvé via variante"
        # On s'arrête tôt dès que la confiance est suffisante
        if best_score >= MIN_SCORE:
            break

    if best_cand is None or best_score < MIN_SCORE:
        r = empty_result(pid, name)
        r["nb_homonymes"] = best_nb
        r["score"] = round(max(best_score, 0), 1)
        return r

    return build_result(pid, name, best_cand, best_status, best_score, best_nb)

# ----------------------------------------------------------------------------
# I/O Excel + checkpoint
# ----------------------------------------------------------------------------

def read_rows(input_path, sheet=None, has_header=True):
    wb = load_workbook(input_path, read_only=True, data_only=True)
    ws = wb[sheet] if sheet else wb.active
    rows = []
    for i, row in enumerate(ws.iter_rows(values_only=True), start=1):
        if has_header and i == 1:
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
    wb.close()
    return rows


def load_checkpoint(path):
    if os.path.exists(path):
        try:
            with open(path, "r", encoding="utf-8") as f:
                return json.load(f)
        except Exception:
            print(f"[!] Checkpoint illisible ({path}), on repart de zéro.")
    return {}


def save_checkpoint(path, results):
    tmp = path + ".tmp"
    with open(tmp, "w", encoding="utf-8") as f:
        json.dump(results, f, ensure_ascii=False)
    os.replace(tmp, path)  # atomique


def write_output(output_path, results_dict, rows):
    wb = Workbook()
    ws = wb.active
    ws.title = "SIREN"

    headers = [
        "ID", "Nom", "SIREN trouvé", "Nom Sirene",
        "Code NAF", "Tranche effectif",
        "Statut", "État admin",
        "Nombre d'homonymes", "Note de sélection",
    ]
    ws.append(headers)
    for cell in ws[1]:
        cell.font = Font(bold=True)

    # Traduction lisible de l'état administratif INSEE
    ETAT_LABEL = {"A": "Actif", "C": "Fermé", "": ""}

    # Traduction lisible des tranches d'effectifs (codes INSEE)
    # Source : référentiel INSEE des tranches d'effectifs salariés
    TRANCHE_LABEL = {
        "NN": "Non renseigné",
        "00": "0 salarié",
        "01": "1 ou 2",
        "02": "3 à 5",
        "03": "6 à 9",
        "11": "10 à 19",
        "12": "20 à 49",
        "21": "50 à 99",
        "22": "100 à 199",
        "31": "200 à 249",
        "32": "250 à 499",
        "41": "500 à 999",
        "42": "1 000 à 1 999",
        "51": "2 000 à 4 999",
        "52": "5 000 à 9 999",
        "53": "10 000 et plus",
        "": "",
    }

    for (pid, name, _addr) in rows:
        r = results_dict.get(pid) or empty_result(pid, name)
        statut = r.get("statut", "Non trouvé")
        etat = r.get("etat_admin", "") or ""
        tranche = r.get("tranche_effectif", "") or ""
        ws.append([
            pid, name,
            r.get("siren", ""),
            r.get("nom_sirene", ""),
            r.get("naf", ""),
            TRANCHE_LABEL.get(tranche, tranche),
            statut,
            ETAT_LABEL.get(etat, etat),
            r.get("nb_homonymes", 0),
            r.get("score", 0.0),
        ])

    widths = [14, 40, 14, 40, 11, 16, 22, 11, 10, 12]
    for i, w in enumerate(widths, start=1):
        ws.column_dimensions[get_column_letter(i)].width = w
    ws.freeze_panes = "A2"

    # ------------------------------------------------------------------
    # Onglet "Lisez-moi" : comment interpréter la Note de sélection
    # ------------------------------------------------------------------
    info = wb.create_sheet("Lisez-moi")

    info.append(["Comment lire la Note de sélection"])
    info["A1"].font = Font(bold=True, size=14)
    info.append([])
    info.append(["La note synthétise la confiance de l'algorithme dans le match SIREN retenu."])
    info.append(["Plus elle est haute, plus le candidat est solide. Échelle indicative :"])
    info.append([])
    info.append(["Plage", "Interprétation"])
    info["A6"].font = Font(bold=True); info["B6"].font = Font(bold=True)
    info.append(["≥ 130",      "Match très fiable (nom exact + bonus CP/Paris/Actif)"])
    info.append(["100 – 129",  "Match fiable (inclusion ou exact, sans tous les bonus)"])
    info.append(["70 – 99",    "Match correct mais à relire si l'enjeu est important"])
    info.append(["40 – 69",    "Match fragile — relecture recommandée"])
    info.append(["< 40",       "Trop incertain — affiché en \"Non trouvé\""])
    info.append([])

    info.append(["Comment la note est construite"])
    info[f"A{info.max_row}"].font = Font(bold=True, size=12)
    info.append([])
    info.append(["Critère", "Effet sur la note"])
    r = info.max_row
    info[f"A{r}"].font = Font(bold=True); info[f"B{r}"].font = Font(bold=True)
    info.append(["Nom identique au registre",                              "+100"])
    info.append(["Inclusion (nom recherché contenu dans le résultat)",     "+70"])
    info.append(["Similarité partielle des mots (Jaccard sur tokens)",     "jusqu'à +60"])
    info.append(["Aucun mot en commun avec le résultat",                   "−20"])
    info.append(["Code postal du siège = celui de l'adresse Pipedrive",    "+30"])
    info.append(["Siège à Paris (75xxx) ET société active",                "+25"])
    info.append(["État administratif : Actif",                             "+15"])
    info.append(["État administratif : Fermé",                             "−15"])
    info.append(["Siège sans code postal (souvent branche étrangère)",     "−20"])
    info.append([])

    info.append(["Réflexes de relecture (par ordre de retour sur investissement)"])
    info[f"A{info.max_row}"].font = Font(bold=True, size=12)
    info.append([])
    info.append(["1. Filtrer Statut = \"Non trouvé\" — souvent noms tronqués, marques étrangères, sociétés défuntes."])
    info.append(["2. Filtrer Statut = \"Trouvé via variante\" trié sur Note croissante — c'est là que l'algo a deviné."])
    info.append(["3. Filtrer État admin = \"Fermé\" — comptes potentiellement à archiver côté CRM."])
    info.append([])

    info.append(["Limites honnêtes"])
    info[f"A{info.max_row}"].font = Font(bold=True, size=12)
    info.append([])
    info.append(["Quand plusieurs sociétés actives portent exactement le même nom et que l'adresse"])
    info.append(["Pipedrive ne permet pas de trancher (CP manquant ou non concordant), le bon match"])
    info.append(["devient indéterminable depuis cette seule API. Recouper alors avec Google, LinkedIn"])
    info.append(["ou la recherche web — typiquement quelques % du fichier."])
    info.append([])

    info.append(["Lecture des autres colonnes"])
    info[f"A{info.max_row}"].font = Font(bold=True, size=12)
    info.append([])
    info.append(["Code NAF", "Code d'activité principale INSEE, format \"NN.NNL\" (ex : 62.01Z = programmation informatique). Référentiel complet : insee.fr/fr/information/2406147"])
    info.append(["Tranche effectif", "Fourchette d'effectifs salariés telle que déclarée à l'INSEE. La donnée peut être absente ou \"Non renseigné\" pour les petites structures."])
    info.append([])

    info.append(["Source"])
    info[f"A{info.max_row}"].font = Font(bold=True, size=12)
    info.append(["Données : API publique recherche-entreprises.api.gouv.fr (DINUM)"])

    info.column_dimensions["A"].width = 75
    info.column_dimensions["B"].width = 24

    wb.save(output_path)

# ----------------------------------------------------------------------------
# Main
# ----------------------------------------------------------------------------

def format_eta(seconds: float) -> str:
    if seconds <= 0 or seconds != seconds:  # NaN guard
        return "?"
    m, s = divmod(int(seconds), 60)
    h, m = divmod(m, 60)
    if h:
        return f"{h}h{m:02d}"
    return f"{m}m{s:02d}s"


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("input", help="Fichier Excel Pipedrive (xlsx)")
    parser.add_argument("output", help="Fichier Excel de sortie (xlsx)")
    parser.add_argument("--checkpoint", default="siren_checkpoint.json",
                        help="JSON de reprise (défaut: siren_checkpoint.json)")
    parser.add_argument("--sheet", default=None,
                        help="Nom de l'onglet (défaut: premier onglet)")
    parser.add_argument("--no-header", action="store_true",
                        help="Le fichier n'a pas de ligne d'en-tête")
    args = parser.parse_args()

    print(f"[•] Lecture de : {args.input}")
    rows = read_rows(args.input, args.sheet, has_header=not args.no_header)
    total = len(rows)
    print(f"[•] {total} sociétés à traiter.")

    results = load_checkpoint(args.checkpoint)
    print(f"[•] Checkpoint : {len(results)} entrées déjà en base.")

    todo = [r for r in rows if r[0] not in results]
    to_do = len(todo)
    print(f"[•] Restant à interroger : {to_do}")
    if to_do == 0:
        print("[•] Rien à faire, écriture directe du fichier final.")
        write_output(args.output, results, rows)
        print(f"[✓] Fichier écrit : {args.output}")
        return

    start = time.monotonic()
    processed = 0
    lock = threading.Lock()

    def worker(item):
        pid, name, addr = item
        try:
            return pid, process_company(pid, name, addr)
        except Exception as e:
            r = empty_result(pid, name)
            r["error"] = str(e)
            return pid, r

    try:
        with ThreadPoolExecutor(max_workers=MAX_THREADS) as pool:
            futures = {pool.submit(worker, item): item for item in todo}
            for future in as_completed(futures):
                pid, result = future.result()
                with lock:
                    results[pid] = result
                    processed += 1
                    done_total = len(results)

                    if processed % PROGRESS_EVERY == 0 or processed == to_do:
                        elapsed = time.monotonic() - start
                        rate = processed / elapsed if elapsed > 0 else 0
                        eta = (to_do - processed) / rate if rate > 0 else 0
                        print(
                            f"[{done_total}/{total}] "
                            f"{rate:.1f} soc/s – ETA {format_eta(eta)} – "
                            f"{result.get('statut')}: "
                            f"{(result.get('nom') or '')[:40]}"
                        )

                    if processed % CHECKPOINT_EVERY == 0:
                        save_checkpoint(args.checkpoint, results)
                        print(f"[•] Checkpoint sauvegardé ({done_total} traités).")

    except KeyboardInterrupt:
        print("\n[!] Interruption clavier — sauvegarde du checkpoint...")
    finally:
        save_checkpoint(args.checkpoint, results)
        print(f"[•] Écriture du fichier de sortie : {args.output}")
        write_output(args.output, results, rows)

        found = sum(1 for r in results.values() if r.get("statut") == "Trouvé")
        variant = sum(1 for r in results.values()
                      if r.get("statut") == "Trouvé via variante")
        missing = sum(1 for r in results.values() if r.get("statut") == "Non trouvé")
        print(
            f"[✓] Terminé : {found} direct, {variant} via variante, "
            f"{missing} non trouvés (total {found + variant + missing})."
        )


if __name__ == "__main__":
    main()
