#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
campagne.py — Pipeline de candidatures spontanées (alternance)

Chaque étape se lance séparément :

    python campagne.py source              # 1. Sourcing SIRENE (API Recherche-Entreprises)
    python campagne.py source --segment Telecom --pages 60   #    un seul thème, plus en profondeur
    python campagne.py emails              # 2. Site web + email de contact (best-effort)
    python campagne.py send                # 3. Envoi des candidatures (DRY-RUN par défaut)
    python campagne.py send --go           #    ... envoi réel
    python campagne.py relances            # 4. Relances J+3 / J+7 / J+14 (DRY-RUN par défaut)
    python campagne.py relances --go       #    ... envoi réel
    python campagne.py reponses            # Lit et classe les réponses reçues dans Gmail
    python campagne.py export              # Exporte le suivi vers Excel (candidatures_AAAA-MM-JJ.xlsx)
    python campagne.py marquer <SIREN> positif|entretien|refus|offre|autre   # Classement manuel
    python campagne.py status              # Tableau de bord du fichier d'état
    python campagne.py stop <SIREN|email>  # Ne plus jamais contacter (ex. : on t'a répondu)

Tout est mémorisé dans un fichier d'état JSON (STATE_FILE) : c'est lui qui garantit
qu'une même entreprise (SIREN) ou une même adresse email n'est jamais contactée deux fois.
"""
from __future__ import annotations

import argparse
import base64
import json
import os
import random
import re
import sys
import time
import unicodedata
from datetime import date, datetime
from pathlib import Path
from urllib import robotparser
from urllib.parse import parse_qs, unquote, urljoin, urlparse

import requests
from bs4 import BeautifulSoup

# =============================================================================
# CONFIGURATION TECHNIQUE (à adapter) — l'identité et les gabarits sont dans config.py
# =============================================================================

STATE_FILE = "etat.json"            # fichier d'état (ignoré par git)
CREDENTIALS_FILE = "credentials.json"  # téléchargé depuis Google Cloud (OAuth)
TOKEN_FILE = "token.json"           # créé automatiquement à la 1re connexion

# Scopes Gmail : envoi + lecture seule (la lecture sert uniquement à détecter
# les réponses / bounces avant de relancer). Si tu changes les scopes, supprime token.json.
GMAIL_SCOPES = [
    "https://www.googleapis.com/auth/gmail.send",
    "https://www.googleapis.com/auth/gmail.readonly",
]

# ---- Étape 1 : segments SIRENE ------------------------------------------------
# Chaque segment = un jeu de filtres envoyé à l'API Recherche-Entreprises.
#   section_activite_principale : lettre NAF (ex. "J" = information et communication)
#   activite_principale         : code NAF précis (ex. "62.01Z" = programmation informatique)
#   departement                 : ex. "75" ou "75,92,93" (liste séparée par des virgules)
#   code_postal                 : ex. "75011"
#   tranche_effectif_salarie    : codes INSEE séparés par des virgules :
#       00=0 sal. | 01=1-2 | 02=3-5 | 03=6-9 | 11=10-19 | 12=20-49 | 21=50-99 | 22=100-199
#       31=200-249 | 32=250-499 | 41=500-999 | 42=1000-1999 | 51=2000-4999 | 52=5000-9999 | 53=10000+
#   max_pages                   : nombre max de pages (25 entreprises/page) pour ce segment
# ---- ZONE, TAILLES, PROFONDEUR (à adapter) --------------------------------------
# Île-de-France : 75 Paris, 92 Hauts-de-Seine, 93 Seine-St-Denis, 94 Val-de-Marne (petite couronne),
#                 91 Essonne, 78 Yvelines, 95 Val-d'Oise, 77 Seine-et-Marne (grande couronne).
# TOUTE LA FRANCE : ZONE = ""  (aucun filtre géographique ; attention, énormément de résultats).
ZONE = "75,92,93,94,91,78,95,77"
# True = une requête par département : on contourne le plafond de ~10 000 résultats de l'API
# et on est sûr de couvrir chaque département.
ECLATER_PAR_DEPARTEMENT = True
TAILLES_PME = "03,11,12,21,22,31,32"        # 6 à 499 salariés : les plus réactives pour une alternance
TAILLES_GRANDES = "41,42,51,52,53"           # 500 salariés et plus
MAX_PAGES_DEFAUT = 40                        # 40 pages x 25 = 1000 entreprises max par requête


def _seg(nom: str, naf: str | None = None, tailles: str = TAILLES_PME,
         section: str | None = None, pages: int = MAX_PAGES_DEFAUT, zone: str | None = None) -> dict:
    """Fabrique un segment. naf = codes NAF séparés par des virgules ; section = lettre NAF ;
    zone = surcharge de ZONE pour ce segment seulement ("" = toute la France)."""
    params: dict = {"tranche_effectif_salarie": tailles}
    if naf:
        params["activite_principale"] = naf
    if section:
        params["section_activite_principale"] = section
    z = ZONE if zone is None else zone
    if z:
        params["departement"] = z
    return {"nom": nom, "params": params, "max_pages": pages}


# Un segment = un thème. Les doublons entre segments sont sans effet (dédoublonnage par SIREN).
SEGMENTS = [
    _seg("Dev & conseil IT - PME", "62.01Z,62.02A,62.02B"),
    _seg("Editeurs de logiciels & SaaS - PME", "58.29A,58.29B,58.29C"),
    _seg("Data, hebergement & portails web - PME", "63.11Z,63.12Z,63.99Z"),
    _seg("Infogerance & autres services IT - PME", "62.03Z,62.09Z"),
    _seg("R&D et IA - PME", "72.19Z,72.11Z"),
    _seg("Etudes & conseil data - PME", "73.20Z,70.22Z"),
    _seg("E-commerce & plateformes - PME", "47.91A,47.91B,58.21Z"),
    # Grands groupes : plus de volume d'alternants, mais adresse générique moins lue
    _seg("Grands groupes IT & data", "62.01Z,62.02A,62.02B,63.11Z,58.29A,58.29B,58.29C", TAILLES_GRANDES),
    # Banque / assurance : grosses équipes data & IA
    _seg("Banque & assurance (data/IA)", section="K", tailles="32,41,42,51,52,53", pages=20),
]
# SEGMENTS = [
#     _seg("Telecom & operateurs - PME", "61.10Z,61.20Z,61.30Z,61.90Z"),
#     _seg("Cloud, hebergement & data - PME", "63.11Z"),
#     _seg("Infogerance & exploitation - PME", "62.03Z,62.09Z"),
#     _seg("ESN, conseil & dev - PME", "62.01Z,62.02A,62.02B"),
#     _seg("Edition de logiciels & SaaS - PME", "58.29A,58.29B,58.29C"),
#     _seg("Reseaux & installation - PME", "33.20D"),
#     _seg("Support IT & helpdesk - PME", "95.11Z,95.12Z,82.20Z"),
#     _seg("Revendeurs & integrateurs IT - PME", "46.51Z,46.52Z"),
#     _seg("Equipements telecom & informatique - PME", "26.20Z,26.30Z"),
#     # Grands groupes : l'adresse générique est moins lue, mais les volumes d'alternants sont plus grands.
#     _seg("Grands groupes IT & telecom", "61.10Z,61.20Z,62.01Z,62.02A,62.03Z,63.11Z", TAILLES_GRANDES),
#     # Banques / assurances : de grosses DSI avec des besoins cloud / DevOps.
#     _seg("Banque & assurance (DSI)", section="K", tailles="32,41,42,51,52,53", pages=20),
# ]
# Filtres appliqués à TOUS les segments : établissements actifs, et on écarte
# les entrepreneurs individuels (le "contact" serait alors une personne physique -> RGPD).
PARAMS_COMMUNS = {"etat_administratif": "A", "est_entrepreneur_individuel": "false"}
PER_PAGE = 25  # maximum accepté par l'API

API_URL = "https://recherche-entreprises.api.gouv.fr/search"

# ---- Étape 2 : scraping --------------------------------------------------------
MAX_PAGES_PAR_SITE = 5               # home + pages contact/mentions légales/recrutement
DELAI_ENTRE_ENTREPRISES = (2.0, 4.0)  # pause aléatoire (s) pour rester poli avec DuckDuckGo/les sites

USER_AGENT = (
    "Mozilla/5.0 (X11; Linux x86_64) AppleWebKit/537.36 (KHTML, like Gecko) "
    "Chrome/124.0 Safari/537.36"
)

# Sites d'annuaires / réseaux qui ne sont JAMAIS le site officiel de l'entreprise
DOMAINES_ANNUAIRES = (
    "pappers.fr", "societe.com", "verif.com", "infogreffe.fr", "manageo.fr", "societeinfo.com",
    "annuaire-entreprises.data.gouv.fr", "data.gouv.fr", "linkedin.com", "facebook.com",
    "instagram.com", "twitter.com", "x.com", "youtube.com", "tiktok.com", "indeed.com",
    "glassdoor.fr", "glassdoor.com", "welcometothejungle.com", "pagesjaunes.fr", "kompass.com",
    "europages.fr", "mappy.com", "wikipedia.org", "lefigaro.fr", "lesechos.fr", "bfmtv.com",
    "francetravail.fr", "pole-emploi.fr", "jobteaser.com", "hellowork.com", "cadremploi.fr",
    "entreprises.lefigaro.fr", "bodacc.fr", "journal-officiel.gouv.fr", "google.com", "bing.com",
)

# Préfixes d'emails jamais utilisés (inutiles ou sensibles)
PREFIXES_EXCLUS = {
    "noreply", "no-reply", "donotreply", "do-not-reply", "dpo", "rgpd", "privacy", "abuse",
    "webmaster", "postmaster", "mailer-daemon", "unsubscribe",
}
DOMAINES_EXCLUS = ("sentry", "wixpress", "example.", "domain.", "votredomaine", "yourdomain")

# Priorité des adresses génériques (0 = la meilleure)
PREFIXES_PAR_PRIORITE = [
    {"recrutement", "recrutements", "recrut", "rh", "drh", "hr", "jobs", "job", "carriere",
     "carrieres", "careers", "candidature", "candidatures", "talent", "talents", "emploi",
     "stage", "stages", "alternance", "recruitment"},           # 0
    {"contact", "contacts"},                                     # 1
    {"info", "infos", "bonjour", "hello", "accueil", "secretariat", "administration",
     "direction", "commercial"},                                 # 2
]

MOTS_GENERIQUES = {
    "sas", "sarl", "sa", "sasu", "eurl", "snc", "societe", "groupe", "group", "france", "paris",
    "holding", "conseil", "services", "service", "solutions", "solution", "technologies",
    "technology", "consulting", "informatique", "ingenierie", "developpement", "gestion",
    "systemes", "systeme", "digital", "and", "les", "des", "etablissements", "ets",
}

LIENS_UTILES = re.compile(
    r"contact|mention|legal|legales|rgpd|recrut|carriere|emploi|job|rejoindre|equipe|propos|about|nous-joindre",
    re.I,
)
EMAIL_RE = re.compile(r"[A-Za-z0-9._%+\-]+@[A-Za-z0-9\-]+(?:\.[A-Za-z0-9\-]+)*\.[A-Za-z]{2,}")
EXT_FICHIERS = (".png", ".jpg", ".jpeg", ".gif", ".svg", ".webp", ".css", ".js", ".woff", ".ico")

SESSION = requests.Session()
SESSION.headers.update({"User-Agent": USER_AGENT, "Accept-Language": "fr-FR,fr;q=0.9"})


# =============================================================================
# FICHIER D'ÉTAT (JSON)
# =============================================================================
# Structure :
# {
#   "meta": {"cree_le": ..., "compteur": {"date": "2026-10-26", "n": 12}},
#   "entreprises": {
#     "<SIREN>": {
#        "siren", "nom", "code_postal", "ville", "naf", "section", "effectif", "segment",
#        "site", "email", "email_source", "email_verifie",
#        "statut": "source" | "a_contacter" | "sans_email" | "envoye" | "reponse" | "stop" | "cloture",
#        "premier_envoi", "sujet", "thread_id", "message_id",
#        "relances": {"3": {...}, "7": {...}, "14": {...}}
#     }
#   }
# }

def maintenant() -> str:
    return datetime.now().astimezone().isoformat(timespec="seconds")


def charger_etat() -> dict:
    """Charge le fichier d'état (ou en crée un vide)."""
    p = Path(STATE_FILE)
    if not p.exists():
        return {"meta": {"cree_le": maintenant()}, "entreprises": {}}
    with p.open(encoding="utf-8") as f:
        return json.load(f)


def sauver_etat(etat: dict) -> None:
    """Écriture atomique : on écrit dans un fichier temporaire puis on remplace.
    Ainsi un crash en pleine écriture ne corrompt jamais l'état."""
    tmp = Path(STATE_FILE + ".tmp")
    with tmp.open("w", encoding="utf-8") as f:
        json.dump(etat, f, ensure_ascii=False, indent=2)
    os.replace(tmp, STATE_FILE)


def charger_config():
    """Charge config.py (identité, gabarits, throttle...)."""
    try:
        import config  # noqa: WPS433
    except ModuleNotFoundError:
        sys.exit("config.py introuvable : copie config.example.py en config.py puis remplis-le.")
    return config


# =============================================================================
# ÉTAPE 1 — SOURCING SIRENE (API Recherche-Entreprises, sans clé)
# =============================================================================

def appel_api(params: dict) -> dict | None:
    """Appelle l'API avec quelques retries (limite ~7 requêtes/s, erreurs 429/5xx)."""
    for tentative in range(4):
        try:
            resp = SESSION.get(API_URL, params=params, timeout=20)
        except requests.RequestException as exc:
            print(f"   ! erreur réseau ({exc}), nouvel essai...")
            time.sleep(2 * (tentative + 1))
            continue
        if resp.status_code == 200:
            return resp.json()
        if resp.status_code in (429, 500, 502, 503, 504):
            time.sleep(2 ** tentative * 2)  # backoff : 2s, 4s, 8s, 16s
            continue
        print(f"   ! API : HTTP {resp.status_code} — {resp.text[:200]}")
        return None
    return None


def normaliser_entreprise(r: dict, segment: str) -> dict:
    """Extrait les champs utiles d'un résultat de l'API."""
    siege = r.get("siege") or {}
    nom = r.get("nom_complet") or r.get("nom_raison_sociale") or "?"
    return {
        "siren": r.get("siren"),
        "nom": nom,
        "code_postal": siege.get("code_postal"),
        "ville": siege.get("libelle_commune"),
        "naf": r.get("activite_principale") or siege.get("activite_principale"),
        "section": r.get("section_activite_principale"),
        "effectif": r.get("tranche_effectif_salarie"),
        "segment": segment,
        "site": None,
        "email": None,
        "email_source": None,
        "email_verifie": False,
        "statut": "source",
        "premier_envoi": None,
        "sujet": None,
        "thread_id": None,
        "message_id": None,
        "relances": {},
        "ajoute_le": maintenant(),
    }


def diagnostiquer_segment(params: dict) -> None:
    """Quand un segment ne donne rien : affiche l'URL appelée, puis retire chaque filtre
    un par un pour montrer lequel bloque les résultats."""
    url = requests.Request("GET", API_URL, params=params).prepare().url
    print(f"   URL appelée : {url}")
    print("   Diagnostic : nombre de résultats en retirant UN filtre à la fois")
    for cle in params:
        if cle in ("page", "per_page"):
            continue
        test = {k: v for k, v in params.items() if k != cle}
        test.update(page=1, per_page=1)
        d = appel_api(test)
        total = d.get("total_results", "?") if d else "erreur"
        print(f"     sans {cle:<30} -> {total}")
        time.sleep(0.3)
    print("   -> Le filtre dont le retrait fait remonter les résultats est celui à corriger.")


def decouper_segment(seg: dict) -> list[tuple[str, dict]]:
    """Découpe un segment en une requête par département (si ECLATER_PAR_DEPARTEMENT)."""
    deps = [d.strip() for d in str(seg["params"].get("departement", "")).split(",") if d.strip()]
    if not ECLATER_PAR_DEPARTEMENT or len(deps) <= 1:
        return [(seg["nom"], seg["params"])]
    return [(f"{seg['nom']} [{d}]", {**seg["params"], "departement": d}) for d in deps]


def parcourir_requete(etat: dict, nom_segment: str, label: str, params_seg: dict,
                      max_pages: int) -> tuple[int, int]:
    """Parcourt les pages d'UNE requête. Retourne (nouvelles entreprises, total annoncé par l'API)."""
    nouvelles, annonce = 0, 0
    for page in range(1, max_pages + 1):
        params = {**PARAMS_COMMUNS, **params_seg, "page": page, "per_page": PER_PAGE}
        data = appel_api(params)
        if not data:
            print(f"   ! {label} : pas de réponse exploitable de l'API (page {page})")
            break
        resultats = data.get("results", [])
        if page == 1:
            annonce = data.get("total_results", 0) or 0
        for r in resultats:
            siren = r.get("siren")
            if not siren or siren in etat["entreprises"]:
                continue  # déjà connue : on ne l'écrase jamais (préserve l'historique d'envoi)
            etat["entreprises"][siren] = normaliser_entreprise(r, nom_segment)
            nouvelles += 1
        if not resultats or page >= data.get("total_pages", 0):
            break
        time.sleep(0.25)  # reste sous la limite de débit de l'API
    print(f"   {label:<62} {annonce:>5} annoncées | {nouvelles:>4} nouvelles")
    return nouvelles, annonce


def etape_sourcing(etat: dict, filtre_segment: str | None = None, pages: int | None = None) -> None:
    """Parcourt chaque segment (puis chaque département) et ajoute les nouvelles entreprises à l'état."""
    total_nouvelles, total_annonce, premier = 0, 0, None
    for seg in SEGMENTS:
        if filtre_segment and filtre_segment.lower() not in seg["nom"].lower():
            continue
        print(f"\n== Segment : {seg['nom']}")
        for label, params_seg in decouper_segment(seg):
            premier = premier or params_seg
            n, annonce = parcourir_requete(etat, seg["nom"], label, params_seg,
                                           pages or seg.get("max_pages", MAX_PAGES_DEFAUT))
            total_nouvelles += n
            total_annonce += annonce
            sauver_etat(etat)
    print(f"\n=> {total_nouvelles} nouvelles entreprises (total dans l'état : {len(etat['entreprises'])})")
    if total_annonce == 0 and premier:  # rien du tout : probablement un problème, on diagnostique
        print("Aucun résultat sur l'ensemble des requêtes : diagnostic du premier segment.")
        diagnostiquer_segment({**PARAMS_COMMUNS, **premier, "page": 1, "per_page": PER_PAGE})
    else:
        print("Étape suivante : python campagne.py emails --limit 50")


# =============================================================================
# ÉTAPE 2 — SITE WEB + EMAIL DE CONTACT (best-effort, sans clé)
# =============================================================================

def sans_accents(s: str) -> str:
    return unicodedata.normalize("NFKD", s).encode("ascii", "ignore").decode().lower()


def jetons_nom(nom: str) -> list[str]:
    """Mots significatifs du nom d'entreprise, pour vérifier qu'un domaine lui correspond."""
    mots = re.findall(r"[a-z0-9]+", sans_accents(nom))
    return [m for m in mots if len(m) >= 3 and m not in MOTS_GENERIQUES]


def domaine_annuaire(host: str) -> bool:
    return any(host == d or host.endswith("." + d) for d in DOMAINES_ANNUAIRES)

SERPER_API_KEY = os.environ.get("SERPER_API_KEY", "")


def _chercher_serper(ent: dict) -> tuple[list[str], str]:
    """Recherche du site officiel via l'API Google de Serper.dev."""
    requete = f"{nom_lisible(ent['nom'])} {ent.get('ville') or ''} site officiel"
    try:
        r = SESSION.post(
            "https://google.serper.dev/search",
            headers={"X-API-KEY": SERPER_API_KEY, "Content-Type": "application/json"},
            json={"q": requete, "gl": "fr", "hl": "fr", "num": 10},
            timeout=15,
        )
    except requests.RequestException as exc:
        return [], f"erreur réseau Serper ({exc.__class__.__name__})"
    if r.status_code != 200:
        return [], f"Serper HTTP {r.status_code}"
    urls: list[str] = []
    for item in r.json().get("organic", []):
        p = urlparse(item.get("link", ""))
        host = p.netloc.lower().removeprefix("www.")
        if not host or domaine_annuaire(host):
            continue
        base = f"{p.scheme}://{p.netloc}"
        if base not in urls:
            urls.append(base)
    return urls[:6], ("" if urls else "aucun résultat exploitable")

_DDG_ECHECS = 0  # nombre d'échecs consécutifs des moteurs : au-delà de 3, on arrête de les solliciter


def _chercher_moteurs(ent: dict) -> tuple[list[str], str]:
    """Interroge DuckDuckGo (versions HTML et lite, sans clé).
    Retourne (liste d'URL candidates 'https://domaine', diagnostic en cas d'échec)."""
    if SERPER_API_KEY:
        return _chercher_serper(ent)
    global _DDG_ECHECS
    if _DDG_ECHECS >= 3:
        return [], "moteurs de recherche bloqués (ignorés pour la suite du lot)"
    requete = f"{nom_lisible(ent['nom'])} {ent.get('ville') or ''} site officiel"
    diag = "aucun résultat exploitable"
    for endpoint in ("https://html.duckduckgo.com/html/", "https://lite.duckduckgo.com/lite/"):
        try:
            resp = SESSION.post(endpoint, data={"q": requete}, timeout=15)
        except requests.RequestException as exc:
            diag = f"erreur réseau ({exc.__class__.__name__})"
            continue
        if resp.status_code != 200:
            diag = f"DuckDuckGo HTTP {resp.status_code} (blocage anti-robot probable)"
            continue
        soup = BeautifulSoup(resp.text, "html.parser")
        urls: list[str] = []
        for a in soup.find_all("a", href=True):
            href = a["href"]
            if "uddg=" in href:  # DuckDuckGo enveloppe les liens : ...?uddg=<url encodée>
                href = unquote(parse_qs(urlparse(href).query).get("uddg", [""])[0])
            p = urlparse(href)
            host = p.netloc.lower().removeprefix("www.")
            if p.scheme not in ("http", "https") or not host or "duckduckgo.com" in host:
                continue
            if domaine_annuaire(host):
                continue
            base = f"{p.scheme}://{p.netloc}"
            if base not in urls:
                urls.append(base)
        if urls:
            _DDG_ECHECS = 0
            return urls[:6], ""
    _DDG_ECHECS += 1
    return [], diag


def deviner_domaines(ent: dict) -> list[str]:
    """Plan B sans moteur de recherche : construit des adresses probables à partir du nom
    (ex. 'ACME CONSEIL' -> acme.fr, acme.com, acmeconseil.fr...)."""
    brut = re.findall(r"[a-z0-9]+", sans_accents(re.sub(r"\s*\(.*?\)", "", ent["nom"])))
    brut = [m for m in brut if m not in ("sas", "sarl", "sa", "sasu", "eurl", "snc", "les", "des", "et", "and")]
    signif = list(dict.fromkeys(jetons_nom(re.sub(r"\s*\(.*?\)", "", ent["nom"]))))
    bases: list[str] = []
    for combo in (signif[:1], signif[:2], brut[:2], brut[:3]):
        if not combo:
            continue
        for sep in ("", "-"):
            b = sep.join(combo)
            if len(b) >= 3 and b not in bases:
                bases.append(b)
    urls: list[str] = []
    for b in bases[:4]:
        for tld in (".fr", ".com"):
            urls.append(f"https://{b}{tld}")
    return urls


def valider_site(url: str, ent: dict, strict: bool) -> str | None:
    """Vérifie qu'un site appartient bien à l'entreprise. Retourne l'URL de base ou None.
    - le texte de la page doit contenir un mot significatif du nom ;
    - si strict (site simplement deviné) : on exige en plus la ville OU le SIREN, sur la home
      ou sur une page contact / mentions légales."""
    page = telecharger(url)
    if not page:
        return None
    html_txt, url_finale = page
    jetons = jetons_nom(ent["nom"])
    texte = sans_accents(BeautifulSoup(html_txt, "html.parser").get_text(" "))
    host = sans_accents(urlparse(url_finale).netloc).replace("-", "")
    if not (any(j in texte for j in jetons) or any(j in host for j in jetons)):
        return None
    base = f"{urlparse(url_finale).scheme}://{urlparse(url_finale).netloc}"
    siren = ent.get("siren") or ""
    ville = sans_accents(ent.get("ville") or "")

    def preuve(t: str) -> bool:
        return bool((ville and ville in t) or (siren and siren in re.sub(r"\s+", "", t)))

    if not strict or preuve(texte):
        return base
    for u in pages_candidates(url_finale, html_txt)[:3]:
        p2 = telecharger(u)
        if p2 and preuve(sans_accents(BeautifulSoup(p2[0], "html.parser").get_text(" "))):
            return base
    return None


def trouver_site(ent: dict) -> str | None:
    """1) moteurs de recherche (résultats vérifiés), 2) adresses devinées à partir du nom."""
    if not jetons_nom(ent["nom"]):
        return None
    urls, diag = _chercher_moteurs(ent)
    for u in urls:
        site = valider_site(u, ent, strict=False)
        if site:
            return site
    for u in deviner_domaines(ent):
        site = valider_site(u, ent, strict=True)
        if site:
            return site
    if diag:
        print(f"   (recherche web : {diag})")
    return None


_ROBOTS: dict[str, robotparser.RobotFileParser] = {}


def robots_ok(url: str) -> bool:
    """Respecte robots.txt (en cas d'erreur de lecture, on autorise)."""
    p = urlparse(url)
    base = f"{p.scheme}://{p.netloc}"
    if base not in _ROBOTS:
        rp = robotparser.RobotFileParser()
        try:
            r = SESSION.get(base + "/robots.txt", timeout=8)
            rp.parse(r.text.splitlines() if r.status_code == 200 else [])
        except requests.RequestException:
            rp.parse([])
        rp.modified()  # sans ça, can_fetch() renvoie False par défaut
        _ROBOTS[base] = rp
    return _ROBOTS[base].can_fetch("*", url)


def telecharger(url: str) -> tuple[str, str] | None:
    """Télécharge une page HTML. Retourne (texte_html, url_finale) ou None."""
    if not robots_ok(url):
        return None
    try:
        r = SESSION.get(url, timeout=10, allow_redirects=True)
    except requests.RequestException:
        return None
    if r.status_code != 200 or "html" not in r.headers.get("Content-Type", "").lower():
        return None
    if len(r.content) > 2_000_000:
        return None
    return r.text, r.url


def decoder_cfemail(hexa: str) -> str | None:
    """Décode les emails obfusqués par Cloudflare (data-cfemail)."""
    try:
        octets = bytes.fromhex(hexa)
        cle = octets[0]
        return bytes(c ^ cle for c in octets[1:]).decode()
    except (ValueError, IndexError, UnicodeDecodeError):
        return None


def email_plausible(email: str) -> bool:
    e = email.lower()
    if e.endswith(EXT_FICHIERS) or len(e) > 80:
        return False
    local, _, dom = e.partition("@")
    if local in PREFIXES_EXCLUS or any(x in dom for x in DOMAINES_EXCLUS):
        return False
    return True


def extraire_emails(html_text: str) -> set[str]:
    """Extrait les emails d'une page : liens mailto:, Cloudflare, texte brut, '[at]'."""
    soup = BeautifulSoup(html_text, "html.parser")
    trouves: set[str] = set()
    for a in soup.find_all("a", href=True):
        if a["href"].lower().startswith("mailto:"):
            trouves.update(EMAIL_RE.findall(unquote(a["href"][7:]).split("?")[0]))
    for el in soup.select("[data-cfemail]"):
        e = decoder_cfemail(el["data-cfemail"])
        if e:
            trouves.add(e)
    for t in soup(["script", "style"]):
        t.decompose()
    texte = soup.get_text(" ")
    texte = re.sub(r"\s*[\[\(]\s*(?:at|arobase)\s*[\]\)]\s*", "@", texte, flags=re.I)
    trouves.update(EMAIL_RE.findall(texte))
    return {e.lower().strip(".") for e in trouves if email_plausible(e)}


def pages_candidates(url_home: str, html_home: str) -> list[str]:
    """Pages susceptibles de contenir un email : liens contact / mentions légales / recrutement."""
    host = urlparse(url_home).netloc.removeprefix("www.")
    pages: list[str] = []
    soup = BeautifulSoup(html_home, "html.parser")
    for a in soup.find_all("a", href=True):
        url = urljoin(url_home, a["href"]).split("#")[0]
        if urlparse(url).netloc.removeprefix("www.") != host:
            continue
        if LIENS_UTILES.search(url + " " + a.get_text(" ")) and url not in pages:
            pages.append(url)
    for chemin in ("/contact", "/mentions-legales"):  # chemins classiques, au cas où
        u = urljoin(url_home, chemin)
        if u not in pages:
            pages.append(u)
    return pages[: MAX_PAGES_PAR_SITE - 1]


def priorite_email(email: str) -> int:
    """0 = recrutement/RH, 1 = contact, 2 = info/accueil, 3 = autre (souvent nominatif)."""
    local = email.split("@")[0]
    for rang, groupe in enumerate(PREFIXES_PAR_PRIORITE):
        if local in groupe:
            return rang
    return 3


def meme_domaine(email: str, host: str) -> bool:
    a = email.split("@")[1].split(".")[-2:]
    b = host.removeprefix("www.").split(".")[-2:]
    return a == b


def choisir_email(candidats: dict[str, str], host: str, accepter_autres: bool) -> tuple[str, str] | None:
    """Choisit la meilleure adresse. Par défaut on ne garde que les adresses GÉNÉRIQUES
    (recrutement@, contact@...) : on évite les adresses nominatives (données personnelles)."""
    options = []
    for email, source in candidats.items():
        p = priorite_email(email)
        if p == 3 and not accepter_autres:
            continue
        options.append((p, 0 if meme_domaine(email, host) else 1, email, source))
    if not options:
        return None
    options.sort()
    return options[0][2], options[0][3]


def scraper_site(site: str, accepter_autres: bool) -> tuple[str, str] | None:
    """Home + pages utiles -> (email, page_source) ou None."""
    home = telecharger(site)
    if not home:
        return None
    html_home, url_home = home
    host = urlparse(url_home).netloc
    candidats: dict[str, str] = {e: url_home for e in extraire_emails(html_home)}
    for url in pages_candidates(url_home, html_home):
        page = telecharger(url)
        if page:
            for e in extraire_emails(page[0]):
                candidats.setdefault(e, url)
    return choisir_email(candidats, host, accepter_autres)


def etape_emails(etat: dict, limite: int | None, retry: bool, filtre_segment: str | None = None) -> None:
    cfg = charger_config()
    accepter_autres = getattr(cfg, "ACCEPTER_AUTRES_EMAILS", False)
    if retry:  # ré-essaie celles qui n'avaient rien donné
        for e in etat["entreprises"].values():
            if e["statut"] == "sans_email":
                e["email_verifie"] = False
                e["statut"] = "source"
    cibles = [e for e in etat["entreprises"].values() if not e["email_verifie"] and e["statut"] == "source"]
    if filtre_segment:  # ex. --segment Telecom : ne traiter qu'un thème
        cibles = [e for e in cibles if filtre_segment.lower() in (e.get("segment") or "").lower()]
    if limite:
        cibles = cibles[:limite]
    print(f"{len(cibles)} entreprise(s) à traiter.")
    for i, ent in enumerate(cibles, 1):
        print(f"[{i}/{len(cibles)}] {ent['nom']} ({ent.get('ville')})")
        try:
            if not ent.get("site"):
                ent["site"] = trouver_site(ent)
            if ent["site"]:
                res = scraper_site(ent["site"], accepter_autres)
                if res:
                    ent["email"], ent["email_source"] = res
                    ent["statut"] = "a_contacter"
                    print(f"   OK  {ent['email']}  ({ent['site']})")
                else:
                    ent["statut"] = "sans_email"
                    print(f"   --  site trouvé ({ent['site']}) mais pas d'email exploitable")
            else:
                ent["statut"] = "sans_email"
                print("   --  site introuvable")
        except Exception as exc:  # une entreprise qui plante ne doit pas arrêter le lot
            ent["statut"] = "sans_email"
            print(f"   !  erreur ignorée : {exc}")
        ent["email_verifie"] = True
        sauver_etat(etat)
        time.sleep(random.uniform(*DELAI_ENTRE_ENTREPRISES))


# =============================================================================
# GABARITS (sujet / corps / accroche par secteur)
# =============================================================================

class _Vide(dict):
    """format_map tolérant : un {placeholder} inconnu reste tel quel au lieu de planter."""
    def __missing__(self, cle):
        return "{" + cle + "}"


def nom_lisible(nom: str) -> str:
    """'ACME CONSEIL (ACME)' -> 'Acme Conseil'."""
    nom = re.sub(r"\s*\(.*?\)", "", nom).strip()
    return nom.title() if nom.isupper() else nom

def variables(ent: dict, cfg) -> dict:
    v = dict(cfg.IDENTITE)
    postes = getattr(cfg, "POSTE_PAR_NAF", {})
    for cle in (ent.get("naf"), ent.get("section")):   # le poste suit le secteur
        if cle and cle in postes:
            v["poste"] = postes[cle]
            break
    v.update(
        nom_entreprise=nom_lisible(ent["nom"]),
        ville=ent.get("ville") or "",
        code_postal=ent.get("code_postal") or "",
        naf=ent.get("naf") or "",
    )
    return v

# def variables(ent: dict, cfg) -> dict:
#     v = dict(cfg.IDENTITE)
#     v.update(
#         nom_entreprise=nom_lisible(ent["nom"]),
#         ville=ent.get("ville") or "",
#         code_postal=ent.get("code_postal") or "",
#         naf=ent.get("naf") or "",
#     )
#     return v


_A_DEV = "Le développement d'applications chez {nom_entreprise} m'intéresse particulièrement : je souhaite y mettre en pratique mes compétences full stack (React, TypeScript, Next.js, Python) au sein d'une équipe produit."
_A_EDITEUR = "Les produits logiciels de {nom_entreprise} correspondent à ce que je souhaite construire en alternance : des applications web fiables, de l'API au front, avec un vrai souci de qualité (tests, CI/CD)."
_A_DATA = "Les projets data de {nom_entreprise} m'attirent : j'aimerais y apporter mes compétences en Python, en traitement de données et en automatisation de pipelines."
_A_IA = "Les travaux de {nom_entreprise} en recherche et en intelligence artificielle correspondent à mon souhait de me spécialiser en data et en IA, en lien avec mes projets en Python."
_A_CONSEIL = "Les missions de conseil et d'analyse de {nom_entreprise} m'intéressent : je souhaite y valoriser mon goût pour la donnée et mes compétences en développement et en automatisation."
_A_ECOM = "Les plateformes et le produit numérique de {nom_entreprise} m'intéressent : j'aimerais contribuer au développement web full stack en alternance."

ACCROCHES_PAR_DEFAUT = {
    "62.01Z": _A_DEV, "62.02A": _A_DEV, "62.02B": _A_DEV, "62.03Z": _A_DEV, "62.09Z": _A_DEV,
    "58.29A": _A_EDITEUR, "58.29B": _A_EDITEUR, "58.29C": _A_EDITEUR,
    "63.11Z": _A_DATA, "63.12Z": _A_DEV, "63.99Z": _A_DATA,
    "72.19Z": _A_IA, "72.11Z": _A_IA,
    "73.20Z": _A_CONSEIL, "70.22Z": _A_CONSEIL,
    "47.91A": _A_ECOM, "47.91B": _A_ECOM, "58.21Z": _A_ECOM,
    "K": "Les enjeux data et IA des systèmes d'information de {nom_entreprise} (scoring, automatisation, analyse) correspondent à mon projet de me spécialiser en data et en IA, en plus de mes compétences full stack.",
}


def choisir_accroche(ent: dict, cfg) -> str:
    """Du plus précis au plus général : code NAF (config.py, puis intégré), puis section (config.py,
    puis intégrée), puis 'default' de config.py."""
    for cle in (ent.get("naf"), ent.get("section")):
        if cle and cle in cfg.ACCROCHES:
            return cfg.ACCROCHES[cle]
        if cle and cle in ACCROCHES_PAR_DEFAUT:
            return ACCROCHES_PAR_DEFAUT[cle]
    return cfg.ACCROCHES.get("default", "")


def rendre(gabarit: str, v: dict) -> str:
    return gabarit.format_map(_Vide(v))


def composer_premier_mail(ent: dict, cfg) -> tuple[str, str]:
    v = variables(ent, cfg)
    v["accroche"] = rendre(choisir_accroche(ent, cfg), v)
    sujet = rendre(cfg.SUJET, v)
    corps = rendre(cfg.CORPS, v).rstrip() + "\n\n" + rendre(cfg.PIED_DE_PAGE, v).strip() + "\n"
    return sujet, corps


def composer_relance(ent: dict, cfg, delai: int) -> tuple[str, str]:
    v = variables(ent, cfg)
    v["date_premier_envoi"] = (ent.get("premier_envoi") or "")[:10]
    sujet = "Re: " + (ent.get("sujet") or rendre(cfg.SUJET, v))
    corps = rendre(cfg.RELANCES[delai], v).rstrip() + "\n\n" + rendre(cfg.PIED_DE_PAGE, v).strip() + "\n"
    return sujet, corps


# =============================================================================
# ÉTAPE 3 — ENVOI VIA GMAIL (OAuth)
# =============================================================================

def gmail_service():
    """Authentifie l'utilisateur (navigateur au 1er lancement) et retourne le client Gmail."""
    from google.auth.transport.requests import Request
    from google.oauth2.credentials import Credentials
    from google_auth_oauthlib.flow import InstalledAppFlow
    from googleapiclient.discovery import build

    creds = None
    if Path(TOKEN_FILE).exists():
        creds = Credentials.from_authorized_user_file(TOKEN_FILE, GMAIL_SCOPES)
    if not creds or not creds.valid:
        if creds and creds.expired and creds.refresh_token:
            creds.refresh(Request())
        else:
            if not Path(CREDENTIALS_FILE).exists():
                sys.exit(f"{CREDENTIALS_FILE} introuvable : voir le README (section Gmail API).")
            flow = InstalledAppFlow.from_client_secrets_file(CREDENTIALS_FILE, GMAIL_SCOPES)
            creds = flow.run_local_server(port=0)
        Path(TOKEN_FILE).write_text(creds.to_json(), encoding="utf-8")
    return build("gmail", "v1", credentials=creds)


def construire_message(cfg, destinataire: str, sujet: str, corps: str,
                       joindre_cv: bool, in_reply_to: str | None = None):
    from email.message import EmailMessage

    msg = EmailMessage()
    msg["To"] = destinataire
    msg["From"] = f"{cfg.IDENTITE['prenom']} {cfg.IDENTITE['nom']} <{cfg.IDENTITE['email']}>"
    msg["Subject"] = sujet
    # Désinscription : en-tête standard + ligne STOP dans le pied de page du corps
    msg["List-Unsubscribe"] = f"<mailto:{cfg.IDENTITE['email']}?subject=STOP>"
    if in_reply_to:  # relance : même fil de discussion
        msg["In-Reply-To"] = in_reply_to
        msg["References"] = in_reply_to
    msg.set_content(corps)
    cv = getattr(cfg, "CV_PATH", None)
    if joindre_cv and cv and Path(cv).exists():
        data = Path(cv).read_bytes()
        msg.add_attachment(data, maintype="application", subtype="pdf", filename=Path(cv).name)
    return msg


def envoyer_gmail(service, msg, thread_id: str | None = None) -> dict:
    """Envoie le message et retourne {id, thread_id, message_id}."""
    raw = base64.urlsafe_b64encode(msg.as_bytes()).decode()
    corps = {"raw": raw}
    if thread_id:
        corps["threadId"] = thread_id
    envoye = service.users().messages().send(userId="me", body=corps).execute()
    message_id = None
    try:  # récupère l'en-tête Message-ID pour chaîner les relances dans le même fil
        meta = service.users().messages().get(
            userId="me", id=envoye["id"], format="metadata", metadataHeaders=["Message-ID"]
        ).execute()
        for h in meta.get("payload", {}).get("headers", []):
            if h["name"].lower() == "message-id":
                message_id = h["value"]
    except Exception:
        pass
    return {"id": envoye["id"], "thread_id": envoye.get("threadId"), "message_id": message_id}


def compteur_du_jour(etat: dict) -> int:
    c = etat["meta"].get("compteur", {})
    return c.get("n", 0) if c.get("date") == date.today().isoformat() else 0


def incrementer_compteur(etat: dict) -> None:
    etat["meta"]["compteur"] = {"date": date.today().isoformat(), "n": compteur_du_jour(etat) + 1}


def emails_deja_contactes(etat: dict) -> set[str]:
    return {e["email"].lower() for e in etat["entreprises"].values()
            if e.get("email") and e.get("premier_envoi")}


def domaine_blackliste(email: str, cfg) -> bool:
    dom = email.split("@")[1].lower()
    return any(dom == d.lower() or dom.endswith("." + d.lower()) for d in getattr(cfg, "DOMAINES_BLACKLIST", []))


def pause(cfg) -> None:
    attente = random.uniform(cfg.PAUSE_MIN_S, cfg.PAUSE_MAX_S)
    print(f"   ... pause {attente:.0f} s")
    time.sleep(attente)


def etape_envoi(etat: dict, go: bool, limite: int | None, test_to: str | None) -> None:
    cfg = charger_config()
    deja = emails_deja_contactes(etat)
    restant = cfg.LIMITE_QUOTIDIENNE - compteur_du_jour(etat)
    if restant <= 0 and not test_to:
        print(f"Limite quotidienne atteinte ({cfg.LIMITE_QUOTIDIENNE}). Reviens demain.")
        return

    file_attente = []
    for ent in etat["entreprises"].values():
        if ent["statut"] != "a_contacter" or ent.get("premier_envoi") or not ent.get("email"):
            continue
        if ent["email"].lower() in deja or domaine_blackliste(ent["email"], cfg):
            continue
        file_attente.append(ent)
    if test_to:  # un test n'est pas soumis à la limite quotidienne
        plafond = limite or 3
    else:
        plafond = min(restant, limite) if limite else restant
    file_attente = file_attente[:plafond]

    # Test sans données : si aucune entreprise n'est prête, on envoie un mail d'exemple
    # (entreprise fictive, état jamais modifié) pour valider Gmail, le rendu et le CV joint.
    if test_to and not file_attente:
        print("Aucune entreprise prête dans l'état : envoi d'un mail d'EXEMPLE (entreprise fictive).")
        file_attente = [{
            "nom": "ENTREPRISE EXEMPLE", "ville": "Paris", "code_postal": "75001",
            "naf": "62.02A", "section": "J", "email": test_to, "siren": "000000000",
        }]

    print(f"{len(file_attente)} candidature(s) à envoyer "
          f"({'ENVOI RÉEL' if go else 'DRY-RUN : rien ne sera envoyé'})"
          f"{' -> test vers ' + test_to if test_to else ''}.")
    if not file_attente:
        return

    service = gmail_service() if go else None
    for i, ent in enumerate(file_attente, 1):
        sujet, corps = composer_premier_mail(ent, cfg)
        dest = test_to or ent["email"]
        print(f"\n[{i}/{len(file_attente)}] {nom_lisible(ent['nom'])} <{dest}>  — {sujet}")
        if not go:
            if i <= 2:  # affiche le corps des 2 premiers pour vérifier le rendu
                print("-" * 60 + "\n" + corps + "-" * 60)
            continue
        try:
            msg = construire_message(cfg, dest, sujet, corps, joindre_cv=True)
            res = envoyer_gmail(service, msg)
        except Exception as exc:
            code = getattr(getattr(exc, "resp", None), "status", None)
            print(f"   ! échec : {exc}")
            if code in (403, 429):
                print("   Quota / limite Gmail atteint : arrêt du lot.")
                break
            continue
        if not test_to:  # un envoi de test ne touche JAMAIS l'état
            ent.update(statut="envoye", premier_envoi=maintenant(), sujet=sujet,
                       thread_id=res["thread_id"], message_id=res["message_id"])
            incrementer_compteur(etat)
            sauver_etat(etat)  # sauvegarde immédiate : jamais de double envoi après un crash
        print("   envoyé.")
        if i < len(file_attente):
            pause(cfg)


# =============================================================================
# ÉTAPE 4 — RELANCES (J+3, J+7, J+14 depuis le premier envoi)
# =============================================================================

def a_recu_reponse(service, ent: dict, mon_adresse: str) -> bool:
    """True si le fil contient un message d'un autre expéditeur (réponse OU bounce)."""
    if not ent.get("thread_id"):
        return False
    try:
        th = service.users().threads().get(
            userId="me", id=ent["thread_id"], format="metadata", metadataHeaders=["From"]
        ).execute()
    except Exception:
        return False
    for m in th.get("messages", []):
        for h in m.get("payload", {}).get("headers", []):
            if h["name"].lower() == "from" and mon_adresse.lower() not in h["value"].lower():
                return True
    return False


def relances_dues(etat: dict, cfg) -> list[tuple[dict, int]]:
    """Liste (entreprise, délai) à relancer aujourd'hui.
    Si plusieurs relances sont en retard, on n'envoie que la plus avancée
    (jamais deux relances d'un coup) et on marque les autres comme ignorées."""
    delais = sorted(cfg.RELANCES)
    dues = []
    for ent in etat["entreprises"].values():
        if ent["statut"] != "envoye" or not ent.get("premier_envoi"):
            continue
        jours = (date.today() - datetime.fromisoformat(ent["premier_envoi"]).date()).days
        echeances = [d for d in delais if jours >= d and str(d) not in ent["relances"]]
        if echeances:
            dues.append((ent, max(echeances)))
    return dues


def etape_relances(etat: dict, go: bool, limite: int | None) -> None:
    cfg = charger_config()
    dues = relances_dues(etat, cfg)
    restant = cfg.LIMITE_QUOTIDIENNE - compteur_du_jour(etat)
    plafond = min(x for x in (limite, restant) if x is not None)
    print(f"{len(dues)} relance(s) due(s) aujourd'hui "
          f"({'ENVOI RÉEL' if go else 'DRY-RUN : rien ne sera envoyé'}).")
    if not dues or plafond <= 0:
        if plafond <= 0:
            print("Limite quotidienne atteinte.")
        return

    service, moi = None, None
    if go:
        service = gmail_service()
        moi = service.users().getProfile(userId="me").execute()["emailAddress"]
    elif dues:
        print("(dry-run : la détection des réponses Gmail n'est pas faite, elle l'est avec --go)")

    envoyees = 0
    for ent, delai in dues:
        if envoyees >= plafond:
            print("Plafond atteint, le reste sera traité au prochain lancement.")
            break
        if go and a_recu_reponse(service, ent, moi):
            ent["statut"] = "reponse"
            sauver_etat(etat)
            print(f"-- {nom_lisible(ent['nom'])} : réponse détectée, plus de relance.")
            continue
        sujet, corps = composer_relance(ent, cfg, delai)
        print(f"\n[J+{delai}] {nom_lisible(ent['nom'])} <{ent['email']}>  — {sujet}")
        if not go:
            if envoyees == 0:
                print("-" * 60 + "\n" + corps + "-" * 60)
            envoyees += 1
            continue
        try:
            msg = construire_message(cfg, ent["email"], sujet, corps,
                                     joindre_cv=False, in_reply_to=ent.get("message_id"))
            res = envoyer_gmail(service, msg, thread_id=ent.get("thread_id"))
        except Exception as exc:
            code = getattr(getattr(exc, "resp", None), "status", None)
            print(f"   ! échec : {exc}")
            if code in (403, 429):
                print("   Quota / limite Gmail atteint : arrêt du lot.")
                break
            continue
        # Les relances plus anciennes non envoyées sont marquées "ignoree"
        for d in sorted(cfg.RELANCES):
            if d < delai and str(d) not in ent["relances"]:
                ent["relances"][str(d)] = {"statut": "ignoree"}
        ent["relances"][str(delai)] = {"statut": "envoyee", "date": maintenant(), "id": res["id"]}
        if all(str(d) in ent["relances"] for d in cfg.RELANCES):
            ent["statut"] = "cloture"  # séquence terminée : plus aucun contact
        incrementer_compteur(etat)
        sauver_etat(etat)
        envoyees += 1
        print("   envoyée.")
        pause(cfg)


# =============================================================================
# UTILITAIRES : status / stop
# =============================================================================

def commande_status(etat: dict) -> None:
    from collections import Counter
    ents = etat["entreprises"].values()
    c = Counter(e["statut"] for e in ents)
    print(f"Entreprises : {len(etat['entreprises'])}")
    for statut in ("source", "a_contacter", "sans_email", "envoye", "reponse", "erreur_remise", "cloture", "stop"):
        print(f"  {statut:<12} {c.get(statut, 0)}")
    print(f"Envois aujourd'hui : {compteur_du_jour(etat)}")
    par_seg: dict = {}
    for e in ents:
        s = par_seg.setdefault(e.get("segment") or "?", [0, 0])
        s[0] += 1
        s[1] += 1 if e.get("email") else 0
    print("Par segment (entreprises | avec email) :")
    for nom, (n, avec) in sorted(par_seg.items(), key=lambda kv: -kv[1][0]):
        print(f"  {nom:<46} {n:>5} | {avec:>4}")
    try:
        cfg = charger_config()
        print(f"Relances dues aujourd'hui : {len(relances_dues(etat, cfg))}")
    except SystemExit:
        pass


# =============================================================================
# RÉPONSES + EXPORT EXCEL
# =============================================================================

CATEGORIES_MANUELLES = ("positif", "entretien", "refus", "offre", "autre")


def classer_reponse(expediteur: str, extrait: str) -> str:
    """Classement APPROXIMATIF par mots-clés : erreur_remise / automatique / refus / positif / a_lire.
    À vérifier à la main (commande `marquer`) : seule ta lecture du mail fait foi."""
    t = sans_accents((expediteur + " " + extrait).replace("\u2019", "'"))
    if any(m in t for m in ("mailer-daemon", "postmaster", "delivery status", "undeliverable",
                            "adresse introuvable", "address not found", "delivery has failed",
                            "n'a pas pu etre remis", "message not delivered")):
        return "erreur_remise"
    if any(m in t for m in ("reponse automatique", "out of office", "automatic reply", "autoreply",
                            "absent du bureau", "actuellement absent", "en conges")):
        return "automatique"
    if any(m in t for m in ("malheureusement", "regret", "ne donnons pas suite", "pas de besoin",
                            "pas de poste", "pas de recrutement", "pas d'alternant", "ne recrutons pas",
                            "ne pouvons pas", "n'avons pas", "pas interess", "decliner", "au revoir")):
        return "refus"
    if any(m in t for m in ("entretien", "rencontrer", "echanger", "echange", "rendez-vous", "rdv",
                            "appel", "disponible", "interess", "ravi", "contacter", "visio")):
        return "positif"
    return "a_lire"


def lire_reponse(service, ent: dict, moi: str) -> dict | None:
    """Dernier message d'un autre expéditeur dans le fil Gmail de l'entreprise (ou None)."""
    th = service.users().threads().get(
        userId="me", id=ent["thread_id"], format="metadata", metadataHeaders=["From"]
    ).execute()
    derniere = None
    for m in th.get("messages", []):
        exp = next((h["value"] for h in m.get("payload", {}).get("headers", [])
                    if h["name"].lower() == "from"), "")
        if moi.lower() not in exp.lower():
            derniere = (m, exp)
    if not derniere:
        return None
    m, exp = derniere
    date_iso = datetime.fromtimestamp(int(m.get("internalDate", "0")) / 1000).astimezone() \
        .isoformat(timespec="seconds")
    extrait = m.get("snippet", "")
    return {"date": date_iso, "expediteur": exp, "extrait": extrait,
            "categorie": classer_reponse(exp, extrait), "message_id": m.get("id"), "manuel": False}


def commande_reponses(etat: dict) -> None:
    """Lit les réponses dans Gmail, les classe et les enregistre dans l'état."""
    service = gmail_service()
    moi = service.users().getProfile(userId="me").execute()["emailAddress"]
    nb = 0
    for ent in etat["entreprises"].values():
        if not ent.get("thread_id") or ent["statut"] not in ("envoye", "reponse", "cloture"):
            continue
        if (ent.get("reponse") or {}).get("manuel"):
            continue  # classement fait à la main : on n'y touche pas
        try:
            rep = lire_reponse(service, ent, moi)
        except Exception as exc:
            print(f"   ! {ent['nom']} : {exc}")
            continue
        if not rep or rep["categorie"] == "automatique":
            continue  # pas de réponse, ou simple réponse automatique d'absence
        ent["reponse"] = rep
        ent["statut"] = "erreur_remise" if rep["categorie"] == "erreur_remise" else "reponse"
        nb += 1
        print(f"[{rep['categorie']:<13}] {nom_lisible(ent['nom'])} : {rep['extrait'][:90]}")
    sauver_etat(etat)
    print(f"\n{nb} réponse(s) enregistrée(s). Exporte-les avec : python campagne.py export")


def commande_marquer(etat: dict, cible: str, categorie: str) -> None:
    """Classe une réponse à la main (prioritaire sur le classement automatique)."""
    if categorie not in CATEGORIES_MANUELLES:
        sys.exit(f"Catégorie inconnue. Choix : {', '.join(CATEGORIES_MANUELLES)}")
    for ent in etat["entreprises"].values():
        if cible == ent["siren"] or (ent.get("email") and cible.lower() == ent["email"].lower()):
            rep = ent.get("reponse") or {"date": maintenant(), "expediteur": "", "extrait": ""}
            rep.update(categorie=categorie, manuel=True)
            ent["reponse"] = rep
            ent["statut"] = "reponse"  # plus aucune relance
            sauver_etat(etat)
            print(f"{ent['nom']} -> {categorie}")
            return
    print(f"Introuvable : {cible}")


EN_TETES_EXPORT = ["SIREN", "Entreprise", "Ville", "Code postal", "NAF", "Site web", "Email", "Statut",
                   "1er envoi", "Relance J+3", "Relance J+7", "Relance J+14",
                   "Réponse", "Date réponse", "Extrait de la réponse", "Mes notes"]


def lignes_export(etat: dict, tout: bool) -> list[list]:
    lignes = []
    for e in etat["entreprises"].values():
        if not tout and not (e.get("email") or e.get("premier_envoi")):
            continue
        rel = e.get("relances", {})
        rep = e.get("reponse") or {}
        def d(cle):
            r = rel.get(cle) or {}
            return (r.get("date") or "")[:10] or r.get("statut", "")
        lignes.append([e["siren"], nom_lisible(e["nom"]), e.get("ville"), e.get("code_postal"), e.get("naf"),
                       e.get("site"), e.get("email"), e["statut"], (e.get("premier_envoi") or "")[:10],
                       d("3"), d("7"), d("14"), rep.get("categorie", ""), (rep.get("date") or "")[:10],
                       rep.get("extrait", ""), ""])
    return lignes


def commande_export(etat: dict, fichier: str | None, csv_only: bool, tout: bool) -> None:
    """Exporte le suivi vers Excel (.xlsx) ou CSV. Un nouveau fichier daté est créé à chaque fois."""
    lignes = lignes_export(etat, tout)
    base = fichier or f"candidatures_{date.today().isoformat()}"
    base = re.sub(r"\.(xlsx|csv)$", "", base)
    try:
        if csv_only:
            raise ImportError
        from openpyxl import Workbook
        from openpyxl.styles import Alignment, Font, PatternFill
        from openpyxl.utils import get_column_letter
    except ImportError:
        import csv
        chemin = base + ".csv"
        with open(chemin, "w", newline="", encoding="utf-8-sig") as f:  # utf-8-sig : accents OK dans Excel
            w = csv.writer(f, delimiter=";")
            w.writerow(EN_TETES_EXPORT)
            w.writerows(lignes)
        print(f"{len(lignes)} ligne(s) exportée(s) -> {chemin} (CSV : s'ouvre dans Excel)")
        return
    wb = Workbook()
    ws = wb.active
    ws.title = "Candidatures"
    ws.append(EN_TETES_EXPORT)
    for c in ws[1]:
        c.font = Font(bold=True, color="FFFFFF")
        c.fill = PatternFill("solid", fgColor="305496")
    for l in lignes:
        ws.append(l)
    largeurs = [11, 30, 16, 10, 8, 30, 30, 14, 11, 12, 12, 12, 13, 12, 60, 30]
    for i, w in enumerate(largeurs, 1):
        ws.column_dimensions[get_column_letter(i)].width = w
    for row in ws.iter_rows(min_row=2, min_col=15, max_col=15):
        for c in row:
            c.alignment = Alignment(wrap_text=True, vertical="top")
    ws.freeze_panes = "C2"
    ws.auto_filter.ref = ws.dimensions
    chemin = base + ".xlsx"
    wb.save(chemin)
    print(f"{len(lignes)} ligne(s) exportée(s) -> {chemin}")


def commande_site(etat: dict, siren: str, url: str) -> None:
    """Renseigne à la main le site d'une entreprise (puis relance `emails` pour scraper son email)."""
    ent = etat["entreprises"].get(siren)
    if not ent:
        sys.exit(f"SIREN inconnu : {siren}")
    if not url.startswith("http"):
        url = "https://" + url
    ent.update(site=url, statut="source", email_verifie=False)
    sauver_etat(etat)
    print(f"Site enregistré pour {ent['nom']} : {url}. Lance maintenant : python campagne.py emails")


def commande_stop(etat: dict, cibles: list[str]) -> None:
    """Marque des entreprises (SIREN) ou adresses email comme 'à ne plus contacter'."""
    for cible in cibles:
        trouve = False
        for ent in etat["entreprises"].values():
            if cible == ent["siren"] or (ent.get("email") and cible.lower() == ent["email"].lower()):
                ent["statut"] = "stop"
                trouve = True
                print(f"STOP : {ent['nom']} ({ent['siren']})")
        if not trouve:
            print(f"Introuvable : {cible}")
    sauver_etat(etat)


# =============================================================================
# POINT D'ENTRÉE
# =============================================================================

def main() -> None:
    parser = argparse.ArgumentParser(description="Pipeline de candidatures spontanées (alternance)")
    sub = parser.add_subparsers(dest="cmd", required=True)

    p1 = sub.add_parser("source", help="Étape 1 : sourcing SIRENE")
    p1.add_argument("--segment", help="ne traiter que les segments dont le nom contient ce texte")
    p1.add_argument("--pages", type=int, help="nombre max de pages par requête (remplace max_pages)")

    p2 = sub.add_parser("emails", help="Étape 2 : site web + email de contact")
    p2.add_argument("--limit", type=int, help="nombre max d'entreprises à traiter")
    p2.add_argument("--retry", action="store_true", help="ré-essayer celles sans email")
    p2.add_argument("--segment", help="ne traiter que les entreprises d'un segment (texte contenu dans son nom)")

    p3 = sub.add_parser("send", help="Étape 3 : envoi des candidatures (dry-run par défaut)")
    p3.add_argument("--go", action="store_true", help="ENVOIE réellement les emails")
    p3.add_argument("--limit", type=int, help="nombre max d'emails")
    p3.add_argument("--test-to", metavar="ADRESSE",
                    help="envoie les emails à CETTE adresse (la tienne) pour tester le rendu ; état non modifié")

    p4 = sub.add_parser("relances", help="Étape 4 : relances J+3/J+7/J+14 (dry-run par défaut)")
    p4.add_argument("--go", action="store_true", help="ENVOIE réellement les relances")
    p4.add_argument("--limit", type=int, help="nombre max de relances")

    sub.add_parser("status", help="Résumé du fichier d'état")
    sub.add_parser("reponses", help="Lire et classer les réponses reçues dans Gmail")
    p7 = sub.add_parser("export", help="Exporter le suivi vers Excel (.xlsx) ou CSV")
    p7.add_argument("--fichier", help="nom du fichier (sans extension)")
    p7.add_argument("--csv", action="store_true", help="forcer le format CSV")
    p7.add_argument("--tout", action="store_true", help="inclure aussi les entreprises sans email")
    p8 = sub.add_parser("marquer", help="Classer une réponse à la main")
    p8.add_argument("cible", help="SIREN ou email")
    p8.add_argument("categorie", choices=CATEGORIES_MANUELLES)
    p6 = sub.add_parser("site", help="Renseigner à la main le site d'une entreprise")
    p6.add_argument("siren")
    p6.add_argument("url")
    p5 = sub.add_parser("stop", help="Ne plus contacter ces SIREN / emails")
    p5.add_argument("cibles", nargs="+")

    args = parser.parse_args()
    etat = charger_etat()

    try:
        if args.cmd == "source":
            etape_sourcing(etat, args.segment, args.pages)
        elif args.cmd == "emails":
            etape_emails(etat, args.limit, args.retry, args.segment)
        elif args.cmd == "send":
            etape_envoi(etat, args.go, args.limit, args.test_to)
        elif args.cmd == "relances":
            etape_relances(etat, args.go, args.limit)
        elif args.cmd == "status":
            commande_status(etat)
        elif args.cmd == "reponses":
            commande_reponses(etat)
        elif args.cmd == "export":
            commande_export(etat, args.fichier, args.csv, args.tout)
        elif args.cmd == "marquer":
            commande_marquer(etat, args.cible, args.categorie)
        elif args.cmd == "site":
            commande_site(etat, args.siren, args.url)
        elif args.cmd == "stop":
            commande_stop(etat, args.cibles)
    except KeyboardInterrupt:
        sauver_etat(etat)
        print("\nInterrompu : état sauvegardé.")


if __name__ == "__main__":
    main()