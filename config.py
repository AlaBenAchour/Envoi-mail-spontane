# -*- coding: utf-8 -*-
"""
config.py — configuration d'Ala BenAchour (Master Data & IA, ETNA).
Ce fichier est dans le .gitignore : ne le commite jamais.
"""

IDENTITE = {
    "prenom": "Ala",
    "nom": "BenAchour",
    # Doit être l'adresse du compte Google qui servira à l'envoi (voir README, étape Gmail).
    "email": "benach_a@etna-alternance.net",   # <<< À VÉRIFIER : doit être un compte Google/Gmail
    "telephone": "06 12 07 02 02",
    "formation": "Master Data & IA à l'ETNA",
    "poste": "développeur Full Stack ou Data Analyst",
    "rythme": "1 vendredi sur 3 à l'école + 33 h d'e-learning modulables selon vos besoins",
    "date_debut": "dès que possible",
    "portfolio": "https://alabenachour.vercel.app/",
    "github": "https://github.com/AlaBenAchour",
    "linkedin": "https://www.linkedin.com/in/alabenachour/",
}

# CV joint au premier email (le fichier est à côté de campagne.py)
CV_PATH = "CV_BenAchour_Ala_alt_fullstack_norml.pdf"

SUJET = "Candidature spontanée – Alternance {poste} – {prenom} {nom}"

CORPS = """Bonjour,

{accroche}

Je suis actuellement en {formation} et je recherche une alternance de {poste}. \
Le rythme est très compatible avec une présence en entreprise : {rythme}.

Côté pratique, j'ai conçu et exploité des API REST connectées à une base MySQL lors de mon stage \
chez Orange, et automatisé des tâches avec des scripts Python et Bash. Je développe aussi mes propres \
projets (React, Vue 3, TypeScript, Next.js), avec des tests automatisés et du CI/CD, en travaillant \
avec Git, GitHub et GitLab, en méthodes agile/scrum, et quotidiennement sous Linux.
Au-delà de mes compétences techniques, je suis une personne curieuse, autonome et motivée, avec une réelle envie d'apprendre \
auprès de professionnels expérimentés tout en apportant une contribution concrète aux projets de votre entreprise.

Mon CV est joint ; vous trouverez mes projets ici :
Portfolio : {portfolio}
GitHub : {github}
LinkedIn : {linkedin}

Je serais ravi d'échanger avec vous, même brièvement, pour voir si {nom_entreprise} pourrait accueillir un alternant.

Bien cordialement,
{prenom} {nom}
{telephone}
"""

# Accroche par secteur : code NAF précis -> lettre de section -> "default"
_DEV = "Le développement d'applications chez {nom_entreprise} m'intéresse particulièrement : je souhaite y mettre en pratique mes compétences full stack (React, TypeScript, Python) au sein d'une équipe produit."
_EDITEUR = "Les produits logiciels de {nom_entreprise} correspondent à ce que je souhaite construire en alternance : des applications web fiables, de l'API au front, avec un vrai souci de qualité."
_DATA = "Les projets autour de la donnée chez {nom_entreprise} m'attirent : j'aimerais y apporter mes compétences en Python, en traitement de données et en automatisation, en lien avec mon Master Data & IA."
_IA = "Les travaux de {nom_entreprise} en recherche et en intelligence artificielle correspondent à mon Master Data & IA et à mon souhait de me spécialiser dans ce domaine."
_CONSEIL = "Les missions de conseil et d'analyse de {nom_entreprise} m'intéressent : je souhaite y valoriser mon goût pour la donnée et mes compétences en développement."

ACCROCHES = {
    "62.01Z": _DEV, "62.02A": _DEV, "62.02B": _DEV, "62.03Z": _DEV, "62.09Z": _DEV, "63.12Z": _DEV,
    "58.29A": _EDITEUR, "58.29B": _EDITEUR, "58.29C": _EDITEUR,
    "63.11Z": _DATA, "63.99Z": _DATA,
    "72.19Z": _IA, "72.11Z": _IA,
    "73.20Z": _CONSEIL, "70.22Z": _CONSEIL,
    "K": "Les enjeux data et IA des systèmes d'information de {nom_entreprise} correspondent à mon Master Data & IA, ainsi qu'à mes compétences en développement full stack.",
    "J": "Votre positionnement dans le numérique chez {nom_entreprise} m'intéresse particulièrement : c'est le secteur dans lequel je veux construire ma carrière en développement et en data.",
    "default": "Votre entreprise, {nom_entreprise}, basée à {ville}, a retenu mon attention : je recherche une alternance en développement full stack ou en data et souhaiterais vous proposer ma candidature.",
}
# Poste annoncé selon le secteur (code NAF, puis section). Sinon : IDENTITE["poste"].
_FS, _DA = "développeur Full Stack", "Data Analyst"
POSTE_PAR_NAF = {
    "62.01Z": _FS, "62.02A": _FS, "62.02B": _FS, "62.03Z": _FS, "62.09Z": _FS,
    "58.29A": _FS, "58.29B": _FS, "58.29C": _FS, "63.12Z": _FS,
    "63.11Z": _DA, "63.99Z": _DA, "72.19Z": _DA, "72.11Z": _DA,
    "73.20Z": _DA, "70.22Z": _DA, "K": _DA,
}
RELANCES = {
    3: """Bonjour,

Je me permets de revenir vers vous au sujet de ma candidature spontanée pour une alternance \
de {poste}, envoyée le {date_premier_envoi}. Je reste très motivé à l'idée de rejoindre {nom_entreprise}.

Bien cordialement,
{prenom} {nom}
{telephone}
""",
    7: """Bonjour,

Je reviens vers vous concernant ma candidature en alternance ({poste}). \
Vous pouvez consulter mes projets ici : {portfolio} et {github}. \
Je reste disponible pour un échange à votre convenance.

Bien cordialement,
{prenom} {nom}
{telephone}
""",
    14: """Bonjour,

Sans retour de votre part, je comprends que vous n'avez pas de besoin pour le moment. \
Je vous remercie d'avoir pris le temps de lire mes messages et reste à votre disposition \
si une opportunité se présentait.

Bien cordialement,
{prenom} {nom}
{telephone}
""",
}

# Pied de page ajouté automatiquement à chaque mail : origine de l'adresse + désinscription (RGPD).
# Pour le retirer : PIED_DE_PAGE = ""
PIED_DE_PAGE = """--
Vous recevez ce message car votre adresse professionnelle figure sur le site de {nom_entreprise}. \
Pour ne plus être contacté(e), répondez simplement « STOP »."""

# ---- Volume d'envoi ---------------------------------------------------------------
# Plafond de mails par jour (premiers envois + relances). Ton objectif est ~50/jour.
# Les 2-3 premiers jours, force un volume plus bas : `send --go --limit 20`, puis 35,
# puis laisse monter jusqu'au plafond (un compte qui passe de 0 à 50 mails/jour d'un coup
# a plus de risque de finir en spam).
LIMITE_QUOTIDIENNE = 50
# Pied de page ajouté à chaque mail : origine de l'adresse + désinscription (RGPD).
PIED_DE_PAGE = """--
Vous recevez ce message car votre adresse professionnelle figure sur le site de {nom_entreprise}. \
Pour ne plus être contacté(e), répondez simplement « STOP »."""
# Pause aléatoire entre deux mails (secondes). Ne descends pas sous 15 s.
PAUSE_MIN_S = 30
PAUSE_MAX_S = 60
DOMAINES_BLACKLIST = []      # ex. ["orange.com"] pour ne pas recontacter un ancien employeur
ACCEPTER_AUTRES_EMAILS = False