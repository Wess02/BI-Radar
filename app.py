# Inventaire lisible des sources d'un projet Power BI (PBIP) - interface Streamlit
# Lecture seule : aucune connexion à GCP, aucun fichier du projet n'est modifié.
# Sortie : tableaux à l'écran + classeur Excel mis en forme (inventaire_sources.xlsx)
# Lancement : streamlit run app.py

from collections import Counter
from io import BytesIO
from pathlib import Path
from urllib.parse import quote
import base64
import html
import json
import re
import zipfile

import pandas as pd
import streamlit as st
from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

# ----------------------------------------------------------------------
# Paramètres
# ----------------------------------------------------------------------
XLSX_NOM = "inventaire_sources.xlsx"

# Nom affiché dans l'interface (modifiable)
APP_NOM = "BI Radar"
APP_ICONE = "📡"

# Le logo peut être placé dans /content/logo_eqd.png ou à côté de app.py.
LOGO_EQD_CANDIDATS = (
    Path("/content/logo_eqd.png"),
    Path("logo_eqd.png"),
    Path(r"C:\Users\XVPL8665\Downloads\GetImage.png"),
)

# Seuls les fichiers du modèle sémantique sont analysés (pas les visuels du rapport).
EXTENSIONS_MODELE = {".tmdl", ".bim"}

# Longueur maximale d'une formule DAX affichée
DAX_MAX = 2000

# ----------------------------------------------------------------------
# Expressions régulières
# ----------------------------------------------------------------------
BQ_SOURCE_RE = re.compile(r"\bGoogleBigQuery\s*\.\s*Database\b", re.IGNORECASE)
EXCEL_RE = re.compile(r"\bExcel\s*\.\s*Workbook\b", re.IGNORECASE)
SHAREPOINT_RE = re.compile(r"\bSharePoint\s*\.\s*(?:Files|Contents)\b", re.IGNORECASE)

# Chaîne littérale M : "texte" (les guillemets sont doublés à l'intérieur)
LITTERAL_RE = re.compile(r'"((?:[^"]|"")*)"')
# Bloc enregistrement M : [ ... ] sans crochets imbriqués
RECORD_RE = re.compile(r"$$([^\[$$]*)\]")
# Paire clé = valeur dans un enregistrement (valeur littérale ou identifiant/paramètre)
PAIR_RE = re.compile(
    r'(#"[^"]+"|[A-Za-z_]\w*)\s*=\s*("(?:[^"]|"")*"|#"[^"]+"|[A-Za-z_]\w*)'
)
# Paramètre Power Query : expression Nom = "valeur" meta [...]
PARAM_RE = re.compile(r'^expression\s+(.+?)\s*=\s*"((?:[^"]|"")*)"', re.IGNORECASE)

# Valeur M : littéral ou identifiant (paramètre)
VAL = r'("[^"]*"|#"[^"]+"|[A-Za-z_]\w*)'
# Navigation BigQuery (tolérante, sans exiger les crochets)
BQ_NAME_KIND_RE = re.compile(
    r'\bName\s*=\s*' + VAL + r'(?:\s*,\s*Kind\s*=\s*"(\w+)")?', re.IGNORECASE)
BQ_KIND_NAME_RE = re.compile(
    r'\bKind\s*=\s*"(\w+)"\s*,\s*Name\s*=\s*' + VAL, re.IGNORECASE)
BQ_SCHEMA_ITEM_RE = re.compile(
    r'\bSchema\s*=\s*' + VAL + r'\s*,\s*Item\s*=\s*' + VAL, re.IGNORECASE)
BILLING_RE = re.compile(r'\bBillingProject\s*=\s*' + VAL, re.IGNORECASE)

URL_RE = re.compile(r"^https?://", re.IGNORECASE)
SITE_RE = re.compile(r"^(https?://[^/]+/(?:sites|teams)/[^/]+)", re.IGNORECASE)
FICHIER_EXT_RE = re.compile(r"\.(xlsx|xlsm|xlsb|xls|csv|txt)$", re.IGNORECASE)
# URL SharePoint écrite directement entre guillemets dans le code M (lien en dur)
URL_SHAREPOINT_EN_DUR_RE = re.compile(r'"https?://[^"]*sharepoint', re.IGNORECASE)

AUTRES_CONNECTEURS = {
    "Web.Contents": re.compile(r"\bWeb\s*\.\s*Contents\s*\(\s*\"([^\"]+)\"", re.IGNORECASE),
    "Sql.Database": re.compile(r"\bSql\s*\.\s*Database\s*\(\s*\"([^\"]+)\"", re.IGNORECASE),
    "Odbc.DataSource": re.compile(r"\b(Odbc)\s*\.\s*DataSource\b", re.IGNORECASE),
    "PostgreSQL.Database": re.compile(r"\bPostgreSQL\s*\.\s*Database\s*\(\s*\"([^\"]+)\"", re.IGNORECASE),
    "MySQL.Database": re.compile(r"\bMySQL\s*\.\s*Database\s*\(\s*\"([^\"]+)\"", re.IGNORECASE),
    "Csv.Document": re.compile(r"\b(Csv)\s*\.\s*Document\b", re.IGNORECASE),
}

# Identifiant SQL projet.dataset.table (requêtes natives, hors URL)
BQ_TABLE_RE = re.compile(
    r"`([a-z][a-z0-9-]{4,62})\.([A-Za-z_][A-Za-z0-9_]*)\.([A-Za-z_][A-Za-z0-9_$-]*)`"
    r"|(?<![\w./:-])([a-z][a-z0-9-]{4,62})\.([A-Za-z_][A-Za-z0-9_]*)\.([A-Za-z_][A-Za-z0-9_$]*)(?![\w./:-])",
    re.IGNORECASE,
)

# Début d'un objet TMDL de premier niveau (sans indentation)
OBJET_TMDL_RE = re.compile(
    r"^(table|expression|relationship)[ \t]+(.+?)[ \t]*(?:=.*)?$", re.MULTILINE)

# Éléments d'une table TMDL (un seul niveau d'indentation : tabulation ou 4 espaces)
NIVEAU1 = r"(?:\t| {4})"
STRUCT_RE = re.compile(
    r"^" + NIVEAU1 + r"(column|measure)[ \t]+('(?:[^']|'')+'|[^\s=]+)[ \t]*(=.*)?$",
    re.MULTILINE)
FIN_BLOC_RE = re.compile(r"^" + NIVEAU1 + r"\S", re.MULTILINE)
# Ligne de propriété (marque la fin d'une formule DAX multi-lignes)
PROP_RE = re.compile(r"^(?:[A-Za-z]+:|annotation\b|changedProperty\b|extendedProperty\b)")
# Partition TMDL : partition Nom = m | calculated | entity
PARTITION_RE = re.compile(r"^[ \t]+partition[ \t]+.+?=[ \t]*(\w+)", re.MULTILINE)
SOURCE_RE = re.compile(r"^[ \t]+source[ \t]*=", re.MULTILINE)
MODE_RE = re.compile(r"^[ \t]+mode:[ \t]*(\w+)", re.MULTILINE)
COLONNE_REL_RE = re.compile(r"^('(?:[^']|'')+'|[^.]+)\.(.+)$")
CARACTERES_ILLEGAUX_RE = re.compile(r"[\x00-\x08\x0b\x0c\x0e-\x1f]")

MODES = {
    "import": "Import",
    "directquery": "DirectQuery",
    "dual": "Dual",
    "directlake": "Direct Lake",
    "push": "Push",
}

# Formats nommés (Power BI / VBA) et leur description lisible
FORMATS_NOMMES = {
    "general number": "Nombre général",
    "currency": "Monétaire",
    "fixed": "Nombre fixe (2 décimales)",
    "standard": "Standard (milliers, 2 décimales)",
    "percent": "Pourcentage (2 décimales)",
    "scientific": "Scientifique",
    "yes/no": "Oui / Non",
    "true/false": "Vrai / Faux",
    "on/off": "Activé / Désactivé",
    "general date": "Date et heure générales",
    "long date": "Date longue",
    "medium date": "Date moyenne",
    "short date": "Date courte",
    "long time": "Heure longue",
    "medium time": "Heure moyenne",
    "short time": "Heure courte",
}
SYMBOLES_MONNAIE = "€$£¥"

# Gravité des contrôles qualité (ordre d'affichage)
ORDRE_GRAVITE = {"Erreur": 0, "Avertissement": 1, "Info": 2}
# Pastilles affichées à l'écran uniquement (l'export Excel garde le texte simple)
ICONES_GRAVITE = {"Erreur": "🔴 Erreur", "Avertissement": "🟠 Avertissement", "Info": "🔵 Info"}

# Colonnes de référence utilisées par les filtres
COL_PROJET = "Projet (ZIP)"
COL_TABLE_RESUME = "Table / Expression Power BI"
COL_TYPE = "Type"
COL_MODE = "Mode"
COL_SOURCES = "Source(s)"
COL_LAB = "Lab BigQuery (projet GCP)"
COL_DATASET = "Base de données (dataset)"
COL_TABLE_BQ = "Table BigQuery"
MOTIF_TYPES = r"\s*\+\s*|,\s*"
MOTIF_LIGNES = r"\n"

# Description des onglets : (clé, titre, colonnes, largeurs Excel, indices des colonnes-liens)
ONGLETS = [
    ("resume", "Résumé",
     [COL_PROJET, COL_TABLE_RESUME, COL_TYPE, COL_MODE, COL_SOURCES,
      COL_LAB, COL_DATASET, COL_TABLE_BQ, "Lien SharePoint"],
     [22, 38, 12, 14, 30, 26, 34, 44, 90], (8,)),
    ("bq", "BigQuery",
     [COL_PROJET, "Table Power BI", COL_MODE, "Projet de facturation",
      COL_LAB, COL_DATASET, COL_TABLE_BQ, "Détection", "Lien console BigQuery"],
     [22, 34, 14, 26, 26, 40, 46, 20, 70], (8,)),
    ("sp", "SharePoint-Excel",
     [COL_PROJET, "Table Power BI", COL_MODE, "Site SharePoint", "Dossier",
      "Fichier", "Lien du fichier", "Feuille / Table lue"],
     [22, 34, 14, 55, 70, 36, 90, 26], (3, 4, 6)),
    ("autres", "Autres connecteurs",
     [COL_PROJET, "Table Power BI", "Connecteur", "Cible"],
     [22, 34, 24, 70], ()),
    ("colonnes", "Colonnes",
     [COL_PROJET, "Table", "Colonne", "Type de colonne", "Type de données",
      "Colonne source", "Masquée"],
     [22, 34, 34, 16, 16, 34, 10], ()),
    ("mesures", "Mesures",
     [COL_PROJET, "Table", "Mesure", "Formule DAX", "Format", "Format lisible",
      "Dossier d'affichage"],
     [22, 34, 34, 80, 40, 48, 24], ()),
    ("relations", "Relations",
     [COL_PROJET, "Table source", "Colonne source", "Table cible", "Colonne cible",
      "Cardinalité", "Sens du filtre", "Active"],
     [22, 30, 30, 30, 30, 14, 18, 10], ()),
    ("qualite", "Contrôles qualité",
     [COL_PROJET, "Gravité", "Contrôle", "Objet", "Détail"],
     [22, 14, 36, 34, 90], ()),
    ("diag", "Diagnostic",
     [COL_PROJET, "Table Power BI", "Code M à partir du connecteur BigQuery"],
     [22, 34, 140], ()),
]

# Colonnes contenant un nom de table, par onglet (pour les filtres latéraux)
COLONNES_TABLES = {
    "bq": ["Table Power BI"],
    "sp": ["Table Power BI"],
    "autres": ["Table Power BI"],
    "colonnes": ["Table"],
    "mesures": ["Table"],
    "relations": ["Table source", "Table cible"],
    "qualite": ["Objet"],
    "diag": ["Table Power BI"],
}

# Clés des widgets de filtres (pour le bouton de réinitialisation)
CLE_RECHERCHE = "filtre_recherche"
CLES_MULTI = ["filtre_projets", "filtre_types", "filtre_modes", "filtre_labs", "filtre_datasets"]

# Style de l'interface : identité EQD noir, orange et blanc
CSS = """
<style>
:root {
    --eqd-orange: #F47721;
    --eqd-orange-dark: #C85B0A;
    --eqd-black: #171717;
    --eqd-white: #FFFFFF;
    --eqd-text-muted: #666666;
    --eqd-border: #E3E3E3;
    --eqd-surface: #FFFFFF;
}
html, body, [class*="css"] {
    font-family: "Segoe UI", Arial, sans-serif;
}
.block-container {
    padding-top: 1.35rem;
    padding-bottom: 3rem;
    max-width: 1440px;
}
[data-testid="stAppViewContainer"] {
    background: linear-gradient(to bottom, #171717 0 182px, #F5F5F4 182px);
}
[data-testid="stHeader"] {
    background: #171717;
}
[data-testid="stHeader"] button {
    color: #FFFFFF;
}
[data-testid="stHeader"] button svg {
    fill: #FFFFFF;
}
.bandeau {
    display: flex;
    align-items: center;
    gap: 1.25rem;
    box-sizing: border-box;
    min-height: 136px;
    background: #171717;
    border-radius: 16px;
    padding: 0.75rem 1.2rem;
    margin-bottom: 1.5rem;
    box-shadow: 0 3px 12px rgba(0, 0, 0, 0.09);
}
.logo-eqd {
    display: block;
    flex: 0 0 auto;
    width: 250px;
    max-width: 36%;
    height: 92px;
    object-fit: contain;
    border-radius: 8px;
    align-self: center;
    z-index: 1;
}
.bandeau-texte {min-width: 0;}
.bandeau h1 {
    color: #FFFFFF;
    margin: 0;
    font-size: 1.9rem;
    line-height: 1.1;
    padding: 0;
    letter-spacing: -0.015em;
}
.bandeau p {
    color: #D0D0D0;
    margin: 0.45rem 0 0 0;
    font-size: 0.92rem;
    max-width: 720px;
}
div[data-testid="stMetric"] {
    background: var(--eqd-surface);
    border: 1px solid var(--eqd-border);
    border-left: 3px solid var(--eqd-orange);
    border-radius: 8px;
    padding: 0.7rem 0.9rem;
    box-shadow: 0 2px 6px rgba(0, 0, 0, 0.035);
}
div[data-testid="stMetricValue"] {
    color: var(--eqd-black);
    font-weight: 650;
}
div[data-testid="stMetricLabel"] {color: var(--eqd-text-muted);}
.carte {
    border: 1px solid var(--eqd-border);
    border-left: 3px solid var(--eqd-orange);
    border-radius: 8px;
    padding: 1rem 1.1rem;
    height: 100%;
    background: var(--eqd-surface);
    box-shadow: 0 2px 7px rgba(0, 0, 0, 0.035);
    transition: transform 140ms ease, box-shadow 140ms ease, border-color 140ms ease;
}
.carte:hover {
    transform: translateY(-2px);
    border-color: #D2D2D2;
    box-shadow: 0 5px 13px rgba(0, 0, 0, 0.075);
}
.carte h4 {
    margin: 0 0 0.4rem 0;
    color: #242424;
    font-size: 1rem;
}
.carte p {
    margin: 0;
    color: var(--eqd-text-muted);
    font-size: 0.92rem;
    line-height: 1.55;
}
.pastille {
    display: inline-block;
    padding: 0.35rem 0.9rem;
    border-radius: 6px;
    font-weight: 600;
    margin-right: 0.6rem;
    margin-bottom: 0.4rem;
    font-size: 0.95rem;
}
.p-erreur {background: rgba(220, 53, 69, 0.15); color: #DC3545; border: 1px solid #DC3545;}
.p-avert {background: rgba(244, 119, 33, 0.13); color: #C65B0B; border: 1px solid #F47721;}
.p-info {background: rgba(80, 80, 80, 0.10); color: #555555; border: 1px solid #777777;}
.p-ok {background: rgba(40, 167, 69, 0.12); color: #218838; border: 1px solid #28A745;}
section[data-testid="stSidebar"] {
    background: #EEEEEC;
    border-right: 1px solid #DCDCDC;
}
section[data-testid="stSidebar"] [data-testid="stSidebarContent"] {
    padding-left: 1rem;
    padding-right: 0.9rem;
}
section[data-testid="stSidebar"] h1,
section[data-testid="stSidebar"] h2,
section[data-testid="stSidebar"] h3 {
    color: var(--eqd-black);
}
section[data-testid="stSidebar"] [data-testid="stMarkdownContainer"] p,
section[data-testid="stSidebar"] label,
section[data-testid="stSidebar"] [data-testid="stCaptionContainer"] {
    color: #555555;
}
section[data-testid="stSidebar"] [data-baseweb="select"] > div,
section[data-testid="stSidebar"] [data-baseweb="input"] > div {
    background: #FFFFFF;
    border-color: #D5D5D5;
    border-radius: 6px;
}
section[data-testid="stSidebar"] [data-baseweb="select"] > div:focus-within,
section[data-testid="stSidebar"] [data-baseweb="input"] > div:focus-within {
    border-color: var(--eqd-orange);
    box-shadow: 0 0 0 1px var(--eqd-orange);
}
.stTabs [data-baseweb="tab-list"] {
    gap: 0.1rem;
    border-bottom: 1px solid #DADADA;
}
button[data-baseweb="tab"] {
    border-radius: 4px 4px 0 0;
    padding: 0.55rem 0.9rem;
    background: transparent;
    transition: color 140ms ease, background 140ms ease;
}
button[data-baseweb="tab"][aria-selected="true"] {
    color: var(--eqd-orange-dark);
    border-bottom: 2px solid var(--eqd-orange);
    background: rgba(244, 119, 33, 0.045);
}
div[data-testid="stDownloadButton"] button {
    font-weight: 600;
    border-radius: 6px;
    background: var(--eqd-orange);
    border: 1px solid var(--eqd-orange);
    color: #FFFFFF;
    min-height: 42px;
    transition: background 140ms ease, border-color 140ms ease, transform 140ms ease;
}
div[data-testid="stDownloadButton"] button:hover {
    background: var(--eqd-orange-dark);
    border-color: var(--eqd-orange-dark);
    transform: translateY(-1px);
}
div[data-testid="stFileUploader"] section {
    border: 1px dashed #C9C9C9;
    border-radius: 8px;
    background: rgba(255, 255, 255, 0.65);
    transition: border-color 140ms ease, background 140ms ease;
}
div[data-testid="stFileUploader"] section:hover {
    border-color: var(--eqd-orange);
    background: #FFFFFF;
}
div[data-testid="stDataFrame"] {
    border: 1px solid var(--eqd-border);
    border-radius: 8px;
    overflow: hidden;
}
.pied {
    text-align: center;
    color: #777777;
    font-size: 0.85rem;
    margin-top: 2rem;
    padding-top: 1rem;
    border-top: 1px solid #DEDEDE;
}
@media (prefers-reduced-motion: reduce) {
    *, *::before, *::after {
        transition-duration: 0.01ms !important;
        scroll-behavior: auto !important;
    }
}
@media (max-width: 700px) {
    .bandeau {
        align-items: center;
        gap: 0.75rem;
        min-height: 0;
        padding: 0.75rem;
    }
    .logo-eqd {
        max-width: 48%;
        width: 160px;
        height: 59px;
    }
    .bandeau h1 {font-size: 1.45rem;}
    .bandeau p {font-size: 0.83rem;}
}
</style>
"""


# ----------------------------------------------------------------------
# Vérification du ZIP
# ----------------------------------------------------------------------
def verifier_zip(donnees):
    """Vérifie que les octets reçus forment un ZIP valide. Retourne (ok, message)."""
    if zipfile.is_zipfile(BytesIO(donnees)):
        return True, ""

    signature = donnees[:8]
    return False, (
        "Ce fichier n'est pas une archive ZIP valide "
        f"(signature lue : {signature!r}, un ZIP commence par b'PK'). "
        "Recréez le ZIP depuis votre ordinateur : clic droit sur le DOSSIER complet "
        "du projet PBIP > Envoyer vers > Dossier compressé. "
        "Ne renommez pas un .pbix ou .pbip en .zip."
    )


# ----------------------------------------------------------------------
# Lecture du modèle : génère (type, nom, code) pour chaque table / expression / relation
# ----------------------------------------------------------------------
def normaliser(texte):
    """Rend le code M lisible : guillemets échappés, entités HTML, guillemets typographiques."""
    texte = html.unescape(texte)
    texte = texte.replace('\\"', '"').replace("\\n", "\n").replace("\\r", "").replace("\\t", " ")
    return texte.replace("\u201c", '"').replace("\u201d", '"')


def denom(nom):
    """Retire les apostrophes TMDL d'un nom : 'Ma table' -> Ma table."""
    nom = nom.strip()
    if len(nom) >= 2 and nom.startswith("'") and nom.endswith("'"):
        return nom[1:-1].replace("''", "'")
    return nom.strip('"')


def quoter(nom):
    """Met un nom entre apostrophes TMDL s'il contient des caractères spéciaux."""
    if re.search(r"\W", nom):
        return "'" + nom.replace("'", "''") + "'"
    return nom


def objets_tmdl(texte):
    """Découpe un fichier TMDL en objets (table / expression / relationship)."""
    reperes = list(OBJET_TMDL_RE.finditer(texte))
    for i, m in enumerate(reperes):
        fin = reperes[i + 1].start() if i + 1 < len(reperes) else len(texte)
        yield m.group(1), denom(m.group(2)), texte[m.start():fin]


def objets_bim(texte):
    """Extrait les tables / expressions / relations d'un modèle .bim (JSON).

    Chaque table est reconstituée en pseudo-TMDL pour que l'analyse soit identique.
    """
    try:
        modele = json.loads(texte).get("model", {})
    except json.JSONDecodeError:
        return

    def vers_texte(source):
        return "\n".join(source) if isinstance(source, list) else str(source or "")

    for table in modele.get("tables", []):
        nom = table.get("name", "")
        lignes = [f"table {quoter(nom)}"]

        for c in table.get("columns", []):
            entete = f"\tcolumn {quoter(c.get('name', ''))}"
            if c.get("type") == "calculated":
                entete += " = " + " ".join(vers_texte(c.get("expression", "")).split())
            lignes.append(entete)
            if c.get("dataType"):
                lignes.append(f"\t\tdataType: {c['dataType']}")
            if c.get("sourceColumn"):
                lignes.append(f"\t\tsourceColumn: {c['sourceColumn']}")
            if c.get("isHidden"):
                lignes.append("\t\tisHidden")

        for me in table.get("measures", []):
            lignes.append(f"\tmeasure {quoter(me.get('name', ''))} =")
            for ligne in vers_texte(me.get("expression", "")).splitlines():
                lignes.append("\t\t" + ligne)
            if me.get("formatString"):
                lignes.append(f"\t\tformatString: {me['formatString']}")
            if me.get("displayFolder"):
                lignes.append(f"\t\tdisplayFolder: {me['displayFolder']}")

        for p in table.get("partitions", []):
            source = p.get("source", {})
            lignes.append(f"\tpartition {quoter(p.get('name', 'Partition'))} = "
                          f"{source.get('type', 'm')}")
            if p.get("mode"):
                lignes.append(f"\t\tmode: {p['mode']}")
            lignes.append("\t\tsource =")
            for ligne in vers_texte(source.get("expression", "")).splitlines():
                lignes.append("\t\t\t" + ligne)

        yield "table", nom, "\n".join(lignes)

    for expr in modele.get("expressions", []):
        nom = expr.get("name", "")
        # Reconstitue la forme TMDL pour que les paramètres soient reconnus
        yield "expression", nom, f"expression {nom} = {vers_texte(expr.get('expression', ''))}"

    for i, rel in enumerate(modele.get("relationships", [])):
        lignes = [f"relationship {rel.get('name', i)}",
                  f"\tfromColumn: {quoter(rel.get('fromTable', ''))}.{quoter(rel.get('fromColumn', ''))}",
                  f"\ttoColumn: {quoter(rel.get('toTable', ''))}.{quoter(rel.get('toColumn', ''))}"]
        if rel.get("crossFilteringBehavior"):
            lignes.append(f"\tcrossFilteringBehavior: {rel['crossFilteringBehavior']}")
        if rel.get("fromCardinality"):
            lignes.append(f"\tfromCardinality: {rel['fromCardinality']}")
        if rel.get("toCardinality"):
            lignes.append(f"\ttoCardinality: {rel['toCardinality']}")
        if rel.get("isActive") is False:
            lignes.append("\tisActive: false")
        yield "relationship", str(rel.get("name", i)), "\n".join(lignes)


def lire_objets_modele(archive):
    """Génère (type, nom, code) pour le modèle sémantique, sans les copies TMDLScripts."""
    with zipfile.ZipFile(archive) as zf:
        for nom in zf.namelist():
            if nom.endswith("/"):
                continue
            bas = nom.lower()
            if Path(nom).suffix.lower() not in EXTENSIONS_MODELE:
                continue
            if "semanticmodel" not in bas or "tmdlscripts" in bas:
                continue
            try:
                texte = zf.read(nom).decode("utf-8-sig", errors="ignore")
            except (KeyError, OSError):
                continue
            if bas.endswith(".bim"):
                yield from objets_bim(texte)
            else:
                yield from objets_tmdl(texte)


def lire_parametres(objets):
    """Dictionnaire {nom du paramètre: valeur} issu des expressions du modèle."""
    params = {}
    for type_objet, nom, code in objets:
        if type_objet != "expression":
            continue
        m = PARAM_RE.search(normaliser(code))
        if m:
            params[nom] = m.group(2).replace('""', '"')
    return params


# ----------------------------------------------------------------------
# Outils d'analyse M
# ----------------------------------------------------------------------
def nettoyer_cle(cle):
    cle = cle.strip()
    if cle.startswith('#"') and cle.endswith('"'):
        cle = cle[2:-1]
    return cle.lower()


def resoudre(brut, params):
    """Retourne la valeur d'un littéral ou d'un paramètre Power Query."""
    if brut.startswith('"'):
        return brut[1:-1].replace('""', '"')
    ident = brut[2:-1] if brut.startswith('#"') else brut
    return params.get(ident, f"(paramètre {ident})")


def enregistrements(segment, params):
    """Génère un dict {clé minuscule: valeur} pour chaque bloc [..] contenant des paires."""
    for m in RECORD_RE.finditer(segment):
        paires = PAIR_RE.findall(m.group(1))
        if paires:
            yield {nettoyer_cle(c): resoudre(v, params) for c, v in paires}


def litteraux(code):
    return [m.group(1).replace('""', '"') for m in LITTERAL_RE.finditer(code)]


# ----------------------------------------------------------------------
# Analyse d'un objet : sources
# ----------------------------------------------------------------------
def segments_bigquery(code):
    """Génère le code M de chaque source BigQuery (du connecteur au suivant)."""
    sources = list(BQ_SOURCE_RE.finditer(code))
    for i, m in enumerate(sources):
        fin = sources[i + 1].start() if i + 1 < len(sources) else len(code)
        yield code[m.start():fin]


def analyser_bigquery(code_brut, params):
    """Retourne la liste des (facturation, projet, dataset, table, detection)."""
    code = normaliser(code_brut)
    resultats = []

    for segment in segments_bigquery(code):
        b = BILLING_RE.search(segment)
        facturation = resoudre(b.group(1), params) if b else ""

        # Événements de navigation dans l'ordre d'apparition
        evenements = []
        for m in BQ_NAME_KIND_RE.finditer(segment):
            evenements.append((m.start(), "nom", resoudre(m.group(1), params),
                               (m.group(2) or "").lower()))
        for m in BQ_KIND_NAME_RE.finditer(segment):
            evenements.append((m.start(), "nom", resoudre(m.group(2), params),
                               m.group(1).lower()))
        for m in BQ_SCHEMA_ITEM_RE.finditer(segment):
            evenements.append((m.start(), "item", resoudre(m.group(1), params),
                               resoudre(m.group(2), params)))
        evenements.sort(key=lambda e: e[0])

        projet = dataset = ""
        trouve = False
        for _, type_ev, a, k in evenements:
            if type_ev == "item":
                resultats.append((facturation, projet or facturation, a, k, "Navigation"))
                trouve = True
            elif k in ("", "project", "database"):
                projet, dataset = a, ""
            elif k == "schema":
                dataset = a
            elif k in ("table", "view"):
                resultats.append((facturation, projet or facturation, dataset, a, "Navigation"))
                trouve = True

        for t in BQ_TABLE_RE.finditer(segment):
            g = t.groups()
            p, d, tb = g[:3] if g[0] else g[3:6]
            resultats.append((facturation, p, d, tb, "Requête SQL"))
            trouve = True

        if not trouve:
            resultats.append((facturation, projet or facturation, dataset, "", "Table non lisible"))
    return resultats


def analyser_sharepoint(code, params):
    """Retourne la liste des (site, dossier, fichier, lien_fichier, feuille)."""
    if not (SHAREPOINT_RE.search(code) or EXCEL_RE.search(code)
            or "sharepoint.com" in code.lower()):
        return []

    lits = list(dict.fromkeys(litteraux(code)))

    # Substitue les paramètres utilisés comme URL
    urls = [l for l in lits if URL_RE.match(l) and "sharepoint" in l.lower()]
    for rec in enregistrements(code, params):
        for valeur in rec.values():
            if URL_RE.match(valeur) and "sharepoint" in valeur.lower() and valeur not in urls:
                urls.append(valeur)

    if not urls and not SHAREPOINT_RE.search(code):
        return []

    site = ""
    for u in urls:
        m = SITE_RE.match(u)
        if m:
            site = m.group(1)
            break
    if not site and urls:
        site = urls[0]

    urls_fichier = [u for u in urls if FICHIER_EXT_RE.search(u)]
    urls_dossier = [u for u in urls if not FICHIER_EXT_RE.search(u)]
    # Dossier = l'URL la plus profonde qui n'est pas un fichier
    dossier = max(urls_dossier, key=lambda u: u.rstrip("/").count("/"), default="")
    if dossier.rstrip("/") == site.rstrip("/"):
        dossier = ""

    noms = [l for l in lits if not URL_RE.match(l) and FICHIER_EXT_RE.search(l)]
    noms += [u.rstrip("/").rsplit("/", 1)[-1] for u in urls_fichier]
    noms = list(dict.fromkeys(noms))

    feuilles = []
    for rec in enregistrements(code, params):
        if rec.get("kind", "").lower() in ("sheet", "table") and "item" in rec:
            feuilles.append(rec["item"])
    feuilles = ", ".join(dict.fromkeys(feuilles))

    base_lien = (dossier or site).rstrip("/")
    lignes = []
    for nom in noms:
        lien = next((u for u in urls_fichier if u.endswith(nom)), "")
        if not lien and base_lien:
            lien = f"{base_lien}/{nom}"
        lignes.append((site, dossier, nom, lien, feuilles))
    if not lignes:
        lignes.append((site, dossier, "", dossier or site, feuilles))
    return lignes


def analyser_autres(code):
    """Retourne la liste des (connecteur, cible) pour les autres sources."""
    resultats = []
    for nom, motif in AUTRES_CONNECTEURS.items():
        for m in motif.finditer(code):
            cible = m.group(1) if m.groups() and m.group(1).lower() not in ("odbc", "csv") else ""
            resultats.append((nom, cible))
    return list(dict.fromkeys(resultats))


def extrait_bigquery(code_brut, longueur=2500):
    """Code M à partir du connecteur BigQuery (pour le diagnostic)."""
    code = normaliser(code_brut)
    m = BQ_SOURCE_RE.search(code)
    debut = max(0, m.start() - 200) if m else 0
    return " ".join(code[debut:debut + longueur].split())


def joindre(valeurs):
    """Valeurs uniques non vides, séparées par un saut de ligne."""
    return "\n".join(dict.fromkeys(v for v in valeurs if v))


def lien_console(projet, dataset, table):
    """Lien vers la table dans la console BigQuery ('' si un élément est illisible)."""
    if not (projet and dataset and table):
        return ""
    if any(v.startswith("(paramètre") for v in (projet, dataset, table)):
        return ""
    p, d, t = (quote(v, safe="") for v in (projet, dataset, table))
    return (f"https://console.cloud.google.com/bigquery?project={p}"
            f"&ws=!1m5!1m4!4m3!1s{p}!2s{d}!3s{t}")


# ----------------------------------------------------------------------
# Analyse d'un objet : mode, format, colonnes, mesures, relations
# ----------------------------------------------------------------------
def analyser_mode(code):
    """Retourne le mode de chargement de la table : Import, DirectQuery, Dual, Calculée..."""
    m = PARTITION_RE.search(code)
    if not m:
        return ""
    type_partition = m.group(1).lower()
    bloc = code[m.end():]
    fin_proprietes = SOURCE_RE.search(bloc)
    proprietes = bloc[:fin_proprietes.start()] if fin_proprietes else bloc
    mode = MODE_RE.search(proprietes)
    if mode:
        return MODES.get(mode.group(1).lower(), mode.group(1))
    if type_partition == "calculated":
        return "Calculée"
    if type_partition == "entity":
        return "Direct Lake"
    return "Import"  # Mode par défaut de Power BI quand rien n'est précisé


def decrire_format(fmt):
    """Traduit un format brut (ex. #,0.###\\ "€") en description lisible."""
    fmt = (fmt or "").strip()
    if not fmt:
        return "Non défini"

    nomme = FORMATS_NOMMES.get(fmt.lower())
    if nomme:
        return nomme

    section = fmt.split(";")[0]  # Section des valeurs positives
    symbole = next((s for s in SYMBOLES_MONNAIE if s in section), "")
    # Retire les textes entre guillemets et les caractères échappés (\ , \$ ...)
    nu = re.sub(r'"[^"]*"|\\.', "", section)

    if not re.search(r"[0#]", nu):
        if re.search(r"[ymdhs]", nu, re.IGNORECASE):
            return "Date / heure"
        return "Texte / personnalisé"

    if "%" in nu:
        type_format = "Pourcentage"
    elif symbole:
        type_format = f"Monétaire ({symbole})"
    else:
        type_format = "Nombre"

    details = []
    decimales = re.search(r"\.([0#]+)", nu)
    if decimales:
        fixes = decimales.group(1).count("0")
        maxi = len(decimales.group(1))
        details.append(f"{fixes} décimale(s)" if fixes == maxi
                       else f"jusqu'à {maxi} décimales")
    else:
        details.append("entier")
    if re.search(r"[0#],[0#]", nu):
        details.append("séparateur de milliers")
    if ";" in fmt:
        details.append("format négatif/zéro défini")
    return " · ".join([type_format] + details)


def valeur_propriete(bloc, nom):
    """Valeur d'une propriété TMDL (ex. dataType: string) dans un bloc, sinon ''."""
    m = re.search(r"^[ \t]+" + nom + r":[ \t]*(.+?)[ \t]*$", bloc, re.MULTILINE)
    return m.group(1).strip() if m else ""


def analyser_structure(code):
    """Retourne (colonnes, mesures) d'une table.

    colonnes : (nom, type, type de données, colonne source, masquée)
    mesures  : (nom, formule DAX, format, format lisible, dossier d'affichage)
    """
    colonnes, mesures = [], []
    reperes = list(STRUCT_RE.finditer(code))

    for m in reperes:
        suite = FIN_BLOC_RE.search(code, m.end())
        bloc = code[m.end():suite.start()] if suite else code[m.end():]
        nom = denom(m.group(2))
        reste = (m.group(3) or "")[1:].strip()

        if m.group(1) == "column":
            colonnes.append((
                nom,
                "Calculée" if m.group(3) else "Données",
                valeur_propriete(bloc, "dataType"),
                valeur_propriete(bloc, "sourceColumn"),
                "Oui" if re.search(r"^[ \t]+isHidden\b", bloc, re.MULTILINE) else "Non",
            ))
        else:
            corps = [reste] if reste else []
            for ligne in bloc.split("\n"):
                s = ligne.strip()
                if not s:
                    continue
                if PROP_RE.match(s):
                    break
                corps.append(s)
            dax = "\n".join(l for l in corps if l != "```")[:DAX_MAX]
            format_brut = valeur_propriete(bloc, "formatString").strip('"')
            mesures.append((
                nom, dax,
                format_brut,
                decrire_format(format_brut),
                valeur_propriete(bloc, "displayFolder"),
            ))
    return colonnes, mesures


def scinder_colonne(valeur):
    """'Table'.'Colonne' ou Table.Colonne -> (table, colonne)."""
    m = COLONNE_REL_RE.match(valeur.strip())
    if not m:
        return valeur, ""
    return denom(m.group(1)), denom(m.group(2))


def analyser_relation(code):
    """Retourne (table source, colonne source, table cible, colonne cible,
    cardinalité, sens du filtre, active)."""
    table_de, col_de = scinder_colonne(valeur_propriete(code, "fromColumn"))
    table_vers, col_vers = scinder_colonne(valeur_propriete(code, "toColumn"))

    symbole = {"one": "1", "many": "*"}
    de = valeur_propriete(code, "fromCardinality").lower() or "many"
    vers = valeur_propriete(code, "toCardinality").lower() or "one"
    cardinalite = f"{symbole.get(de, de)}:{symbole.get(vers, vers)}"

    sens = valeur_propriete(code, "crossFilteringBehavior").lower()
    sens = {"bothdirections": "Les deux sens", "automatic": "Automatique"}.get(sens, "Un seul sens")
    active = "Non" if valeur_propriete(code, "isActive").lower() == "false" else "Oui"
    return (table_de, col_de, table_vers, col_vers, cardinalite, sens, active)


# ----------------------------------------------------------------------
# Contrôles qualité
# ----------------------------------------------------------------------
def controles_modele(resultat):
    """Contrôles qui nécessitent une vue d'ensemble du modèle (relations, datasets)."""
    qualite = []

    for table_de, col_de, table_vers, col_vers, cardinalite, sens, active in resultat["relations"]:
        detail = f"{table_de}[{col_de}] → {table_vers}[{col_vers}]"
        if active == "Non":
            qualite.append(("Avertissement", "Relation inactive", table_de, detail))
        if cardinalite == "*:*":
            qualite.append(("Avertissement", "Relation plusieurs-à-plusieurs (*:*)",
                            table_de, detail))
        if sens == "Les deux sens":
            qualite.append(("Info", "Filtre bidirectionnel", table_de, detail))

    # Datasets différents au sein d'un même lab BigQuery : on signale les minoritaires
    # ligne BigQuery : (table, mode, facturation, lab, dataset, table BQ, détection, lien)
    par_lab = {}
    for ligne in resultat["bq"]:
        nom, lab, dataset = ligne[0], ligne[3], ligne[4]
        if lab and dataset:
            par_lab.setdefault(lab, []).append((nom, dataset))
    for lab, items in par_lab.items():
        comptes = Counter(d for _, d in items)
        if len(comptes) < 2:
            continue
        majoritaire = comptes.most_common(1)[0][0]
        for nom, dataset in items:
            if dataset != majoritaire:
                qualite.append((
                    "Avertissement", "Dataset différent de la majorité", nom,
                    f"{lab}.{dataset} (dataset majoritaire : {majoritaire})"))
    return qualite


# ----------------------------------------------------------------------
# Analyse complète d'une archive
# ----------------------------------------------------------------------
def analyser_archive(donnees):
    """Analyse le ZIP (octets) et retourne un dictionnaire de résultats (sans colonne projet)."""
    archive = BytesIO(donnees)

    with zipfile.ZipFile(archive) as zf:
        contenu = zf.namelist()

    resultat = {
        "contenu": contenu,
        "a_modele": any(n.lower().endswith((".tmdl", ".bim")) for n in contenu),
        "nb_objets": 0,
        "nb_params": 0,
        "resume": [], "bq": [], "sp": [], "autres": [], "diag": [],
        "colonnes": [], "mesures": [], "relations": [], "qualite": [],
    }
    if not resultat["a_modele"]:
        return resultat

    objets = list(lire_objets_modele(archive))
    params = lire_parametres(objets)
    resultat["nb_objets"] = len(objets)
    resultat["nb_params"] = len(params)
    qualite = resultat["qualite"]

    vus = set()
    for type_objet, nom, code_brut in objets:
        if type_objet == "relationship":
            resultat["relations"].append(analyser_relation(code_brut))
            continue

        cle = (type_objet, nom)
        if cle in vus or not nom:
            continue
        vus.add(cle)

        # Colonnes et mesures (toutes les tables, avec ou sans source externe)
        mode = ""
        if type_objet == "table":
            mode = analyser_mode(code_brut)
            colonnes, mesures = analyser_structure(code_brut)
            for c in colonnes:
                resultat["colonnes"].append((nom,) + c)
            for me in mesures:
                resultat["mesures"].append((nom,) + me)

            sans_format = [me[0] for me in mesures if not me[2]]
            if sans_format:
                liste = ", ".join(sans_format[:10]) + (" ..." if len(sans_format) > 10 else "")
                qualite.append(("Info", "Mesures sans format", nom,
                                f"{len(sans_format)} mesure(s) : {liste}"))

        code = normaliser(code_brut)
        bq = list(dict.fromkeys(analyser_bigquery(code_brut, params)))
        sp = list(dict.fromkeys(analyser_sharepoint(code, params)))
        autres = analyser_autres(code)

        if not (bq or sp or autres):
            continue  # Table calculée, paramètre, etc. : sans source externe

        types = []
        if bq:
            types.append("BigQuery")
        if sp:
            types.append("SharePoint / Excel")
        if autres:
            types.append(", ".join(sorted({a[0] for a in autres})))

        libelle = "Table" if type_objet == "table" else "Expression"
        resultat["resume"].append((
            nom, libelle, mode, " + ".join(types),
            joindre(b[1] for b in bq),            # Lab BigQuery (projet GCP)
            joindre(b[2] for b in bq),            # Base de données (dataset)
            joindre(b[3] for b in bq),            # Table BigQuery
            joindre(s[3] for s in sp),            # Lien SharePoint
        ))

        for facturation, projet, dataset, table, detection in bq:
            resultat["bq"].append((nom, mode, facturation, projet, dataset, table, detection,
                                   lien_console(projet, dataset, table)))
            if any(v.startswith("(paramètre") for v in (facturation, projet, dataset, table)):
                qualite.append(("Avertissement", "Paramètre non résolu", nom,
                                f"Valeur lue : {projet}.{dataset}.{table}"))
            if not table:
                qualite.append(("Erreur", "Table BigQuery illisible", nom,
                                "Voir l'onglet Diagnostic"))
        if bq and any(not b[3] for b in bq):
            resultat["diag"].append((nom, extrait_bigquery(code_brut)))
        for site, dossier, fichier, lien, feuille in sp:
            resultat["sp"].append((nom, mode, site, dossier, fichier, lien, feuille))
        if sp and URL_SHAREPOINT_EN_DUR_RE.search(code):
            qualite.append(("Info", "Lien SharePoint en dur dans le code M", nom,
                            joindre(s[0] for s in sp)))
        for connecteur, cible in autres:
            resultat["autres"].append((nom, connecteur, cible))

    resultat["relations"] = list(dict.fromkeys(resultat["relations"]))
    qualite.extend(controles_modele(resultat))
    resultat["qualite"] = list(dict.fromkeys(qualite))

    # Tri pour une lecture plus facile
    resultat["resume"].sort(key=lambda r: (r[3], r[0].lower()))
    for cle in ("bq", "sp", "autres", "colonnes", "mesures"):
        resultat[cle].sort(key=lambda r: (r[0].lower(), str(r[1]).lower()))
    resultat["relations"].sort(key=lambda r: (r[0].lower(), r[2].lower()))
    resultat["qualite"].sort(key=lambda r: (ORDRE_GRAVITE.get(r[0], 9), r[1], r[2].lower()))
    return resultat


def nom_unique(nom, deja_pris):
    """Évite deux projets de même nom : rapport, rapport (2), rapport (3)..."""
    candidat, n = nom, 2
    while candidat in deja_pris:
        candidat = f"{nom} ({n})"
        n += 1
    deja_pris.add(candidat)
    return candidat


def consolider(analyses):
    """Fusionne plusieurs analyses en DataFrames, avec une colonne Projet (ZIP) en tête."""
    dfs = {}
    for cle, _, colonnes, _, _ in ONGLETS:
        lignes = [(projet,) + ligne
                  for projet, resultat in analyses
                  for ligne in resultat[cle]]
        dfs[cle] = pd.DataFrame(lignes, columns=colonnes)
    return dfs


# ----------------------------------------------------------------------
# Filtres latéraux
# ----------------------------------------------------------------------
def eclater(cellule, motif):
    """Découpe une cellule multi-valeurs en liste de valeurs non vides."""
    return [v.strip() for v in re.split(motif, str(cellule)) if v.strip()]


def valeurs_possibles(serie, motif):
    """Liste triée des valeurs uniques d'une colonne multi-valeurs."""
    return sorted({v for cellule in serie for v in eclater(cellule, motif)})


def filtrer_colonne(df, colonne, test):
    """Garde les lignes dont la valeur de `colonne` satisfait `test` (gère le DataFrame vide)."""
    if df.empty:
        return df
    return df[df[colonne].apply(test).astype(bool)]


def filtrer_tables(df, colonnes_tables, autorises):
    """Garde les lignes dont au moins une table (avec son projet) est autorisée."""
    if df.empty:
        return df
    masque = df.apply(
        lambda ligne: any((ligne[COL_PROJET], ligne[c]) in autorises for c in colonnes_tables),
        axis=1,
    ).astype(bool)
    return df[masque]


def appliquer_filtres(dfs, projets, types, modes, labs, datasets, recherche):
    """Applique les filtres latéraux à tous les onglets. Retourne un dict de DataFrames."""
    resume = dfs["resume"]
    if projets:
        resume = filtrer_colonne(resume, COL_PROJET, lambda v: v in projets)
    if types:
        resume = filtrer_colonne(resume, COL_SOURCES,
                                 lambda v: any(t in types for t in eclater(v, MOTIF_TYPES)))
    if modes:
        resume = filtrer_colonne(resume, COL_MODE, lambda v: v in modes)
    if labs:
        resume = filtrer_colonne(resume, COL_LAB,
                                 lambda v: any(l in labs for l in eclater(v, MOTIF_LIGNES)))
    if datasets:
        resume = filtrer_colonne(resume, COL_DATASET,
                                 lambda v: any(d in datasets for d in eclater(v, MOTIF_LIGNES)))

    filtre_source_actif = bool(types or modes or labs or datasets)
    autorises = set(zip(resume[COL_PROJET], resume[COL_TABLE_RESUME]))

    resultats = {}
    for cle, df in dfs.items():
        if cle == "resume":
            res = resume
        else:
            res = df
            if projets:
                res = filtrer_colonne(res, COL_PROJET, lambda v: v in projets)
            if filtre_source_actif:
                res = filtrer_tables(res, COLONNES_TABLES[cle], autorises)

        if recherche and not res.empty:
            masque = res.astype(str).apply(
                lambda col: col.str.contains(recherche, case=False, regex=False)
            ).any(axis=1)
            res = res[masque]
        resultats[cle] = res
    return resultats


# ----------------------------------------------------------------------
# Écriture Excel
# ----------------------------------------------------------------------
COULEUR_ENTETE = PatternFill("solid", fgColor="111111")
POLICE_ENTETE = Font(bold=True, color="FFFFFF")
POLICE_LIEN = Font(color="F47721", underline="single")
BORDURE = Border(*(Side(style="thin", color="BFBFBF"),) * 4)


def securiser(valeur):
    """Évite les formules accidentelles (=...) et les caractères interdits dans Excel."""
    if isinstance(valeur, str):
        valeur = CARACTERES_ILLEGAUX_RE.sub("", valeur)[:32000]
        if valeur.startswith("="):
            valeur = " " + valeur
    return valeur


def ecrire_feuille(wb, titre, colonnes, lignes, largeurs, colonnes_liens=()):
    """Écrit une feuille mise en forme. colonnes_liens : indices (0-based) à rendre cliquables."""
    ws = wb.create_sheet(titre)
    ws.append(colonnes)
    for ligne in lignes:
        ws.append([securiser(v) for v in ligne])

    for col in range(1, len(colonnes) + 1):
        cellule = ws.cell(row=1, column=col)
        cellule.fill = COULEUR_ENTETE
        cellule.font = POLICE_ENTETE
        cellule.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        ws.column_dimensions[get_column_letter(col)].width = largeurs[col - 1]

    for row in ws.iter_rows(min_row=2, max_row=ws.max_row, max_col=len(colonnes)):
        for cellule in row:
            cellule.alignment = Alignment(vertical="top", wrap_text=True)
            cellule.border = BORDURE
            valeur = cellule.value
            if (cellule.column - 1) in colonnes_liens and isinstance(valeur, str) \
                    and URL_RE.match(valeur) and "\n" not in valeur and len(valeur) < 2000:
                cellule.hyperlink = valeur.replace(" ", "%20")
                cellule.font = POLICE_LIEN

    ws.row_dimensions[1].height = 30
    ws.freeze_panes = "A2"
    if lignes:
        ws.auto_filter.ref = f"A1:{get_column_letter(len(colonnes))}{ws.max_row}"
    return ws


def construire_xlsx(dfs):
    """Construit le classeur Excel (données filtrées) en mémoire et retourne ses octets."""
    wb = Workbook()
    wb.remove(wb.active)
    for cle, titre, colonnes, largeurs, liens in ONGLETS:
        df = dfs[cle]
        if cle == "diag" and df.empty:
            continue
        ecrire_feuille(wb, titre, colonnes, df.values.tolist(), largeurs, liens)

    tampon = BytesIO()
    wb.save(tampon)
    return tampon.getvalue()


# ----------------------------------------------------------------------
# Interface Streamlit
# ----------------------------------------------------------------------
@st.cache_data(show_spinner=False)
def analyser_en_cache(donnees):
    """Évite de relancer l'analyse à chaque interaction avec l'interface."""
    return analyser_archive(donnees)


def trouver_logo():
    """Retourne le premier chemin de logo existant, sinon None."""
    return next((chemin for chemin in LOGO_EQD_CANDIDATS if chemin.is_file()), None)


def afficher_bandeau():
    """Bandeau EQD avec logo et identité visuelle noir, orange et blanc."""
    logo_html = ""
    chemin_logo = trouver_logo()

    if chemin_logo:
        try:
            logo_base64 = base64.b64encode(chemin_logo.read_bytes()).decode("ascii")
            logo_html = (
                f'<img class="logo-eqd" src="data:image/png;base64,{logo_base64}" '
                'alt="Logo EQD — Expertise et analyse de la Qualité de Donnée">'
            )
        except OSError:
            logo_html = ""

    st.markdown(
        f'<div class="bandeau">{logo_html}'
        '<div class="bandeau-texte">'
        f'<h1>{html.escape(APP_NOM)}</h1>'
        "<p>Inventaire des sources, colonnes, mesures et relations de vos projets "
        "Power BI (PBIP). Lecture seule : rien n'est modifié ni envoyé.</p>"
        "</div></div>",
        unsafe_allow_html=True,
    )


def afficher_accueil():
    """Cartes d'explication affichées avant le téléversement."""
    etapes = [
        ("1 · Déposez", "Un ou plusieurs ZIP de projets PBIP, avec le dossier "
                        "<code>*.SemanticModel</code>."),
        ("2 · Explorez", "Sources BigQuery et SharePoint, mode de chargement, colonnes, "
                         "mesures, relations et contrôles qualité."),
        ("3 · Exportez", "Filtrez à gauche, puis téléchargez un classeur Excel mis en forme."),
    ]
    for colonne, (titre, texte) in zip(st.columns(3), etapes):
        colonne.markdown(f'<div class="carte"><h4>{titre}</h4><p>{texte}</p></div>',
                         unsafe_allow_html=True)
    st.write("")


def afficher_tableau(df, colonnes, colonnes_liens=(), message_vide="Aucune ligne."):
    """Affiche un tableau déjà filtré ; colonnes_liens : indices des colonnes cliquables."""
    if df.empty:
        st.info(message_vide)
        return

    # Pastilles de gravité : affichage uniquement, les données restent inchangées
    affichage = df
    if "Gravité" in df.columns:
        affichage = df.copy()
        affichage["Gravité"] = affichage["Gravité"].map(lambda g: ICONES_GRAVITE.get(g, g))

    config = {colonnes[i]: st.column_config.LinkColumn(colonnes[i]) for i in colonnes_liens}
    hauteur = int(min(620, 36 + 35 * len(affichage)))
    st.dataframe(affichage, use_container_width=True, hide_index=True,
                 column_config=config, height=hauteur)
    st.caption(f"{len(df)} ligne(s)")


def afficher_pastilles_qualite(qualite):
    """Pastilles colorées résumant les contrôles qualité."""
    if qualite.empty:
        st.markdown('<span class="pastille p-ok">✅ Aucune anomalie détectée</span>',
                    unsafe_allow_html=True)
        return
    nb_err = int((qualite["Gravité"] == "Erreur").sum())
    nb_av = int((qualite["Gravité"] == "Avertissement").sum())
    nb_info = int((qualite["Gravité"] == "Info").sum())
    st.markdown(
        f'<span class="pastille p-erreur">🔴 {nb_err} erreur(s)</span>'
        f'<span class="pastille p-avert">🟠 {nb_av} avertissement(s)</span>'
        f'<span class="pastille p-info">🔵 {nb_info} information(s)</span>',
        unsafe_allow_html=True,
    )


def filtre_multiselect(label, options, cle):
    """Multiselect de la barre latérale, sans valeur obsolète si les ZIP changent."""
    st.session_state[cle] = [v for v in st.session_state.get(cle, []) if v in options]
    return st.sidebar.multiselect(label, options, key=cle)


def reinitialiser_filtres():
    """Vide tous les filtres latéraux (appelé par le bouton de réinitialisation)."""
    st.session_state[CLE_RECHERCHE] = ""
    for cle in CLES_MULTI:
        st.session_state[cle] = []


def main():
    chemin_logo = trouver_logo()
    page_icon = str(chemin_logo) if chemin_logo else APP_ICONE
    st.set_page_config(page_title=f"{APP_NOM} · Inventaire Power BI", page_icon=page_icon,
                       layout="wide")
    st.markdown(CSS, unsafe_allow_html=True)
    afficher_bandeau()

    fichiers = st.file_uploader("📂 Fichiers .zip des projets PBIP (un ou plusieurs)",
                                type=["zip"], accept_multiple_files=True)
    if not fichiers:
        afficher_accueil()
        st.stop()

    # Analyse de chaque ZIP : un ZIP invalide est signalé puis ignoré
    analyses, noms_pris = [], set()
    with st.spinner("Analyse des modèles en cours..."):
        for fichier in fichiers:
            donnees = fichier.getvalue()
            ok, message = verifier_zip(donnees)
            if not ok:
                st.error(f"{fichier.name} : {message}")
                continue

            resultat = analyser_en_cache(donnees)
            if not resultat["a_modele"]:
                st.warning(
                    f"{fichier.name} : aucun fichier .tmdl / .bim. Le dossier "
                    "'<Nom>.SemanticModel' est absent. Fichier ignoré."
                )
                with st.expander(f"Contenu de {fichier.name}"):
                    st.write(resultat["contenu"][:100])
                continue

            projet = nom_unique(Path(fichier.name).stem, noms_pris)
            analyses.append((projet, resultat))
            st.caption(f"✔ Analysé : {fichier.name} ({len(donnees):,} octets) → projet « {projet} »")

    if not analyses:
        st.stop()

    dfs = consolider(analyses)

    # ------------------------------------------------------------------
    # Filtres latéraux (vide = pas de filtre)
    # ------------------------------------------------------------------
    st.sidebar.header("🔎 Filtres")
    recherche = st.sidebar.text_input("Recherche texte (tous les onglets)", key=CLE_RECHERCHE)
    projets = filtre_multiselect("Projet (ZIP)", [p for p, _ in analyses], "filtre_projets")
    types = filtre_multiselect("Type de source",
                               valeurs_possibles(dfs["resume"][COL_SOURCES], MOTIF_TYPES),
                               "filtre_types")
    modes = filtre_multiselect("Mode (Import / DirectQuery...)",
                               sorted({m for m in dfs["resume"][COL_MODE] if m}),
                               "filtre_modes")
    labs = filtre_multiselect("Lab BigQuery (projet GCP)",
                              valeurs_possibles(dfs["resume"][COL_LAB], MOTIF_LIGNES),
                              "filtre_labs")
    datasets = filtre_multiselect("Base de données (dataset)",
                                  valeurs_possibles(dfs["resume"][COL_DATASET], MOTIF_LIGNES),
                                  "filtre_datasets")
    st.sidebar.button("↺ Réinitialiser les filtres", on_click=reinitialiser_filtres,
                      use_container_width=True)
    st.sidebar.caption(
        "Les filtres type, mode, lab et dataset retiennent les tables ayant une source "
        "externe correspondante. Les filtres s'appliquent aussi à l'export Excel."
    )

    filtres = appliquer_filtres(dfs, projets, types, modes, labs, datasets, recherche)
    resume = filtres["resume"]

    # ------------------------------------------------------------------
    # Indicateurs
    # ------------------------------------------------------------------
    c1, c2, c3, c4, c5, c6, c7 = st.columns(7)
    c1.metric("Projets", len(analyses))
    c2.metric("Tables avec source", len(resume))
    c3.metric("Lignes BigQuery", len(filtres["bq"]))
    c4.metric("Lignes SharePoint", len(filtres["sp"]))
    c5.metric("Colonnes", len(filtres["colonnes"]))
    c6.metric("Mesures", len(filtres["mesures"]))
    c7.metric("Relations", len(filtres["relations"]))

    nb_import = int((resume[COL_MODE] == "Import").sum()) if not resume.empty else 0
    nb_dq = int((resume[COL_MODE] == "DirectQuery").sum()) if not resume.empty else 0
    st.caption(f"Mode de chargement des tables affichées : {nb_import} Import · "
               f"{nb_dq} DirectQuery · "
               f"{len(resume) - nb_import - nb_dq} autre(s) ou sans mode")

    bq = filtres["bq"]
    non_lisibles = int((bq[COL_TABLE_BQ] == "").sum()) if not bq.empty else 0
    if non_lisibles:
        st.warning(
            f"{non_lisibles} référence(s) BigQuery sans nom de table lisible : "
            "voir l'onglet « Diagnostic »."
        )

    # Synthèse des contrôles qualité
    qualite = filtres["qualite"]
    afficher_pastilles_qualite(qualite)

    # Export Excel (données filtrées)
    st.download_button(
        "⬇️ Télécharger le classeur Excel (données filtrées)",
        data=construire_xlsx(filtres),
        file_name=XLSX_NOM,
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        type="primary",
    )

    # ------------------------------------------------------------------
    # Onglets
    # ------------------------------------------------------------------
    messages_vides = {
        "resume": "Aucune source externe trouvée.",
        "bq": "Aucune source BigQuery trouvée.",
        "sp": "Aucune source SharePoint / Excel trouvée.",
        "autres": "Aucun autre connecteur trouvé.",
        "colonnes": "Aucune colonne trouvée.",
        "mesures": "Aucune mesure trouvée.",
        "relations": "Aucune relation trouvée.",
        "qualite": "Aucune anomalie détectée.",
    }
    # L'onglet Diagnostic n'apparaît que si des tables sont illisibles
    onglets_visibles = [o for o in ONGLETS if o[0] != "diag" or not dfs["diag"].empty]
    onglets = st.tabs([f"{o[1]} ({len(filtres[o[0]])})" for o in onglets_visibles])

    for (cle, titre, colonnes, _, liens), onglet in zip(onglets_visibles, onglets):
        with onglet:
            if cle == "diag":
                st.write("Code M à partir du connecteur BigQuery, pour les tables non lisibles.")
                for _, ligne in filtres["diag"].iterrows():
                    with st.expander(f"{ligne[COL_PROJET]} · {ligne['Table Power BI']}"):
                        st.code(ligne["Code M à partir du connecteur BigQuery"], language="text")
            else:
                afficher_tableau(filtres[cle], colonnes, liens, messages_vides[cle])

    st.caption(
        f"Objets du modèle lus : {sum(r['nb_objets'] for _, r in analyses)} "
        f"(paramètres : {sum(r['nb_params'] for _, r in analyses)})"
    )
    st.markdown(f'<div class="pied">{html.escape(APP_NOM)} · lecture seule · '
                "aucune donnée n'est envoyée hors de cette application</div>",
                unsafe_allow_html=True)


main()
