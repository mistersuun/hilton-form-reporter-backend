# generation.py

import logging
import re
import pathlib
import unicodedata
from datetime import datetime
import pandas as pd
from docx import Document
from docx.oxml.ns import qn
from docx.text.paragraph import Paragraph
from fastapi import HTTPException

logger = logging.getLogger(__name__)

# Symboles pour Oui/Non
CHECKED, UNCHECKED = "☑", "☐"

# Mapping des colonnes Excel vers balises du template
MAP = {
    "Nom du candidat":            "NOM",
    "Date prise de références":   "DATE_PR",
    "Statut":                     "STATUT",
    "Département":                "POSTE",
    "Candidature retenue ou non": "RETENU",
    "Date entrevue personne":     "DATE_ENT_PERS",
    "Candidat rejoint oui/non":   "REJOINT",
    "Date entrevue téléphonique": "DATE_ENT_TEL",
}

# Questions Oui/Non du modèle : texte de la question -> balise de la réponse
QUESTIONS = {"Candidat retenu": "RETENU", "Message laissé": "REJOINT"}

# Balises reconnues dans le modèle Word
PLACEHOLDERS = {"NOM", "DATE_PR", "STATUT", "POSTE", "DATE_ENT_PERS", "DATE_ENT_TEL", "MSG_DATE"}
_PLACEHOLDER = re.compile(r"<<\s*(\w+)\s*>>")

# « Oui » ou « Non », avec la case qui précède s'il y en a déjà une
_WORD = r"(?:[☐☑☒]\s*)?\b(?:Oui|Non)\b"
_CHOICE = re.compile(_WORD, re.I)
# (?=...) : trouve aussi les paires qui se chevauchent, ex. « ou non : Oui / Non »
_PAIR = re.compile(rf"(?=({_WORD}[^\w☐☑☒]*{_WORD}))", re.I)


# --- Modèle Word ---------------------------------------------------------

def _open_template(tpl_fp: pathlib.Path):
    try:
        return Document(tpl_fp)
    except Exception as e:
        logger.warning("Modèle illisible (%s)", type(e).__name__)
        raise HTTPException(
            400, "Le modèle Word est illisible. Ouvrez-le dans Word et enregistrez-le au format .docx.")

def _paragraphs(doc) -> list[Paragraph]:
    """Tous les paragraphes, une seule fois chacun : corps, tableaux, zones de texte, en-têtes, pieds."""
    roots = [doc.element.body]
    for s in doc.sections:
        for part in (s.header, s.footer, s.first_page_header, s.first_page_footer,
                     s.even_page_header, s.even_page_footer):
            if not part.is_linked_to_previous:
                roots.append(part._element)
    return [Paragraph(p, doc) for root in roots for p in root.iter(qn("w:p"))]

def _run_text(p: Paragraph) -> str:
    return "".join(r.text for r in p.runs)

def _splice(p: Paragraph, start: int, end: int, new: str):
    """Remplace un passage sans toucher à la mise en forme ni aux images du reste du paragraphe."""
    pos, first = 0, True
    for r in p.runs:
        text = r.text
        s, e = pos, pos + len(text)
        pos = e
        if e <= start or s >= end:
            continue
        r.text = text[:max(start, s) - s] + (new if first else "") + text[min(end, e) - s:]
        first = False

def fill_placeholders(p: Paragraph, values: dict[str, str]):
    # De droite à gauche : les positions restent valables, et une valeur
    # qui contient elle-même une balise n'est pas remplacée à son tour.
    for m in reversed(list(_PLACEHOLDER.finditer(_run_text(p)))):
        if m.group(1) in values:
            _splice(p, m.start(), m.end(), values[m.group(1)])

def _find_choice(text: str, question: str):
    """Position des mots Oui/Non qui répondent à la question, ou None."""
    start = text.find(question)
    if start < 0:
        return None
    start += len(question)
    # S'arrêter avant la question suivante si elle est sur la même ligne
    end = min([i for q in QUESTIONS if (i := text.find(q, start)) >= 0], default=len(text))
    pairs = [m.span(1) for m in _PAIR.finditer(text, start, end) if m.end(1) <= end]
    # « (oui/non) : ☐ Oui ☐ Non » : préférer les mots qui ont des cases
    pairs = [s for s in pairs if re.search("[☐☑☒]", text[slice(*s)])] or pairs
    # La dernière paire de la ligne, avec la case qui la précède
    return max(pairs, key=lambda s: (s[1], -s[0]), default=None)

def mark_choice(p: Paragraph, question: str, answer: str) -> bool:
    """Coche la réponse. Si elle n'est ni « oui » ni « non », les deux cases restent vides."""
    text = _run_text(p)
    pair = _find_choice(text, question)
    if not pair:
        return False

    def box(m):
        word = re.sub(r"^[☐☑☒]\s*", "", m.group())
        return f"{CHECKED if word.lower() == answer else UNCHECKED} {word}"

    _splice(p, *pair, _CHOICE.sub(box, text[slice(*pair)]))
    return True

def check_template(tpl_fp: pathlib.Path) -> list[str]:
    """Signale ce que l'application ne pourra pas remplir dans le modèle."""
    paragraphs = _paragraphs(_open_template(tpl_fp))
    texts = [_run_text(p) for p in paragraphs]
    fillable = {n for t in texts for n in _PLACEHOLDER.findall(t)}
    # Texte complet, y compris les liens et contrôles que l'application ne modifie pas
    present = {n for p in paragraphs
               for n in _PLACEHOLDER.findall("".join(t.text or "" for t in p._p.iter(qn("w:t"))))}

    warnings = [f"La balise <<{n}>> n'est pas reconnue et restera telle quelle."
                for n in sorted((fillable | present) - PLACEHOLDERS)]
    warnings += [f"La balise <<{n}>> est dans un lien ou un champ et ne sera pas remplie."
                 for n in sorted((present - fillable) & PLACEHOLDERS)]
    if "NOM" not in fillable | present:
        warnings.append("La balise <<NOM>> est absente : le nom n'apparaîtra pas dans le formulaire.")
    warnings += [f"Aucune case Oui/Non trouvée après « {q} » : la réponse ne sera pas cochée."
                 for q in QUESTIONS if not any(_find_choice(t, q) for t in texts)]
    return warnings


# --- Liste Excel ---------------------------------------------------------

def _norm_header(header) -> str:
    """Ignore la casse et les espaces superflus dans un en-tête."""
    text = unicodedata.normalize("NFC", str(header))
    return re.sub(r"\s+", " ", text).strip().casefold()

def _canonical_columns(df: pd.DataFrame) -> pd.DataFrame:
    """Ramène les en-têtes aux noms de MAP ; refuse colonnes manquantes ou en double."""
    expected = {_norm_header(col): col for col in MAP}
    df.columns = [expected.get(_norm_header(c), c) for c in df.columns]

    found = list(df.columns)
    missing = [col for col in MAP if col not in found]
    if missing:
        raise HTTPException(
            400, "Colonnes manquantes à la ligne 2 du fichier Excel : " + ", ".join(missing) + ".")
    doubled = [col for col in MAP if found.count(col) > 1]
    if doubled:
        raise HTTPException(
            400, "Colonnes en double à la ligne 2 du fichier Excel : " + ", ".join(doubled) + ".")
    return df

def _safe_name(nom: str) -> str:
    """Transforme un nom en morceau de nom de fichier valide sous Windows, Mac et Linux."""
    text = unicodedata.normalize("NFC", nom).replace(" ", "_")
    text = re.sub(r'[<>:"/\\|?*\s\x00-\x1f]', "-", text)
    # Limite en octets : un nom de fichier ne peut pas dépasser 255 octets
    return text.encode("utf-8")[:150].decode("utf-8", "ignore")

def _unique_name(nom: str, stamp: str, used: set[str]) -> str:
    base = _safe_name(nom)
    name, n = f"Form_{base}_{stamp}.docx", 1
    # casefold : Windows et Mac confondent majuscules et minuscules
    while name.casefold() in used:
        n += 1
        name = f"Form_{base}_{n}_{stamp}.docx"
    used.add(name.casefold())
    return name

def parse_answer(value: str) -> str:
    """« oui », « non », « vide » ou « inconnu ». On ne devine jamais."""
    if not value:
        return "vide"
    m = re.match(r"(oui|non)\b", value, re.I)
    return m.group(1).lower() if m else "inconnu"

def _warnings(c: dict) -> list[str]:
    out = []
    for key, label in (("RETENU", "Candidature retenue"), ("REJOINT", "Candidat rejoint")):
        value, answer = c["valeurs"][key], c["reponses"][key]
        if answer == "vide":
            out.append(f"{label} : pas de réponse, les cases resteront vides.")
        elif answer == "inconnu":
            out.append(f"{label} : « {value} » n'est ni Oui ni Non, les cases resteront vides.")
        elif value.lower() != answer:
            out.append(f"{label} : « {value} » sera noté {answer.capitalize()} seulement.")
    if c["reponses"]["REJOINT"] == "oui" and not c["valeurs"]["DATE_ENT_TEL"]:
        out.append("Candidat rejoint, mais la date d'entrevue téléphonique manque.")
    empty = [col for col, key in MAP.items() if key in ("STATUT", "POSTE") and not c["valeurs"][key]]
    if empty:
        out.append("Vide : " + ", ".join(empty) + ".")
    return out

def load_candidates(excel_fp: pathlib.Path) -> list[dict]:
    """Lit la liste Excel. Chaque candidat garde son numéro de ligne Excel."""
    # On saute la première ligne vide pour lire les vrais en-têtes à la ligne 2.
    # Seule l'erreur Excel #N/A compte comme vide : "NA" ou "None" peut être un vrai nom.
    try:
        df = pd.read_excel(excel_fp, header=1, dtype=str, keep_default_na=False, na_values=["#N/A"])
    except Exception as e:
        logger.warning("Fichier Excel illisible (%s)", type(e).__name__)
        raise HTTPException(
            400, "Le fichier Excel est illisible ou vide. Vérifiez que les en-têtes sont à la ligne 2, "
                 "puis enregistrez-le au format .xlsx.")
    df = _canonical_columns(df).fillna("").astype(str)

    candidates = []
    # Les données commencent à la ligne 3 du fichier Excel
    for line, (_, row) in enumerate(df.iterrows(), start=3):
        values = {}
        for col, key in MAP.items():
            v = re.sub(r"\s+00:00:00$", "", row[col].strip())
            values[key] = "" if v.lower() == "nan" else v
        values["NOM"] = row["Nom du candidat"].strip()
        if not values["NOM"]:
            continue
        c = {
            "ligne": line,
            "valeurs": values,
            "reponses": {k: parse_answer(values[k]) for k in ("RETENU", "REJOINT")},
        }
        c["avertissements"] = _warnings(c)
        candidates.append(c)

    if not candidates:
        raise HTTPException(400, "Aucun candidat trouvé dans le fichier Excel (à partir de la ligne 3).")

    lines_by_name: dict[str, list[int]] = {}
    for c in candidates:
        lines_by_name.setdefault(c["valeurs"]["NOM"].casefold(), []).append(c["ligne"])
    for c in candidates:
        others = [str(n) for n in lines_by_name[c["valeurs"]["NOM"].casefold()] if n != c["ligne"]]
        if others:
            c["avertissements"].append("Même nom à la ligne " + ", ".join(others) + ".")
    return candidates


# --- Formulaires ---------------------------------------------------------

def _build_form(tpl_fp: pathlib.Path, c: dict):
    values = {k: v or "N/A" for k, v in c["valeurs"].items()}
    values["MSG_DATE"] = values["DATE_ENT_TEL"] if c["reponses"]["REJOINT"] == "oui" else ""
    doc = Document(tpl_fp)
    for p in _paragraphs(doc):
        # Cocher avant de remplir : un nom ne doit pas être pris pour une réponse
        for question, key in QUESTIONS.items():
            mark_choice(p, question, c["reponses"][key])
        fill_placeholders(p, {k: values[k] for k in PLACEHOLDERS})
    return doc

def run_reporter(excel_fp: pathlib.Path, tpl_fp: pathlib.Path, out_dir: pathlib.Path,
                 lines: set[int] | None = None) -> list[str]:
    """Crée un formulaire par candidat, ou seulement pour les lignes Excel demandées.
    Renvoie les erreurs, une par ligne en échec."""
    candidates = load_candidates(excel_fp)
    if lines is not None:
        candidates = [c for c in candidates if c["ligne"] in lines]
        if len(candidates) != len(lines):
            raise HTTPException(400, "La sélection ne correspond plus au fichier Excel. Choisissez-le de nouveau.")
        if not candidates:
            raise HTTPException(400, "Aucun candidat sélectionné.")

    _open_template(tpl_fp)  # un modèle illisible est une erreur globale, pas une erreur par ligne

    stamp = datetime.now().strftime("%Y%m%d")
    out_dir.mkdir(exist_ok=True)
    used: set[str] = set()
    errors: list[str] = []
    for c in candidates:
        nom = c["valeurs"]["NOM"]
        try:
            _build_form(tpl_fp, c).save(out_dir / _unique_name(nom, stamp, used))
        except Exception as e:
            # Pas de donnée personnelle dans les journaux
            logger.error("Ligne %d : échec (%s)", c["ligne"], type(e).__name__)
            errors.append(f"Ligne {c['ligne']} ({nom}) : le formulaire n'a pas pu être créé.")

    if len(errors) == len(candidates):
        raise HTTPException(400, "Aucun formulaire créé. " + " ".join(errors))
    return errors
