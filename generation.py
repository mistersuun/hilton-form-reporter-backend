# generation.py

import logging
import re
import pathlib
import unicodedata
from datetime import datetime
import pandas as pd
from docx import Document
from docx.table import _Cell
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

def _iter_paragraphs_and_cells(doc: Document):
    for p in doc.paragraphs:
        yield p
    for tbl in doc.tables:
        for row in tbl.rows:
            for cell in row.cells:
                yield cell
                for p in cell.paragraphs:
                    yield p

def _rewrite_runs(obj: Paragraph | _Cell, new_text: str):
    if isinstance(obj, _Cell):
        for p in obj.paragraphs:
            _rewrite_runs(p, new_text)
        return
    for r in obj.runs:
        r.text = ""
    if obj.runs:
        obj.runs[0].text = new_text
    else:
        obj.add_run(new_text)

def replace_text(obj: Paragraph | _Cell, old: str, new: str):
    if isinstance(obj, _Cell):
        for p in obj.paragraphs:
            replace_text(p, old, new)
        return
    if old in obj.text:
        _rewrite_runs(obj, obj.text.replace(old, new))

def mark_choice(obj: Paragraph | _Cell, keyword: str, yes_selected: bool):
    if isinstance(obj, _Cell):
        for p in obj.paragraphs:
            if mark_choice(p, keyword, yes_selected):
                return True
        return False
    if keyword not in obj.text:
        return False
    def repl(m):
        word = m.group(0)
        if word.lower().startswith("oui"):
            return f"{CHECKED} Oui" if yes_selected else f"{UNCHECKED} Oui"
        else:
            return f"{UNCHECKED} Non" if yes_selected else f"{CHECKED} Non"
    new = re.sub(r"\b(Oui|Non)\b", repl, obj.text, count=2, flags=re.I)
    _rewrite_runs(obj, new)
    return True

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

def run_reporter(excel_fp: pathlib.Path, tpl_fp: pathlib.Path, out_dir: pathlib.Path) -> list[str]:
    """Crée un formulaire par candidat. Renvoie les erreurs, une par ligne en échec."""
    # On saute la première ligne vide pour lire les vrais en-têtes à la ligne 2.
    # Seule l'erreur Excel #N/A compte comme vide : "NA" ou "None" peut être un vrai nom.
    df = pd.read_excel(excel_fp, header=1, dtype=str, keep_default_na=False, na_values=["#N/A"])
    df = _canonical_columns(df).fillna("").astype(str)

    Document(tpl_fp)  # un modèle illisible est une erreur globale, pas une erreur par ligne

    stamp = datetime.now().strftime("%Y%m%d")
    out_dir.mkdir(exist_ok=True)
    used: set[str] = set()
    errors: list[str] = []

    # Les données commencent à la ligne 3 du fichier Excel
    for line, (_, row) in enumerate(df.iterrows(), start=3):
        nom = row["Nom du candidat"].strip()
        if not nom:
            continue

        try:
            vals = {}
            for col, key in MAP.items():
                raw = row.get(col, "")
                v = raw.strip()
                v = re.sub(r"\s+00:00:00$", "", v)
                vals[key] = v if v and v.lower() != "nan" else "N/A"

            retenu = vals["RETENU"].lower().startswith("oui")
            rejoint = vals["REJOINT"].lower().startswith("oui")

            doc = Document(tpl_fp)
            for obj in _iter_paragraphs_and_cells(doc):
                replace_text(obj, "<<NOM>>", nom)
                replace_text(obj, "<<DATE_PR>>", vals["DATE_PR"])
                replace_text(obj, "<<STATUT>>", vals["STATUT"])
                replace_text(obj, "<<POSTE>>", vals["POSTE"])
                replace_text(obj, "<<DATE_ENT_PERS>>", vals["DATE_ENT_PERS"])
                replace_text(obj, "<<DATE_ENT_TEL>>", vals["DATE_ENT_TEL"])
                msg = vals["DATE_ENT_TEL"] if rejoint else ""
                replace_text(obj, "<<MSG_DATE>>", msg)
                mark_choice(obj, "Candidat retenu", retenu)
                mark_choice(obj, "Message laissé", rejoint)

            doc.save(out_dir / _unique_name(nom, stamp, used))
        except Exception as e:
            # Pas de donnée personnelle dans les journaux
            logger.error("Ligne %d : échec (%s)", line, type(e).__name__)
            errors.append(f"Ligne {line} ({nom}) : le formulaire n'a pas pu être créé.")

    if not used and not errors:
        raise HTTPException(400, "Aucun candidat trouvé dans le fichier Excel (à partir de la ligne 3).")
    if not any(out_dir.glob("*.docx")):
        raise HTTPException(400, "Aucun formulaire créé. " + " ".join(errors))
    return errors
