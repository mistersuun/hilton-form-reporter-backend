# main.py

import io
import logging
import os
import pathlib
from contextlib import contextmanager
from tempfile import TemporaryDirectory
from urllib.parse import quote
from zipfile import ZipFile

from fastapi import FastAPI, File, Form, HTTPException, Response, UploadFile
from fastapi.middleware.cors import CORSMiddleware

from generation import check_template, load_candidates, run_reporter

logger = logging.getLogger(__name__)

MAX_UPLOAD = 10 * 1024 * 1024  # 10 Mo par fichier
DOCX_TYPE = "application/vnd.openxmlformats-officedocument.wordprocessingml.document"

app = FastAPI(title="Form-Reporter API")

# --- CORS pour autoriser ton front Netlify ---
# EXTRA_ORIGINS (séparées par des virgules) sert au développement local
extra_origins = [o.strip() for o in os.getenv("EXTRA_ORIGINS", "").split(",") if o.strip()]
app.add_middleware(
    CORSMiddleware,
    allow_origins=["https://silly-chaja-152562.netlify.app", *extra_origins],
    allow_credentials=True,
    allow_methods=["*"],
    allow_headers=["*"],
    expose_headers=["X-Forms-Failed", "Content-Disposition"],
)
# ----------------------------------------------


def _save(upload: UploadFile, dest: pathlib.Path, extension: str, error: str) -> pathlib.Path:
    """Enregistre sous un nom fixe : ne jamais utiliser le nom envoyé par le client comme chemin."""
    if not upload.filename.lower().endswith(extension):
        raise HTTPException(400, error)
    data = upload.file.read(MAX_UPLOAD + 1)
    if len(data) > MAX_UPLOAD:
        raise HTTPException(413, "Fichier trop volumineux : 10 Mo maximum.")
    dest.write_bytes(data)
    return dest


def _save_excel(upload: UploadFile, tmpdir: pathlib.Path) -> pathlib.Path:
    return _save(upload, tmpdir / "input.xlsx", ".xlsx",
                 "Format Excel invalide : enregistrez le fichier au format .xlsx")


def _save_template(upload: UploadFile, tmpdir: pathlib.Path) -> pathlib.Path:
    return _save(upload, tmpdir / "template.docx", ".docx",
                 "Format Word invalide : enregistrez le modèle au format .docx")


@contextmanager
def _workspace():
    """Dossier temporaire ; une panne imprévue devient un message clair, sans détail interne."""
    try:
        with TemporaryDirectory() as tmp:
            yield pathlib.Path(tmp)
    except HTTPException:
        raise
    except Exception as e:
        logger.error("Erreur interne (%s)", type(e).__name__)
        raise HTTPException(500, "Une erreur interne est survenue. Réessayez dans un instant.")


def _parse_rows(rows: str | None) -> set[int] | None:
    if rows is None:
        return None
    try:
        return {int(r) for r in rows.split(",") if r.strip()}
    except ValueError:
        raise HTTPException(400, "Sélection de candidats invalide.")


@app.get("/health")
def health():
    # Appelé à l'ouverture de la page pour réveiller le serveur
    return {"ok": True}


# « def » et non « async def » : FastAPI l'exécute hors de la boucle principale,
# donc un gros lot ne bloque pas les autres utilisateurs.
@app.post("/preview")
def preview(excel: UploadFile = File(...), template: UploadFile | None = File(None)):
    """Liste les candidats et les points à vérifier, sans créer de formulaire."""
    with _workspace() as tmpdir:
        return {
            "candidats": load_candidates(_save_excel(excel, tmpdir)),
            "modele": check_template(_save_template(template, tmpdir)) if template else [],
        }


@app.post("/generate")
def generate(
    excel: UploadFile = File(...),
    template: UploadFile = File(...),
    rows: str | None = Form(None),    # lignes Excel à traiter, ex. "3,5,8" ; vide ou absent : toutes
    as_docx: bool = Form(False),      # renvoie le .docx seul si un seul formulaire est créé
):
    with _workspace() as tmpdir:
        out_dir = tmpdir / "output"
        errors = run_reporter(
            _save_excel(excel, tmpdir), _save_template(template, tmpdir), out_dir, _parse_rows(rows))
        files = sorted(out_dir.glob("*.docx"))

        if as_docx and len(files) == 1 and not errors:
            return Response(files[0].read_bytes(), media_type=DOCX_TYPE, headers={
                "Content-Disposition": f"attachment; filename*=UTF-8''{quote(files[0].name)}",
                "X-Forms-Failed": "0",
            })

        # Création du ZIP en mémoire
        buf = io.BytesIO()
        with ZipFile(buf, "w") as zipf:
            for file in files:
                zipf.write(file, file.name)
            if errors:
                # utf-8-sig : le Bloc-notes et Word affichent bien les accents
                zipf.writestr("ERREURS.txt", "\r\n".join(errors).encode("utf-8-sig"))

        return Response(buf.getvalue(), media_type="application/zip", headers={
            "Content-Disposition": "attachment; filename=reports.zip",
            "X-Forms-Failed": str(len(errors)),
        })
