# main.py

from fastapi import FastAPI, File, UploadFile, HTTPException
from fastapi.middleware.cors import CORSMiddleware
from fastapi.responses import StreamingResponse
from tempfile import TemporaryDirectory
from zipfile import ZipFile
import io
import pathlib

from generation import run_reporter

app = FastAPI(title="Form-Reporter API")

# --- CORS pour autoriser ton front Netlify ---
app.add_middleware(
    CORSMiddleware,
    allow_origins=["https://silly-chaja-152562.netlify.app"],
    allow_credentials=True,
    allow_methods=["*"],
    allow_headers=["*"],
    expose_headers=["X-Forms-Failed"],
)
# ----------------------------------------------

@app.post("/generate")
async def generate(
    excel: UploadFile = File(...),
    template: UploadFile = File(...)
):
    # Vérification des extensions
    if not excel.filename.lower().endswith(".xlsx"):
        raise HTTPException(400, "Format Excel invalide : enregistrez le fichier au format .xlsx")
    if not template.filename.lower().endswith(".docx"):
        raise HTTPException(400, "Format Word invalide")

    with TemporaryDirectory() as tmp:
        tmpdir = pathlib.Path(tmp)
        # Noms fixes : ne jamais utiliser le nom envoyé par le client comme chemin
        excel_fp = tmpdir / "input.xlsx"
        tpl_fp   = tmpdir / "template.docx"

        # Sauvegarde les uploads
        with open(excel_fp, "wb") as f:
            f.write(await excel.read())
        with open(tpl_fp, "wb") as f:
            f.write(await template.read())

        out_dir = tmpdir / "output"
        try:
            errors = run_reporter(excel_fp, tpl_fp, out_dir)
        except HTTPException:
            # Remonte les 400 personnalisés
            raise
        except Exception as e:
            # Autres erreurs en 400
            raise HTTPException(400, f"Erreur lors du traitement : {e}")

        # Création du ZIP en mémoire
        buf = io.BytesIO()
        with ZipFile(buf, "w") as zipf:
            for file in out_dir.glob("*.docx"):
                zipf.write(file, file.name)
            if errors:
                # utf-8-sig : le Bloc-notes et Word affichent bien les accents
                zipf.writestr("ERREURS.txt", "\r\n".join(errors).encode("utf-8-sig"))
        buf.seek(0)

        return StreamingResponse(
            buf,
            media_type="application/zip",
            headers={
                "Content-Disposition": "attachment; filename=reports.zip",
                "X-Forms-Failed": str(len(errors)),
            }
        )
