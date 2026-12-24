# tests/test_generate.py
# Données inventées uniquement.

import io
import pathlib
import sys
import zipfile

import openpyxl
import pytest
from docx import Document
from fastapi.testclient import TestClient

sys.path.insert(0, str(pathlib.Path(__file__).resolve().parents[1]))
import main  # noqa: E402

HEADERS = [
    "Nom du candidat", "Date prise de références", "Statut", "Département",
    "Candidature retenue ou non", "Date entrevue personne",
    "Candidat rejoint oui/non", "Date entrevue téléphonique",
]
client = TestClient(main.app, raise_server_exceptions=False)


def row(name, statut="Actif"):
    return [name, "2025-01-02", statut, "Cuisine", "Oui", "2025-01-03", "Oui", "2025-01-04"]


def excel(rows, headers=HEADERS):
    wb = openpyxl.Workbook()
    ws = wb.active
    for r, values in enumerate([headers, *rows], start=2):  # ligne 1 vide
        for c, value in enumerate(values, start=1):
            ws.cell(r, c, value)
    buf = io.BytesIO()
    wb.save(buf)
    return buf.getvalue()


def template():
    doc = Document()
    doc.add_paragraph("<<NOM>> | <<STATUT>> | <<POSTE>>")
    buf = io.BytesIO()
    doc.save(buf)
    return buf.getvalue()


def post(rows, headers=HEADERS, excel_name="a.xlsx", template_name="t.docx"):
    return client.post("/generate", files={
        "excel": (excel_name, excel(rows, headers)),
        "template": (template_name, template()),
    })


def forms(resp):
    """{nom de fichier: texte du premier paragraphe} pour chaque formulaire."""
    assert resp.status_code == 200, resp.text
    z = zipfile.ZipFile(io.BytesIO(resp.content))
    return {n: Document(io.BytesIO(z.read(n))).paragraphs[0].text
            for n in z.namelist() if n.endswith(".docx")}


# --- SCRUM-8 : un formulaire par candidat ---

def test_normal_run():
    out = forms(post([row("Zoé Martel"), row("Luc Roy")]))
    assert sorted(out.values()) == ["Luc Roy | Actif | Cuisine", "Zoé Martel | Actif | Cuisine"]
    assert any(n.startswith("Form_Zoé_Martel_2") for n in out)


def test_same_names_all_kept():
    # "A B_2" vise la collision avec le suffixe ; "a b" la casse sous Windows
    rows = [row("A B", "un"), row("A B", "deux"), row("A B_2", "trois"), row("a b", "quatre")]
    out = forms(post(rows))
    assert sorted(t.split(" | ")[1] for t in out.values()) == ["deux", "quatre", "trois", "un"]
    assert len({n.casefold() for n in out}) == 4


@pytest.mark.parametrize("name", [
    "Marie/Jean", "..\\..\\x", "../../evil", "/etc/x", 'a:b*c?"<d>|', "é" * 200, "😀" * 100,
    "x" * 400, "NA", "None", "...", "O'Neil-Côté",
])
def test_difficult_names(name):
    resp = post([row(name), row("Luc Roy")])
    out = forms(resp)
    assert f"{name} | Actif | Cuisine" in out.values()
    assert len(out) == 2
    for n in out:
        assert len(n.encode()) <= 255 and not set(n) & set('/\\:*?"<>|')


def test_bad_row_does_not_stop_the_others(monkeypatch):
    import generation
    real = generation.fill_placeholders

    def fails_for_bad(p, values):
        if values["NOM"] == "Bad Row":
            raise ValueError("secret detail")
        real(p, values)

    monkeypatch.setattr(generation, "fill_placeholders", fails_for_bad)
    resp = post([row("Luc Roy"), [None] * 8, row("Bad Row")])
    assert list(forms(resp).values()) == ["Luc Roy | Actif | Cuisine"]
    assert resp.headers["x-forms-failed"] == "1"
    report = zipfile.ZipFile(io.BytesIO(resp.content)).read("ERREURS.txt").decode("utf-8-sig")
    assert "Ligne 5" in report and "Bad Row" in report and "secret" not in report

    resp = post([row("Bad Row")])
    assert resp.status_code == 400 and "Ligne 3" in resp.json()["detail"]


def test_no_error_report_when_all_is_well():
    resp = post([row("Luc Roy")])
    assert resp.headers["x-forms-failed"] == "0"
    assert "ERREURS.txt" not in zipfile.ZipFile(io.BytesIO(resp.content)).namelist()


# --- SCRUM-10 : colonnes et liste vide ---

def test_headers_ignore_case_and_spaces():
    messy = [f"  {h.upper().replace(' ', '  ')} " for h in HEADERS]
    assert list(forms(post([row("Luc Roy")], messy)).values()) == ["Luc Roy | Actif | Cuisine"]


def test_missing_columns_are_all_named():
    headers = [{"Statut": "État", "Département": "Service"}.get(h, h) for h in HEADERS]
    resp = post([row("Luc Roy")], headers)
    assert resp.status_code == 400
    assert "Statut" in resp.json()["detail"] and "Département" in resp.json()["detail"]
    assert "Nom du candidat" not in resp.json()["detail"]


def test_duplicate_column_is_refused():
    resp = post([row("Luc Roy") + ["Inactif"]], HEADERS + ["statut "])
    assert resp.status_code == 400 and "Statut" in resp.json()["detail"]


@pytest.mark.parametrize("rows", [[], [row(None)], [row("   ")]])
def test_empty_list_is_refused(rows):
    resp = post(rows)
    assert resp.status_code == 400 and "Aucun candidat" in resp.json()["detail"]


def test_excel_na_error_is_still_blank():
    out = forms(post([row("#N/A"), row("Luc Roy", "#N/A")]))
    assert list(out.values()) == ["Luc Roy | N/A | Cuisine"]


def test_xls_is_refused_clearly():
    resp = post([row("Luc Roy")], excel_name="a.xls")
    assert resp.status_code == 400 and ".xlsx" in resp.json()["detail"]


# --- SCRUM-11 : rien n'est écrit hors du dossier temporaire ---

@pytest.mark.parametrize("absolute", [True, False])
def test_upload_names_cannot_escape(tmp_path, monkeypatch, absolute):
    work = tmp_path / "work"
    work.mkdir()
    monkeypatch.setattr("tempfile.tempdir", str(work))
    prefix = f"{tmp_path}/" if absolute else "../../"
    victim = tmp_path / "t.docx"
    victim.write_bytes(b"original")
    resp = post([row("Luc Roy")], excel_name=prefix + "a.xlsx", template_name=prefix + "t.docx")
    assert len(forms(resp)) == 1
    assert victim.read_bytes() == b"original"
    assert sorted(p.name for p in tmp_path.iterdir()) == ["t.docx", "work"]
    assert list(work.iterdir()) == []


@pytest.mark.parametrize("name", ["output/x.docx", "nodir/x.docx", "x" * 300 + ".docx"])
def test_odd_upload_names_work(name):
    assert len(forms(post([row("Luc Roy")], template_name=name))) == 1
