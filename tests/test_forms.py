# tests/test_forms.py : cases Oui/Non, mise en forme, aperçu et sélection. Données inventées.

import base64
import io
import zipfile

import pytest
from docx import Document
from test_generate import HEADERS, client, excel, forms, post, row

PNG = base64.b64decode(
    "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNk+M9QDwADhgGAWjR9awAAAABJRU5ErkJggg==")
BOXES = "Candidat retenu ☐ Oui ☐ Non"


def person(retenu="Oui", rejoint="Oui", name="Luc Roy", tel="2025-01-04"):
    return [name, "2025-01-02", "Actif", "Cuisine", retenu, "2025-01-03", rejoint, tel]


def to_bytes(doc):
    buf = io.BytesIO()
    doc.save(buf)
    return buf.getvalue()


def make(build, candidate=None):
    """Génère un formulaire à partir du modèle construit par build(doc)."""
    tpl = Document()
    build(tpl)
    resp = client.post("/generate", data={"as_docx": "true"}, files={
        "excel": ("a.xlsx", excel([candidate or person()])), "template": ("t.docx", to_bytes(tpl))})
    assert resp.status_code == 200, resp.text
    return Document(io.BytesIO(resp.content))


# --- SCRUM-7 : on ne devine jamais une réponse ---

@pytest.mark.parametrize("value,expected", [
    ("Oui", "☑ Oui ☐ Non"), (" OUI ", "☑ Oui ☐ Non"), ("Non", "☐ Oui ☑ Non"),
    (None, "☐ Oui ☐ Non"), ("En attente", "☐ Oui ☐ Non"), ("O", "☐ Oui ☐ Non"), ("Nonante", "☐ Oui ☐ Non"),
])
def test_answers(value, expected):
    doc = make(lambda d: d.add_paragraph(BOXES), person(retenu=value))
    assert doc.paragraphs[0].text == "Candidat retenu " + expected


# --- SCRUM-9 : une seule case par choix ---

@pytest.mark.parametrize("line,expected", [
    ("Candidat retenu Oui Non", "Candidat retenu ☑ Oui ☐ Non"),
    ("Candidat retenu : ☐ Oui   ☒ Non", "Candidat retenu : ☑ Oui   ☐ Non"),
    ("Candidat retenu ou non : Oui / Non", "Candidat retenu ou non : ☑ Oui / ☐ Non"),
    ("Candidat retenu (oui/non) : ☐ Oui ☐ Non", "Candidat retenu (oui/non) : ☑ Oui ☐ Non"),
    ("Candidat retenu ☐ Non ☐ Oui", "Candidat retenu ☐ Non ☑ Oui"),
    ("Candidat retenu ☐ Oui ☐ Non Message laissé ☐ Oui ☐ Non",
     "Candidat retenu ☑ Oui ☐ Non Message laissé ☐ Oui ☑ Non"),
])
def test_boxes(line, expected):
    assert make(lambda d: d.add_paragraph(line), person(rejoint="Non")).paragraphs[0].text == expected


def test_boxes_in_merged_and_nested_cells():
    def build(d):
        t = d.add_table(2, 2)
        t.cell(0, 0).merge(t.cell(0, 1)).text = BOXES
        t.cell(1, 0).add_table(1, 1).cell(0, 0).text = BOXES
    t = make(build).tables[0]
    assert t.cell(0, 0).text == t.cell(1, 0).tables[0].cell(0, 0).text == "Candidat retenu ☑ Oui ☐ Non"


# --- SCRUM-16 : mise en forme ---

def test_formatting_image_and_header_are_kept():
    def build(d):
        p = d.add_paragraph()
        p.add_run("Nom : ").bold = True
        p.add_run("<<N")          # Word coupe souvent une balise en morceaux
        p.add_run("OM>>").italic = True
        p.add_run().add_picture(io.BytesIO(PNG))
        d.sections[0].header.paragraphs[0].text = "Dossier <<NOM>>"
    doc = make(build)
    p = doc.paragraphs[0]
    assert p.text == "Nom : Luc Roy"
    assert p.runs[0].bold and not p.runs[1].bold
    assert len(doc.inline_shapes) == 1
    assert doc.sections[0].header.paragraphs[0].text == "Dossier Luc Roy"


def test_values_are_never_reinterpreted():
    doc = make(lambda d: d.add_paragraph("<<NOM>> Candidat retenu ☐ Oui ☐ Non"),
               person(name="Candidat retenu Oui Non <<STATUT>>", retenu="Non"))
    assert doc.paragraphs[0].text == "Candidat retenu Oui Non <<STATUT>> Candidat retenu ☐ Oui ☑ Non"


# --- Aperçu ---

def preview(rows, tpl=None, headers=HEADERS):
    files = {"excel": ("a.xlsx", excel(rows, headers))}
    if tpl:
        files["template"] = ("t.docx", to_bytes(tpl))
    return client.post("/preview", files=files)


def test_preview_lists_candidates_and_warnings():
    data = preview([person(), [None] * 8, person(None, "x", "Ana"), person("Oui sous réserve", tel=None)]).json()
    a, b, c = data["candidats"]
    assert (a["ligne"], b["ligne"], c["ligne"]) == (3, 5, 6)
    assert b["reponses"] == {"RETENU": "vide", "REJOINT": "inconnu"} and len(b["avertissements"]) == 2
    assert a["avertissements"] == ["Même nom à la ligne 6."]
    text = " ".join(c["avertissements"])
    assert "sous réserve" in text and "téléphonique manque" in text and "ligne 3" in text
    assert a["valeurs"]["DATE_PR"] == "2025-01-02"


def test_preview_checks_the_template():
    good = Document()
    good.add_paragraph("<<NOM>>")
    good.add_paragraph(BOXES)
    good.add_paragraph("Message laissé ☐ Oui ☐ Non")
    assert preview([person()], good).json()["modele"] == []
    bad = Document()
    bad.add_paragraph("<<SALAIRE>>")
    warnings = " ".join(preview([person()], bad).json()["modele"])
    for expected in ("SALAIRE", "<<NOM>>", "Candidat retenu", "Message laissé"):
        assert expected in warnings


def test_preview_reports_errors():
    assert "Colonnes manquantes" in preview([person()], headers=["Nom du candidat"] + ["z"] * 7).json()["detail"]


# --- Sélection ---

def generate(people, **data):
    tpl = Document()
    tpl.add_paragraph("<<NOM>>")
    return client.post("/generate", data=data, files={
        "excel": ("a.xlsx", excel(people)), "template": ("t.docx", to_bytes(tpl))})


def test_only_selected_rows():
    people = [person(name=n) for n in ("Un", "Deux", "Trois")]
    assert sorted(forms(generate(people, rows="3,5")).values()) == ["Trois", "Un"]
    for bad in (",", "99", "abc", "3,99"):
        assert generate(people, rows=bad).status_code == 400, bad


def test_single_docx_keeps_the_accents_in_its_name():
    resp = generate([person(name="Zoé"), person(name="Luc")], rows="3", as_docx="true")
    assert "Form_Zo%C3%A9_" in resp.headers["content-disposition"]
    assert Document(io.BytesIO(resp.content)).paragraphs[0].text == "Zoé"


# --- Erreurs ---

@pytest.mark.parametrize("excel_bytes,tpl_bytes,word", [(b"x", None, "Excel"), (None, b"x", "Word")])
def test_unreadable_files_give_a_clear_message(excel_bytes, tpl_bytes, word):
    resp = client.post("/generate", files={
        "excel": ("a.xlsx", excel_bytes or excel([person()])),
        "template": ("t.docx", tpl_bytes or to_bytes(Document()))})
    assert resp.status_code == 400
    assert word in resp.json()["detail"] and "/tmp" not in resp.text


def test_too_large_file_is_refused(monkeypatch):
    import main
    monkeypatch.setattr(main, "MAX_UPLOAD", 100)
    assert post([row("Luc")]).status_code == 413


def test_health():
    assert client.get("/health").json() == {"ok": True}
