from pathlib import Path

from docx import Document
from streamlit.testing.v1 import AppTest

import report_generator


APP = Path(__file__).resolve().parents[1] / "app.py"


def start_app():
    app = AppTest.from_file(str(APP)).run()
    assert not app.exception
    assert app.title[0].value == "NVA Annual Report Generator"
    return app


def button(app, label):
    return next(element for element in app.button if element.label == label)


def document_text(path):
    return "\n".join(paragraph.text for paragraph in Document(path).paragraphs)


def test_generate_offline_demo(tmp_path, monkeypatch):
    def unexpected_request(*args, **kwargs):
        raise AssertionError("The demo must not query Cristin")

    monkeypatch.chdir(tmp_path)
    monkeypatch.setattr(report_generator, "fetch_publications", unexpected_request)
    monkeypatch.setattr(report_generator, "fetch_person_details", unexpected_request)
    app = start_app()
    app.number_input[0].set_value(2025)
    button(app, "Generate offline demo").click().run()

    assert not app.exception
    assert not app.error
    assert app.success[0].value == "Demo report generated using synthetic data."
    assert app.get("download_button")
    text = document_text(tmp_path / "reports" / "Aarsrapport_2025_DEMO.docx")
    assert "Demo Researcher" in text
    assert "Example study on research reporting & reproducibility" in text


def test_generate_real_report_with_mocked_api(tmp_path, monkeypatch):
    def fake_publications(person_id, *, session):
        assert person_id == "123456"
        return []

    def fake_person(person_id, *, session):
        assert person_id == "123456"
        return {"first_name": "Example", "surname": "Researcher"}

    monkeypatch.chdir(tmp_path)
    monkeypatch.setattr(report_generator, "fetch_publications", fake_publications)
    monkeypatch.setattr(report_generator, "fetch_person_details", fake_person)
    app = start_app()
    app.text_input[0].set_value("123456")
    app.number_input[0].set_value(2025)
    button(app, "Generate Report").click().run()

    assert not app.exception
    assert not app.error
    assert app.success[0].value == "Report generated successfully."
    assert app.get("download_button")
    text = document_text(tmp_path / "reports" / "Aarsrapport_2025_Example Researcher.docx")
    assert "Example Researcher" in text
