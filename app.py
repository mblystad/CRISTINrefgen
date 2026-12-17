from __future__ import annotations

from datetime import date
from pathlib import Path
from uuid import uuid4

import streamlit as st

from report_generator import (
    find_missing_placeholders,
    generate_demo_report,
    generate_report,
    resolve_template_path,
)


MANUAL_SECTIONS = {
    "Forskningsarbeid": [
        (
            "Internasjonal forskningsdeltagelse i grupper, prosjekter, multisenterstudier, "
            "tverrfaglig",
            "forskningsarbeid_internasjonal_deltagelse",
        ),
        (
            "Internasjonal forskningsledelse for grupper, prosjekter, multisenterstudier studier",
            "forskningsarbeid_internasjonal_ledelse",
        ),
        (
            "Nasjonal forskningsdeltagelse, grupper, prosjekter, multisenter, tverrfaglig",
            "forskningsarbeid_nasjonal_deltagelse",
        ),
        (
            "Nasjonal forskningsledelse for grupper, prosjekter, multisenter studier",
            "forskningsarbeid_nasjonal_ledelse",
        ),
        ("Innvilget søknad på forskningsmidler", "forskningsarbeid_innvilget_soknad"),
        ("Utenlandsopphold (feltarbeid, utveksling, fellowships)", "forskningsarbeid_utenlandsopphold"),
        ("Innovasjon", "forskningsarbeid_innovasjon"),
        ("Deltagelse i nasjonale nettverk, workshops", "forskningsarbeid_nasjonale_nettverk"),
        ("Deltagelse i internasjonale nettverk, workshops", "forskningsarbeid_internasjonale_nettverk"),
    ],
    "Formidling": [
        (
            "Faglig formidling, nasjonale og internasjonale konferanser, møter. Foredrag og abstracts",
            "formidling_faglig",
        ),
        ("Politisk formidling, rapporter, NOU, ekspertgruppe", "formidling_politisk"),
        ("Kronikker (aviser)", "formidling_kronikker"),
        ("Populærvitenskapelig formidling, podcasts, etc.", "formidling_popularvitenskapelig"),
        ("Tv, radio, avisintervjuer", "formidling_media"),
    ],
    "Veiledning og evaluering": [
        ("Veiledning PhD", "veiledning_phd"),
        ("Opponent PhD", "opponent_phd"),
        ("Referee vitenskapelige artikler", "referee_vitenskapelige_artikler"),
        ("Veiledning masteroppgave", "veiledning_masteroppgave"),
        ("Sensur masteroppgave", "sensur_masteroppgave"),
        ("Professor/1. amanuensis vurderinger", "professor_vurderinger"),
    ],
}


st.set_page_config(
    page_title="CRISTIN Annual Report Generator",
    page_icon=":page_facing_up:",
    layout="centered",
)


def persist_uploaded_template(uploaded_file) -> Path:
    """Persist the uploaded template to disk and return its path."""
    output_dir = Path("reports") / "uploaded_templates"
    output_dir.mkdir(parents=True, exist_ok=True)
    suffix = Path(uploaded_file.name).suffix or ".docx"
    destination = output_dir / f"template_{uuid4().hex}{suffix}"
    destination.write_bytes(uploaded_file.getbuffer())
    return destination


def main() -> None:
    """Run the Streamlit UI for generating annual reports."""
    st.title("NVA Annual Report Generator")
    st.write(
        "Upload a Word template, enter an NVA person ID, choose the report year, "
        "and download the filled report."
    )

    default_template = None
    try:
        default_template = resolve_template_path()
        st.caption(f"Default template: {default_template.name}")
    except FileNotFoundError:
        st.warning("No default template found in templates/. Please upload a template.")

    uploaded_template = st.file_uploader(
        "Template (.docx)",
        type=["docx"],
        help="Upload the institution template with placeholders.",
    )

    person_id = st.text_input("NVA person ID", placeholder="123456")
    report_year = st.number_input(
        "Report year",
        min_value=1900,
        max_value=date.today().year + 1,
        value=date.today().year,
        step=1,
    )
    report_year = int(report_year)

    manual_fields = {}
    with st.expander("Andre aktiviteter (valgfritt)"):
        st.caption(
            "Legg inn fritekst for deler som ikke finnes i NVA. "
            "Hvert felt er valgfritt og kan stå tomt."
        )
        for section, fields in MANUAL_SECTIONS.items():
            st.subheader(section)
            for label, key in fields:
                manual_fields[key] = st.text_area(
                    label,
                    key=f"manual_{key}",
                    placeholder="Skriv inn tekst (valgfritt)",
                )

    generate = st.button("Generate Report")
    demo = st.button(
        "Generate offline demo",
        help="Use synthetic data and the bundled template. No NVA request is sent.",
    )

    if demo:
        try:
            output_path = generate_demo_report(report_year)
        except (FileNotFoundError, OSError) as exc:
            st.error(f"Failed to generate demo report: {exc}")
            return
        st.success("Demo report generated using synthetic data.")
        offer_download(output_path)
    elif generate:
        if not person_id.strip():
            st.error("Please enter an NVA person ID.")
            return

        if not person_id.strip().isdigit():
            st.error("NVA person ID must be numeric.")
            return

        template_path = None
        if uploaded_template is not None:
            template_path = persist_uploaded_template(uploaded_template)
        else:
            template_path = default_template

        if template_path is None:
            st.error("Template missing. Upload a template or add one to the templates folder.")
            return

        try:
            missing = find_missing_placeholders(template_path)
        except Exception:
            missing = []
        if missing:
            missing_preview = ", ".join(missing[:8])
            if len(missing) > 8:
                missing_preview = f"{missing_preview}, ..."
            st.warning(
                "Template is missing required placeholders and may render blanks: "
                f"{missing_preview}"
            )

        with st.spinner("Generating report..."):
            try:
                output_path = generate_report(
                    person_id.strip(),
                    report_year=report_year,
                    template_path=template_path,
                    manual_fields=manual_fields,
                )
            except Exception as exc:  # Broad on purpose to bubble errors to the UI
                st.error(f"Failed to generate report: {exc}")
                return

        st.success("Report generated successfully.")
        offer_download(output_path)


def offer_download(output_path: Path) -> None:
    """Expose the generated Word file and show where it was saved."""
    with output_path.open("rb") as fp:
        st.download_button(
            label="Download report",
            data=fp,
            file_name=output_path.name,
            mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
        )
    st.info(f"Saved locally to {output_path}")


if __name__ == "__main__":
    main()
