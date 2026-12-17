# NVA Annual Report Generator

This project generates a filled annual report (Aarsrapport) from an NVA person ID and a Word template. The Streamlit UI lets a non-coder upload the institution template, select the report year, and download the completed report.

## Features

- Fetches publication data from the legacy Cristin REST API for a given person ID.
- Filters publications by a user-selected year.
- Formats APA-style references and groups them by publication category.
- Fills a Word template (docxtpl) and returns the finished report.
- Streamlit UI for quick, no-code use, including optional manual activity fields.

## Requirements

- Python 3.12 (the version used for the clean-install check).
- Internet access to install dependencies. A real report also needs the legacy Cristin REST API to be reachable; the offline demo does not.

Run these commands from the repository root:

```bash
python -m venv .venv
# macOS/Linux:
source .venv/bin/activate
# Windows PowerShell (instead of source): .\.venv\Scripts\Activate.ps1
python -m pip install -r requirements.txt
python -m streamlit run app.py --server.address 127.0.0.1
```

Open the localhost URL printed by Streamlit (usually http://127.0.0.1:8501).

- **Try without an ID or live API:** leave the ID and template upload blank and click **Generate offline demo**. Download the Word report with synthetic data and the bundled template.
- **Generate a real report:** enter a numeric NVA person ID and year, optionally upload a Word template, and click **Generate Report**. This path sends the ID to the legacy Cristin REST API and may be unavailable if that service is down. See [Sikt's API transition guidance](https://www.sikt.no/tjenester/nasjonalt-vitenarkiv-nva/hjelpeside-nva/sporsmal-og-svar-om-nva).

Reports are saved locally to `reports/` and can also be downloaded from the app. Only upload templates you trust. Do not commit personal reports or uploaded templates.

## Template placeholders

The default template in `templates/Aarsrapport-plan_MAL.docx` contains Jinja placeholders that this app fills. Custom templates must include the same placeholders.

Required placeholders:

- `{{ report_year }}`
- `{{ person_name }}`
- `{{ institution_name }}`
- `{{ institution_name_secondary }}`
- `{{ publisert_monografi_niva2 }}`
- `{{ publisert_monografi_niva1 }}`
- `{{ publisert_artikkel_niva2 }}`
- `{{ publisert_artikkel_niva1 }}`
- `{{ publisert_antologi_niva2 }}`
- `{{ publisert_antologi_niva1 }}`
- `{{ publisert_book_review }}`
- `{{ publisert_annet }}`

Each publication placeholder is replaced with a double newline-separated list of APA-style references for the selected year.
The UI will warn if required placeholders appear to be missing, but it will still generate a report.

Optional placeholders (manual entry in the UI):

- `{{ forskningsarbeid_internasjonal_deltagelse }}`
- `{{ forskningsarbeid_internasjonal_ledelse }}`
- `{{ forskningsarbeid_nasjonal_deltagelse }}`
- `{{ forskningsarbeid_nasjonal_ledelse }}`
- `{{ forskningsarbeid_innvilget_soknad }}`
- `{{ forskningsarbeid_utenlandsopphold }}`
- `{{ forskningsarbeid_innovasjon }}`
- `{{ forskningsarbeid_nasjonale_nettverk }}`
- `{{ forskningsarbeid_internasjonale_nettverk }}`
- `{{ formidling_faglig }}`
- `{{ formidling_politisk }}`
- `{{ formidling_kronikker }}`
- `{{ formidling_popularvitenskapelig }}`
- `{{ formidling_media }}`
- `{{ veiledning_phd }}`
- `{{ opponent_phd }}`
- `{{ referee_vitenskapelige_artikler }}`
- `{{ veiledning_masteroppgave }}`
- `{{ sensur_masteroppgave }}`
- `{{ professor_vurderinger }}`

Some formidling fields are also auto-populated from CRISTIN categories when available:

- `formidling_faglig`: lectures, academic lectures, posters, other presentations.
- `formidling_media`: interviews, programme participation.
- `formidling_kronikker`: feature articles, reader opinion pieces.

Manual input is appended after any auto-populated text.

## Project structure

- `app.py` - Streamlit UI.
- `report_generator.py` - CRISTIN API integration, categorization, and template rendering.
- `templates/Aarsrapport-plan_MAL.docx` - Default Word template with placeholders.
- `tests/` - Unit tests (pytest).
- `requirements.txt` - Python dependencies.

## Testing

Install test dependencies and run:

```bash
python -m pytest -q
```

Tests cover:

- Categorizing publication data into report sections.
- Formatting APA references.
- Building the template context.
- Rendering a docx template with placeholders.
- Streamlit UI with the bundled template, a synthetic offline report and a mocked live lookup.

## Notes

- The CRISTIN API may have rate limits. If you see errors, retry after a short pause.
- The template is institution-standardized. Keep the structure intact and only replace content with placeholders.

## Troubleshooting

- Report is blank in a section: verify the template includes the required placeholders from the list above.
- "Template missing" error: place `Aarsrapport-plan_MAL.docx` in `templates/` or upload a template in the UI.
- API errors or timeouts: the CRISTIN/NVA API may be rate-limited; retry after a short pause.
- "NVA person ID must be numeric": the app expects digits only.
