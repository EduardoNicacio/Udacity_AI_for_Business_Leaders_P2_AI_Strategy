# GAIBL Project 2 - Generative AI Strategy (Meridian Harbor Insurance)

CEO presentation built from `aibl-c2-project-presentation-template.pptx`.
**Meridian Harbor Insurance is a fictitious company created for this course exercise; every
company figure in the deck is an illustrative assumption.** No real employer, client or
colleague information is used.

## Build

```powershell
python -m venv .venv
.venv\Scripts\python -m pip install -r requirements.txt
.venv\Scripts\python src\build.py        # always starts from the pristine template (idempotent)
.venv\Scripts\python src\check.py        # must exit 0
.venv\Scripts\python src\export_png.py   # visual QA images -> build\png\
Compress-Archive -Force -Path deliverables\Eduardo_Nicacio_GAIBL_Project.pptx -DestinationPath deliverables\Eduardo_Nicacio_GAIBL_Project.zip
```

## Contents

- `deliverables/Eduardo_Nicacio_GAIBL_Project.pptx` and `.zip`
- `src/content.json` - single source of truth for all slide text and scores
- `src/build.py`, `src/check.py`, `src/export_png.py`, `requirements.txt`
- `docs/sources.md` - verified external evidence (URLs, dates, exact figures)
- `docs/video-script.md` - optional bonus video script (< 3 min)
