# PSG Syllabus Parser

A parser that extracts structured data (courses, credits, prerequisites, outcomes, etc.) from PSG's digital syllabus / course book documents, built as an ingestion layer for downstream academic tools.

> **Note:** Currently tuned to PSG's course book format only — not a general-purpose syllabus parser. Other institutions' documents will likely not parse correctly.

## Why

Digital syllabus documents from PSG aren't directly usable for programmatic tasks (recommendation systems, advising bots, curriculum analysis, etc.). This project converts them into clean, structured data that other tools can consume.

## Features

- Extracts course code, title, credits, prerequisites, and learning outcomes from PSG course book documents
- Outputs structured data (JSON)
- Designed as a standalone ingestion step — plug the output into any downstream pipeline

## Installation

```bash
git clone https://github.com/hitrohitro/syllabusParser.git
cd syllabusParser
pip install -r requirements.txt
```

## Usage

```bash
python main.py --input path/to/syllabus.docx --output path/to/output.json
```


## Input Format

- PSG digital course book documents (doc/docx)

## Output Format

```json
{
  "course_code": "",
  "course_title": "",
  "semester": "",
  "section": "",
  "hours_per_week": {},
  "credits": "",
  "prerequisites": [],
  "marks": {},
  "category": "",
  "note": "",
  "syllabus": {},
  "additional_notes": [],
  "textbooks": [],
  "references": []
}
```


## Limitations

- Only works with PSG course book formatting — will break on syllabus documents from other institutions or in a different layout
- Other edge cases (e.g., scanned/image-based, older document formats)

## Roadmap

- [ ] Support additional PSG document formats
- [ ] Add validation/error handling for malformed documentss
- [ ] Package as a reusable module for other academic tooling

## Contributing

This is a college-specific project. Reach out if you'd like to contribute.
