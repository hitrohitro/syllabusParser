# PSG Syllabus Parser

A parser that extracts structured data (courses, credits, prerequisites, outcomes, etc.) from PSG's digital syllabus / course book documents, built as an ingestion layer for downstream academic tools.

> **Note:** Currently tuned to PSG's course book format only — not a general-purpose syllabus parser. Other institutions' documents will likely not parse correctly.

## Why

Digital syllabus PDFs from PSG aren't directly usable for programmatic tasks (recommendation systems, advising bots, curriculum analysis, etc.). This project converts them into clean, structured data that other tools can consume.

## Features

- Extracts course code, title, credits, prerequisites, and learning outcomes from PSG course book PDFs
- Outputs structured data (JSON/CSV — *update once finalized*)
- Designed as a standalone ingestion step — plug the output into any downstream pipeline

## Installation

```bash
git clone <repo-url>
cd psg-syllabus-parser
pip install -r requirements.txt
```

## Usage

```bash
python parse.py --input path/to/syllabus.pdf --output path/to/output.json
```

*(Update this section with actual CLI args / usage once the interface is finalized.)*

## Input Format

- PSG digital course book PDFs (specify version/format if there are multiple)
- *Add a sample file or link to an example if possible*

## Output Format

```json
{
  "course_code": "",
  "title": "",
  "credits": "",
  "prerequisites": [],
  "outcomes": []
}
```

*(Adjust schema to match your actual extraction fields.)*

## Limitations

- Only works with PSG course book formatting — will break on syllabus documents from other institutions or in a different layout
- Other edge cases (e.g., scanned/image-based PDFs, older document formats)

## Roadmap

- [ ] Support additional PSG document formats
- [ ] Add validation/error handling for malformed PDFs
- [ ] Package as a reusable module for other academic tooling

## Contributing

This is a college-specific project. Reach out if you'd like to contribute.
