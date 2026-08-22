"""
Extract the full scheme + detailed syllabus from a PSG "Courses of Study and
Scheme of Assessment" Word document (.doc or .docx) into a single JSON file,
one object per course.

Usage:
    python3 main.py <input.doc|input.docx> [output.json]

Requires: python-docx  (pip install python-docx --break-system-packages)
LibreOffice ('soffice') on PATH if the input is an old-style .doc file.
"""
import json
import re
import subprocess
import sys
import os
import shutil
from docx import Document

# ---------------------------------------------------------------------------
# CODE_PREFIX identifies course codes for this document family, e.g. '18XT'
# for the TCS syllabus, '20XD' for the MSc Data Science one. Codes are this
# prefix plus exactly 2 more letters/digits (18XT11, 18XTE1, 18XTOA, ...).
# Change this if a future document uses a different prefix.
# ---------------------------------------------------------------------------
CODE_PREFIX = '18XT'
CODE_RE_SCHEME = re.compile(rf'^{CODE_PREFIX}[A-Z0-9]{{2}}$')
CODE_RE_SYLLABUS = re.compile(rf'^({CODE_PREFIX}[A-Z0-9]{{2}})\s+(.+)$')
CODE_RE_LIST_ITEM = re.compile(rf'^({CODE_PREFIX}[A-Z0-9]{{2}})(?=[A-Z])')


def ensure_docx(path):
    """Old .doc files can't be read by python-docx -- convert via LibreOffice.
    Converts into the current working directory since the input's directory
    (e.g. a read-only uploads folder) may not be writable."""
    if path.lower().endswith('.docx'):
        return path
    if shutil.which('soffice') is None:
        raise RuntimeError(
            'This is a legacy .doc file. Convert it to .docx first, or install '
            'LibreOffice and make its soffice command available on PATH.'
        )
    out_dir = os.getcwd()
    subprocess.run(
        ['soffice', '--headless', '--convert-to', 'docx', '--outdir', out_dir, path],
        check=True, capture_output=True,
    )
    converted = os.path.join(out_dir, os.path.splitext(os.path.basename(path))[0] + '.docx')
    if not os.path.exists(converted):
        raise RuntimeError(f'Conversion failed: {converted} not found')
    return converted


def clean_text(s):
    if s is None:
        return None
    s = s.replace('\xa0', ' ').replace('\t', ' ')
    s = re.sub(r'\s+', ' ', s)
    return s.strip()


def dedup_row(row):
    """Collapse horizontally-merged cells (same underlying <w:tc>) into one value."""
    out, last_tc = [], None
    for c in row.cells:
        tc_id = id(c._tc)
        if tc_id == last_tc:
            continue
        out.append(clean_text(c.text))
        last_tc = tc_id
    return out


def is_context_row(cells):
    """A semester/elective-group banner row: one label, merged/blank elsewhere.
    E.g. ['I SEMESTER', ''] or ['OPEN ELECTIVES (Two to be opted)', '']."""
    if not cells or not cells[0]:
        return False
    return all(c == '' or c == cells[0] for c in cells[1:])


def is_scheme_table(table):
    """Scheme tables have a 'Course Code' header; the redundant per-category
    summary tables in this doc use an 'S.No.' schema instead -- skip those."""
    for row in table.rows[:2]:
        cells = dedup_row(row)
        joined = ' '.join(cells).upper()
        if 'S.NO' in joined or 'SL.' in joined:
            return False
        if 'COURSE CODE' in joined:
            return True
    return False


def extract_scheme(doc):
    courses = []
    context = {"semester": None, "section": None}

    for table in doc.tables:
        if not is_scheme_table(table):
            continue
        for row in table.rows:
            cells = dedup_row(row)
            if not any(cells):
                continue

            if is_context_row(cells):
                text = cells[0]
                if 'SEMESTER' in text.upper():
                    context["semester"] = text
                    context["section"] = None
                elif 'ELECTIVE' in text.upper():
                    context["section"] = text
                    context["semester"] = None
                continue

            if cells[0] in ('Course Code', 'Sl.', 'S.No.'):
                continue
            if cells[0].upper().startswith('TOTAL'):
                continue

            code = cells[0]
            if not CODE_RE_SCHEME.match(code):
                continue

            entry = {
                "course_code": code,
                "course_title": None,
                "semester": context["semester"],
                "section": context["section"],
                "hours_per_week": {"L": None, "T": None, "P": None},
                "credits": None,
                "prerequisites": None,
                "marks": {"CA": None, "FE": None, "total": None},
                "category": None,
                "note": None,
                "syllabus": None,
            }

            if len(cells) == 10:
                # standard row: Code, Title, L, T, P, Credit, CA, FE, Total, Category
                _, title, L, T, P, credits, ca, fe, tot, cat = cells
                entry.update({
                    "course_title": title,
                    "hours_per_week": {"L": L, "T": T, "P": P},
                    "credits": credits or None,
                    "marks": {"CA": ca or None, "FE": fe or None, "total": tot or None},
                    "category": cat,
                })
            elif len(cells) == 6:
                # grade-only row, e.g. "PERSONALITY AND CHARACTER DEVELOPMENT" (MC):
                # Code, Title, L, T, note (marks replaced by a footnote), Category
                _, title, L, T, note, cat = cells
                entry.update({
                    "course_title": title,
                    "hours_per_week": {"L": L, "T": T, "P": None},
                    "category": cat,
                    "note": note,
                })
            else:
                entry["course_title"] = cells[1] if len(cells) > 1 else None
                entry["category"] = cells[-1]
                entry["note"] = "raw_cells: " + " | ".join(cells)

            courses.append(entry)

    return courses


# ---------------------------------------------------------------------------
# PART 2 -- detailed syllabus (units, textbooks, references) from paragraphs
# ---------------------------------------------------------------------------

TRAILING_LTPC_RE = re.compile(r'^(.*?)\s+((?:\d+\s+){2,}\d+)\s*$')
SEM_RE = re.compile(r'^SEMESTER', re.I)
LTPC_RE = re.compile(r'^[\d\s]+$')
TOTAL_RE = re.compile(r'^Total\b', re.I)
TEXTBOOKS_RE = re.compile(r'^TEXT\s*BOOKS?\s*:?\s*$', re.I)
REFERENCES_RE = re.compile(r'^REFERENCES?\s*:?\s*$', re.I)
PREREQ_RE = re.compile(r'^PREREQUISITES?\s*:?\s*$', re.I)


def is_bold(p):
    runs = [r for r in p.runs if r.text.strip()]
    if not runs:
        return False
    return all(r.bold for r in runs)


def clean_list_item(t):
    t = re.sub(r'^\s*\d+[\.\)]\s*|^\s*[a-zA-Z][\.\)]\s*', '', t).strip()
    t = CODE_RE_LIST_ITEM.sub(r'\1 ', t)  # e.g. "18XT53COMPUTER..." -> "18XT53 COMPUTER..."
    return clean_text(t)


HOURS_SUFFIX_RE = re.compile(r'^(.*?)\(([\d]+(?:\s*\+\s*[\d]+)*)\)\s*$')


def split_hours(content):
    m = HOURS_SUFFIX_RE.match(content)
    if m and m.group(1).strip():
        return clean_text(m.group(1)), clean_text(m.group(2))
    return content, None


def has_allcaps_word(s):
    """At least one word of length > 2 that is fully uppercase, e.g. 'ARCHITECTURES'."""
    return any(w.isupper() and len(w) > 2 for w in re.findall(r"[A-Za-z]+", s))


def is_unit_heading(t):
    # A syllabus unit heading is a short topic phrase, separated from its
    # content by ":" (most common) or "-"/"\u2013" (occasional, e.g.
    # "TRANSPORT LAYER- TCP concepts..."). Case can be Title Case, mixed, or
    # ALL CAPS, and the heading itself may contain punctuation Word likes to
    # throw around (parens, "+", accented letters, internal hyphens like
    # "BARAB\u00c1SI-ALBERT MODEL") -- so we match "everything up to the
    # separator" rather than an enumerated whitelist of characters.

    # 1) "<heading>: <content>" -- primary, most common form.
    m = re.match(r'^([^\s:][^:]{0,79}?):\s*(.*)$', t)
    if m:
        heading, rest = m.group(1).strip(), m.group(2).strip()
        if heading and heading[0].isalpha() and len(heading.split()) <= 8 and not heading.endswith('.'):
            return heading, rest

    # 2) "<heading>- <content>" -- no-colon variant. Require an ALL-CAPS word
    # in the heading fragment as the signal that this is a real heading and
    # not just a sentence that happens to contain a hyphen (lab-exercise
    # notes like "Implementation of packages - GUI Programming" have no
    # ALL-CAPS word and are correctly left as notes).
    m = re.match(r'^([^\s:\-\u2013][^:\-\u2013]{0,59}?)\s*[-\u2013]\s*(.+)$', t)
    if m:
        heading, rest = m.group(1).strip(), m.group(2).strip()
        words = heading.split()
        if (heading and heading[0].isalpha() and 1 <= len(words) <= 6
                and has_allcaps_word(heading) and not heading.endswith('.') and len(rest) > 15):
            return heading, rest

    return None


def extract_syllabus(doc):
    syllabus_by_code = {}
    current_semester = None
    entry = None
    section = None

    def flush():
        nonlocal entry
        if entry is not None:
            syllabus_by_code[entry['course_code']] = entry
        entry = None

    for p in doc.paragraphs:
        t = clean_text(p.text)
        if not t:
            continue

        if SEM_RE.match(t) and is_bold(p):
            current_semester = t
            continue

        m = CODE_RE_SYLLABUS.match(t)
        if m and is_bold(p):
            flush()
            code, title = m.group(1), m.group(2).strip()
            ltpc_inline = None
            tm = TRAILING_LTPC_RE.match(title)
            if tm and tm.group(1).strip():
                title = tm.group(1).strip()
                ltpc_inline = tm.group(2).strip()
            entry = {
                "course_code": code,
                "course_title_syllabus": title,
                "semester_syllabus": current_semester,
                "ltpc_raw": ltpc_inline,
                "units": [],
                "notes": [],
                "total_hours": None,
                "textbooks": [],
                "references": [],
                "prerequisite_courses": []
            }
            section = None
            continue

        if entry is None:
            continue

        if entry['ltpc_raw'] is None and LTPC_RE.match(t):
            entry['ltpc_raw'] = t
            continue

        if TOTAL_RE.match(t):
            entry['total_hours'] = t
            continue

        if TEXTBOOKS_RE.match(t):
            section = 'textbooks'
            continue

        if REFERENCES_RE.match(t):
            section = 'references'
            continue

        if section == 'textbooks':
            entry['textbooks'].append(clean_list_item(t))
            continue
        if section == 'references':
            entry['references'].append(clean_list_item(t))
            continue

        # PREREQUISITES sections don't appear in every document family (e.g.
        # the TCS syllabus has none at all) -- this is a harmless no-op when
        # absent. Bare "PREREQUISITES" with no colon is the common form.
        if PREREQ_RE.match(t):
            section = 'prereq_detail'
            continue

        if section == 'prereq_detail':
            if re.match(rf'^{CODE_PREFIX}', t):
                entry['prerequisite_courses'].append(clean_list_item(t))
                continue
            if t.strip().upper() == 'NIL':
                section = None
                continue
            section = None  # doesn't look like a course code/NIL; fall through

        unit = is_unit_heading(t)
        if unit:
            section = None
            content, hours = split_hours(unit[1])
            entry['units'].append({"topic": unit[0], "content": content, "hours": hours})
        else:
            entry['notes'].append(clean_list_item(t))

    flush()
    return syllabus_by_code


def main():
    if len(sys.argv) < 2:
        print(f"Usage: {sys.argv[0]} <input.doc|input.docx> [output.json]")
        sys.exit(1)

    input_path = sys.argv[1]
    output_path = sys.argv[2] if len(sys.argv) > 2 else 'courses_full.json'

    docx_path = ensure_docx(input_path)
    doc = Document(docx_path)

    courses = extract_scheme(doc)
    syllabus_by_code = extract_syllabus(doc)

    for c in courses:
        s = syllabus_by_code.get(c['course_code'])
        if s:
            c['syllabus'] = {
                "ltpc_raw": s['ltpc_raw'],
                "total_hours": s['total_hours'],
                "prerequisite_courses": s['prerequisite_courses'],
                "units": s['units'],
                "additional_notes": s['notes'],
                "textbooks": s['textbooks'],
                "references": s['references']
            }

    with open(output_path, 'w', encoding='utf-8') as f:
        json.dump(courses, f, indent=2, ensure_ascii=False)

    with_syllabus = sum(1 for c in courses if c['syllabus'])
    print(f"Extracted {len(courses)} courses ({with_syllabus} with detailed syllabus content)")
    print(f"Wrote {output_path}")


if __name__ == '__main__':
    main()