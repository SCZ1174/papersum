# Papersum

[中文文档 / Chinese README](README.zh-CN.md)

Papersum is a Codex skill for turning local research papers into a compact, reusable summary package. It reads `.docx` papers from a project directory first, falls back to `.pdf` papers when no DOCX source is available, extracts the source text, drafts a structured Simplified Chinese synthesis, generates one paper-summary image by default unless explicitly skipped, and builds a polished Chinese Word report.

The standard output package contains exactly two final files by default:

- one paper summary image: `<directory-name>_paper_summary.png`
- one Chinese Word summary report: `<directory-name>_paper_summary.docx`

The Word report starts with the summary image, followed by structured Chinese written synthesis covering the research background, methods, findings, limitations, and integrated conclusion.

If the user explicitly asks to skip the summary image to save time or image quota, Papersum produces only the final `.docx` report and does not create or embed a placeholder PNG.

## When To Use This Skill

Use Papersum when you already have local paper files and want to quickly create a readable, shareable, and archivable research summary.

Common use cases:

- Preview a single paper before deep reading.
- Prepare structured notes for a lab meeting, journal club, literature discussion, or supervisor meeting.
- Summarize one or more papers into a consistent Chinese Word report format.
- Compare multiple papers in one folder across research question, method, dataset, model, outcome, findings, and evidence gaps.
- Extract reusable material for later slides, reports, reading notes, or literature-review drafts.
- Process biomedical, pharmaceutical, clinical, engineering, computational, or interdisciplinary papers where key details such as study design, endpoints, model assumptions, datasets, statistics, and limitations matter.

This skill is not designed to do these tasks by itself:

- Search for or download the latest papers.
- Run OCR on scanned PDFs.
- Translate a full paper line by line.
- Generate a PowerPoint deck.
- Replace expert review, systematic-review appraisal, statistical verification, or publication-level editing.

## How It Works

Papersum follows a fixed workflow so the final output stays predictable.

1. Resolve the target directory  
   The skill uses the current working directory unless the user names another paper directory.

2. Select source files  
   The skill prefers `.docx` files. If valid DOCX papers exist, it processes those files and skips local PDFs to avoid extracting the same paper twice. If no DOCX files are available, it falls back to PDF files. File extensions are matched case-insensitively, so `.DOCX`, `.docx`, `.PDF`, and `.pdf` are all supported.

3. Extract paper text  
   The bundled script `scripts/paper_summary.py` extracts paragraphs and tables. Use `--input-file` when you want to process one named paper directly, and use `--work-dir auto` to let the script create a temporary work directory with a project-local fallback for restricted environments. DOCX extraction uses only the Python standard library. PDF extraction is best-effort: the script tries optional local extractors such as `pypdf`, `PyPDF2`, or `pdftotext`, then falls back to a simple bundled text-stream parser for selectable-text PDFs.

4. Create a compact digest and draft a temporary Markdown synthesis  
   Run the `digest` command after extraction to create `paper_digest.md`, `image_prompt_facts.md`, and `summary_draft.md`. The agent should use this compact digest first, opening the full extracted text only when a needed method, result, limitation, or table detail is missing. The title/source section should be a compact Markdown table, and main sections should use real Markdown headings; the generated report body remains Simplified Chinese even though this README describes the structure in English. Extraction files, prompt drafts, metadata, and Markdown drafts should stay in the temporary work directory.

5. Generate one paper summary image  
   The default workflow uses an available image generation tool, such as `image_gen`, to create one information-dense research infographic or graphical abstract. Build the prompt from `image_prompt_facts.md` and the revised summary rather than from the full extracted paper. The image should use short labels and visual structure; detailed facts belong in the Word report body. Skip this step only when the user explicitly requests a text-only report.

6. Build the final Word report  
   The bundled script combines the selected image and Markdown body into a standalone `.docx` file. The default report places the image first, inserts a page break, and then adds the written synthesis. In text-only mode, the report starts directly with the title and written synthesis. The builder applies report-oriented Word styling, including colored section headings, readable Chinese body text, first-line indentation, compact source information tables, shaded table headers, first-column emphasis for two-column tables, and alternating row shading for larger tables.

7. Validate and clean up  
   Use `scripts/paper_summary.py validate --docx <final-docx> --expect-image` for the standard image workflow. The final paper directory should contain only the requested final files from this workflow: normally one image and one DOCX report, or only one DOCX report when the user requested no image. Temporary extracted text, prompts, Markdown drafts, and JSON metadata should not be kept as final deliverables unless the user explicitly asks for diagnostics.

## Installation

### Install With npx

If your environment supports the skills CLI through `npx`, install directly from GitHub.

For this repository:

```bash
npx skills add SCZ1174/papersum -g -y
```

If you fork or rename the repository, use:

```bash
npx skills add <owner>/<repo> -g -y
```

If you later move `papersum` into a repository that contains multiple skills, use the subdirectory form:

```bash
npx skills add <owner>/<repo>@papersum -g -y
```

Example for a multi-skill repository:

```bash
npx skills add SCZ1174/agent-skills@papersum -g -y
```

Flags:

- `-g` installs the skill globally at the user level.
- `-y` accepts installation prompts automatically.
- If you do not want a global install, remove `-g`; the exact behavior depends on your skills CLI environment.

Restart Codex or open a new session if the skill does not appear immediately after installation.

### Manual Installation

You can also copy the full `papersum` folder into your Codex skills directory. Keep the folder structure intact:

```text
papersum/
├── SKILL.md
├── README.md
├── README.zh-CN.md
├── agents/
├── references/
└── scripts/
```

Restart Codex after copying the folder so the skill metadata is reloaded.

## Requirements

Required:

- Codex or another compatible agent environment that can load local skills.
- Python available as `python`, `python3`, `py`, or a bundled interpreter.
- An image generation capability, such as `image_gen`, for the standard two-file deliverable. This is not required when the user explicitly requests a text-only DOCX report.

Optional but useful for PDF extraction:

- `pypdf`
- `PyPDF2`
- `pdftotext`

DOCX input and DOCX output do not require Office, LibreOffice, Pandoc, or `python-docx`. The bundled script uses only the Python standard library for DOCX extraction and generation.

## Usage

Prefer invoking the skill with `$papersum`. If your Codex client or runtime supports slash-style skill aliases, `/papersum` can also work; when in doubt, use `$papersum` because it is the standard skill invocation form.

Typical prompts:

```text
$papersum Summarize the paper files in this directory and write the Word report in Chinese.
```

```text
$papersum Please summarize the papers in the current folder and create one summary image plus one Chinese Word report.
```

```text
$papersum Process C:\path\to\paper-folder and produce a Chinese academic-style paper summary report.
```

```text
$papersum Process only 2026 Shen CNS.docx in this folder and generate one summary image plus one Chinese Word report.
```

```text
$papersum Use the PDF papers here and generate one summary image plus one Chinese DOCX report.
```

To save time or image quota, explicitly ask for a text-only report:

```text
$papersum Process the paper files here and create only the DOCX report. Do not generate the summary image.
```

For nested paper folders, ask for recursive search explicitly:

```text
$papersum Recursively search this project for paper files and generate the summary image and Word report.
```

## Output Files

If the user does not name output files, Papersum writes the final files to the target paper directory:

```text
<directory-name>_paper_summary.png
<directory-name>_paper_summary.docx
```

If the user explicitly asks not to generate an image, Papersum writes only the final DOCX report and does not create a PNG.

The Word report usually includes these Chinese sections:

- Paper summary image.
- Title and source files, formatted as a compact table.
- Research background and problem statement.
- Research objective or hypothesis.
- Study design, data, model, or experimental route.
- Key methods and technical route.
- Main results.
- Mechanistic interpretation, result explanation, or conceptual model.
- Novelty and contribution.
- Limitations and risk of bias.
- Practical, clinical, or scientific significance.
- Integrated conclusion.

For multiple papers, the report should also synthesize cross-paper comparisons, consistent findings, conflicting findings, evidence gaps, and future research directions.

The written body is designed for readability in Word rather than plain text export: section titles and body text use different colors, normal paragraphs use readable spacing and first-line indentation, and tables use shaded headers and row emphasis.

## Script Commands

Users normally do not need to run the script manually. These commands are mainly useful for debugging or development.

Extract paper text:

```bash
python scripts/paper_summary.py extract --input-dir <paper-dir> --work-dir auto
```

Build the final Word report:

```bash
python scripts/paper_summary.py build --summary <temp-work-dir>/summary.md --image <summary-image.png> --out <paper-dir>/<name>_paper_summary.docx --title "<report-title>"
```

Build a text-only Word report when the user explicitly skips image generation:

```bash
python scripts/paper_summary.py build --summary <temp-work-dir>/summary.md --no-image --out <paper-dir>/<name>_paper_summary.docx --title "<report-title>"
```

If `python` is not available, use the Python command for your environment:

```bash
python3 scripts/paper_summary.py extract --input-dir <paper-dir> --work-dir auto
```

or:

```bash
py scripts/paper_summary.py extract --input-dir <paper-dir> --work-dir auto
```

## Compatibility Notes

- The skill does not depend on author-specific local paths such as `C:\Users\...`, `/Users/...`, or `/home/...`.
- File extensions are handled case-insensitively for `.docx`, `.DOCX`, `.pdf`, and `.PDF`.
- DOCX extraction and DOCX generation use only the Python standard library.
- PDF extraction is best-effort. Scanned, image-only, encrypted, complex two-column, or formula-heavy PDFs may fail or extract poorly.
- If no image generation tool is available, the standard two-file deliverable cannot be completed automatically. Ask the user to provide a PNG/JPEG image or explicitly approve a text-only fallback.
- The generated Word file uses common Office XML and requests Microsoft YaHei for Chinese text. It applies both named styles and direct formatting so headings, normal paragraphs, and tables remain visibly formatted in Word-style previewers. Non-Windows systems may substitute fonts, but the document package should remain valid.
- Image models can produce inaccurate or unreadable text inside generated images. Treat the Word body as the source of detailed factual content.

## Project Status And Limitations

Papersum is intended for everyday research reading, learning, and personal workflow support. It is not yet a complete or fully polished scholarly automation system. It may not handle every paper format, every PDF type, or every agent runtime environment. Generated content should be reviewed by a human, especially for study conclusions, numerical results, statistical claims, clinical implications, and limitations.

