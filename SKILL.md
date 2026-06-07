---
name: papersum
description: Summarize research papers supplied as project-local .docx files, or PDFs when no DOCX source is available, generate one detailed GPT paper summary image, and create a polished .docx report that starts with the image followed by structured paper synthesis. Use when Codex is asked to process local paper files and produce a summary image plus Word summary report while keeping extraction, prompts, and Markdown as temporary files.
---

# Papersum

## Overview

Use this skill to turn one or more project-local `.docx` or `.pdf` research papers into exactly two final deliverables by default:

- one detailed GPT-generated paper summary image
- one polished `.docx` summary report with the image first and the written synthesis after it

If the user explicitly asks to skip the summary image to save time or image quota, produce a text-only `.docx` report with the same structured synthesis and do not create a PNG.

Keep extraction files, image prompts, draft Markdown, and other working files in a temporary directory. Do not leave intermediate files in the project unless the user explicitly asks for diagnostics.

## Compatibility

- This skill is path-portable: use the current working directory or the project directory named by the user. Do not rely on user-specific directories or absolute paths from the skill author.
- Command examples use `python` as a placeholder for the active Python interpreter. On some systems the working command may be `python3`, `py`, or the Python executable bundled with the host environment.
- The bundled script uses only the Python standard library for DOCX extraction and DOCX generation. PDF extraction is best-effort: optional local tools such as `pypdf`, `PyPDF2`, or `pdftotext` improve reliability, while scanned or image-only PDFs usually require OCR or a DOCX source.
- GPT image generation requires an available image generation tool such as `image_gen`. If no image generation tool is available, ask the user to provide a PNG/JPEG summary image or approve a changed deliverable. Do not silently skip the image when the requested output is the standard one-image plus one-DOCX package.
- The generated DOCX uses common Office XML and may request Microsoft YaHei for Chinese text. On non-Windows systems, Word or LibreOffice may substitute fonts without breaking the file.

## Workflow

1. Resolve inputs and outputs.
   - Use the current working directory unless the user names another project directory.
   - Include `.docx` papers in that directory first, matching file extensions case-insensitively. If any valid `.docx` source exists, use the `.docx` file(s) and skip project-local PDFs to avoid duplicate extraction of the same paper.
   - If no valid `.docx` source exists, include `.pdf` papers as the fallback source type, also matching extensions case-insensitively.
   - Use recursive search only when the user asks or papers are clearly organized in subfolders.
   - Ignore Word lock files (`~$*.docx`) and previous summary/report outputs.
   - If the user does not name outputs, create `<directory-name>_paper_summary.png` and `<directory-name>_paper_summary.docx` in the target directory.

2. Create a temporary work directory.
   - Prefer OS temp (`tempfile.TemporaryDirectory`, PowerShell temp path, or equivalent).
   - Store extracted text, summary drafts, image prompts, and validation notes there.
   - Delete the work directory at the end of a successful run.

3. Extract source text with the bundled script.
   - Run:
     ```bash
     python <skill-dir>/scripts/paper_summary.py extract --input-dir <paper-dir> --work-dir <temp-work-dir>
     ```
   - If `python` is not available, use the host's active Python command such as `python3`, `py`, or a bundled runtime.
   - Add `--recursive` only when needed.
   - Read `<temp-work-dir>/extracted_papers.md` and `<temp-work-dir>/source_metadata.json`.
   - Check `source_metadata.json` to confirm whether `source_selection` is `docx_preferred` or `pdf_fallback`.
   - PDF extraction is best-effort and uses available local extractors (`pypdf`, `PyPDF2`, or `pdftotext`) before falling back to a bundled text-stream parser for selectable-text PDFs. If PDF extraction fails or the PDF is scanned/image-only, tell the user whether providing a DOCX, installing a PDF text extractor, or running OCR would resolve it.
   - If extraction finds no papers, stop and tell the user which directory was searched.

4. Draft the synthesis in temporary Markdown.
   - Read `references/summary-template.md` before drafting the summary.
   - Write the final report body to `<temp-work-dir>/summary.md`.
   - Use the user's language by default. If the user writes in Chinese, produce Chinese academic prose.
   - Format the "Title and source files" / "题名与来源文件" section as a compact Markdown table with fields such as source file, title, authors, year, DOI, journal, and keywords.
   - Use real Markdown headings (`## 1. ...`) for each written section whenever possible. The builder also recognizes short plain numbered headings such as `1. 研究背景与问题`, but Markdown headings remain the most reliable input.
   - For multiple papers, synthesize across papers instead of producing only isolated abstracts.
   - Preserve important numbers, methods, endpoints, populations, models, datasets, and limitations from the source text.

5. Generate the summary image with GPT image.
   - Skip this step when the user explicitly asks not to generate a summary image.
   - Use the built-in `image_gen` tool by default.
   - If `image_gen` or an equivalent image generation capability is unavailable, pause and ask whether the user wants to provide a PNG/JPEG image or accept a non-standard fallback. Record that the normal two-file deliverable cannot be completed without an image source.
   - Use a detailed scientific infographic or graphical-abstract prompt based on the extracted paper content and `references/summary-template.md`.
   - Make the image information-dense, with clear visual panels for background, key methods, key findings, mechanism, and implications.
   - Keep in-image text short and exact because generated text can drift; put full detail in the `.docx` body.
   - Save exactly one selected final summary image into the target directory using the chosen final summary image name.
   - Generate only this one image by default.

6. Build the final `.docx`.
   - Run:
     ```bash
     python <skill-dir>/scripts/paper_summary.py build --summary <temp-work-dir>/summary.md --image <final-summary-image> --out <final-docx> --title "<report-title>"
     ```
   - If the user explicitly requested no summary image, run:
     ```bash
     python <skill-dir>/scripts/paper_summary.py build --summary <temp-work-dir>/summary.md --no-image --out <final-docx> --title "<report-title>"
     ```
   - In the default image workflow, the script inserts the paper summary image first, then a page break and the written content. In no-image mode, the report starts with the title and written content.
   - The script writes a standalone Word document with improved Chinese report styling. It applies both Word style definitions and direct formatting in `document.xml`, including colored section headings, darker neutral body text, readable line spacing, first-line indentation for normal paragraphs, a compact information table for the source/title section, shaded table headers, first-column emphasis for two-column information tables, and alternating row shading for larger tables.

7. Validate and clean up.
   - Confirm the target directory has only the requested two new final files from this workflow: the summary image and the `.docx`.
   - Confirm the `.docx` opens as a valid zip package and contains `word/document.xml` plus the embedded image under `word/media/`.
   - For layout-sensitive runs, inspect `word/document.xml` or render/open the DOCX to confirm headings, body paragraphs, and tables are not plain unformatted text. At minimum, check that paragraph styles such as `Heading1`, `Heading2`, `BodyText`, `TableHeader`, and `TableBody` appear in `document.xml`.
   - Delete temporary files and folders after success.
   - If validation fails, keep diagnostics only in OS temp while fixing the issue; do not add extra project-visible deliverables.

## Output Rules

- Produce exactly one final image file and one final `.docx` file by default.
- If the user explicitly asks not to generate an image, produce only the final `.docx` file and do not embed a placeholder image.
- Put the summary image at the very beginning of the `.docx`.
- Put all written summary content after the image.
- Do not create persistent final Markdown, extracted text, prompt files, JSON metadata, PDFs, slide decks, or extra images unless the user explicitly changes the deliverable requirements.
- Do not include prior generated summary reports as source papers.
- To reduce time and image quota, avoid duplicate visual assets and do not regenerate a usable image unless it has a substantive content or legibility problem.

## Bundled Resources

- `scripts/paper_summary.py`
  - `extract`: find `.docx` files first, fall back to `.pdf` files only when no `.docx` source is available, and extract paper text into temporary Markdown plus JSON metadata.
  - `build`: create the final `.docx` from a summary Markdown file and one final summary image.
- `references/summary-template.md`
  - Required structure for written synthesis, summary-image prompt planning, and Chinese report layout expectations.
