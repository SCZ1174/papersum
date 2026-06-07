# Summary and Image Template

Use this reference when drafting the temporary `summary.md` and the GPT image prompt.

## Written Summary Structure

Write in the user's language. For Chinese requests, use formal Chinese academic style.
For Chinese `.docx` reports, draft Markdown that converts cleanly into a polished report: use clear `##` section headings, concise paragraphs, and Markdown tables for comparisons. Avoid overly long bullet lists unless the source itself is list-heavy.
For the first section, "Title and source files" / "题名与来源文件", use a compact Markdown table rather than loose paragraphs.
Use `## 1. ...` style headings for section titles. The DOCX builder can also recover short plain numbered headings, but explicit Markdown headings give the most predictable layout.

Recommended sections:

1. Title and source files (as a table)
2. Research background and problem
3. Research objective or hypothesis
4. Study design, data, model, or experimental route
5. Key methods and technical route
6. Main results
7. Mechanism, interpretation, or conceptual model
8. Innovation and contribution
9. Limitations and risk of bias
10. Practical, clinical, or scientific implications
11. Integrated conclusion

For multiple papers, add:

- Cross-paper comparison
- Consensus findings
- Conflicting findings
- Evidence gaps and future work

## Extraction Priorities

Preserve these details whenever available:

- article title, authors, journal, year, DOI
- disease, drug, population, sample, dataset, cell line, animal model, or simulation context
- inclusion criteria, intervention/exposure, comparator, outcome, endpoint, and follow-up
- model structure, parameters, software, equations, assumptions, and validation approach
- quantitative results with units, confidence intervals, p values, fold changes, or error bars
- figures/tables described in the text
- limitations stated by authors and limitations inferred from study design

If the source text lacks a field, write "not reported" or the equivalent in the user's language rather than inventing details.

## GPT Image Prompt Pattern

### Summary Image

Use case: scientific-educational
Asset type: one-page research summary infographic / graphical abstract
Primary request: create a detailed visual summary of the paper or paper set
Language: match the user's language; use short labels only
Layout: portrait or landscape poster with 4 to 6 structured panels
Panels:
- Background / research question
- Study design or data source
- Key methods
- Key results with compact quantitative callouts
- Mechanism or conceptual interpretation
- Conclusion and implications
Style: clean academic journal graphical abstract, high information density, crisp icons, arrows, pathway or mechanism elements, readable hierarchy
Constraints: no watermark, no fake logos, no invented numbers, no long paragraphs of text

Prompt guidance:

- Feed the image model only the most important verified facts from the paper summary.
- Use concise labels, abbreviated quantitative callouts, and visual structure instead of long text blocks.
- Ask for clear panel separation, numbered flow, and visual hierarchy.
- If a generated image has illegible or hallucinated text, regenerate with shorter labels and more icon/diagram emphasis.

## DOCX Layout Guidance

The final Word report should read like a polished Chinese academic summary:

- Summary image first, then written content.
- Use a centered report title, clear heading hierarchy, readable line spacing, and first-line indentation for body paragraphs.
- Use distinct visual treatment for titles and body content: colored section headings and darker neutral body text.
- The builder applies direct Word XML formatting in addition to named styles, so section titles, body paragraphs, source tables, and comparison tables should remain visually distinct in Word and common previewers.
- Format the title/source section as a two-column information table.
- Convert comparison-heavy content into Markdown tables so the builder can create styled tables.
- Prefer short paragraphs over dense blocks of text.
- Keep detailed evidence in the body, not in the images.

## Efficiency Guidance

- Generate only one summary image by default.
- Keep prompts concise and fact-dense to reduce image regeneration.
- Reuse a satisfactory generated image rather than regenerating for minor stylistic preferences.
