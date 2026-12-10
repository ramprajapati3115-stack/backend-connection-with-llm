# Salhakar Security & Reliability Assessment Report Generator

A small Node.js utility that programmatically generates a formatted Microsoft Word (`.docx`) report using the [`docx`](https://www.npmjs.com/package/docx) npm package. The report follows the structure required by a recruitment take-home assignment: the **Salhakar Backend & AI Engineer Security & Reliability Assessment**.

Instead of writing the report by hand in Word, the report is built section by section in JavaScript (title page, headings, tables, bulleted lists, styled placeholders) and exported as a ready-to-use `.docx` file.

## Contents

| File | Purpose |
|---|---|
| `package.json` / `package-lock.json` | Node project manifest. Single dependency: `docx ^9.16.2`. |
| `build_report.js` | Generates the blank, reusable **TEMPLATE** report with instructions and `[bracketed placeholder]` fields for the candidate to fill in. |
| `build_report_no_issues.js` | Generates the **submitted** report, stating honestly that no live testing occurred because no written scope was received in time. |
| `docs/Project_Documentation.pdf` | Full write-up of what this project does and how it works. |
| `docs/Salhakar_Assessment_Task_Summary.pdf` | Summary of what the Salhakar assessment itself asked candidates to do. |

> Generated `.docx` report files (`Salhakar_Security_Assessment_Report_*.docx`) are intentionally excluded from this repo via `.gitignore` — they're the candidate's filled-in output, not source code.

## How it works

Both scripts follow the same pattern:

- Small helper functions (`h1`, `h2`, `h3`, `p`, `bold`, `bulleted`, `fieldLine`, `twoColTable`) wrap the `docx` API so each report section reads as plain function calls.
- A styled `Document` is assembled from `Paragraph`, `Table`, and `PageBreak` objects — title page, Executive Summary, Scope & Methodology, Findings/Areas Reviewed, Severity & Priority Overview, AI/Tools Disclosure, and a signed Candidate Declaration.
- A shared list of 9 review areas (Backend API & reliability, Login & access control, Authorisation & data exposure, Secrets & configuration, Data/storage/infrastructure, AI/LLM features, Async jobs & integrations, Payments & subscriptions, Privacy & availability) is looped over to build one section per area.
- `Packer.toBuffer(doc)` serializes the document and `fs.writeFileSync(...)` writes the resulting `.docx` to disk.

## Usage

```bash
npm install
node build_report.js              # writes the blank TEMPLATE .docx
node build_report_no_issues.js    # writes the submitted .docx
```

`node_modules/` is not committed — run `npm install` after cloning to regenerate it from `package.json` / `package-lock.json`.

## Why no live testing appears in the output

The assignment's own guide states that receiving it is **not**, by itself, authorization to test Salhakar's live systems — a separate, written scope (authorized domains, test accounts, approved time window) was required first. That scope was not received before the submission deadline, so rather than fabricate findings or test without authorization, the generated report honestly states that no live testing occurred, while still documenting exactly what checks would be run first in each of the 9 areas once scope and access are granted.

See `docs/Salhakar_Assessment_Task_Summary.pdf` for the full breakdown of the assignment's requirements.
