const fs = require("fs");
const {
  Document, Packer, Paragraph, TextRun, HeadingLevel, AlignmentType,
  Table, TableRow, TableCell, WidthType, ShadingType, BorderStyle,
  PageBreak, LevelFormat, convertInchesToTwip,
} = require("docx");

const GREY = "F2F2F2";
const DARK = "1A1A1A";
const RED = "B00000";

const FULL_WIDTH = convertInchesToTwip(6.5); // 8.5in page - 1in margins

function h1(text) {
  return new Paragraph({ text, heading: HeadingLevel.HEADING_1 });
}
function h2(text) {
  return new Paragraph({ text, heading: HeadingLevel.HEADING_2 });
}
function h3(text) {
  return new Paragraph({ text, heading: HeadingLevel.HEADING_3 });
}
function p(text, opts = {}) {
  return new Paragraph({
    children: [new TextRun({ text, ...opts })],
    spacing: { after: 160 },
  });
}
function bold(text) {
  return new TextRun({ text, bold: true });
}
function bulleted(items) {
  return items.map(
    (t) =>
      new Paragraph({
        text: t,
        numbering: { reference: "bullets", level: 0 },
        spacing: { after: 80 },
      })
  );
}
function instructionBox(lines) {
  return new Table({
    width: { size: FULL_WIDTH, type: WidthType.DXA },
    columnWidths: [FULL_WIDTH],
    rows: [
      new TableRow({
        children: [
          new TableCell({
            width: { size: FULL_WIDTH, type: WidthType.DXA },
            shading: { type: ShadingType.CLEAR, fill: GREY, color: "auto" },
            margins: { top: 160, bottom: 160, left: 160, right: 160 },
            children: lines.map(
              (l, i) =>
                new Paragraph({
                  children: [new TextRun({ text: l, italics: true, color: "444444" })],
                  spacing: { after: i === lines.length - 1 ? 0 : 100 },
                })
            ),
          }),
        ],
      }),
    ],
  });
}
function fieldLine(label, placeholder) {
  return new Paragraph({
    children: [
      bold(label + ": "),
      new TextRun({ text: placeholder, color: RED }),
    ],
    spacing: { after: 120 },
  });
}
function twoColTable(rows, header) {
  const colW = FULL_WIDTH / 2;
  const headerRow = new TableRow({
    tableHeader: true,
    children: header.map(
      (t) =>
        new TableCell({
          width: { size: colW, type: WidthType.DXA },
          shading: { type: ShadingType.CLEAR, fill: DARK, color: "auto" },
          margins: { top: 80, bottom: 80, left: 120, right: 120 },
          children: [new Paragraph({ children: [new TextRun({ text: t, bold: true, color: "FFFFFF" })] })],
        })
    ),
  });
  const bodyRows = rows.map(
    (r) =>
      new TableRow({
        children: r.map(
          (cellText, i) =>
            new TableCell({
              width: { size: colW, type: WidthType.DXA },
              margins: { top: 80, bottom: 80, left: 120, right: 120 },
              children: [
                new Paragraph({
                  children: [new TextRun({ text: cellText, color: i === 1 ? RED : "000000" })],
                }),
              ],
            })
        ),
      })
  );
  return new Table({
    width: { size: FULL_WIDTH, type: WidthType.DXA },
    columnWidths: [colW, colW],
    rows: [headerRow, ...bodyRows],
  });
}

// ---- One blank finding template, reused per review area ----
function findingTemplate(index, areaName, areaDescription) {
  return [
    h2(`Finding ${index} (template) — Area: ${areaName}`),
    p(areaDescription, { italics: true, color: "555555" }),
    fieldLine("Finding title & location", "[Short descriptive title] — [page / feature / endpoint / workflow]"),
    h3("Problem & evidence"),
    fieldLine("Expected result", "[what the system should have done]"),
    fieldLine("Actual result", "[what it actually did]"),
    fieldLine("Reproduction steps", "1. [...]  2. [...]  3. [...]"),
    fieldLine("Evidence", "[reference to screenshot/log file name; redact all sensitive data before attaching]"),
    h3("Impact & affected parties"),
    fieldLine("Impact", "[what an attacker or user could achieve]"),
    fieldLine("Affected parties", "[whose data, account, workflow or service]"),
    h3("Severity & rationale"),
    fieldLine("Severity", "[Critical / High / Medium / Low / Informational]"),
    fieldLine("Rationale", "[likelihood + impact reasoning, per Section 05 of the guide]"),
    h3("Likely cause"),
    fieldLine("Hypothesis", "[your reasoned root cause — label clearly as an assumption if unconfirmed]"),
    h3("Recommended fix"),
    fieldLine("Fix", "[specific validation / authorisation / configuration change]"),
    h3("Production implementation"),
    fieldLine("Implement & test", "[how an engineer should build and test the fix]"),
    fieldLine("Release & rollback", "[how to release it safely and roll back if needed]"),
    h3("Urgency"),
    fieldLine("Urgency", "[whether immediate containment is needed, and why]"),
    p("— OR, if nothing was found in this area —", { bold: true }),
    p("No confirmed issues were found in this area within the authorised scope and time available. " +
      "Tests performed: [list the specific checks you ran]. Limitations: [what you could not test and why].",
      { color: "555555" }),
  ];
}

const REVIEW_AREAS = [
  ["Backend API & reliability", "Endpoint behaviour, request/response contracts, input validation, error handling, idempotency, retries, timeouts, key workflows."],
  ["Login & access control", "Authentication, password/reset flows, sessions, logout, role permissions, access to another user's resources."],
  ["Authorisation & data exposure", "Authorisation checks on every endpoint, rate limits, sensitive data in responses/errors/logs."],
  ["Secrets & configuration", "Accidental exposure of API keys, tokens, credentials, debug details, sensitive configuration."],
  ["Data, storage & infrastructure", "Data model/query design, migrations, caching, externally observable misconfiguration. No direct infra access unless separately authorised."],
  ["AI / LLM features", "Prompt injection/jailbreak resistance, unsafe tool/function calls, RAG access controls, confidential-context leakage, unreliable/unvalidated outputs, weak boundaries between users."],
  ["Async jobs & integrations", "Job idempotency, retries/dead-letter handling, webhook signature verification, third-party integration safety, cross-tenant data access during async processing."],
  ["Payments & subscriptions", "Plan access, entitlement checks, subscription states, improper access to restricted features."],
  ["Privacy & availability", "Exposure of personal/legal information, excessive data collection, reliability issues. No denial-of-service testing."],
];

const doc = new Document({
  numbering: {
    config: [
      { reference: "bullets", levels: [{ level: 0, format: LevelFormat.BULLET, text: "•", alignment: AlignmentType.LEFT, style: { paragraph: { indent: { left: 360, hanging: 360 } } } }] },
    ],
  },
  styles: {
    default: {
      document: { run: { font: "Calibri", size: 22 } }, // 11pt
      title: { run: { font: "Calibri", size: 44, bold: true, color: DARK }, paragraph: { spacing: { after: 160 } } },
      heading1: { run: { font: "Calibri", size: 30, bold: true, color: DARK }, paragraph: { spacing: { before: 320, after: 160 }, keepNext: true, border: { bottom: { style: BorderStyle.SINGLE, size: 6, color: DARK, space: 4 } } } },
      heading2: { run: { font: "Calibri", size: 25, bold: true, color: "333333" }, paragraph: { spacing: { before: 240, after: 120 }, keepNext: true } },
      heading3: { run: { font: "Calibri", size: 22, bold: true, color: "555555" }, paragraph: { spacing: { before: 160, after: 80 }, keepNext: true } },
    },
  },
  sections: [
    {
      properties: {},
      children: [
        // ---------------- Title page ----------------
        new Paragraph({ text: "", spacing: { before: 1200 } }),
        new Paragraph({
          children: [new TextRun({ text: "CANDIDATE SECURITY & RELIABILITY ASSESSMENT REPORT", bold: true, size: 44, color: DARK })],
          alignment: AlignmentType.CENTER,
          spacing: { after: 240 },
        }),
        new Paragraph({
          children: [new TextRun({ text: "Backend & AI Engineer — Recruitment Assignment", size: 28, color: "555555" })],
          alignment: AlignmentType.CENTER,
          spacing: { after: 100 },
        }),
        new Paragraph({
          children: [new TextRun({ text: "Prepared for: Salhakar (salhakar.com)", size: 22, color: "777777" })],
          alignment: AlignmentType.CENTER,
          spacing: { after: 480 },
        }),
        fieldLine("Candidate name", "[Your full name]"),
        fieldLine("College", "[Your college]"),
        fieldLine("Submission date", "[DD Month 2026]"),
        new Paragraph({ children: [new PageBreak()] }),

        // ---------------- Instructions box (delete before submission) ----------------
        h1("How to use this template — delete this page before you submit"),
        instructionBox([
          "1. Get Salhakar's written scope first: exact domain/subdomains, approved test accounts, and the approved time window. The guide itself says it is NOT permission to test on its own (Section 03). If you don't have that scope yet, ask the placement office / Salhakar contact before testing anything.",
          "2. Test only what is authorised. No real customer data, no destructive actions, no secret use, no scanning/DoS, no infra/DB/SSH access without separate written permission.",
          "3. Replace every [bracketed red] placeholder with your own real, verified result. Delete any 'Finding N (template)' block for an area where you found nothing, and instead keep the 'No confirmed issues were found' line for that area — never invent a finding.",
          "4. Keep one real worked finding per area you actually tested; it's fine, and expected, for several areas to end in 'no confirmed issues found' if that's genuinely what you observed.",
          "5. Fill in the AI/tools disclosure section honestly — list every AI tool, including this one, with what it helped with. The guide explicitly permits disclosed AI assistance.",
          "6. You must personally be able to explain and demonstrate every finding — don't include anything you can't defend in a follow-up conversation.",
          "7. Sign the declaration yourself at the end; export the final file as .docx or .pdf per Section 07.",
        ]),
        new Paragraph({ children: [new PageBreak()] }),

        // ---------------- Executive summary ----------------
        h1("Executive Summary"),
        fieldLine("Scope tested", "[the exact domain/subdomains/accounts you were authorised to test]"),
        fieldLine("Testing window", "[start–end date/time actually used]"),
        fieldLine("Approach", "[manual testing via browser dev tools / Postman / curl against authorised test accounts; no automated scanners used unless approved]"),
        p("Summary of results:"),
        twoColTable(
          [
            ["Critical", "[count]"], ["High", "[count]"], ["Medium", "[count]"],
            ["Low", "[count]"], ["Informational", "[count]"], ["Areas with no confirmed issues", "[count / list]"],
          ],
          ["Severity", "Count"]
        ),
        new Paragraph({ text: "", spacing: { before: 200 } }),
        p("One-paragraph overall risk posture: [2–4 sentences — the most important 1–2 findings, overall maturity observed, and anything requiring urgent attention]."),
        new Paragraph({ children: [new PageBreak()] }),

        // ---------------- Scope & methodology ----------------
        h1("Scope & Methodology"),
        h2("In scope (as authorised in writing by Salhakar)"),
        ...bulleted(["[domain/subdomain 1]", "[API environment / account(s) provided]", "[features explicitly included]"]),
        h2("Out of scope"),
        ...bulleted(["Infrastructure, databases, SSH, cloud consoles, source repositories (unless separately authorised in writing)", "Destructive actions, data modification/deletion, DoS, high-volume scanning, phishing, social engineering, third-party attacks", "Anything outside the written scope, accounts, or time window"]),
        h2("Tools used"),
        ...bulleted(["[e.g. browser DevTools, Postman/curl, manual review — list only what you actually used]"]),
        new Paragraph({ children: [new PageBreak()] }),

        // ---------------- Findings ----------------
        h1("Findings"),
        p("One entry per confirmed issue. Areas with nothing found still get an entry stating so (Section 04 of the assessment guide).", { italics: true }),
        ...REVIEW_AREAS.flatMap(([name, desc], i) => [
          ...findingTemplate(i + 1, name, desc),
          new Paragraph({ children: [new PageBreak()] }),
        ]),

        // ---------------- Severity & priority overview ----------------
        h1("Severity & Priority Overview"),
        p("List every confirmed finding here in priority order (Critical/High first). Keep the severity consistent with Section 05 of the assessment guide — do not inflate."),
        twoColTable(
          [["[Finding title]", "[Critical/High/Medium/Low/Informational]"], ["…", "…"]],
          ["Finding", "Severity"]
        ),
        new Paragraph({ children: [new PageBreak()] }),

        // ---------------- AI, tools & reference disclosure ----------------
        h1("AI, Tools & Reference Disclosure"),
        h2("AI platforms used"),
        twoColTable(
          [
            ["Claude (Anthropic) — claude.ai / Claude Code", "Used to: understand the assignment structure, draft this report template and field-by-field guidance, and suggest a standard, safe testing checklist per review area. All actual testing, evidence, and findings in this report are my own work, verified by me. [Edit this to match exactly what you used it for.]"],
            ["[Any other AI tool used]", "[Exactly how it assisted]"],
          ],
          ["Platform", "Purpose & how it assisted"]
        ),
        new Paragraph({ text: "", spacing: { before: 200 } }),
        h2("Repositories, documentation & tools"),
        twoColTable([["[name / URL]", "[purpose]"]], ["Reference", "Purpose"]),
        new Paragraph({ text: "", spacing: { before: 200 } }),
        h2("Open source repositories / libraries used"),
        twoColTable([["[name, URL, licence]", "[how adapted/integrated]"]], ["Component", "Use"]),
        new Paragraph({ text: "", spacing: { before: 200 } }),
        h2("Salhakar data disclosure"),
        fieldLine("Was any Salhakar information entered into an AI platform?", "[Yes/No — if yes, state exactly what, and confirm no confidential/real user data was uploaded]"),
        h2("Verification responsibility"),
        p("I personally verified every claim, test result and recommendation in this report, and can explain and demonstrate each finding on request."),
        new Paragraph({ children: [new PageBreak()] }),

        // ---------------- Submission checklist ----------------
        h1("Submission Checklist (Section 07 of the guide)"),
        ...bulleted([
          "Final report saved as one .docx or .pdf file",
          "Executive summary included",
          "Every finding uses the required format; areas with nothing found say so explicitly",
          "Severity & priority overview included",
          "AI, tools & reference disclosure completed and honest",
          "All credentials, tokens, personal data and confidential data redacted from evidence/screenshots",
          "Declaration below completed and signed by me personally",
        ]),
        new Paragraph({ children: [new PageBreak()] }),

        // ---------------- Candidate declaration ----------------
        h1("Candidate Declaration"),
        p("I confirm that this report reflects work I performed within the scope authorised by Salhakar. The findings and evidence are accurate to the best of my knowledge. I have disclosed all AI tools, external references and testing tools used, and I have not knowingly accessed, copied, modified or disclosed unauthorised data or systems. I understand that I may be asked to explain and demonstrate my work, and that fabricated findings or undisclosed copying may lead to disqualification."),
        new Paragraph({ text: "", spacing: { before: 200 } }),
        twoColTable([["[Your full name]", "[Your email]"], ["[Mobile number]", "[College]"], ["[Semester]", "[Date]"]], ["Field", "Value"]),
        new Paragraph({ text: "", spacing: { before: 300 } }),
        fieldLine("Signature", "[sign here personally before submitting]"),
      ],
    },
  ],
});

Packer.toBuffer(doc).then((buf) => {
  fs.writeFileSync("Salhakar_Security_Assessment_Report_TEMPLATE.docx", buf);
  console.log("Wrote Salhakar_Security_Assessment_Report_TEMPLATE.docx");
});
