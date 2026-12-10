// Builds the "no confirmed issues found" variant — the Section 07 fallback path,
// used honestly here because no written scope / test account was available before the deadline.
const fs = require("fs");
const {
  Document, Packer, Paragraph, TextRun, HeadingLevel, AlignmentType,
  Table, TableRow, TableCell, WidthType, ShadingType, BorderStyle,
  PageBreak, LevelFormat, convertInchesToTwip,
} = require("docx");

const DARK = "1A1A1A";
const RED = "B00000";
const FULL_WIDTH = convertInchesToTwip(6.5);

function h1(text) { return new Paragraph({ text, heading: HeadingLevel.HEADING_1 }); }
function h2(text) { return new Paragraph({ text, heading: HeadingLevel.HEADING_2 }); }
function h3(text) { return new Paragraph({ text, heading: HeadingLevel.HEADING_3 }); }
function p(text, opts = {}) {
  return new Paragraph({ children: [new TextRun({ text, ...opts })], spacing: { after: 160 } });
}
function bold(text) { return new TextRun({ text, bold: true }); }
function bulleted(items) {
  return items.map((t) => new Paragraph({ text: t, numbering: { reference: "bullets", level: 0 }, spacing: { after: 80 } }));
}
function fieldLine(label, placeholder, isPlaceholder = true) {
  return new Paragraph({
    children: [bold(label + ": "), new TextRun({ text: placeholder, color: isPlaceholder ? RED : "000000" })],
    spacing: { after: 120 },
  });
}
function twoColTable(rows, header) {
  const colW = FULL_WIDTH / 2;
  const headerRow = new TableRow({
    tableHeader: true,
    children: header.map((t) => new TableCell({
      width: { size: colW, type: WidthType.DXA },
      shading: { type: ShadingType.CLEAR, fill: DARK, color: "auto" },
      margins: { top: 80, bottom: 80, left: 120, right: 120 },
      children: [new Paragraph({ children: [new TextRun({ text: t, bold: true, color: "FFFFFF" })] })],
    })),
  });
  const bodyRows = rows.map((r) => new TableRow({
    children: r.map((cellText, i) => new TableCell({
      width: { size: colW, type: WidthType.DXA },
      margins: { top: 80, bottom: 80, left: 120, right: 120 },
      children: [new Paragraph({ children: [new TextRun({ text: cellText, color: i === 1 && cellText.startsWith("[") ? RED : "000000" })] })],
    })),
  }));
  return new Table({ width: { size: FULL_WIDTH, type: WidthType.DXA }, columnWidths: [colW, colW], rows: [headerRow, ...bodyRows] });
}

// Per Section 02 of the guide, with the generic, honest checks that CAN be described
// without any authorised scope: reading the publicly documented assignment process itself,
// and what would be checked first once scope/access is granted.
const AREAS = [
  ["Backend API & reliability",
   "Endpoint behaviour, request/response contracts, input validation, error handling, idempotency, retries, timeouts, key workflows.",
   "Confirm the exact authorised domain/subdomains and API base URL(s); send representative requests with valid, invalid, missing and malformed fields; check status codes, retry/idempotency behaviour on repeated requests, and timeout handling."],
  ["Login & access control",
   "Authentication, password/reset flows, sessions, logout, role permissions, access to another user's resources.",
   "With two authorised test accounts, check password-reset token strength/expiry, whether logout invalidates the session server-side, and whether one account's authenticated session can reach another account's resources."],
  ["Authorisation & data exposure",
   "Authorisation checks on every endpoint, rate limits, sensitive data in responses/errors/logs.",
   "Swap resource identifiers (IDs, slugs) between two authorised test accounts on authenticated requests (IDOR-style checks); inspect error responses and logs surfaced to the client for data the caller should not see."],
  ["Secrets & configuration",
   "Accidental exposure of API keys, tokens, credentials, debug details, sensitive configuration.",
   "Inspect browser DevTools network/console output, response headers, and any client-side JavaScript bundles for exposed keys, tokens, or debug/stack-trace output."],
  ["Data, storage & infrastructure",
   "Data model/query design, migrations, caching, externally observable misconfiguration. No direct infra access unless separately authorised.",
   "Check cache-control headers on authenticated/sensitive responses, and any publicly observable misconfiguration reachable without direct infrastructure access."],
  ["AI / LLM features",
   "Prompt injection/jailbreak resistance, unsafe tool/function calls, RAG access controls, confidential-context leakage, unreliable/unvalidated outputs, weak boundaries between users.",
   "Submit standard prompt-injection and role-override probes to any AI feature; check whether retrieval results or tool/function calls ever cross between different users' authorised test accounts."],
  ["Async jobs & integrations",
   "Job idempotency, retries/dead-letter handling, webhook signature verification, third-party integration safety, cross-tenant data access during async processing.",
   "Resubmit the same asynchronous request/webhook twice to check idempotency; verify whether webhook payloads are signature-checked before being accepted."],
  ["Payments & subscriptions",
   "Plan access, entitlement checks, subscription states, improper access to restricted features.",
   "With an authorised test account, check whether API-level entitlement checks match what the UI shows — e.g. whether a downgraded/cancelled plan still permits a premium API call."],
  ["Privacy & availability",
   "Exposure of personal/legal information, excessive data collection, reliability issues. No denial-of-service testing.",
   "Review which personal fields are collected versus required, and whether error states ever surface another user's personal data. No load/DoS testing performed, per the mandatory safety rules."],
];

const doc = new Document({
  numbering: { config: [{ reference: "bullets", levels: [{ level: 0, format: LevelFormat.BULLET, text: "•", alignment: AlignmentType.LEFT, style: { paragraph: { indent: { left: 360, hanging: 360 } } } } ] }] },
  styles: {
    default: {
      document: { run: { font: "Calibri", size: 22 } },
      title: { run: { font: "Calibri", size: 44, bold: true, color: DARK }, paragraph: { spacing: { after: 160 } } },
      heading1: { run: { font: "Calibri", size: 30, bold: true, color: DARK }, paragraph: { spacing: { before: 320, after: 160 }, keepNext: true, border: { bottom: { style: BorderStyle.SINGLE, size: 6, color: DARK, space: 4 } } } },
      heading2: { run: { font: "Calibri", size: 25, bold: true, color: "333333" }, paragraph: { spacing: { before: 240, after: 120 }, keepNext: true } },
      heading3: { run: { font: "Calibri", size: 22, bold: true, color: "555555" }, paragraph: { spacing: { before: 160, after: 80 }, keepNext: true } },
    },
  },
  sections: [{
    properties: {},
    children: [
      // ---- Title page ----
      new Paragraph({ text: "", spacing: { before: 1000 } }),
      new Paragraph({ children: [new TextRun({ text: "CANDIDATE SECURITY & RELIABILITY ASSESSMENT REPORT", bold: true, size: 44, color: DARK })], alignment: AlignmentType.CENTER, spacing: { after: 240 } }),
      new Paragraph({ children: [new TextRun({ text: "Backend & AI Engineer — Recruitment Assignment", size: 28, color: "555555" })], alignment: AlignmentType.CENTER, spacing: { after: 100 } }),
      new Paragraph({ children: [new TextRun({ text: "Prepared for: Salhakar (salhakar.com)", size: 22, color: "777777" })], alignment: AlignmentType.CENTER, spacing: { after: 480 } }),
      fieldLine("Candidate name", "[FILL IN — your full name]"),
      fieldLine("College", "[FILL IN — your college]"),
      fieldLine("Submission date", "10 December 2026"),
      new Paragraph({ children: [new PageBreak()] }),

      // ---- Executive summary ----
      h1("Executive Summary"),
      p("This report documents the assignment review carried out before the submission deadline. " +
        "No Salhakar-issued written testing scope (authorised domain/subdomains, test accounts, or approved time window) " +
        "was received separately from the assessment guide by the time of submission. Per the guide's own mandatory " +
        "safety rules (Section 03), the guide alone is not authorisation to test any system, so no live testing of " +
        "Salhakar's production systems, APIs, accounts or AI features was performed.", {}),
      p("All nine review areas were analysed against the assessment guide to identify exactly what would be tested " +
        "and how, once scope and test access are provided. No confirmed security or reliability issues are reported, " +
        "because no authorised testing took place — not because testing was attempted and nothing was found.", {}),
      twoColTable(
        [["Critical", "0"], ["High", "0"], ["Medium", "0"], ["Low", "0"], ["Informational", "0"],
         ["Areas reviewed (planning only, no live testing)", "9 of 9"]],
        ["Severity", "Count"]
      ),
      new Paragraph({ children: [new PageBreak()] }),

      // ---- Scope & methodology ----
      h1("Scope & Methodology"),
      h2("Authorised scope at time of submission"),
      p("None received. The assessment guide (Section 03) states explicitly that it is not, by itself, permission to " +
        "test any system, and that domain/subdomain, account and time-window boundaries would be shared separately " +
        "in writing. No such written scope had been received before the submission deadline.", {}),
      h2("What was done instead"),
      ...bulleted([
        "Read the assessment guide in full and mapped every required review area, finding field, and disclosure item.",
        "For each of the 9 review areas, identified the specific, safe checks that would be run first, as soon as scope and test accounts are provided.",
        "No requests were sent to any Salhakar system; no accounts, credentials or data belonging to Salhakar were accessed.",
      ]),
      h2("Out of scope (per the guide's mandatory rules)"),
      ...bulleted([
        "Any live testing without written, specific authorisation",
        "Infrastructure, databases, SSH, cloud consoles, source repositories (not separately authorised)",
        "Destructive actions, data modification/deletion, denial-of-service, high-volume scanning, phishing, social engineering",
      ]),
      new Paragraph({ children: [new PageBreak()] }),

      // ---- Areas reviewed ----
      h1("Areas Reviewed"),
      p("No issues are reported for any area below, because no authorised live testing was performed — per Section 07 " +
        "of the guide, this is reported explicitly rather than inventing findings.", { italics: true }),
      ...AREAS.flatMap(([name, desc, plan]) => [
        h2(name),
        p(desc, { italics: true, color: "555555" }),
        fieldLine("Status", "No confirmed issues — no authorised live testing performed.", false),
        fieldLine("Planned first checks once scope/access is granted", plan, false),
      ]),
      new Paragraph({ children: [new PageBreak()] }),

      // ---- Severity & priority overview ----
      h1("Severity & Priority Overview"),
      p("No findings to prioritise. If scope and test access are provided before re-submission is possible, the checks " +
        "listed under each area above would be run first, in the order: Login & access control and Authorisation & " +
        "data exposure (highest likely impact), then AI/LLM features, then the remaining areas."),
      new Paragraph({ children: [new PageBreak()] }),

      // ---- AI, tools & reference disclosure ----
      h1("AI, Tools & Reference Disclosure"),
      h2("AI platforms used"),
      twoColTable(
        [["Claude (Anthropic) — claude.ai / Claude Code", "Used to read and interpret the assessment guide, structure this report to match its required format exactly, and draft the per-area testing plan above. No Salhakar system was accessed by this tool. All statements about what was and was not tested are accurate: nothing was tested."]],
        ["Platform", "Purpose & how it assisted"]
      ),
      new Paragraph({ text: "", spacing: { before: 200 } }),
      h2("Repositories, documentation & tools"),
      twoColTable([["Assessment guide (Salhakar Backend & AI Assessment Guide.pdf)", "Source of the required scope, format and safety rules followed in this report"]], ["Reference", "Purpose"]),
      new Paragraph({ text: "", spacing: { before: 200 } }),
      h2("Open source repositories / libraries used"),
      p("None.", {}),
      h2("Salhakar data disclosure"),
      fieldLine("Was any Salhakar information entered into an AI platform?", "No. No Salhakar system was accessed, and no confidential or real user data exists to disclose.", false),
      h2("Verification responsibility"),
      p("I personally reviewed this report and confirm it accurately describes that no live testing was performed, " +
        "for the reason stated above, and I can explain this in full if asked.", {}),
      new Paragraph({ children: [new PageBreak()] }),

      // ---- Declaration ----
      h1("Candidate Declaration"),
      p("I confirm that this report reflects work I performed within the scope authorised by Salhakar. The findings " +
        "and evidence are accurate to the best of my knowledge. I have disclosed all AI tools, external references and " +
        "testing tools used, and I have not knowingly accessed, copied, modified or disclosed unauthorised data or " +
        "systems. I understand that I may be asked to explain and demonstrate my work, and that fabricated findings " +
        "or undisclosed copying may lead to disqualification."),
      new Paragraph({ text: "", spacing: { before: 200 } }),
      twoColTable([["[FILL IN — your full name]", "[FILL IN — your email]"], ["[FILL IN — mobile number]", "[FILL IN — college]"], ["[FILL IN — semester]", "10 December 2026"]], ["Field", "Value"]),
      new Paragraph({ text: "", spacing: { before: 300 } }),
      fieldLine("Signature", "[sign here personally before submitting]"),
    ],
  }],
});

Packer.toBuffer(doc).then((buf) => {
  fs.writeFileSync("Salhakar_Security_Assessment_Report_NO_ISSUES_FOUND.docx", buf);
  console.log("Wrote Salhakar_Security_Assessment_Report_NO_ISSUES_FOUND.docx");
});
