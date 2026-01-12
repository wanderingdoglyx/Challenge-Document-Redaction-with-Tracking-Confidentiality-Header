/* global Office, Word */

const REDACT = "[REDACTED]";

/** Unlabeled patterns */
const EMAIL_RE = /\b[A-Z0-9._%+-]+@[A-Z0-9.-]+\.[A-Z]{2,}\b/gi;
const PHONE_RE =
  /\b(?:\+?1[\s.\-()]*)?(?:\(\s*\d{3}\s*\)|\d{3})[\s.\-()]*\d{3}[\s.\-()]*\d{4}\b/g;
const SSN_FULL_RE = /\b\d{3}[\s\-]?\d{2}[\s\-]?\d{4}\b/g;
const CREDIT_CARD_RE = /\b(?:\d[ -]*?){13,19}\b/g;

type LabeledRule = { name: string; re: RegExp };

/**
 * Labeled rules: match "<label><value>" and replace that whole match with "<label>[REDACTED]"
 * (so we preserve the label).
 */
const LABELED_RULES: LabeledRule[] = [
  // Recent order # / Order #
  { name: "order", re: /\b((?:Recent\s+)?Order\s*#?\s*[:\-]?\s*)([A-Z0-9\-]{3,})\b/gi },

  // Employee ID variants:
  // Employee ID, EmployeeID, Emp ID, EmpID, Employee Number, Employee #
  {
    name: "employee_id",
    re:
      /\b((?:Employee\s*ID|EmployeeID|Emp\s*ID|EmpID|Employee\s*Number|Employee\s*#)\s*[:\-]?\s*)([A-Z0-9\-]{3,})\b/gi
  },

  // DOB / Date of Birth
  {
    name: "dob",
    re:
      /\b((?:DOB|Date\s+of\s+Birth)\s*[:\-]?\s*)(\d{1,2}[\/\-]\d{1,2}[\/\-]\d{2,4}|\b(?:Jan|Feb|Mar|Apr|May|Jun|Jul|Aug|Sep|Sept|Oct|Nov|Dec)[a-z]*\s+\d{1,2},\s+\d{4})\b/gi
  },

  // Insurance policy number variants:
  // Insurance Policy Number, Insurance policy #, Policy Number, Policy #, Policy No., Policy ID, Member ID
  {
    name: "insurance_policy",
    re:
      /\b((?:Insurance\s*Policy(?:\s*Number)?|Insurance\s*policy\s*#?|Policy(?:\s*Number)?|Policy\s*#|Policy\s*No\.?|Policy\s*ID|Member\s*ID)\s*[:\-]?\s*)([A-Z0-9\-]{4,})\b/gi
  },

  // SSN last 4 variants
  {
    name: "ssn_last4",
    re:
      /\b((?:SSN\s*(?:last\s*4|last\s*four)\s*[:\-]?\s*)|(?:last\s+four\s+digits\s+of\s+(?:the\s+)?social\s+security\s+number\s*[:\-]?\s*))(\d{4})\b/gi
  },

  // Billing address (bounded)
  {
    name: "billing_address",
    re:
      /\b(Billing\s+Address\s*[:\-]?\s*)(.{10,160}?)(?=\s+(?:Phone|Email|DOB|Date\s+of\s+Birth|Gender|Age|Employee\s*(?:ID|Number)|Insurance|Policy|Order|SSN)\b|$)/gi
  }
];

Office.onReady(() => {
  const root = document.getElementById("app-body") || document.body;

  if (!document.getElementById("run")) {
    root.innerHTML = `
      <div style="font-family: Segoe UI, system-ui, sans-serif; padding: 14px; max-width: 520px;">
        <h2 style="margin:0 0 10px;">Document Redaction</h2>
        <button id="run"
          style="width:100%; padding:12px 14px; border-radius:10px; border:1px solid #222; background:#111; color:#fff; font-weight:600; cursor:pointer;">
          Redact & Add Header
        </button>
        <pre id="status"
          style="margin-top:12px; padding:10px 12px; border-radius:10px; background:#f3f3f3; white-space:pre-wrap;"
          aria-live="polite"></pre>
      </div>
    `;
  }

  document.getElementById("run")?.addEventListener("click", () => run());
});

async function run() {
  setStatus("Working…");

  try {
    await Word.run(async (context) => {
      const doc = context.document;

      const canTrack =
        Office.context?.requirements?.isSetSupported?.("WordApi", "1.5") ||
        Office.context?.requirements?.isSetSupported?.("WordApi", "1.4");
      if (canTrack) doc.changeTrackingMode = Word.ChangeTrackingMode.trackAll;

      // Proof marker (keep or remove as you like)
      doc.body.insertParagraph("=== RUN MARKER: add-in executed ===", Word.InsertLocation.start);

      await addConfidentialHeader(context);

      const tableStats = await redactTables(context);
      const bodyStats = await redactParagraphs(context);

      setStatus(
        `Done.\n` +
          `Table cells redacted: ${tableStats.cellsRedacted}\n` +
          `Paragraph replacements: ${bodyStats.replaced}\n` +
          `TrackChanges: ${canTrack ? "ON" : "N/A"}`
      );
    });
  } catch (e: any) {
    setStatus(`Error: ${e?.message ?? String(e)}`, true);
  }
}

/** Redact table columns: Age(1), Gender(2), Email(3), Phone(4). */
async function redactTables(context: Word.RequestContext): Promise<{ cellsRedacted: number }> {
  const tables = context.document.body.tables;
  tables.load("items");
  await context.sync();

  let cellsRedacted = 0;

  for (const table of tables.items) {
    const rows = table.rows;
    rows.load("items");
    await context.sync();

    // Start from row 1 (skip header row)
    for (let i = 1; i < rows.items.length; i++) {
      const cells = rows.items[i].cells;
      cells.load("items");
      await context.sync();

      for (const col of [1, 2, 3, 4]) {
        if (col >= cells.items.length) continue;

        const cellBody = cells.items[col].body;

        // IMPORTANT: avoid clear() to prevent "double" tracked changes
        cellBody.insertText(REDACT, Word.InsertLocation.replace);

        cellsRedacted++;
      }

      await context.sync();
    }
  }

  return { cellsRedacted };
}

/** Paragraph-by-paragraph detection + replacement (safe). */
async function redactParagraphs(context: Word.RequestContext): Promise<{ replaced: number }> {
  const paragraphs = context.document.body.paragraphs;
  paragraphs.load("items");
  await context.sync();

  for (const p of paragraphs.items) p.load("text");
  await context.sync();

  let replaced = 0;

  for (const p of paragraphs.items) {
    const text = normalize(p.text || "");
    if (!text) continue;

    // Labeled fields
    for (const rule of LABELED_RULES) {
      const matches = matchAll(rule.re, text);
      for (const m of matches) {
        const full = m[0];
        const label = m[1] ?? "";
        const replacement = `${label}${REDACT}`;

        const results = p.search(full, { matchCase: false, matchWholeWord: false });
        results.load("items");
        await context.sync();

        for (const r of results.items) {
          r.insertText(replacement, Word.InsertLocation.replace);
          replaced++;
        }
        await context.sync();
      }
    }

    // Unlabeled patterns
    replaced += await replaceAllMatchesInParagraph(context, p, text, EMAIL_RE, REDACT);
    replaced += await replaceAllMatchesInParagraph(context, p, text, PHONE_RE, REDACT);
    replaced += await replaceAllMatchesInParagraph(context, p, text, SSN_FULL_RE, REDACT);

    // Credit card (digit-length check)
    const ccMatches = unique(text.match(CREDIT_CARD_RE) ?? []);
    for (const raw of ccMatches) {
      const digits = raw.replace(/\D/g, "");
      if (digits.length < 13 || digits.length > 19) continue;

      const results = p.search(raw, { matchCase: false, matchWholeWord: false });
      results.load("items");
      await context.sync();

      for (const r of results.items) {
        r.insertText(REDACT, Word.InsertLocation.replace);
        replaced++;
      }
      await context.sync();
    }
  }

  return { replaced };
}

async function replaceAllMatchesInParagraph(
  context: Word.RequestContext,
  p: Word.Paragraph,
  text: string,
  re: RegExp,
  replacement: string
): Promise<number> {
  let count = 0;
  const matches = unique(text.match(re) ?? []);

  for (const m of matches) {
    const needle = m.trim();
    if (needle.length < 4) continue;

    const results = p.search(needle, { matchCase: false, matchWholeWord: false });
    results.load("items");
    await context.sync();

    for (const r of results.items) {
      r.insertText(replacement, Word.InsertLocation.replace);
      count++;
    }
    await context.sync();
  }

  return count;
}

async function addConfidentialHeader(context: Word.RequestContext) {
  const sections = context.document.sections;
  sections.load("items");
  await context.sync();

  for (const section of sections.items) {
    section
      .getHeader(Word.HeaderFooterType.primary)
      .insertText("CONFIDENTIAL DOCUMENT", Word.InsertLocation.start);
  }
  await context.sync();
}

function normalize(s: string): string {
  return s
    .replace(/\u00A0/g, " ")
    .replace(/[\u2010\u2011\u2012\u2013\u2014\u2212]/g, "-")
    .replace(/\s+/g, " ")
    .trim();
}

function unique(arr: string[]): string[] {
  const set = new Set<string>();
  for (const a of arr) {
    const t = a.trim();
    if (t) set.add(t);
  }
  return Array.from(set);
}

function matchAll(re: RegExp, s: string): RegExpExecArray[] {
  const out: RegExpExecArray[] = [];
  const r = new RegExp(re.source, re.flags.includes("g") ? re.flags : re.flags + "g");
  let m: RegExpExecArray | null;
  while ((m = r.exec(s)) !== null) out.push(m);
  return out;
}

function setStatus(msg: string, isError = false) {
  const el = document.getElementById("status");
  if (!el) return;
  el.textContent = msg;
  (el as HTMLElement).style.background = isError ? "#ffe8e8" : "#f3f3f3";
  (el as HTMLElement).style.color = isError ? "#8a0000" : "#111";
}
