/* global Office, Word */

const REDACTED = "[REDACTED]";
const CONFIDENTIAL_TEXT = "CONFIDENTIAL DOCUMENT";

/* =========================
   Detection regexes (JS)
   ========================= */
const EMAIL_RE = /\b[A-Z0-9._%+-]+@[A-Z0-9.-]+\.[A-Z]{2,}\b/gi;
const PHONE_RE =
  /(?:\+?1[\s.\-]?)?(?:\(\s*\d{3}\s*\)|\d{3})[\s.\-]?\d{3}[\s.\-]?\d{4}\b/g;
const SSN_RE = /\b\d{3}-\d{2}-\d{4}\b/g;
const CC_RE = /\b\d{4}-\d{4}-\d{4}-\d{4}\b/g;
const DOB_RE = /\b\d{1,2}[\/-]\d{1,2}[\/-]\d{2,4}\b/g;
const EMP_RE = /\bEMP-\d{4}-\d{3,}\b/gi;
const MRN_RE = /\bMRN-\d{3,}\b/gi;
const INS_RE = /\bINS-\d{3,}\b/gi;

/* =========================
   Word wildcard patterns
   (fixes table/run issues)
   ========================= */
const WILDCARDS = [
  "\\([0-9]{3}\\)[ ]{0,3}[0-9]{3}-[0-9]{4}",
  "[0-9]{3}-[0-9]{3}-[0-9]{4}",
  "[0-9]{3}.[0-9]{3}.[0-9]{4}",
  "[0-9]{3}-[0-9]{2}-[0-9]{4}",
  "[0-9]{4}-[0-9]{4}-[0-9]{4}-[0-9]{4}",
  "[0-9]{1,2}/[0-9]{1,2}/[0-9]{2,4}",
  "[0-9]{1,2}-[0-9]{1,2}-[0-9]{2,4}",
  "EMP-[0-9]{4}-[0-9]{3,}",
  "MRN-[0-9]{3,}",
  "INS-[0-9]{3,}"
];

/* =========================
   UI bootstrap
   ========================= */
Office.onReady((info) => {
  const root = document.getElementById("app-body") || document.body;

  if (info.host !== Office.HostType.Word) {
    root.innerHTML = "<p>Open this add-in in Microsoft Word.</p>";
    return;
  }

  root.innerHTML = `
    <div style="font-family:Segoe UI; padding:14px; max-width:460px">
      <h2>Doco Challenge</h2>

      <label>
        <input id="showReport" type="checkbox" />
        Show redaction report (counts)
      </label>

      <div style="margin:12px 0">
        <button id="run">Redact document</button>
        <button id="clear">Clear status</button>
      </div>

      <pre id="status" style="background:#f3f3f3;padding:10px"></pre>
    </div>
  `;

  document.getElementById("run")!.onclick = () => run();
  document.getElementById("clear")!.onclick = () => setStatus("");
});

/* =========================
   Helpers
   ========================= */
function wantReport(): boolean {
  return (document.getElementById("showReport") as HTMLInputElement)?.checked;
}

function setStatus(msg: string) {
  const el = document.getElementById("status");
  if (el) el.textContent = msg;
}

/* =========================
   SAFE Track Changes enable
   ========================= */
async function enableTrackChangesSafe(
  context: Word.RequestContext
): Promise<{ enabled: boolean; note?: string }> {
  if (!Office.context.requirements.isSetSupported("WordApi", "1.5")) {
    return { enabled: false, note: "WordApi 1.5 not supported" };
  }

  try {
    (context.document as any).trackRevisions = true;
    await context.sync();
    return { enabled: true };
  } catch (e: any) {
    return { enabled: false, note: "Track changes not available" };
  }
}

/* =========================
   Add Confidential Header
   ========================= */
async function addConfidentialHeader(
  context: Word.RequestContext
): Promise<"HEADER" | "BODY"> {
  try {
    const sections = context.document.sections;
    sections.load("items");
    await context.sync();

    if (sections.items.length > 0) {
      sections.items[0]
        .getHeader(Word.HeaderFooterType.primary)
        .insertText(CONFIDENTIAL_TEXT + "\n", Word.InsertLocation.start);
      await context.sync();
      return "HEADER";
    }
  } catch {}

  context.document.body.insertParagraph(
    CONFIDENTIAL_TEXT,
    Word.InsertLocation.start
  );
  await context.sync();
  return "BODY";
}

/* =========================
   Main logic
   ========================= */
async function run() {
  setStatus("Working…");

  try {
    await Word.run(async (context) => {
      const tracking = await enableTrackChangesSafe(context);
      const headerWhere = await addConfidentialHeader(context);

      const oox = context.document.body.getOoxml();
      await context.sync();

      const text = normalize(extractText(oox.value));

      const detected = [
        ...unique(text, EMAIL_RE),
        ...unique(text, PHONE_RE),
        ...unique(text, SSN_RE),
        ...unique(text, CC_RE),
        ...unique(text, DOB_RE),
        ...unique(text, EMP_RE),
        ...unique(text, MRN_RE),
        ...unique(text, INS_RE),
      ];

      let replaced = 0;

      replaced += await replaceLiteral(context, detected);
      replaced += await wildcardSweep(context);

      const trackingLine = tracking.enabled
        ? "Tracking: ON"
        : `Tracking: OFF${tracking.note ? " (" + tracking.note + ")" : ""}`;

      setStatus(
        `Done.\n${trackingLine}\nHeader added: ${headerWhere}\nTotal replacements: ${replaced}`
      );
    });
  } catch (e: any) {
    setStatus("Error: " + (e?.message ?? String(e)));
  }
}

/* =========================
   Replacement helpers
   ========================= */
async function replaceLiteral(
  context: Word.RequestContext,
  values: string[]
): Promise<number> {
  let count = 0;
  const body = context.document.body;

  for (const v of values) {
    const found = body.search(v, {
      matchCase: false,
      ignorePunct: true,
      ignoreSpace: true,
    });
    found.load("items");
    await context.sync();

    for (const r of found.items) {
      r.insertText(REDACTED, Word.InsertLocation.replace);
      count++;
    }
    await context.sync();
  }
  return count;
}

async function wildcardSweep(context: Word.RequestContext): Promise<number> {
  let count = 0;
  const body = context.document.body;

  for (const p of WILDCARDS) {
    const found = body.search(p, { matchWildcards: true });
    found.load("items");
    await context.sync();

    for (const r of found.items) {
      r.insertText(REDACTED, Word.InsertLocation.replace);
      count++;
    }
    await context.sync();
  }
  return count;
}

/* =========================
   Text extraction
   ========================= */
function extractText(ooxml: string): string {
  const out: string[] = [];
  const re = /<w:t[^>]*>(.*?)<\/w:t>/g;
  let m;
  while ((m = re.exec(ooxml))) out.push(m[1]);
  return out.join(" ");
}

function normalize(s: string): string {
  return s.replace(/\s+/g, " ").trim();
}

function unique(text: string, re: RegExp): string[] {
  const set = new Set<string>();
  let m: RegExpExecArray | null;

  // Important: reset lastIndex if re has /g
  re.lastIndex = 0;

  while ((m = re.exec(text))) {
    set.add(m[0]);
    if (m.index === re.lastIndex) re.lastIndex++; // safety for zero-length matches
  }

  return Array.from(set);
}

