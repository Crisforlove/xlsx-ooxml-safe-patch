// SheetKeep Zero-Destruction OOXML Inspector, Surgical Patcher & Local Security Matcher
// Works identically in Browser and Node 22+ with zero external dependencies.

import { readZip, writeZip, getEntryText, setEntryText, createTextEntry } from "./zip.mjs";

export function xmlEscape(s) {
  return String(s ?? "")
    // Characters XML 1.0 forbids would make Excel report the file as corrupt
    .replace(/[\u0000-\u0008\u000B\u000C\u000E-\u001F\uFFFE\uFFFF]/g, "")
    .replace(/&/g, "&amp;")
    .replace(/</g, "&lt;")
    .replace(/>/g, "&gt;")
    .replace(/"/g, "&quot;")
    .replace(/'/g, "&apos;");
}

export function xmlUnescape(s) {
  return String(s ?? "")
    .replace(/&#x([0-9a-f]+);/gi, (_, h) => String.fromCodePoint(parseInt(h, 16)))
    .replace(/&#(\d+);/g, (_, d) => String.fromCodePoint(Number(d)))
    .replace(/&apos;/g, "'")
    .replace(/&quot;/g, '"')
    .replace(/&gt;/g, ">")
    .replace(/&lt;/g, "<")
    .replace(/&amp;/g, "&");
}

// Attributes are matched lazily so a self-closing element (<c .../>, <row .../>) ends at its own "/>".
// A greedy match would run on to the next closing tag and swallow the neighbouring cells.
const cellPattern = () => /<c\b([^>]*?)(?:\/>|>([\s\S]*?)<\/c>)/g;
const rowPattern = () => /<row\b([^>]*?)(?:\/>|>([\s\S]*?)<\/row>)/g;
const refOf = (attrs) => (attrs.match(/(?:^|\s)r="([A-Z]+\d+)"/) || [])[1];

export function colToNum(col) {
  let n = 0;
  for (let i = 0; i < col.length; i++) n = n * 26 + (col.charCodeAt(i) - 64);
  return n;
}

export function splitCellRef(ref) {
  const m = String(ref || "").match(/^([A-Z]+)(\d+)$/);
  return m ? { col: m[1], colNum: colToNum(m[1]), row: Number(m[2]) } : null;
}

function expandRangeContains(sqref, cellRef) {
  const target = splitCellRef(cellRef);
  if (!target) return false;
  for (const part of String(sqref || "").trim().split(/\s+/)) {
    const [startRaw, endRaw] = part.split(":");
    const a = splitCellRef(startRaw);
    const b = endRaw ? splitCellRef(endRaw) : a;
    if (!a || !b) continue;
    if (
      target.colNum >= a.colNum &&
      target.colNum <= b.colNum &&
      target.row >= a.row &&
      target.row <= b.row
    ) {
      return true;
    }
  }
  return false;
}

function parseSharedStrings(xml) {
  if (!xml) return [];
  const out = [];
  const siRe = /<si\b[^>]*>([\s\S]*?)<\/si>/g;
  let m;
  while ((m = siRe.exec(xml))) {
    let text = "";
    const tRe = /<t\b[^>]*>([\s\S]*?)<\/t>/g;
    let tm;
    while ((tm = tRe.exec(m[1]))) text += xmlUnescape(tm[1]);
    out.push(text);
  }
  return out;
}

function parseWorkbookSheets(wbXml, relsXml) {
  const relMap = new Map();
  const relRe = /<Relationship\b[^>]*Id="([^"]+)"[^>]*Target="([^"]+)"/g;
  let rm;
  while ((rm = relRe.exec(relsXml || ""))) {
    let target = rm[2].replace(/^\/+/, "");
    if (!target.startsWith("xl/")) target = `xl/${target}`;
    relMap.set(rm[1], target);
  }
  // Also handle reversed attribute order Target before Id
  const relRe2 = /<Relationship\b[^>]*Target="([^"]+)"[^>]*Id="([^"]+)"/g;
  while ((rm = relRe2.exec(relsXml || ""))) {
    if (!relMap.has(rm[2])) {
      let target = rm[1].replace(/^\/+/, "");
      if (!target.startsWith("xl/")) target = `xl/${target}`;
      relMap.set(rm[2], target);
    }
  }

  const sheets = [];
  const shRe = /<sheet\b([^>]*?)\/>/g;
  let sm;
  while ((sm = shRe.exec(wbXml || ""))) {
    const attrs = sm[1];
    const name = xmlUnescape((attrs.match(/\bname="([^"]+)"/) || [])[1] || "Sheet");
    const rId = (attrs.match(/\br:id="([^"]+)"/) || [])[1] || "";
    const state = (attrs.match(/\bstate="([^"]+)"/) || [])[1] || "visible";
    const path = relMap.get(rId) || "";
    if (path) sheets.push({ name, rId, state, path, hidden: state !== "visible" });
  }
  return sheets;
}

function parseDataValidations(sheetXml, resolveList) {
  const list = [];
  const add = (attrs, sqref, formula) => {
    const type = (attrs.match(/\btype="([^"]+)"/) || [])[1] || "";
    const formula1 = xmlUnescape(formula).trim();
    let options = [];
    if (type === "list") {
      options = /^".*"$/s.test(formula1)
        ? formula1.slice(1, -1).split(",").map((s) => s.trim()).filter(Boolean)
        : resolveList(formula1);
    }
    list.push({ type, sqref, formula1, options });
  };
  let m;
  const dvRe = /<dataValidation\b([^>]*?)(?:\/>|>([\s\S]*?)<\/dataValidation>)/g;
  while ((m = dvRe.exec(sheetXml))) {
    const f1 = ((m[2] || "").match(/<formula1>([\s\S]*?)<\/formula1>/) || [])[1] || "";
    add(m[1], (m[1].match(/\bsqref="([^"]+)"/) || [])[1] || "", f1);
  }
  // Excel 2010+ stores lists that point at another sheet in an extension block
  const x14Re = /<x14:dataValidation\b([^>]*?)>([\s\S]*?)<\/x14:dataValidation>/g;
  while ((m = x14Re.exec(sheetXml))) {
    const f1 = (m[2].match(/<x14:formula1>\s*<xm:f>([\s\S]*?)<\/xm:f>/) || [])[1] || "";
    add(m[1], (m[2].match(/<xm:sqref>([\s\S]*?)<\/xm:sqref>/) || [])[1] || "", f1);
  }
  return list;
}

function parseDefinedNames(wbXml) {
  const names = new Map();
  const re = /<definedName\b([^>]*?)>([\s\S]*?)<\/definedName>/g;
  let m;
  while ((m = re.exec(wbXml))) {
    const name = (m[1].match(/(?:^|\s)name="([^"]+)"/) || [])[1];
    if (name) names.set(xmlUnescape(name).toLowerCase(), xmlUnescape(m[2]).trim());
  }
  return names;
}

// Resolves Sheet!$A$1:$A$4, $A$1:$A$4 or a named range to its values. Returns [] when it cannot (e.g. INDIRECT).
function resolveListRange(formula, ownSheet, rowsBySheet, definedNames) {
  const f = String(formula || "").replace(/^=/, "").trim();
  const target = definedNames.get(f.toLowerCase()) || f;
  const m = target.match(/^(?:(?:'((?:[^']|'')+)'|([^'!:()]+))!)?\$?([A-Z]{1,3})\$?(\d+)(?::\$?([A-Z]{1,3})\$?(\d+))?$/);
  if (!m) return [];
  const rows = rowsBySheet.get((m[1] ? m[1].replace(/''/g, "'") : m[2] || ownSheet).toLowerCase());
  if (!rows) return [];
  const [c1, r1] = [colToNum(m[3]), Number(m[4])];
  const [c2, r2] = [m[5] ? colToNum(m[5]) : c1, m[6] ? Number(m[6]) : r1];
  const out = [];
  for (const [rowNum, cells] of [...rows.entries()].sort((a, b) => a[0] - b[0])) {
    if (rowNum < r1 || rowNum > r2) continue;
    for (const cell of cells.values()) {
      const n = colToNum(cell.col);
      if (n >= c1 && n <= c2 && cell.value.trim()) out.push(cell.value.trim());
    }
  }
  return [...new Set(out)];
}

function parseSheetCells(sheetXml, sharedStrings) {
  const rows = new Map();
  let formulaCount = 0;
  const rowRe = rowPattern();
  let rm;
  while ((rm = rowRe.exec(sheetXml))) {
    const rAttr = (rm[1].match(/\br="(\d+)"/) || [])[1];
    const rowNum = Number(rAttr || 0);
    if (!rowNum) continue;
    const cells = new Map();
    const cellRe = cellPattern();
    let cm;
    while ((cm = cellRe.exec(rm[2] || ""))) {
      const cAttrs = cm[1];
      const cBody = cm[2] || "";
      const ref = refOf(cAttrs);
      if (!ref) continue;
      const type = (cAttrs.match(/\bt="([^"]+)"/) || [])[1] || "";
      const style = (cAttrs.match(/\bs="([^"]+)"/) || [])[1] || null;
      const hasFormula = /<f\b/.test(cBody);
      if (hasFormula) formulaCount++;

      let value = "";
      if (type === "s") {
        const idx = Number((cBody.match(/<v>(\d+)<\/v>/) || [])[1]);
        value = Number.isFinite(idx) ? (sharedStrings[idx] ?? "") : "";
      } else if (type === "inlineStr") {
        const tRe = /<t\b[^>]*>([\s\S]*?)<\/t>/g;
        let tm;
        while ((tm = tRe.exec(cBody))) value += xmlUnescape(tm[1]);
      } else {
        const vm = cBody.match(/<v>([\s\S]*?)<\/v>/);
        if (vm) value = xmlUnescape(vm[1]);
      }
      const parsed = splitCellRef(ref);
      cells.set(parsed.col, { ref, col: parsed.col, row: rowNum, type, style, value, hasFormula });
    }
    rows.set(rowNum, cells);
  }
  return { rows, formulaCount };
}

function detectColumns(rows) {
  const qWords = /\b(question|control|requirement|inquiry|item|prompt|assessment)\b/i;
  const idWords = /\b(id|ids|no|num|number|ref|reference|domain|category|title|owner|ownership)\b|#/i;
  const aWords = /\b(response|answer|status|compliant|compliance|yes\/no|selection)\b/i;
  const nWords = /\b(notes?|evidence|comments?|details|explanation|remarks|justification|description|additional information)\b/i;

  const sorted = [...rows.entries()].sort((a, b) => a[0] - b[0]);
  for (const [rowNum, cells] of sorted.slice(0, 25)) {
    const heads = [...cells.values()].filter((c) => c.value.trim());
    const asks = heads.filter((c) => qWords.test(c.value));
    if (!asks.length) continue;
    // "Question ID" and "Control Domain" also contain question words. Prefer the column that holds the sentences.
    const avgLength = (col) => {
      const texts = sorted.filter(([n]) => n > rowNum).map(([, c]) => (c.get(col)?.value || "").trim()).filter(Boolean);
      return texts.length ? texts.reduce((n, t) => n + t.length, 0) / texts.length : 0;
    };
    const rank = (c) => (/question/i.test(c.value) ? 2 : 0) + (idWords.test(c.value) ? -3 : 0);
    const q = asks.sort((a, b) => rank(b) - rank(a) || avgLength(b.col) - avgLength(a.col))[0];
    const a = heads.find((c) => c.col !== q.col && aWords.test(c.value) && !idWords.test(c.value));
    if (!a) continue;
    const n = heads.find((c) => c.col !== q.col && c.col !== a.col && nWords.test(c.value) && !qWords.test(c.value));
    return { headerRow: rowNum, questionCol: q.col, answerCol: a.col, notesCol: n ? n.col : null };
  }
  return null;
}

export async function inspectXlsx(buffer) {
  const entries = await readZip(buffer);
  const byName = new Map(entries.map((e) => [e.name, e]));
  const wbEntry = byName.get("xl/workbook.xml");
  const relsEntry = byName.get("xl/_rels/workbook.xml.rels");
  if (!wbEntry) throw new Error("Not a valid .xlsx workbook (missing xl/workbook.xml)");

  const wbXml = await getEntryText(wbEntry);
  const relsXml = relsEntry ? await getEntryText(relsEntry) : "";
  const ssEntry = byName.get("xl/sharedStrings.xml");
  const sharedStrings = ssEntry ? parseSharedStrings(await getEntryText(ssEntry)) : [];

  const sheetsMeta = parseWorkbookSheets(wbXml, relsXml);
  const definedNames = parseDefinedNames(wbXml);
  const parsedSheets = [];
  const rowsBySheet = new Map();
  for (const meta of sheetsMeta) {
    const entry = byName.get(meta.path);
    if (!entry) continue;
    const xml = await getEntryText(entry);
    const parsed = parseSheetCells(xml, sharedStrings);
    rowsBySheet.set(meta.name.toLowerCase(), parsed.rows);
    parsedSheets.push({ s: meta, xml, ...parsed });
  }

  const sheetReports = [];
  const allQuestions = [];
  let totalValidations = 0;
  let totalMerges = 0;
  let totalFormulas = 0;
  let hiddenSheets = 0;

  for (const { s, xml, rows, formulaCount } of parsedSheets) {
    const validations = parseDataValidations(xml, (f) => resolveListRange(f, s.name, rowsBySheet, definedNames));
    const mergeCount = (xml.match(/<mergeCell\b/g) || []).length;

    totalValidations += validations.length;
    totalMerges += mergeCount;
    totalFormulas += formulaCount;
    if (s.hidden) hiddenSheets++;

    const cols = s.hidden ? null : detectColumns(rows);
    const sheetQuestions = [];

    if (cols) {
      for (const [rowNum, cells] of [...rows.entries()].sort((a, b) => a[0] - b[0])) {
        if (rowNum <= cols.headerRow) continue;
        const qCell = cells.get(cols.questionCol);
        const qText = (qCell?.value || "").trim();
        if (qText.length < 12) continue;
        const aCell = cells.get(cols.answerCol);
        const nCell = cols.notesCol ? cells.get(cols.notesCol) : null;
        if (aCell?.hasFormula) continue; // never overwrite formula cells

        const answerRef = `${cols.answerCol}${rowNum}`;
        const notesRef = cols.notesCol && !nCell?.hasFormula ? `${cols.notesCol}${rowNum}` : null;
        const dv = validations.find((v) => expandRangeContains(v.sqref, answerRef));

        const qItem = {
          id: `${s.name}!${answerRef}`,
          sheetName: s.name,
          sheetPath: s.path,
          row: rowNum,
          questionRef: `${cols.questionCol}${rowNum}`,
          answerRef,
          notesRef,
          question: qText,
          existingAnswer: (aCell?.value || "").trim(),
          existingNotes: (nCell?.value || "").trim(),
          dropdownOptions: dv?.options || [],
          // A list we could not read (e.g. INDIRECT): the answer must be typed by a person
          dropdownUnresolved: dv?.type === "list" && !dv.options.length,
        };
        sheetQuestions.push(qItem);
        allQuestions.push(qItem);
      }
    }

    sheetReports.push({
      name: s.name,
      path: s.path,
      hidden: s.hidden,
      validations: validations.length,
      merges: mergeCount,
      formulas: formulaCount,
      detectedColumns: cols,
      questionCount: sheetQuestions.length,
    });
  }

  const unanswered = allQuestions.filter((q) => !q.existingAnswer).length;
  const estHoursSaved = Number((unanswered * 0.07).toFixed(1)); // ~4.2 min/question

  return {
    entries,
    sheets: sheetReports,
    summary: {
      sheetCount: sheetReports.length,
      hiddenSheets,
      totalQuestions: allQuestions.length,
      unansweredQuestions: unanswered,
      dataValidations: totalValidations,
      mergedCells: totalMerges,
      formulaCells: totalFormulas,
      estHoursSaved,
    },
    questions: allQuestions,
  };
}

// Surgical cell patcher: replaces or inserts ONLY target cells using inlineStr,
// preserving existing `s="..."` style attributes and leaving EVERY other XML structure byte-identical.
export function patchSheetXml(sheetXml, patches) {
  const byRow = new Map();
  for (const p of patches) {
    const parsed = splitCellRef(p.ref);
    if (!parsed) continue;
    if (!byRow.has(parsed.row)) byRow.set(parsed.row, []);
    byRow.get(parsed.row).push({ ...parsed, ref: p.ref, value: String(p.value ?? "") });
  }
  if (!byRow.size) return sheetXml;

  const cellXml = (ref, styleAttr, value) => {
    const space = /^\s|\s$|\n/.test(value) ? ' xml:space="preserve"' : "";
    return `<c r="${ref}"${styleAttr} t="inlineStr"><is><t${space}>${xmlEscape(value)}</t></is></c>`;
  };

  return sheetXml.replace(rowPattern(), (full, rowAttrs, rowInner = "") => {
    const rNum = Number((rowAttrs.match(/(?:^|\s)r="(\d+)"/) || [])[1] || 0);
    const rowPatches = byRow.get(rNum);
    if (!rowPatches) return full;

    const pending = new Map(rowPatches.map((p) => [p.ref, p]));
    const insertBefore = (colNum) => {
      const ready = [...pending.values()].filter((p) => p.colNum < colNum).sort((a, b) => a.colNum - b.colNum);
      for (const p of ready) pending.delete(p.ref);
      return ready.map((p) => cellXml(p.ref, "", p.value)).join("");
    };

    // Columns that already have a cell are replaced in place; only the rest are inserted
    const present = new Set([...rowInner.matchAll(cellPattern())].map((m) => refOf(m[1])));
    const replacements = new Map([...pending].filter(([ref]) => present.has(ref)));
    for (const ref of replacements.keys()) pending.delete(ref);

    const inner = rowInner.replace(cellPattern(), (cell, attrs, body) => {
      const ref = refOf(attrs);
      const pos = splitCellRef(ref);
      const before = pos ? insertBefore(pos.colNum) : "";
      const patch = replacements.get(ref);
      if (!patch || /<f\b/.test(body || "")) return before + cell; // formula cells are never overwritten
      const style = attrs.match(/(?:^|\s)s="([^"]+)"/);
      return before + cellXml(ref, style ? ` s="${style[1]}"` : "", patch.value);
    });
    return `<row${rowAttrs}>${inner}${insertBefore(Infinity)}</row>`;
  });
}

// Asks Excel to recalculate on open, so scorecards count the new answers instead of showing cached totals.
export function requestRecalculation(wbXml) {
  if (/<calcPr\b/.test(wbXml)) {
    return wbXml.replace(/<calcPr\b([^>]*?)(\/?)>/, (_, attrs, slash) =>
      `<calcPr${attrs.replace(/\s+fullCalcOnLoad="[^"]*"/, "").trimEnd()} fullCalcOnLoad="1"${slash}>`);
  }
  const anchor = ["</definedNames>", "</externalReferences>", "</functionGroups>", "</sheets>"].find((t) => wbXml.includes(t));
  return anchor ? wbXml.replace(anchor, () => `${anchor}<calcPr fullCalcOnLoad="1"/>`) : wbXml;
}

export async function patchXlsx(buffer, patchesBySheetPath) {
  const entries = await readZip(buffer);
  let changed = false;
  for (const entry of entries) {
    const patches = patchesBySheetPath[entry.name];
    if (!patches || !patches.length) continue;
    const origXml = await getEntryText(entry);
    const patchedXml = patchSheetXml(origXml, patches);
    if (patchedXml === origXml) continue;
    setEntryText(entry, patchedXml);
    changed = true;
  }
  const wb = changed && entries.find((e) => e.name === "xl/workbook.xml");
  if (wb) setEntryText(wb, requestRecalculation(await getEntryText(wb)));
  return writeZip(entries);
}

// Sample B2B Security Profile (18 common SOC 2 / SIG Lite / CAIQ topics).
// These are EXAMPLE answers. An entry counts as your answer only after you set "confirmed": true on it.
export const DEFAULT_SECURITY_PROFILE = [
  {
    id: "enc-transit",
    confirmed: false,
    keywords: ["transit", "tls", "https", "ssl", "transport", "in-transit"],
    status: "Yes",
    answer: "All data in transit is encrypted using TLS 1.3 (minimum TLS 1.2) with HSTS enabled across all public and internal endpoints.",
  },
  {
    id: "enc-rest",
    confirmed: false,
    keywords: ["at rest", "aes", "storage encryption", "database encryption", "disk encryption", "kms"],
    status: "Yes",
    answer: "Customer data at rest is encrypted using AES-256 via cloud provider-managed KMS keys with automated annual key rotation.",
  },
  {
    id: "mfa-sso",
    confirmed: false,
    keywords: ["mfa", "multi-factor", "2fa", "sso", "saml", "oidc", "single sign-on", "authentication"],
    status: "Yes",
    answer: "MFA is enforced for 100% of employee production and source-code access; customer accounts support SSO (SAML 2.0 / OIDC) and TOTP MFA.",
  },
  {
    id: "rbac",
    confirmed: false,
    keywords: ["rbac", "role-based", "least privilege", "access control", "quarterly access", "provisioning"],
    status: "Yes",
    answer: "Production access follows strict least-privilege RBAC and is reviewed quarterly; offboarded accounts are revoked within 24 hours.",
  },
  {
    id: "soc2",
    confirmed: false,
    keywords: ["soc 2", "soc2", "iso 27001", "audit report", "certification", "attestation"],
    status: "Partial",
    answer: "Controls are aligned with SOC 2 Type II trust services criteria; formal audit readiness documentation is available under NDA upon request.",
  },
  {
    id: "pentest",
    confirmed: false,
    keywords: ["penetration test", "penetration testing", "pentest", "pentesting", "ethical hack", "third-party security test"],
    status: "Yes",
    answer: "Independent third-party penetration testing is performed annually on web applications and APIs; critical findings are remediated within 7 days.",
  },
  {
    id: "vuln-scan",
    confirmed: false,
    keywords: ["vulnerability", "sca", "sast", "dast", "dependabot", "cve", "patching", "patch management"],
    status: "Yes",
    answer: "Automated SAST and dependency scanning run on every pull request. Critical CVEs are patched within 72 hours and High within 14 days.",
  },
  {
    id: "backup-dr",
    confirmed: false,
    keywords: ["backup", "disaster recovery", "rpo", "rto", "business continuity", "failover", "restore"],
    status: "Yes",
    answer: "Automated encrypted daily backups run with point-in-time recovery (RPO <= 1 hour, RTO <= 4 hours) and semi-annual restore drills.",
  },
  {
    id: "incident-response",
    confirmed: false,
    keywords: ["incident response", "breach", "notification", "72 hours", "security incident", "post-mortem"],
    status: "Yes",
    answer: "We maintain a documented Incident Response Plan and notify affected customers within 72 hours of confirming any security breach involving customer data.",
  },
  {
    id: "logging-siem",
    confirmed: false,
    keywords: ["audit log", "logging", "siem", "monitoring", "alerting", "retention"],
    status: "Yes",
    answer: "Centralized, tamper-evident audit and security logs are retained for at least 365 days with real-time anomaly alerting.",
  },
  {
    id: "sdlc",
    confirmed: false,
    keywords: ["sdlc", "code review", "peer review", "change management", "ci/cd", "staging"],
    status: "Yes",
    answer: "All production changes require peer code review, automated test gates, and separate staging verification prior to deployment.",
  },
  {
    id: "gdpr-dpa",
    confirmed: false,
    keywords: ["gdpr", "ccpa", "dpa", "data processing", "privacy", "data subject", "subprocessor"],
    status: "Yes",
    answer: "We execute standard GDPR/CCPA Data Processing Agreements (DPAs), publish our subprocessor list, and honor deletion requests within 30 days.",
  },
  {
    id: "data-deletion",
    confirmed: false,
    keywords: ["deletion", "retention", "offboarding", "contract termination", "purge", "return of data"],
    status: "Yes",
    answer: "Upon contract termination or written request, customer data is exported on demand and cryptographically purged from primary stores within 30 days.",
  },
  {
    id: "tenant-isolation",
    confirmed: false,
    keywords: ["multi-tenant", "isolation", "segregation", "logical separation", "cross-tenant"],
    status: "Yes",
    answer: "Logical tenant isolation is enforced at the query and authorization layer on every request, backed by automated cross-tenant access tests.",
  },
  {
    id: "endpoint-security",
    confirmed: false,
    keywords: ["endpoint", "mdm", "disk encryption", "filevault", "workstation", "laptop"],
    status: "Yes",
    answer: "All company workstations enforce full-disk encryption, automatic screen lock, EDR/malware protection, and OS patch compliance.",
  },
  {
    id: "hr-training",
    confirmed: false,
    keywords: ["background check", "security awareness", "training", "onboarding", "confidentiality", "nda", "ndas"],
    status: "Yes",
    answer: "All staff sign confidentiality agreements at hire, undergo background verification where permitted by law, and complete annual security awareness training.",
  },
  {
    id: "network-firewall",
    confirmed: false,
    keywords: ["firewall", "waf", "ddos", "network segmentation", "vpc", "rate limit"],
    status: "Yes",
    answer: "Edge WAF, DDoS mitigation, and strict rate limiting protect all public APIs; internal databases are inaccessible from the public internet.",
  },
  {
    id: "secrets-mgmt",
    confirmed: false,
    keywords: ["secrets", "api key", "api keys", "credentials", "vault", "hardcoded", "rotation"],
    status: "Yes",
    answer: "Secrets are stored in encrypted secret managers (never committed to Git), scanned in CI, and rotated on schedule or upon personnel changes.",
  },
];

// Picks the option that means the same as the profile status. Returns "" when none does: a wrong
// pick would be a false statement to the customer, so it is left for a person.
function matchDropdownOption(desired, options) {
  const want = String(desired || "").trim().toLowerCase();
  const exact = options.find((o) => o.toLowerCase() === want);
  if (exact) return exact;
  const same = {
    yes: /^(y|yes\b.*|fully (implemented|compliant|in place|met)|implemented|compliant|in place)$/i,
    partial: /^(partial(ly)?\b.*|partly\b.*|in progress)$/i,
    no: /^(n|no|not (implemented|compliant|in place|met)|non-compliant)$/i,
    "n/a": /^(na|n\.a\.|not applicable)$/i,
  }[want];
  const hits = same ? options.filter((o) => same.test(o)) : [];
  return hits.length === 1 ? hits[0] : "";
}

// Never draft a status when "Yes" is the worrying answer, when the question is about company history,
// or when it is about buildings (the sample profile only covers systems).
const NEEDS_HUMAN =
  /\b(have|has|had)\b.{0,60}\b(experienced|suffered|occurred|been breached|fined|litigation)\b|\bhad\b.{0,40}\b(breach(es)?|incidents?)\b|\b(past|last|previous|prior)\s+(\d+|twelve|six|two|three|five|few)?\s*(months?|years?)\b|\bany\b.{0,40}\b(breach(es)?|incidents?|exceptions?|findings|lawsuits?)\b|\b(hard-?coded|plain-?text|clear-?text|unencrypted|without|shared accounts?|default passwords?)\b|\bphysical(ly)?\b|\b(secure|restricted) areas?\b|\b(data cent(er|re)|office)s?\b/i;
const SAFE_CONTRAST = /\b(rather than|instead of|and not|prohibit\w*|prevent\w*|avoid\w*|never|free of)\b/i;

function escapeRegExp(s) {
  return s.replace(/[.*+?^${}()|[\]\\]/g, "\\$&");
}

function hasKeyword(text, kw) {
  const re = new RegExp(`(?:^|[^a-z0-9])${escapeRegExp(kw.toLowerCase())}s?(?:$|[^a-z0-9])`);
  return re.test(text);
}

export function matchQuestionsOffline(questions, profile = DEFAULT_SECURITY_PROFILE) {
  return questions.map((q) => {
    const text = q.question.toLowerCase();
    let best = null;
    let bestScore = 0;

    for (const item of profile) {
      let hits = 0;
      for (const kw of item.keywords) {
        if (hasKeyword(text, kw)) hits += kw.includes(" ") ? 2 : 1;
      }
      const score = Math.min(1, hits / 2.2);
      if (score > bestScore) {
        bestScore = score;
        best = item;
      }
    }

    // Never replace something the customer or a colleague already filled in
    if (q.existingAnswer) {
      return {
        ...q,
        proposedAnswer: q.existingAnswer,
        proposedNotes: q.existingNotes || "",
        confidence: "ALREADY FILLED",
        score: 0,
        sourceId: null,
      };
    }

    if (!best || bestScore < 0.35) {
      return {
        ...q,
        proposedAnswer: "",
        proposedNotes: q.existingNotes || "",
        confidence: "UNANSWERED",
        score: 0,
        sourceId: null,
      };
    }

    const needsHuman = NEEDS_HUMAN.test(q.question) && !SAFE_CONTRAST.test(q.question);
    let proposedAnswer = "";
    if (!needsHuman && !q.dropdownUnresolved) {
      if (q.dropdownOptions.length) proposedAnswer = matchDropdownOption(best.status, q.dropdownOptions);
      else proposedAnswer = q.notesRef ? best.status : best.answer;
    }
    const proposedNotes = q.existingNotes || (q.notesRef && !needsHuman ? best.answer : "");
    const sure = best.confirmed === true && proposedAnswer && bestScore >= 0.65;

    return {
      ...q,
      proposedAnswer,
      proposedNotes,
      confidence: sure ? "AUTO-FILLED" : "NEEDS REVIEW",
      score: Number(bestScore.toFixed(2)),
      sourceId: best.id,
    };
  });
}

// Builds a realistic 2-sheet SIG Lite / CAIQ style .xlsx with dataValidations, mergeCells, styles & a hidden Scorecard formula tab
export async function buildSampleSigLiteXlsx() {
  const sampleQuestions = [
    ["SEC-01", "Is all customer data encrypted in transit using TLS 1.2 or higher?"],
    ["SEC-02", "Is customer data encrypted at rest using AES-256 or stronger storage encryption?"],
    ["SEC-03", "Do you enforce MFA / multi-factor authentication for employee production access and support SSO?"],
    ["SEC-04", "Is role-based access control (RBAC) and least privilege reviewed on a quarterly cadence?"],
    ["SEC-05", "Do you maintain a current SOC 2 Type II or ISO 27001 attestation report?"],
    ["SEC-06", "Do you conduct independent annual third-party penetration testing?"],
    ["SEC-07", "Do you run automated vulnerability scanning (SAST/SCA) and enforce CVE patch management SLAs?"],
    ["SEC-08", "Are encrypted automated backups tested with defined RPO and RTO disaster recovery objectives?"],
    ["SEC-09", "Do you have a documented Incident Response plan with breach notification within 72 hours?"],
    ["SEC-10", "Are centralized audit logs retained for at least 365 days with security alerting?"],
    ["SEC-11", "Does your SDLC enforce mandatory peer code review and CI/CD change management before production?"],
    ["SEC-12", "Do you provide a GDPR/CCPA Data Processing Agreement (DPA) and maintain a subprocessor list?"],
    ["SEC-13", "Will customer data be cryptographically purged within 30 days of contract termination or deletion request?"],
    ["SEC-14", "Is logical multi-tenant data isolation enforced and tested across customer accounts?"],
    ["SEC-15", "Are company workstations protected by full-disk encryption and endpoint security controls?"],
    ["SEC-16", "Do employees sign NDAs and complete annual security awareness training?"],
    ["SEC-17", "Are public APIs protected by a WAF, firewall, and DDoS mitigation controls?"],
    ["SEC-18", "Are API keys and production secrets managed in a vault rather than hardcoded in Git?"],
    ["SEC-19", "Do you operate dedicated physical colocation cages inside Tier IV military bunkers?"],
    ["SEC-20", "Please describe any FedRAMP High authorization boundary if applicable."],
  ];

  const rowsXml = [
    `<row r="1"><c r="A1" s="1" t="inlineStr"><is><t>Enterprise Vendor Security Assessment (Sample SIG Lite · 20 Controls)</t></is></c></row>`,
    `<row r="2"><c r="A2" s="2" t="inlineStr"><is><t>ID</t></is></c><c r="B2" s="2" t="inlineStr"><is><t>Security Control Question</t></is></c><c r="C2" s="2" t="inlineStr"><is><t>Response</t></is></c><c r="D2" s="2" t="inlineStr"><is><t>Evidence &amp; Notes</t></is></c></row>`,
    ...sampleQuestions.map(
      ([id, q], idx) =>
        `<row r="${idx + 3}"><c r="A${idx + 3}" s="3" t="inlineStr"><is><t>${id}</t></is></c><c r="B${idx + 3}" s="3" t="inlineStr"><is><t>${xmlEscape(q)}</t></is></c><c r="C${idx + 3}" s="3"/><c r="D${idx + 3}" s="3"/></row>`,
    ),
  ].join("");

  const sheet1 = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <cols><col min="1" max="1" width="12" customWidth="1"/><col min="2" max="2" width="64" customWidth="1"/><col min="3" max="3" width="14" customWidth="1"/><col min="4" max="4" width="52" customWidth="1"/></cols>
  <sheetData>${rowsXml}</sheetData>
  <mergeCells count="1"><mergeCell ref="A1:D1"/></mergeCells>
  <dataValidations count="1"><dataValidation type="list" allowBlank="1" showInputMessage="1" showErrorMessage="1" sqref="C3:C22"><formula1>"Yes,Partial,No,N/A"</formula1></dataValidation></dataValidations>
</worksheet>`;

  const sheet2 = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <sheetData>
    <row r="1"><c r="A1" t="inlineStr"><is><t>Metric</t></is></c><c r="B1" t="inlineStr"><is><t>Count</t></is></c></row>
    <row r="2"><c r="A2" t="inlineStr"><is><t>Compliant (Yes)</t></is></c><c r="B2"><f>COUNTIF('Security Questionnaire'!C3:C22,"Yes")</f><v>0</v></c></row>
    <row r="3"><c r="A3" t="inlineStr"><is><t>Partial</t></is></c><c r="B3"><f>COUNTIF('Security Questionnaire'!C3:C22,"Partial")</f><v>0</v></c></row>
    <row r="4"><c r="A4" t="inlineStr"><is><t>Non-Compliant (No)</t></is></c><c r="B4"><f>COUNTIF('Security Questionnaire'!C3:C22,"No")</f><v>0</v></c></row>
  </sheetData>
</worksheet>`;

  const styles = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <fonts count="3"><font><sz val="11"/><name val="Calibri"/></font><font><b/><sz val="13"/><name val="Calibri"/></font><font><b/><sz val="11"/><color rgb="FFFFFFFF"/><name val="Calibri"/></font></fonts>
  <fills count="3"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill><fill><patternFill patternType="solid"><fgColor rgb="FF14161A"/></patternFill></fill></fills>
  <borders count="2"><border/><border><left style="thin"/><right style="thin"/><top style="thin"/><bottom style="thin"/></border></borders>
  <cellXfs count="4">
    <xf numFmtId="0" fontId="0" fillId="0" borderId="0"/>
    <xf numFmtId="0" fontId="1" fillId="0" borderId="0" applyFont="1"/>
    <xf numFmtId="0" fontId="2" fillId="2" borderId="1" applyFont="1" applyFill="1" applyBorder="1"/>
    <xf numFmtId="0" fontId="0" fillId="0" borderId="1" applyBorder="1"><alignment wrapText="1" vertical="top"/></xf>
  </cellXfs>
</styleSheet>`;

  const workbook = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <sheets>
    <sheet name="Security Questionnaire" sheetId="1" r:id="rId1"/>
    <sheet name="Scorecard" sheetId="2" state="hidden" r:id="rId2"/>
  </sheets>
</workbook>`;

  const wbRels = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>
  <Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet2.xml"/>
  <Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>
</Relationships>`;

  const rootRels = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>
</Relationships>`;

  const contentTypes = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>
  <Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>
  <Override PartName="/xl/worksheets/sheet2.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>
  <Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>
</Types>`;

  return writeZip([
    createTextEntry("[Content_Types].xml", contentTypes),
    createTextEntry("_rels/.rels", rootRels),
    createTextEntry("xl/workbook.xml", workbook),
    createTextEntry("xl/_rels/workbook.xml.rels", wbRels),
    createTextEntry("xl/styles.xml", styles),
    createTextEntry("xl/worksheets/sheet1.xml", sheet1),
    createTextEntry("xl/worksheets/sheet2.xml", sheet2),
  ]);
}
