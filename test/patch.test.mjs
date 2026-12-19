import { test } from "node:test";
import assert from "node:assert/strict";
import { execFileSync } from "node:child_process";
import { mkdtemp, writeFile, rm } from "node:fs/promises";
import { tmpdir } from "node:os";
import { join } from "node:path";
import { readZip, writeZip, createTextEntry, getEntryText } from "../src/zip.mjs";
import {
  buildSampleSigLiteXlsx,
  inspectXlsx,
  patchXlsx,
  matchQuestionsOffline,
  patchSheetXml,
  DEFAULT_SECURITY_PROFILE,
} from "../src/ooxml.mjs";

test("buildSampleSigLiteXlsx creates a valid multi-sheet ZIP/XLSX passing unzip -t", async () => {
  const xlsx = await buildSampleSigLiteXlsx();
  assert.ok(xlsx.length > 1500);

  const dir = await mkdtemp(join(tmpdir(), "sheetkeep-test-"));
  try {
    const file = join(dir, "sample.xlsx");
    await writeFile(file, xlsx);
    execFileSync("/usr/bin/unzip", ["-t", "-q", file]);
  } finally {
    await rm(dir, { recursive: true, force: true });
  }

  const report = await inspectXlsx(xlsx);
  assert.equal(report.summary.sheetCount, 2);
  assert.equal(report.summary.hiddenSheets, 1);
  assert.equal(report.summary.totalQuestions, 20);
  assert.equal(report.summary.unansweredQuestions, 20);
  assert.equal(report.summary.dataValidations, 1);
  assert.equal(report.summary.mergedCells, 1);
  assert.equal(report.summary.formulaCells, 3);
  assert.deepEqual(report.questions[0].dropdownOptions, ["Yes", "Partial", "No", "N/A"]);
});

test("patchXlsx surgically writes answers while preserving dataValidations, mergeCells, styles, formulas & hidden Scorecard byte-for-byte", async () => {
  const origBytes = await buildSampleSigLiteXlsx();
  const origEntries = await readZip(origBytes);
  const origStylesRaw = origEntries.find((e) => e.name === "xl/styles.xml").rawCompressed;
  const origScorecardRaw = origEntries.find((e) => e.name === "xl/worksheets/sheet2.xml").rawCompressed;

  const report = await inspectXlsx(origBytes);
  const matched = matchQuestionsOffline(report.questions, DEFAULT_SECURITY_PROFILE.map((p) => ({ ...p, confirmed: true })));

  // Confirm dropdown constraint respected and out-of-scope bunker/FedRAMP questions left UNANSWERED
  assert.equal(matched[0].proposedAnswer, "Yes");
  assert.equal(matched[0].confidence, "AUTO-FILLED");
  assert.equal(matched[4].proposedAnswer, "Partial"); // SOC 2
  assert.equal(matched[18].confidence, "UNANSWERED"); // Tier IV military bunkers
  assert.equal(matched[19].confidence, "UNANSWERED"); // FedRAMP High

  const patches = [];
  for (const m of matched) {
    if (!m.proposedAnswer) continue;
    patches.push({ ref: m.answerRef, value: m.proposedAnswer });
    if (m.notesRef && m.proposedNotes) {
      // Include special XML chars on row 3 to prove proper XML escaping
      const notesVal = m.row === 3 ? `${m.proposedNotes} (TLS >= 1.2 & HSTS <strict>)` : m.proposedNotes;
      patches.push({ ref: m.notesRef, value: notesVal });
    }
  }

  const patchedBytes = await patchXlsx(origBytes, { "xl/worksheets/sheet1.xml": patches });

  // Verify patched ZIP integrity via system unzip -t
  const dir = await mkdtemp(join(tmpdir(), "sheetkeep-patched-"));
  try {
    const file = join(dir, "patched.xlsx");
    await writeFile(file, patchedBytes);
    execFileSync("/usr/bin/unzip", ["-t", "-q", file]);
  } finally {
    await rm(dir, { recursive: true, force: true });
  }

  // Verify untouched ZIP entries remain 100% byte-identical
  const patchedEntries = await readZip(patchedBytes);
  const newStylesRaw = patchedEntries.find((e) => e.name === "xl/styles.xml").rawCompressed;
  const newScorecardRaw = patchedEntries.find((e) => e.name === "xl/worksheets/sheet2.xml").rawCompressed;
  assert.deepEqual(newStylesRaw, origStylesRaw);
  assert.deepEqual(newScorecardRaw, origScorecardRaw);

  // Verify sheet1 preserved <dataValidations>, <mergeCells>, and cell style attribute s="3"
  const sheet1Xml = await getEntryText(patchedEntries.find((e) => e.name === "xl/worksheets/sheet1.xml"));
  assert.ok(sheet1Xml.includes('<mergeCell ref="A1:D1"/>'));
  assert.ok(sheet1Xml.includes('sqref="C3:C22"'));
  assert.ok(sheet1Xml.includes('<formula1>"Yes,Partial,No,N/A"</formula1>'));
  assert.ok(sheet1Xml.includes('<c r="C3" s="3" t="inlineStr"><is><t>Yes</t></is></c>'));
  assert.ok(sheet1Xml.includes("TLS &gt;= 1.2 &amp; HSTS &lt;strict&gt;"));

  // Re-inspect patched workbook: 18 answered, 2 unanswered, 0 structural elements lost
  const afterReport = await inspectXlsx(patchedBytes);
  assert.equal(afterReport.summary.dataValidations, 1);
  assert.equal(afterReport.summary.mergedCells, 1);
  assert.equal(afterReport.summary.formulaCells, 3);
  assert.equal(afterReport.summary.unansweredQuestions, 2);
  assert.equal(afterReport.questions[0].existingAnswer, "Yes");
  assert.ok(afterReport.questions[0].existingNotes.includes("TLS >= 1.2 & HSTS <strict>"));
});

test("patchXlsx refuses to overwrite formula cells defensively", async () => {
  const origBytes = await buildSampleSigLiteXlsx();
  const patchedBytes = await patchXlsx(origBytes, {
    "xl/worksheets/sheet2.xml": [{ ref: "B2", value: "OVERWRITTEN" }],
  });
  const entries = await readZip(patchedBytes);
  const sheet2Xml = await getEntryText(entries.find((e) => e.name === "xl/worksheets/sheet2.xml"));
  assert.ok(sheet2Xml.includes("<f>COUNTIF("));
  assert.equal(sheet2Xml.includes("OVERWRITTEN"), false);
});

// ---- Regressions found 2026-12-19 on an ordinary questionnaire with scoring columns ----

const tiny = (rows, extra = "", lists = "") => writeZip([
  createTextEntry("xl/workbook.xml", `<workbook xmlns:r="r"><sheets><sheet name="Q" sheetId="1" r:id="rId1"/><sheet name="My Lists" sheetId="2" r:id="rId2"/></sheets><definedNames><definedName name="Opts">'My Lists'!$A$1:$A$3</definedName></definedNames><calcPr calcId="191029"/></workbook>`),
  createTextEntry("xl/_rels/workbook.xml.rels", `<Relationships><Relationship Id="rId1" Target="worksheets/sheet1.xml"/><Relationship Id="rId2" Target="worksheets/sheet2.xml"/></Relationships>`),
  createTextEntry("xl/worksheets/sheet1.xml", `<worksheet><sheetData>${rows}</sheetData>${extra}</worksheet>`),
  createTextEntry("xl/worksheets/sheet2.xml", `<worksheet><sheetData>${lists}</sheetData></worksheet>`),
]);
const t = (ref, v) => `<c r="${ref}" t="inlineStr"><is><t>${v}</t></is></c>`;
const head = `<row r="1">${t("A1", "Question ID")}${t("B1", "Question")}${t("C1", "Answer")}${t("D1", "Notes")}${t("E1", "Weight")}</row>`;
const confirmed = DEFAULT_SECURITY_PROFILE.map((p) => ({ ...p, confirmed: true }));

test("patching an empty styled cell never touches the cells to its right", () => {
  const xml = `<row r="2"><c r="B2"><v>1</v></c><c r="C2" s="3"/><c r="D2" s="3"/><c r="E2"><v>5</v></c><c r="F2"><f>E2*2</f><v>10</v></c></row>`;
  assert.equal(
    patchSheetXml(xml, [{ ref: "C2", value: "Yes" }]),
    xml.replace('<c r="C2" s="3"/>', '<c r="C2" s="3" t="inlineStr"><is><t>Yes</t></is></c>'),
  );
});

test("dollar signs, control characters and empty rows do not corrupt the sheet", () => {
  const out = patchSheetXml(`<row r="1"/><row r="2"><c r="A2" s="1"/><c r="D2"/></row>`, [
    { ref: "C2", value: "Cover $1,000,000 via $& \u0001broker" },
    { ref: "B2", value: "b" },
  ]);
  assert.ok(out.startsWith('<row r="1"/><row r="2"><c r="A2" s="1"/><c r="B2"'));
  assert.ok(out.includes("<t>Cover $1,000,000 via $&amp; broker</t></is></c><c r=\"D2\"/></row>"));
});

test("Question ID columns are skipped and existing answers are kept", async () => {
  const r = await inspectXlsx(await tiny(head + `<row r="2">${t("A2", "A&amp;A-01.1")}${t("B2", "Is customer data encrypted at rest with KMS?")}${t("C2", "No")}${t("D2", "Planned")}</row>`));
  assert.equal(r.summary.totalQuestions, 1);
  const [m] = matchQuestionsOffline(r.questions, confirmed);
  assert.deepEqual([m.questionRef, m.proposedAnswer, m.proposedNotes, m.confidence], ["B2", "No", "Planned", "ALREADY FILLED"]);
});

test("dropdowns on another sheet, in named ranges and in the x14 extension are read", async () => {
  const rows = head + [2, 3, 4, 5].map((n) => `<row r="${n}">${t(`B${n}`, "Is customer data encrypted at rest with KMS?")}<c r="C${n}" s="1"/></row>`).join("");
  const dv = `<dataValidations><dataValidation type="whole" sqref="E9"/><dataValidation type="list" sqref="C2"><formula1>'My Lists'!$A$1:$A$3</formula1></dataValidation><dataValidation type="list" sqref="C3"><formula1>Opts</formula1></dataValidation><dataValidation type="list" sqref="C5"><formula1>INDIRECT(A1)</formula1></dataValidation></dataValidations><extLst><x14:dataValidation type="list"><x14:formula1><xm:f>'My Lists'!$A$1:$A$3</xm:f></x14:formula1><xm:sqref>C4</xm:sqref></x14:dataValidation></extLst>`;
  const lists = ["Not implemented", "Partly implemented", "Fully implemented"].map((v, i) => `<row r="${i + 1}">${t(`A${i + 1}`, v)}</row>`).join("");
  const m = matchQuestionsOffline((await inspectXlsx(await tiny(rows, dv, lists))).questions, confirmed);
  assert.deepEqual(m.map((x) => x.proposedAnswer), ["Fully implemented", "Fully implemented", "Fully implemented", ""]);
  assert.equal(m[3].dropdownUnresolved, true);
});

test("no answer is invented: unconfirmed profile, missing option, incident history, adverse questions", () => {
  const q = (question, dropdownOptions = ["No", "Yes"]) => ({ question, dropdownOptions, notesRef: "D2", existingAnswer: "", existingNotes: "" });
  const tls = q("Is customer data encrypted in transit using TLS?");
  assert.equal(matchQuestionsOffline([tls])[0].confidence, "NEEDS REVIEW");
  assert.equal(matchQuestionsOffline([tls], confirmed)[0].confidence, "AUTO-FILLED");
  for (const item of [
    q("Do you hold a current SOC 2 or ISO 27001 certification?"), // profile says Partial, sheet has no such option
    q("Have you experienced a security incident or breach in the last 24 months?"),
    q("Do you store credentials or API keys hardcoded in source code?"),
    q("Is physical access logged and monitored using an auditable access control system?"),
  ]) {
    const [m] = matchQuestionsOffline([item], confirmed);
    assert.deepEqual([m.proposedAnswer, m.confidence], ["", "NEEDS REVIEW"], item.question);
  }
});

test("Excel is asked to recalculate, once, and only when something was written", async () => {
  const src = await tiny(head + `<row r="2">${t("B2", "x")}</row>`);
  const wb = async (b) => getEntryText((await readZip(b)).find((e) => e.name === "xl/workbook.xml"));
  const once = await patchXlsx(src, { "xl/worksheets/sheet1.xml": [{ ref: "C2", value: "Yes" }] });
  const twice = await patchXlsx(once, { "xl/worksheets/sheet1.xml": [{ ref: "C2", value: "No" }] });
  assert.ok((await wb(twice)).includes('<calcPr calcId="191029" fullCalcOnLoad="1"/>'));
  assert.equal(await wb(await patchXlsx(src, {})), await wb(src));
});
