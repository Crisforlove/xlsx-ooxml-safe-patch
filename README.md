# xlsx-ooxml-safe-patch

Zero-dependency, pure-JavaScript **surgical OOXML cell patcher** for `.xlsx` spreadsheets (works in **Node 22+** and **modern browsers** via native `CompressionStream`/`DecompressionStream`).

## Why this exists

Generic spreadsheet libraries (like SheetJS community edition) parse an `.xlsx` workbook into an in-memory JS grid and re-serialize it from scratch—frequently stripping:
- Excel **`<dataValidations>` dropdown lists** (e.g., `"Yes,Partial,No,N/A"`)
- **`<mergeCells>`**, custom column widths, and conditional formatting
- **Hidden `Scorecard` tabs** and `COUNTIF` scoring formulas

`xlsx-ooxml-safe-patch` treats `.xlsx` as what it really is—a ZIP archive of XML parts:
1. Leaves **every unmodified ZIP entry byte-for-byte identical** (`xl/styles.xml`, themes, drawings, `calcChain.xml`, hidden sheets).
2. Surgically patches *only* targeted `<c>` cells inside `xl/worksheets/sheet*.xml` using XML-escaped `inlineStr` (preserving existing `s="..."` style IDs and never touching `sharedStrings.xml`).
3. Defensively **refuses to overwrite formula cells (`<f>`)**.

## Quick Start

```bash
# Run built-in byte-for-byte preservation tests (Node 22+, zero npm install)
npm test
```

```javascript
import { readFile, writeFile } from "node:fs/promises";
import { patchXlsx } from "./src/ooxml.mjs";

const orig = await readFile("vendor-questionnaire.xlsx");
const patched = await patchXlsx(orig, {
  "xl/worksheets/sheet1.xml": [
    { ref: "C3", value: "Yes" },
    { ref: "D3", value: "All data in transit uses TLS 1.3 (minimum TLS 1.2)." },
  ],
});
await writeFile("vendor-questionnaire-completed.xlsx", patched);
```

## Free Browser Preflight Checker & Offline Security Questionnaire Workbench

Need to fill 150–300 question **SIG Lite / CSA CAIQ** vendor security questionnaires without uploading sensitive SOC 2 answers to a third-party cloud?

- **Free browser-local `.xlsx` preflight checker (0 bytes uploaded):** https://sheetkeep.alpstar.dev/
- **SheetKeep Offline Workbench ($49 one-time, no $10k/yr subscription):** Single-file offline HTML workbench built on this exact surgical OOXML engine—includes 18 editable SOC 2 / SIG Lite control templates, dropdown-constrained matching, optional BYOK AI fill, confidence audit table, and CSV audit export.
