import { mkdirSync, writeFileSync } from "node:fs";
import { dirname, join } from "node:path";
import { fileURLToPath } from "node:url";

// One reusable Excel 365 formula, built section by section so each of the
// four required parts (formula, example, when-to-use, checklist) is explicit.
const sections: string[] = [
  "Wide months to tidy rows in one spill (Excel 365)",
  "When: monthly, a 500-product x 12-month grid must become 6,000 tidy rows for a chart, pivot or import. One paste replaces copying each month under the last and retyping product+month 6,000 times; edit the grid, rows update.",
  "Paste in F1, clear F:H first:",
  '=VSTACK({"Product","Month","Sales"},HSTACK(TOCOL(IF(B2:D3<>"",A2:A3)),TOCOL(IF(B2:D3<>"",B1:D1)),TOCOL(B2:D3)))',
  "Example A1:D3 -> spills F1:H7:",
  "Product|Jan|Feb|Mar",
  "Pens|10|12|9",
  "Pads|4|4|7",
  "Spills, row by row:",
  "Product|Month|Sales",
  "Pens|Jan|10; Pens|Feb|12; Pens|Mar|9",
  "Pads|Jan|4; Pads|Feb|4; Pads|Mar|7",
  "Audit: spilled Sales sum to 46, exactly SUM(B2:D3).",
  "Checklist:",
  "- #SPILL!: clear F:H. #NAME?: needs Excel 365 (TOCOL/HSTACK/VSTACK).",
  "- Blank grid cell spills FALSE/FALSE/0: type 0 for no sales, never blank.",
  '- "10" as text stays text, will not sum/chart: retype as a number.',
  "- Grow all three together: B2:D3->B2:M501, A2:A3->A2:A501, B1:D1->B1:M1, or rows misalign/pad #N/A.",
];

const entry = sections.join("\n");

// Gate: UTF-8 text of 1-1000 characters, with every required part present.
const codePoints = [...entry].length;
if (codePoints < 1 || codePoints > 1000) {
  throw new Error(`entry is ${codePoints} code points, outside 1-1000`);
}
const required = ["Excel 365", "When:", "=VSTACK(", "Example", "Checklist:"];
for (const part of required) {
  if (!entry.includes(part)) throw new Error(`missing required part: ${part}`);
}
if (entry.trim().length === 0) throw new Error("entry is only white space");

function writeEntry(): string {
  try {
    mkdirSync("/output", { recursive: true });
    writeFileSync("/output/entry.txt", entry, "utf8");
    return "/output/entry.txt";
  } catch {
    const local = join(dirname(fileURLToPath(import.meta.url)), "output");
    mkdirSync(local, { recursive: true });
    const path = join(local, "entry.txt");
    writeFileSync(path, entry, "utf8");
    return path;
  }
}

const written = writeEntry();
console.log(`wrote ${written}: ${codePoints} code points`);
