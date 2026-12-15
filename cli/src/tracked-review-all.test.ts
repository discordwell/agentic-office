// A tracked save is reverted at once and kept at once: after it, Accept of every change it lists leaves the main part
// as the same save made directly writes it, and Reject of every one gives back the main part as it was before the
// save. Each change is listed once under its line, and a turned line decides the change listed at its place, so two
// new cells' paragraph marks are two changes; a row deletion's line takes the row's words and marks with it; a table is
// kept by the engine's rule once its changes are accepted. Another author's pending changes stay as they were.
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { bodyLines, copied, editBody, inserted, removeCopies } from "./testing/files.ts";
import { mainXml, wordFile } from "./testing/word.ts";

afterEach(removeCopies);

const p = (text: string, style?: string): string =>
  `<w:p>${style === undefined ? "" : `<w:pPr><w:pStyle w:val="${style}"/></w:pPr>`}<w:r><w:t xml:space="preserve">${text}</w:t></w:r></w:p>`;
const cell = (text: string): string =>
  `<w:tc><w:tcPr><w:tcW w:w="3000" w:type="dxa"/></w:tcPr>${p(text)}</w:tc>`;
const tableOf = (rows: readonly (readonly [string, string])[]): string =>
  `<w:tbl><w:tblPr><w:tblW w:w="6000" w:type="dxa"/></w:tblPr><w:tblGrid><w:gridCol w:w="3000"/><w:gridCol w:w="3000"/></w:tblGrid>${rows.map(([a, b]) => `<w:tr>${cell(a)}${cell(b)}</w:tr>`).join("")}</w:tbl>`;

const BLOCKS = [
  p("Pump shed", "Heading1"),
  p("The pump runs at night."),
  p("Check the strainer weekly."),
  tableOf([
    ["Part", "Size"],
    ["Strainer", "20 cm"],
    ["Inlet pipe", "3 m"],
  ]),
  p("Kept by the warden."),
];
const pumpShed = (blocks = BLOCKS): string => wordFile("Pump shed.docx", blocks.join(""));

type Edit = (lines: string[]) => string[];
const each =
  (from: string, to: string): Edit =>
  (lines) =>
    lines.map((l) => (/^\s*↳ /u.test(l) ? l : l.replace(from, to)));
const both =
  (...edits: Edit[]): Edit =>
  (lines) =>
    edits.reduce((ls, e) => e(ls), lines);
const without =
  (...words: string[]): Edit =>
  (lines) =>
    lines.filter((l) => !words.some((w) => l.includes(w)));
const NEW_LINE = inserted("The pump runs at night.", "Prime the pump before a dry start.");
const NEW_ROW = inserted("| Inlet pipe |", "| Impeller | 9 cm |");
const isTable = (l: string): boolean => /^\{[0-9a-z]{6}\} (\[[^\]]*\] )?(⟦table|\|)/u.test(l);

/** Each kind of change a tracked save writes, as the agent writes it in the lines. */
const KINDS: readonly (readonly [string, Edit])[] = [
  ["a new line", NEW_LINE],
  ["a new last row", NEW_ROW],
  ["a new last row and a new line", both(NEW_ROW, NEW_LINE)],
  ["a new first row", inserted("⟦table", "| Lot | Mark |")],
  ["a new row between two", inserted("| Strainer |", "| Seal kit | 4 cm |")],
  ["a changed cell", each("| 3 m |", "| 4 m |")],
  ["a deleted row", without("| Inlet pipe |")],
  ["a new table", inserted("The pump runs at night.", "| Tool | Task |", "| Wrench | Nuts |")],
  ["a deleted table", (lines) => lines.filter((l) => !isTable(l))],
  ["a new list item", inserted("Check the strainer weekly.", "- Grease the bearing.")],
  ["a new heading", inserted("Check the strainer weekly.", "# Sump")],
  ["a new last line in another look", inserted("Kept by the warden.", "# Sump")],
  ["a deleted line", without("Check the strainer weekly.")],
  ["changed words", each("at night", "at dawn")],
  [
    "a moved line",
    (lines) => {
      const at = lines.findIndex((l) => l.includes("Check the strainer weekly."));
      const rest = lines.filter((_, k) => k !== at);
      const to = rest.findIndex((l) => l.includes("The pump runs at night."));
      return [...rest.slice(0, to), lines[at] ?? "", ...rest.slice(to)];
    },
  ],
];

/** Every pending line of the session's own changes turned to `choice`. */
const decided =
  (choice: "accept" | "reject"): Edit =>
  (lines) =>
    lines.map((l) => l.replace(/^(\s*↳ your )pending /u, `$1${choice} `));

/** The revision marks the main part still holds. */
const marks = (xml: string): string[] =>
  xml.match(
    /<w:(ins|del|moveFrom|moveTo|cellIns|cellDel|cellMerge|numberingChange|tblGridChange|\w+PrChange)\b[^>]*>/gu,
  ) ?? [];

const CUT =
  /<w:r>((?:<w:rPr>(?:(?!<\/w:rPr>)[\s\S])*<\/w:rPr>)?)<w:t(?: xml:space="preserve")?>([^<]*)<\/w:t><\/w:r><w:r>\1<w:t(?: xml:space="preserve")?>([^<]*)<\/w:t><\/w:r>/u;
/**
 * The part with each two runs of one look side by side joined. Reject leaves a run cut where the save's change cut it,
 * the same words in runs of one look; only the runs differ.
 */
function joinedRuns(xml: string): string {
  let now = xml;
  for (let was = ""; was !== now;) {
    was = now;
    now = now.replace(CUT, '<w:r>$1<w:t xml:space="preserve">$2$3</w:t></w:r>');
  }
  return now;
}

/** Null where two parts are equal, else each one's text around the first character where they part. */
function parting(a: string, b: string): string | null {
  if (a === b) return null;
  let k = 0;
  while (k < a.length && a[k] === b[k]) k++;
  return `at ${k}: ${a.slice(Math.max(0, k - 160), k + 240)}\n  ---  ${b.slice(Math.max(0, k - 160), k + 240)}`;
}

async function saved(file: string, edit: Edit, track: boolean): Promise<string> {
  expect((await runAo(["open", file], {})).exit).toBe(0);
  editBody(file, edit);
  const out = await runAo(track ? ["save", file, "--track"] : ["save", file], {});
  expect(out.exit, out.text).toBe(0);
  return out.text;
}

/** The file after a tracked save of `edit`, then every change of the session's turned to `choice` and saved. */
async function reviewed(made: string, edit: Edit, choice: "accept" | "reject") {
  const file = copied(made, `${choice}.docx`);
  const said = await saved(file, edit, true);
  const lines = bodyLines(file).filter((l) => /^\s*↳ /u.test(l));
  editBody(file, decided(choice));
  const out = await runAo(["save", file], {});
  expect(out.exit, out.text).toBe(0);
  const xml = mainXml(file);
  const left = bodyLines(file).filter((l) => /^\s*↳ your /u.test(l));
  return { xml, left, told: `${said}\n${lines.join("\n")}\n${out.text}` };
}

describe("a tracked save, then every change of it decided", () => {
  it.each(KINDS)(
    "%s: Accept of all is the direct save, Reject of all the file before",
    async (_, edit) => {
      const made = pumpShed();
      const before = mainXml(made);
      const direct = copied(made, "direct.docx");
      await saved(direct, edit, false);
      const accepted = await reviewed(made, edit, "accept");
      expect(
        {
          marks: marks(accepted.xml),
          left: accepted.left,
          same: parting(accepted.xml, mainXml(direct)),
        },
        accepted.told,
      ).toEqual({ marks: [], left: [], same: null });
      const rejected = await reviewed(made, edit, "reject");
      expect(
        {
          marks: marks(rejected.xml),
          left: rejected.left,
          same: parting(joinedRuns(rejected.xml), joinedRuns(before)),
        },
        rejected.told,
      ).toEqual({ marks: [], left: [], same: null });
    },
  );
});

const today = (): string => new Date().toISOString().slice(0, 10);
const HERS = (): string => `w:author="Wenna Tarrow" w:date="${today()}T08:00:00Z"`;
/** Her pending changes: a new paragraph, its words and mark inserted, and a word of another inserted. */
const herBlocks = (): string[] => [
  BLOCKS[0] ?? "",
  `<w:p><w:pPr><w:rPr><w:ins w:id="71" ${HERS()}/></w:rPr></w:pPr><w:ins w:id="72" ${HERS()}><w:r><w:t>Drain the sump in spring.</w:t></w:r></w:ins></w:p>`,
  `<w:p><w:r><w:t xml:space="preserve">The pump runs </w:t></w:r><w:ins w:id="73" ${HERS()}><w:r><w:t xml:space="preserve">quietly </w:t></w:r></w:ins><w:r><w:t>at night.</w:t></w:r></w:p>`,
  ...BLOCKS.slice(2),
];
const hers = (xml: string): string[] =>
  xml.match(/<w:ins w:id="7[123]"[^>]*?(?:\/>|>[\s\S]*?<\/w:ins>)/gu) ?? [];

describe("another author's pending changes", () => {
  it.each(["accept", "reject"] as const)(
    "stay as they were through %s of all of the session's",
    async (choice) => {
      const made = pumpShed(herBlocks());
      const was = hers(mainXml(made));
      expect(was).toHaveLength(3);
      const edit = both(
        NEW_ROW,
        each("Check the strainer", "Check the inlet strainer"),
        inserted("Check the inlet strainer", "Prime the pump before a dry start."),
      );
      const now = await reviewed(made, edit, choice);
      expect({ hers: hers(now.xml), left: now.left }, now.told).toEqual({ hers: was, left: [] });
    },
  );
});
