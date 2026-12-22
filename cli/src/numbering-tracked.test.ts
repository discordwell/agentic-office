// Numbering alone, set by a tracked save on a paragraph that is not the save's own new one, is a paragraph property
// change that records the properties before, as Word tracks it, and not a w:numPr holding a w:ins, which Word's Accept
// All leaves pending. It is so for items and clauses typed after the last line, whose last paragraph keeps the old last
// one's mark, and for lines of the file made list items. ao's own review decides it with the paragraph break line above
// a new last item; a save's own new paragraph takes its numbering untracked; a file that holds the other form reads
// as before.
import {
  DEFAULT_LIMITS,
  openPackage,
  partXml,
  replaceParts,
  savePackage,
} from "@agentic-office/service/core";
import type { PartName } from "@agentic-office/types";
import { readFileSync, writeFileSync } from "node:fs";
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { bodyLines, editBody, inserted, removeCopies } from "./testing/files.ts";
import { wordMadeFile } from "./testing/word-notes.ts";
import { mainXml } from "./testing/word.ts";

afterEach(removeCopies);

const t = (s: string): string => `<w:r><w:t xml:space="preserve">${s}</w:t></w:r>`;
const para = (s: string, pPr = ""): string =>
  `<w:p>${pPr === "" ? "" : `<w:pPr>${pPr}</w:pPr>`}${t(s)}</w:p>`;
const num = (id: number, lvl: number, mark = ""): string =>
  `<w:numPr><w:ilvl w:val="${lvl}"/><w:numId w:val="${id}"/>${mark}</w:numPr>`;
const lvl = (k: number, text: string, left: number): string =>
  `<w:lvl w:ilvl="${k}"><w:start w:val="1"/><w:numFmt w:val="decimal"/><w:lvlText w:val="${text}"/><w:lvlJc w:val="left"/><w:pPr><w:ind w:left="${left}" w:hanging="567"/></w:pPr></w:lvl>`;
const NUMS =
  '<w:num w:numId="5"><w:abstractNumId w:val="5"/></w:num><w:num w:numId="6"><w:abstractNumId w:val="6"/></w:num>';
const ABSTRACTS =
  `<w:abstractNum w:abstractNumId="5"><w:multiLevelType w:val="multilevel"/>${lvl(0, "L%1", 567)}${lvl(1, "L%1.%2", 1134)}</w:abstractNum>` +
  `<w:abstractNum w:abstractNumId="6"><w:multiLevelType w:val="hybridMultilevel"/>${lvl(0, "%1.", 567)}</w:abstractNum>`;

/**
 * `name` as Word writes a file whose lists number Normal paragraphs: no List Bullet or List Number style, nor their
 * lists, which a file of ao's own starter has.
 */
function wordMade(name: string, body: readonly string[]): string {
  const file = wordMadeFile(name, body.join(""), {
    numbering: { abstracts: ABSTRACTS, nums: NUMS },
  });
  const opened = openPackage(new Uint8Array(readFileSync(file)), DEFAULT_LIMITS);
  if (!opened.ok) throw new Error(opened.refusal.detail);
  const edit = (part: string, cut: RegExp) => {
    const read = partXml(opened.doc, part);
    return {
      part: part as PartName,
      text: (read?.ok === true ? read.xml.text : "").replace(cut, ""),
    };
  };
  const r = replaceParts(opened.doc, [
    edit(
      "/word/styles.xml",
      /<w:style [^>]*w:styleId="List(?:Bullet|Number)"[\s\S]*?<\/w:style>/gu,
    ),
    edit(
      "/word/numbering.xml",
      /<w:abstractNum w:abstractNumId="[01]">[\s\S]*?<\/w:abstractNum>|<w:num w:numId="[12]">[\s\S]*?<\/w:num>/gu,
    ),
  ]);
  if (!r.ok) throw new Error(r.refusal.detail);
  writeFileSync(file, savePackage(r.doc));
  return file;
}

/** A made-up lock's rules: clauses L1, L1.1 under numbered headings, then plain lines, the last plain too. */
const lockRules = (): string =>
  wordMade("Lock rules.docx", [
    para("Gates", `<w:pStyle w:val="Heading1"/>${num(5, 0)}`),
    para("Open the top paddles slowly.", num(5, 1)),
    para("Shut the bottom gates first.", num(5, 1)),
    para("Paddles", `<w:pStyle w:val="Heading1"/>${num(5, 0)}`),
    para("The paddles are never left half open."),
    para("Kept at the lock cottage."),
  ]);

/** A made-up keeper's notes: a numbered list, plain lines, the last plain too. */
const keeperNotes = (more: readonly string[] = []): string =>
  wordMade("Keeper notes.docx", [
    para("Check the gate seals.", num(6, 0)),
    para("Grease the spindles.", num(6, 0)),
    ...more,
    para("The paddles are never left half open."),
    para("Boats wait below the lock."),
    para("Crews hold their lines."),
    para("The keeper signs the log."),
    para("Gates shut at dusk."),
    para("Kept at the lock cottage."),
  ]);

const words = (p: string): string =>
  [...p.matchAll(/<w:t(?: [^>]*)?>([^<]*)</gu)].map((m) => m[1]).join("");
const paragraphs = (xml: string): string[] =>
  [...xml.matchAll(/<w:p[ >][\s\S]*?<\/w:p>/gu)].map((m) => m[0]);
/** The properties of the paragraph whose words start so. */
const pPrOf = (xml: string, start: string): string => {
  const p = paragraphs(xml).find((x) => words(x).startsWith(start)) ?? "";
  return /<w:pPr>[\s\S]*?<\/w:pPr>/u.exec(p)?.[0] ?? "";
};
/** How a paragraph's numbering is tracked, from its properties. */
function numbering(pPr: string): string {
  const numPr = /<w:numPr>[\s\S]*?<\/w:numPr>/u.exec(pPr)?.[0];
  if (numPr === undefined) return "no numbering";
  if (numPr.includes("<w:ins ")) return "a w:ins in its w:numPr";
  if (/<w:pPrChange [^>]*><w:pPr(?:\/>|><\/w:pPr>)<\/w:pPrChange>/u.test(pPr))
    return "a w:pPrChange recording no properties before";
  return pPr.includes("<w:pPrChange") ? "a w:pPrChange" : "untracked";
}
const MARKS = /<w:(ins|del|moveFrom|moveTo|numberingChange|\w+PrChange)\b[^>]*>/gu;
const marks = (xml: string): string[] => xml.match(MARKS) ?? [];
/** Each paragraph's properties and words: what a reject of all gives back, however its runs are cut. */
const shape = (xml: string): string[] =>
  paragraphs(xml).map((p) => `${/<w:pPr>[\s\S]*?<\/w:pPr>/u.exec(p)?.[0] ?? ""} ${words(p)}`);

const decided =
  (choice: "accept" | "reject") =>
  (lines: string[]): string[] =>
    lines.map((l) => l.replace(/^(\s*↳ your )pending /u, `$1${choice} `));

async function trackedSave(file: string, edit: (lines: string[]) => string[]): Promise<void> {
  expect((await runAo(["open", file], {})).exit).toBe(0);
  editBody(file, edit);
  const saved = await runAo(["save", file, "--track"], {});
  expect(saved.exit, saved.text).toBe(0);
}

/** Lines appended after the last line, each case ending on a list item in the last line's style. */
const APPENDED = [
  {
    what: "clauses under a new numbered heading",
    file: lockRules,
    lines: ["# Ropes", "  - L3.1 Ropes are coiled after use.", "  - L3.2 A frayed rope is cut up."],
    last: "A frayed rope",
  },
  {
    what: "a numbered list",
    file: () => keeperNotes(),
    lines: ["1. Bring the key back.", "2. Lock the shed."],
    last: "Lock the shed",
  },
  {
    what: "a bulleted item",
    file: () => keeperNotes(),
    lines: ["- Keep the cottage locked."],
    last: "Keep the cottage",
  },
];

describe("items typed after the last line, in a tracked save", () => {
  it.each(APPENDED)(
    "$what: the last item's numbering is a paragraph property change",
    async ({ file: made, lines, last }) => {
      const file = made();
      await trackedSave(file, inserted("Kept at the lock cottage.", ...lines));
      expect(numbering(pPrOf(mainXml(file), last))).toBe(
        "a w:pPrChange recording no properties before",
      );
    },
  );

  it.each(APPENDED)(
    "$what: ao's review of every line the save left keeps the numbering on accept, gives the file back on reject",
    async ({ file: made, lines, last }) => {
      const file = made();
      const before = shape(mainXml(file));
      await trackedSave(file, inserted("Kept at the lock cottage.", ...lines));
      editBody(file, decided("accept"));
      const kept = await runAo(["save", file], {});
      expect(kept.exit, kept.text).toBe(0);
      expect({ marks: marks(mainXml(file)), last: numbering(pPrOf(mainXml(file), last)) }).toEqual({
        marks: [],
        last: "untracked",
      });
      const again = made();
      await trackedSave(again, inserted("Kept at the lock cottage.", ...lines));
      editBody(again, decided("reject"));
      const back = await runAo(["save", again], {});
      expect(back.exit, back.text).toBe(0);
      expect({ marks: marks(mainXml(again)), shape: shape(mainXml(again)) }).toEqual({
        marks: [],
        shape: before,
      });
    },
  );
});

describe("lines of the file made list items, in a tracked save", () => {
  const MADE = [
    "Boats wait below the lock.",
    "Crews hold their lines.",
    "The keeper signs the log.",
  ];
  /** The ↳ lines under the line holding `words`. */
  const under = (file: string, w: string): string[] => {
    const ls = bodyLines(file);
    const at = ls.findIndex((l) => !/^\s*↳/u.test(l) && l.includes(w));
    const rest = ls.slice(at + 1);
    const end = rest.findIndex((l) => !/^\s*↳/u.test(l));
    return rest.slice(0, end < 0 ? rest.length : end);
  };

  /** A ↳ line up to its date, which what it changes follows. */
  const kindOf = (l: string): string => l.replace(/(\d{4}-\d\d-\d\d): .*$/u, "$1");

  it("each takes its numbering as a paragraph property change, listed as a style change is", async () => {
    const file = keeperNotes();
    await trackedSave(file, (ls) =>
      ls.map((l) =>
        l.replace(
          /^(\{[0-9a-z]{6}\} )(Gates shut|Boats wait|Crews hold|The keeper signs)/u,
          (_: string, a: string, w: string) => (w === "Gates shut" ? `${a}# ${w}` : `${a}- ${w}`),
        ),
      ),
    );
    const xml = mainXml(file);
    expect(MADE.map((w) => numbering(pPrOf(xml, w)))).toEqual(
      MADE.map(() => "a w:pPrChange recording no properties before"),
    );
    const styled = under(file, "Gates shut").map(kindOf);
    expect(styled).toHaveLength(1);
    expect(MADE.map((w) => under(file, w).map(kindOf))).toEqual(MADE.map(() => styled));
  });

  it("a save's own new item takes its numbering untracked", async () => {
    const file = keeperNotes();
    await trackedSave(file, inserted("Boats wait below the lock.", "- Bring a torch."));
    expect(numbering(pPrOf(mainXml(file), "Bring a torch"))).toBe("untracked");
  });
});

describe("a file holding numbering as a w:numPr with a w:ins", () => {
  it("reads it numbered, and a tracked save of another line leaves it as it was", async () => {
    const theirs = '<w:ins w:id="41" w:author="Orla Penhale" w:date="2026-11-30T09:00:00Z"/>';
    const file = keeperNotes([para("Bring the boat hook.", num(6, 0, theirs))]);
    await trackedSave(file, (ls) => ls.map((l) => l.replace("at dusk", "at sunset")));
    expect(bodyLines(file).find((l) => l.includes("Bring the boat hook."))).toMatch(
      /- ⟨3\.⟩ Bring the boat hook\.$/u,
    );
    expect(pPrOf(mainXml(file), "Bring the boat hook")).toBe(`<w:pPr>${num(6, 0, theirs)}</w:pPr>`);
  });
});
