// A tracked save of a changed equation marks only its changed words, inside the equation, as Word marks them: the old
// words of each changed run in a deletion and the new ones in an insertion, its structure and every other run as they
// were, in a paragraph, among words and in a table cell. An equation that holds pending changes reads as its accepted
// view, lists each change under its line, and is decided and edited as a paragraph is: another author's changes stay
// through an edit of another run, and an edit inside her insertion nests ours in hers as body text does.
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { bodyLines, editBody, removeCopies, reopenedLines } from "./testing/files.ts";
import { heldCount } from "./testing/held-count.ts";
import { mainXml, wordFile } from "./testing/word.ts";

afterEach(removeCopies);

const run = (t: string): string => `<w:r><w:t xml:space="preserve">${t}</w:t></w:r>`;
const LOOK =
  '<m:rPr><m:sty m:val="p"/></m:rPr><w:rPr><w:rFonts w:ascii="Cambria Math" w:hAnsi="Cambria Math"/></w:rPr>';
const mr = (t: string): string => `<m:r>${LOOK}<m:t xml:space="preserve">${t}</m:t></m:r>`;
const sub = (base: string, low: string): string =>
  `<m:sSub><m:e>${mr(base)}</m:e><m:sub>${mr(low)}</m:sub></m:sSub>`;
const frac = (num: string, den: string): string =>
  `<m:f><m:num>${num}</m:num><m:den>${den}</m:den></m:f>`;

/** The time the basin takes to drain, alone in its paragraph: a script, a fraction, and a figure among words. */
const DRAIN = `<m:oMathPara><m:oMath>${sub("t", "d")}${mr(" = ")}${frac(mr("4800"), mr("20"))}${mr(" = 240 min")}</m:oMath></m:oMathPara>`;
/** Its depth, among words. */
const DEPTH = `<m:oMath>${sub("d", "max")}${mr(" = 0.9 m")}</m:oMath>`;
/** Its inflow, in a table cell. */
const INFLOW = `<m:oMath>${mr("Q = ")}${frac(mr("V"), mr("t"))}${mr(" = 0.33 L/s")}</m:oMath>`;

const OTTOLINE = 'w:author="Ottoline Brack" w:date="2026-11-30T09:00:00Z"';
const hersDel = (id: number, t: string): string =>
  `<w:del w:id="${id}" ${OTTOLINE}>${mr(t)}</w:del>`;
const hersIns = (id: number, t: string): string =>
  `<w:ins w:id="${id}" ${OTTOLINE}>${mr(t)}</w:ins>`;
/** The drain time with another author's pending changes: its rate 20 to 24, and its time 240 min to 200 min. */
const HERS = `<m:oMathPara><m:oMath>${sub("t", "d")}${mr(" = ")}${frac(mr("4800"), `${hersDel(31, "20")}${hersIns(32, "24")}`)}${mr(" = ")}${hersDel(33, "240 min")}${hersIns(34, "200 min")}</m:oMath></m:oMathPara>`;

const cell = (inner: string): string =>
  `<w:tc><w:tcPr><w:tcW w:w="3000" w:type="dxa"/></w:tcPr><w:p>${inner}</w:p></w:tc>`;
const TABLE = `<w:tbl><w:tblPr><w:tblW w:w="6000" w:type="dxa"/></w:tblPr><w:tblGrid><w:gridCol w:w="3000"/><w:gridCol w:w="3000"/></w:tblGrid><w:tr>${cell(run("Inflow"))}${cell(INFLOW)}</w:tr></w:tbl>`;

const basin = (drain = DRAIN): string =>
  wordFile(
    "Koi basin.docx",
    [
      `<w:p>${run("The basin empties through one valve.")}</w:p>`,
      `<w:p>${drain}</w:p>`,
      `<w:p>${run("It is ")}${DEPTH}${run(" deep at most.")}</w:p>`,
      TABLE,
      `<w:p>${run("Checked each spring.")}</w:p>`,
    ].join(""),
  );

/** Each equation with its one figure changed, as a direct save writes it: the run's text replaced in place. */
const CHANGED = [
  DRAIN.replace(" = 240 min", " = 200 min"),
  DEPTH.replace(" = 0.9 m", " = 1.1 m"),
  INFLOW.replace(" = 0.33 L/s", " = 0.40 L/s"),
];

/** One figure changed in each equation, as the agent writes it in the lines. */
const ONE_FIGURE_EACH = (ls: string[]): string[] =>
  ls.map((l) =>
    l
      .replace("= 240 min⟧", "= 200 min⟧")
      .replace("d_max = 0.9 m⟧", "d_max = 1.1 m⟧")
      .replace("= 0.33 L/s⟧", "= 0.40 L/s⟧"),
  );

async function saved(file: string, edit: (lines: string[]) => string[], track: boolean) {
  await runAo(["open", file], {});
  editBody(file, edit);
  return runAo(track ? ["save", file, "--track"] : ["save", file], {});
}

const esc = (s: string): string => s.replace(/[.*+?^${}()|[\]\\/]/gu, "\\$&");
/** A run's words cut where one figure changed: kept, deleted, inserted, kept. */
const marked = (before: string, was: string, now: string, after: string): RegExp =>
  new RegExp(
    `${esc(mr(before))}<w:del [^>]*>${esc(mr(was))}</w:del><w:ins [^>]*>${esc(mr(now))}</w:ins>${esc(mr(after))}`,
    "u",
  );
/** The main part with adjacent math runs of this test's look joined, as one run is before a tracked edit cuts it. */
const joined = (xml: string): string =>
  xml.replaceAll(`</m:t></m:r><m:r>${LOOK}<m:t xml:space="preserve">`, "");
/** A line's words, after its anchor and its look words. */
const words = (line: string): string => line.replace(/^\{[0-9a-z]{6}\} (\[[^\]]*\] )?/u, "");
const attached = (lines: readonly string[]): string[] =>
  lines.filter((l) => /^\s*↳ /u.test(l)).map((l) => l.trim().replace(/, \d{4}-\d\d-\d\d:/u, ":"));
const turned = (lines: string[], pick: (l: string) => boolean, choice: string): string[] =>
  lines.map((l) => (/^\s*↳ /u.test(l) && pick(l) ? l.replace("pending", choice) : l));

describe("a tracked save of a changed equation", () => {
  it("marks only the changed figure inside each equation, in a paragraph, among words and in a table cell", async () => {
    const file = basin();
    const said = await saved(file, ONE_FIGURE_EACH, true);
    expect(said.exit, said.text).toBe(0);
    const xml = mainXml(file);
    expect(xml).toMatch(marked(" = ", "240", "200", " min"));
    expect(xml).toMatch(marked(" = ", "0.9", "1.1", " m"));
    expect(xml).toMatch(marked(" = ", "0.33", "0.40", " L/s"));
    expect(xml).not.toMatch(/<w:(?:del|ins) [^>]*><m:oMath/u);
    for (const kept of [sub("t", "d"), frac(mr("4800"), mr("20")), sub("d", "max"), mr("Q = ")])
      expect(xml).toContain(kept);
    expect(heldCount(said.text)).toBe(
      "6 tracked changes (3 insertions, 3 deletions)",
    );
  });

  it("shows each equation's accepted form with its changes listed; Reject of all gives each back, Accept of all the direct save", async () => {
    const direct = basin();
    expect((await saved(direct, ONE_FIGURE_EACH, false)).exit).toBe(0);
    const directXml = mainXml(direct);
    expect(directXml).not.toMatch(/<w:(?:del|ins) /u);
    for (const equation of CHANGED) expect(directXml).toContain(equation);
    for (const choice of ["reject", "accept"] as const) {
      const file = basin();
      expect((await saved(file, ONE_FIGURE_EACH, true)).exit).toBe(0);
      const lines = bodyLines(file);
      expect(lines.map(words)).toEqual(
        expect.arrayContaining([
          "⟦equation t_d = (4800)/(20) = 200 min⟧",
          "It is ⟦equation d_max = 1.1 m⟧ deep at most.",
        ]),
      );
      expect(lines.some((l) => l.includes("⟦equation Q = (V)/(t) = 0.40 L/s⟧"))).toBe(true);
      expect(attached(lines)).toEqual(
        expect.arrayContaining(
          [
            ["240", "200"],
            ["0.9", "1.1"],
            ["0.33", "0.40"],
          ].flatMap(([was, now]) => [
            `↳ your pending deletion: "${was}"`,
            `↳ your pending insertion: "${now}"`,
          ]),
        ),
      );
      editBody(file, (ls) => turned(ls, () => true, choice));
      const decided = await runAo(["save", file], {});
      expect(decided.exit, decided.text).toBe(0);
      const now = joined(mainXml(file));
      expect(now).not.toMatch(/<w:(?:del|ins) /u);
      const want = choice === "reject" ? [DRAIN, DEPTH, INFLOW] : CHANGED;
      for (const equation of want) expect([choice, now.includes(equation)]).toEqual([choice, true]);
    }
  });

  it("writes a changed figure in place directly, in a paragraph, among words and in a table cell", async () => {
    const file = basin();
    const said = await saved(file, ONE_FIGURE_EACH, false);
    expect(said.exit, said.text).toBe(0);
    const xml = mainXml(file);
    for (const equation of CHANGED) expect(xml).toContain(equation);
    const lines = (await reopenedLines(file)).map(words);
    expect(lines.some((l) => l.includes("⟦equation Q = (V)/(t) = 0.40 L/s⟧"))).toBe(true);
  });

  it("keeps a script's form when it marks the script's word changed, pending and after Accept", async () => {
    const file = basin();
    const said = await saved(
      file,
      (ls) => ls.map((l) => l.replace("⟦equation t_d =", "⟦equation t_e =")),
      true,
    );
    expect(said.exit, said.text).toBe(0);
    expect(mainXml(file)).toMatch(
      new RegExp(
        `<m:sub><w:del [^>]*>${esc(mr("d"))}</w:del><w:ins [^>]*>${esc(mr("e"))}</w:ins></m:sub>`,
        "u",
      ),
    );
    expect(bodyLines(file).map(words)).toContain("⟦equation t_e = (4800)/(20) = 240 min⟧");
    editBody(file, (ls) => turned(ls, () => true, "accept"));
    expect((await runAo(["save", file], {})).exit).toBe(0);
    expect((await reopenedLines(file)).map(words)).toContain(
      "⟦equation t_e = (4800)/(20) = 240 min⟧",
    );
  });

  it("edits its own pending insertion in place in a later tracked save", async () => {
    const file = basin();
    expect((await saved(file, ONE_FIGURE_EACH, true)).exit).toBe(0);
    editBody(file, (ls) => ls.map((l) => l.replace("= 200 min⟧", "= 210 min⟧")));
    const said = await runAo(["save", file, "--track"], {});
    expect(said.exit, said.text).toBe(0);
    expect(mainXml(file)).toMatch(marked(" = ", "240", "210", " min"));
    const lines = bodyLines(file);
    expect(lines.map(words)).toContain("⟦equation t_d = (4800)/(20) = 210 min⟧");
    expect(attached(lines)).toEqual(
      expect.arrayContaining(['↳ your pending deletion: "240"', '↳ your pending insertion: "210"']),
    );
  });

  it("deletes an equation holding its own changes whole, those changes folded into the deletion", async () => {
    const file = basin();
    expect((await saved(file, ONE_FIGURE_EACH, true)).exit).toBe(0);
    editBody(file, (ls) =>
      ls.map((l) =>
        l.includes("⟦equation t_d") ? l.replace(/⟦equation t_d[^⟧]*⟧/u, "About three hours.") : l,
      ),
    );
    const said = await runAo(["save", file, "--track"], {});
    expect(said.exit, said.text).toBe(0);
    const xml = mainXml(file);
    const gone =
      /<w:del [^>]*>(<m:oMathPara>[\s\S]*?<\/m:oMathPara>)<\/w:del>/u.exec(xml)?.[1] ?? "";
    expect(joined(gone)).toBe(DRAIN);
    editBody(file, (ls) => turned(ls, () => true, "reject"));
    expect((await runAo(["save", file], {})).exit).toBe(0);
    expect(joined(mainXml(file))).toContain(DRAIN);
  });
});

describe("an equation that holds another author's pending changes", () => {
  const HER_LINES = [
    '↳ pending deletion by Ottoline Brack: "20"',
    '↳ pending insertion by Ottoline Brack: "24"',
    '↳ pending deletion by Ottoline Brack: "240 min"',
    '↳ pending insertion by Ottoline Brack: "200 min"',
  ];

  it("reads as its accepted view, lists each change, and takes an accept of one and a reject of another", async () => {
    const file = basin(HERS);
    expect((await runAo(["open", file], {})).exit).toBe(0);
    const lines = bodyLines(file);
    expect(lines.map(words)).toContain("⟦equation t_d = (4800)/(24) = 200 min⟧");
    expect(attached(lines)).toEqual(HER_LINES);
    editBody(file, (ls) => {
      const accepted = turned(ls, (l) => /"2[04]"$/u.test(l), "accept");
      return turned(accepted, (l) => / min"$/u.test(l), "reject");
    });
    const said = await runAo(["save", file], {});
    expect(said.exit, said.text).toBe(0);
    const xml = mainXml(file);
    expect(xml).not.toMatch(/<w:(?:del|ins) /u);
    const again = await reopenedLines(file);
    expect(again.map(words)).toContain("⟦equation t_d = (4800)/(24) = 240 min⟧");
    expect(attached(again)).toEqual([]);
  });

  it("keeps them through a tracked edit of another of its runs", async () => {
    const file = basin(HERS);
    const said = await saved(file, (ls) => ls.map((l) => l.replace("(4800)", "(5400)")), true);
    expect(said.exit, said.text).toBe(0);
    const xml = mainXml(file);
    for (const hers of [
      hersDel(31, "20"),
      hersIns(32, "24"),
      hersDel(33, "240 min"),
      hersIns(34, "200 min"),
    ])
      expect(xml).toContain(hers);
    expect(xml).toMatch(
      new RegExp(
        `<w:del [^>]*>${esc(mr("4800"))}</w:del><w:ins [^>]*>${esc(mr("5400"))}</w:ins>`,
        "u",
      ),
    );
    const lines = bodyLines(file);
    expect(lines.map(words)).toContain("⟦equation t_d = (5400)/(24) = 200 min⟧");
    expect(attached(lines)).toEqual(
      expect.arrayContaining([
        ...HER_LINES,
        '↳ your pending deletion: "4800"',
        '↳ your pending insertion: "5400"',
      ]),
    );
  });

  it("refuses a save that tracks nothing and changes a word of her insertion, and leaves the file as it was", async () => {
    const file = basin(HERS);
    const was = mainXml(file);
    const said = await saved(
      file,
      (ls) => ls.map((l) => l.replace("= 200 min⟧", "= 210 min⟧")),
      false,
    );
    expect(said.exit).not.toBe(0);
    expect(said.text).toContain("another author's pending insertion");
    expect(mainXml(file)).toBe(was);
  });

  it("nests a deletion of a word of her insertion in hers and puts the new word between its halves", async () => {
    const file = basin(HERS);
    const said = await saved(
      file,
      (ls) => ls.map((l) => l.replace("= 200 min⟧", "= 210 min⟧")),
      true,
    );
    expect(said.exit, said.text).toBe(0);
    expect(mainXml(file)).toMatch(
      new RegExp(
        `<w:ins w:id="34" ${OTTOLINE}><w:del [^>]*w:author="(?!Ottoline)[^"]*"[^>]*>${esc(mr("200"))}</w:del></w:ins><w:ins [^>]*>${esc(mr("210"))}</w:ins><w:ins w:id="\\d+" ${OTTOLINE}>${esc(mr(" min"))}</w:ins>`,
        "u",
      ),
    );
    const lines = bodyLines(file);
    expect(lines.map(words)).toContain("⟦equation t_d = (4800)/(24) = 210 min⟧");
    expect(attached(lines)).toEqual(
      expect.arrayContaining([
        ...HER_LINES,
        '↳ your pending deletion: "200"',
        '↳ your pending insertion: "210"',
      ]),
    );
    editBody(file, (ls) => turned(ls, (l) => l.includes("your pending"), "reject"));
    const back = await runAo(["save", file], {});
    expect(back.exit, back.text).toBe(0);
    expect(joined(mainXml(file))).toContain(hersIns(34, "200 min"));
  });
});
