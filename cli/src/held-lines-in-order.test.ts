// A save that writes part of a rewritten body leaves the lines it holds back between the neighbours the agent gave
// them, before a later line written with no anchor and paired with its paragraph, and its receipt counts every line
// it names in the folder the save leaves: the line named and the other line its words name. Fixing that line as the
// receipt says and saving gives the order the agent wrote. Two lines next to each other, both like one paragraph and
// neither with an anchor, are that paragraph split: saved as the same edit with its anchor on the first line.
import { readFileSync, rmSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { removeCopies, written } from "./testing/files.ts";
import { mainXml } from "./testing/word.ts";

afterEach(removeCopies);

const END = "[Letter portrait · margins 72 pt] ⟦end of the document⟧";
const EAST =
  "The east hedge holds hawthorn and blackthorn in equal parts, with a thin run of hazel at the lane end.";
const WEST =
  "The west hedge holds field maple and elder in equal parts, with a wide gap where the old gate stood.";
const SURVEY = [
  "Hedgerow survey",
  "# Findings",
  `${EAST} ${WEST}`,
  "# Next season",
  "We will walk both hedges again in the first week of the thaw and note any new gaps.",
];
const PLAN =
  "We will walk both hedges again in the first week of the thaw, and we will note any new gaps.";
/** The body rewritten with no anchor but the title's, two blank lines after it. */
const REWRITTEN = [
  "",
  "",
  "# Findings",
  `- **East:** ${EAST}`,
  "- **Lane:** The verge along the lane was cut too early this year.",
  `- **West:** ${WEST}`,
  "# Plan",
  PLAN,
  END,
];

const body = (file: string): string => join(`${file}.ao`, "body.md");
const lines = (file: string): string[] =>
  readFileSync(body(file), "utf8")
    .split("\n")
    .filter((l) => l.trim() !== "");
const unanchored = (l: string): string => l.replace(/^\{[0-9a-z]{6}\} /u, "").replace(" ⟨•⟩", "");
const paragraphs = (file: string): string[] =>
  mainXml(file)
    .split("</w:p>")
    .map((p) => [...p.matchAll(/<w:t(?: [^>]*)?>([^<]*)<\/w:t>/gu)].map((m) => m[1]).join(""))
    .filter((t) => t !== "");

it("keeps held lines in the agent's order and counts the lines a refusal names in its folder", async () => {
  const file = written("hedge survey.docx", new Uint8Array());
  rmSync(file);
  expect((await runAo(["new", file], {})).exit).toBe(0);
  writeFileSync(body(file), `${[...SURVEY, END].join("\n")}\n`);
  expect((await runAo(["save", file], {})).exit).toBe(0);
  const title = lines(file)[0] ?? "";
  writeFileSync(body(file), `${[title, ...REWRITTEN].join("\n")}\n`);
  const saved = await runAo(["save", file], {});
  expect(saved.text).toContain("Not written, and left in your files as you wrote them:");

  const named = /^- body\.md line (\d+): This line and line (\d+) have no anchor/mu.exec(saved.text);
  const now = lines(file);
  const at = (n: string | undefined): string => now[Number(n) - 1] ?? "";
  const both = [`- **East:** ${EAST}`, `- **West:** ${WEST}`];
  expect([at(named?.[1]), at(named?.[2])].sort()).toEqual(both);
  expect(now.map(unanchored)).toEqual([title, ...REWRITTEN.slice(2)].map(unanchored));

  const instead = /^ {2}write instead: (.*)$/mu.exec(saved.text)?.[1] ?? "";
  const fixed = now.map((l, k) => (k === Number(named?.[1]) - 1 ? instead : l));
  writeFileSync(body(file), `${fixed.join("\n")}\n`);
  const again = await runAo(["save", file], {});
  expect(again.exit, again.text).toBe(0);
  expect(paragraphs(file)).toEqual([
    "Hedgerow survey",
    "Findings",
    `East: ${EAST}`,
    "Lane: The verge along the lane was cut too early this year.",
    `West: ${WEST}`,
    "Plan",
    PLAN,
  ]);
});

const NORTH = "The north pond holds frogspawn in the reeds by the jetty most springs.";
const SOUTH = "The south pond dries out by midsummer and holds newts only in wet years.";
const POND = ["Pond notes", `${NORTH} ${SOUTH}`, "We clear the duckweed each autumn."];

/** The pond notes, then a tracked save of the middle paragraph split in two, its anchor on the first or on none. */
async function splitPond(anchored: boolean): Promise<{ readonly file: string; readonly text: string }> {
  const file = written(`pond ${anchored ? "anchored" : "split"}.docx`, new Uint8Array());
  rmSync(file);
  expect((await runAo(["new", file], {})).exit).toBe(0);
  writeFileSync(body(file), `${[...POND, END].join("\n")}\n`);
  expect((await runAo(["save", file, "--close"], {})).exit).toBe(0);
  expect((await runAo(["open", file, "--track"], {})).exit).toBe(0);
  const [title, middle, last] = lines(file).map((l) => /^\{[0-9a-z]{6}\}/u.exec(l)?.[0] ?? "");
  const first = anchored ? `${middle} ${NORTH}` : NORTH;
  writeFileSync(
    body(file),
    `${[`${title} ${POND[0]}`, first, SOUTH, `${last} ${POND[2]}`, END].join("\n")}\n`,
  );
  const saved = await runAo(["save", file], {});
  return { file, text: saved.text };
}

it("reads two lines next to each other, both like one paragraph, as it split", async () => {
  const split = await splitPond(false);
  expect(split.text).not.toContain("have no anchor");
  expect(paragraphs(split.file)).toEqual([POND[0], NORTH, SOUTH, POND[2]]);
  const anchored = await splitPond(true);
  const undated = (xml: string): string => xml.replace(/ w:date="[^"]*"/gu, "");
  expect(undated(mainXml(split.file))).toBe(undated(mainXml(anchored.file)));
  expect(split.text).toBe(anchored.text.replaceAll("pond anchored", "pond split"));
});
