// ao bring never fails whole for one change: a change its own check finds it cannot write right is left out and
// named under "Not brought as it stood" with what the reviewer did, in a person's words (who, which paragraph, how
// it read before and after), and every other change of every copy is brought. No line of the bring names a revision
// id or a shape.
import { readFileSync } from "node:fs";
import { afterEach, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { removeCopies } from "./testing/files.ts";
import { mainXml, wordFile } from "./testing/word.ts";

afterEach(removeCopies);

const OTTOLINE = 'w:author="Ottoline Fairbrass" w:date="2026-12-10T09:00:00Z"';
const BRIONY = 'w:author="Briony Quennell" w:date="2026-12-11T15:30:00Z"';
// An insertion with no author: ao's review cannot decide it, so the bring's check finds it wrong once written.
const NAMELESS = 'w:date="2026-12-10T09:05:00Z"';
const r = (t: string): string => `<w:r><w:t xml:space="preserve">${t}</w:t></w:r>`;
const p = (...runs: string[]): string => `<w:p>${runs.join("")}</w:p>`;
const ins = (id: number, who: string, t: string): string =>
  `<w:ins w:id="${id}" ${who}>${r(t)}</w:ins>`;
const del = (id: number, who: string, t: string): string =>
  `<w:del w:id="${id}" ${who}><w:r><w:delText xml:space="preserve">${t}</w:delText></w:r></w:del>`;
const INTERNAL =
  /rev:\d|move_unpaired|malformed|revision_without_author|nested_too_deep|duplicate_id/u;

const FILE = [
  p(r("The Thistlemoor Allotment Society meets on the second Tuesday of each month.")),
  p(r("Each plot holder pays a rent of twelve pounds a season.")),
  p(r("The gates open at six and lock at sunset.")),
  p(r("Children work only with a holder beside them.")),
].join("");

it("leaves out the one change its check finds wrong, names it in words, and brings every other", async () => {
  const file = wordFile("Plots.docx", FILE);
  const odile = wordFile(
    "Plots (Ottoline).docx",
    [
      p(r("The Thistlemoor Allotment Society meets on the second Tuesday of each month.")),
      p(
        r("Each plot holder pays a rent of "),
        del(3, OTTOLINE, "twelve"),
        ins(4, OTTOLINE, "fifteen"),
        r(" pounds a season."),
      ),
      p(r("The gates open at six"), ins(5, NAMELESS, " on weekdays"), r(" and lock at sunset.")),
      p(r("Children work only with a holder beside them.")),
    ].join(""),
  );
  const wren = wordFile(
    "Plots (Briony).docx",
    [
      p(r("The Thistlemoor Allotment Society meets on the second Tuesday of each month.")),
      p(r("Each plot holder pays a rent of twelve pounds a season.")),
      p(r("The gates open at six and lock at sunset.")),
      p(r("Children work only with a holder"), ins(9, BRIONY, " or a coach"), r(" beside them.")),
    ].join(""),
  );
  const said = await runAo(["bring", file, odile, wren], {});
  expect(said.exit, said.text).toBe(0);
  expect(said.text).toMatch(/^Brought into Plots\.docx from 2 copies:/u);
  expect(said.text).not.toMatch(INTERNAL);
  const left = said.text.split("\n").filter((l) => l.startsWith("- In "));
  expect(left).toHaveLength(1);
  expect(left[0]).toContain('"The gates open at six and lock at sunset."');
  expect(left[0]).toContain("an author with no name (Plots (Ottoline).docx)");
  expect(left[0]).toContain('typed " on weekdays"');
  expect(left[0]).toContain('reads "The gates open at six on weekdays and lock at sunset."');
  expect(left[0]).toContain("not brought");
  const xml = mainXml(file);
  expect(xml).toMatch(
    new RegExp(
      `<w:del w:id="\\d+" ${OTTOLINE}><w:r><w:delText xml:space="preserve">twelve</w:delText></w:r></w:del>`,
      "u",
    ),
  );
  expect(xml).toMatch(
    new RegExp(
      `<w:ins w:id="\\d+" ${OTTOLINE}><w:r><w:t xml:space="preserve">fifteen</w:t></w:r></w:ins>`,
      "u",
    ),
  );
  expect(xml).toMatch(
    new RegExp(
      `<w:ins w:id="\\d+" ${BRIONY}><w:r><w:t xml:space="preserve"> or a coach</w:t></w:r></w:ins>`,
      "u",
    ),
  );
  expect(xml).not.toContain("on weekdays");
});

it("writes nothing when the one change of the copies is the one left out, and says which it is", async () => {
  const file = wordFile("Plots.docx", FILE);
  const bytes = readFileSync(file);
  const odile = wordFile(
    "Plots (Ottoline).docx",
    FILE.replace(
      "open at six and",
      `open at six</w:t></w:r>${ins(5, NAMELESS, " on weekdays")}<w:r><w:t xml:space="preserve"> and`,
    ),
  );
  const said = await runAo(["bring", file, odile], {});
  expect(said.exit, said.text).toBe(0);
  expect(said.text).toMatch(/^Nothing to bring into Plots\.docx from 1 copy:/u);
  expect(said.text).not.toMatch(INTERNAL);
  expect(said.text).toMatch(
    /^- In "The gates open at six and lock at sunset\.", an author with no name \(Plots \(Ottoline\)\.docx\) typed " on weekdays".*not brought/mu,
  );
  expect(readFileSync(file).equals(bytes)).toBe(true);
});
