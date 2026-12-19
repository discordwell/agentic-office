// A direct save over a pending change of ao's own of a paragraph's, a run's or a section's properties leaves that
// change as it was, beside what the direct save writes, as it does for a table's: a person still decides it, and
// rejecting it gives the properties before the tracked save, accepting it those the direct save wrote.
import { readFileSync } from "node:fs";
import { afterEach, expect, it } from "vitest";
import type { OpenDocument, RevisionKind } from "@agentic-office/contracts";
import {
  decideRevisions,
  DEFAULT_LIMITS,
  mainDocumentPart,
  mintInitialAnchors,
  openPackage,
  partXml,
  revisionsOf,
} from "@agentic-office/service/core";
import { runAo } from "./cli.ts";
import { copied, editBody, removeCopies } from "./testing/files.ts";
import { mainXml, wordFile } from "./testing/word.ts";

afterEach(removeCopies);

const t = (s: string): string => `<w:p><w:r><w:t>${s}</w:t></w:r></w:p>`;

/** The main part's markup once the file's one pending change of `kind` is accepted or rejected. */
function decided(file: string, kind: RevisionKind, choice: "accept" | "reject"): string {
  const r = openPackage(new Uint8Array(readFileSync(file)), DEFAULT_LIMITS);
  if (!r.ok) throw new Error(r.refusal.detail);
  let k = 0;
  const entropy = { bytes: (n: number) => new Uint8Array(n).map((_, i) => (i === n - 1 ? ++k : 0)) };
  const state = { doc: r.doc, anchors: mintInitialAnchors(r.doc, entropy) };
  const [change, ...more] = revisionsOf(r.doc).entries.filter((e) => e.kind === kind);
  expect(change).toBeDefined();
  expect(more).toEqual([]);
  if (change === undefined) return "";
  const d = decideRevisions(state, [change.key], choice);
  if (!d.ok) throw new Error(`${choice}: ${d.shape}`);
  const doc: OpenDocument = d.state.doc;
  const read = partXml(doc, mainDocumentPart(doc));
  return read?.ok === true ? read.xml.text : "";
}

async function heldBy(file: string): Promise<string> {
  const said = await runAo(["bring", file, copied(file, "copy.docx")], {});
  return /now holds (.*?) and/u.exec(said.text)?.[1] ?? said.text;
}

/** The file saved with `edit` tracked, then laid out anew and saved with `then` directly; the tracked file's markup. */
async function trackedThenDirect(
  edit: (l: string) => string,
  then: (l: string) => string,
): Promise<{ file: string; tracked: string }> {
  const file = wordFile("Kelp.docx", [t("Kelp tally"), t("The skiffs came in at dusk.")].join(""));
  expect((await runAo(["open", file, "--track"], {})).exit).toBe(0);
  editBody(file, (ls) => ls.map(edit));
  expect((await runAo(["save", file, "--track"], {})).text).toContain('tracked as "Agent"');
  const tracked = mainXml(file);
  expect((await runAo(["close", file], {})).exit).toBe(0);
  expect((await runAo(["open", file], {})).exit).toBe(0);
  editBody(file, (ls) => ls.map(then));
  expect((await runAo(["save", file], {})).text).toContain('made directly as "Agent"');
  return { file, tracked };
}

/** The change element of kind `name` in the markup, whole. */
const changeOf = (xml: string, name: string): string =>
  new RegExp(`<w:${name} [^>]*>.*?</w:${name}>`, "u").exec(xml)?.[0] ?? "none";

it("keeps a heading's pending change of ao's own after a direct save makes it another level", async () => {
  const { file, tracked } = await trackedThenDirect(
    (l) => l.replace(/^(\{\w+\}) Kelp tally$/u, "$1 # Kelp tally"),
    (l) => l.replace(/^(\{\w+\}) # Kelp tally$/u, "$1 ## Kelp tally"),
  );
  expect(changeOf(mainXml(file), "pPrChange")).toBe(changeOf(tracked, "pPrChange"));
  expect(mainXml(file)).toContain('<w:pStyle w:val="Heading2"/>');
  expect(await heldBy(file)).toBe("1 pending change (Agent 1)");
  expect(decided(file, "paragraph_format", "reject")).not.toContain("w:pStyle");
  expect(decided(file, "paragraph_format", "accept")).toContain('<w:pStyle w:val="Heading2"/>');
});

it("keeps a run's pending change of ao's own after a direct save adds to its format", async () => {
  const { file, tracked } = await trackedThenDirect(
    (l) => l.replace("The skiffs came", "The **skiffs** came"),
    (l) => l.replace("The **skiffs** came", "The <u>**skiffs**</u> came"),
  );
  expect(changeOf(mainXml(file), "rPrChange")).toBe(changeOf(tracked, "rPrChange"));
  expect(await heldBy(file)).toBe("1 pending change (Agent 1)");
  expect(decided(file, "format", "reject")).not.toMatch(/<w:b\/>|<w:u /u);
  expect(decided(file, "format", "accept")).toContain('<w:b/><w:u w:val="single"/>');
});

it("keeps a section's pending change of ao's own after a direct save sets its margins", async () => {
  const { file, tracked } = await trackedThenDirect(
    (l) => l.replace(/^\[(\w+) portrait · /u, "[$1 landscape · "),
    (l) => l.replace(/margins \d+ pt\] ⟦end/u, "margins 36 pt] ⟦end"),
  );
  expect(changeOf(mainXml(file), "sectPrChange")).toBe(changeOf(tracked, "sectPrChange"));
  expect(mainXml(file)).toContain('w:top="720"');
  expect(await heldBy(file)).toBe("1 pending change (Agent 1)");
  expect(decided(file, "section_format", "reject")).not.toContain('w:orient="landscape"');
  expect(decided(file, "section_format", "accept")).toMatch(/w:orient="landscape".*w:top="720"/u);
});
