// On a deck whose master has no p:hf (an optional element, CT_SlideMaster, which decks other tools write often lack),
// a new slide on a layout no slide uses carries the footer and number its sibling slides show, the footer's words
// theirs, where its layout places them. A deck whose slides show no number gives none to the new slide.
import { readFileSync, rmSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import type { PartName } from "@agentic-office/types";
import {
  DEFAULT_LIMITS,
  openPackage,
  packageParts,
  partXml,
  replaceParts,
  savePackage,
} from "@agentic-office/service/core";
import { afterEach, expect, it } from "vitest";
import { ao, slidePath } from "./testing/deck-folder.ts";
import { removeCopies, written } from "./testing/files.ts";

afterEach(removeCopies);

/** The file with every part matching `name` through `edit`, which must change one. */
function rewritten(file: string, name: RegExp, edit: (xml: string) => string): void {
  const o = openPackage(new Uint8Array(readFileSync(file)), DEFAULT_LIMITS, ["presentation"]);
  if (!o.ok) throw new Error("the file does not open");
  const parts = packageParts(o.doc).flatMap((p) => {
    const x = name.test(p.name) ? partXml(o.doc, p.name) : undefined;
    return x?.ok === true && edit(x.xml.text) !== x.xml.text ? [{ part: p.name as PartName, text: edit(x.xml.text) }] : [];
  });
  if (parts.length === 0) throw new Error(`no part matching ${String(name)} changed`);
  const r = replaceParts(o.doc, parts);
  if (!r.ok) throw new Error("the parts were not replaced");
  writeFileSync(file, savePackage(r.doc));
}

/** The name of the layout in theme.md whose placeholders are `places`. */
const layoutOf = (file: string, places: string): string =>
  new RegExp(`^- "([^"]+)": ${places} · `, "mu").exec(readFileSync(join(`${file}.ao`, "theme.md"), "utf8"))?.[1] ??
  "";

/** A deck of two content slides with a footer, saved, its master's p:hf taken out, and opened. */
async function stripped(number: boolean): Promise<string> {
  const file = written("Sallow ledger.pptx", new Uint8Array());
  rmSync(file);
  await ao("new", file);
  const deck = join(`${file}.ao`, "deck.md");
  writeFileSync(deck, readFileSync(deck, "utf8").replace(/^footer: *$/mu, "footer: Ostwick guild"));
  const content = layoutOf(file, "title, content");
  for (const [n, t] of [[2, "Sallow ledger"], [3, "Sallow tally"]] as const)
    writeFileSync(
      join(`${file}.ao`, "slides", `0${n}.md`),
      `# slide · layout "${content}"\ntitle: ${t}\ncontent:\n  • ${t} rows\n`,
    );
  expect((await ao("save", file)).exit).toBe(0);
  await ao("close", file);
  rewritten(file, /^\/ppt\/slideMasters\/slideMaster\d+\.xml$/u, (x) => x.replace(/<p:hf\b[^>]*\/>/u, ""));
  if (!number)
    rewritten(file, /^\/ppt\/slides\/slide\d+\.xml$/u, (x) =>
      x.replace(/<p:sp>(?:(?!<\/p:sp>).)*?<p:ph type="sldNum"(?:(?!<\/p:sp>).)*?<\/p:sp>/su, ""),
    );
  await ao("open", file);
  return file;
}

async function sides(file: string): Promise<string> {
  const pair = layoutOf(file, "title, left, right");
  writeFileSync(
    join(`${file}.ao`, "slides", "04.md"),
    `# slide · layout "${pair}"\ntitle: Pellam sides\nleft:\n  • Ferrule\nright:\n  • Tamping\n`,
  );
  expect((await ao("save", file)).exit).toBe(0);
  return readFileSync(slidePath(file, 4), "utf8");
}

it("gives a new slide on an unused layout the footer and number its siblings show", async () => {
  const file = await stripped(true);
  expect(readFileSync(slidePath(file, 3), "utf8")).toMatch(/ footer · .*: Ostwick guild$/mu);
  const made = await sides(file);
  expect(made).toMatch(/^\{[a-z0-9]+\} footer · .*: Ostwick guild$/mu);
  expect(made).toMatch(/^\{[a-z0-9]+\} slide number · /mu);
});

it("gives no number to a new slide where its siblings show none", async () => {
  const file = await stripped(false);
  const made = await sides(file);
  expect(made).toMatch(/^\{[a-z0-9]+\} footer · .*: Ostwick guild$/mu);
  expect(made).not.toMatch(/ slide number · /u);
});
