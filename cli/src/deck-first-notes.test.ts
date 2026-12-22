// Speaker notes on a deck whose file has no notes master, as a web editor's export and many a script's file: the notes
// typed under a slide are in the file after the save, with one notes master that PowerPoint lists, in the deck's own
// faces, whichever slides take theirs first; and so where the file names a notes master it does not hold.
import { readFileSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, describe, expect, it } from "vitest";
import type { OpenDocument } from "@agentic-office/contracts";
import type { PartName } from "@agentic-office/types";
import { DEFAULT_LIMITS, openPackage, partXml, replaceParts, savePackage, withoutParts } from "@agentic-office/service/core";
import { ao, notesOf, reread, slidePath } from "./testing/deck-folder.ts";
import { removeCopies, written } from "./testing/files.ts";
import { bridgeDeck, NOTE } from "./testing/bridge-deck.ts";

afterEach(removeCopies);

const PRESENTATION = "/ppt/presentation.xml" as PartName;
const MASTER = "/ppt/notesMasters/notesMaster1.xml";
const NOTES = "/ppt/notesSlides/notesSlide1.xml";
const relsOf = (part: string): PartName => part.replace(/([^/]+)$/u, "_rels/$1.rels") as PartName;

function opened(bytes: Uint8Array): OpenDocument {
  const o = openPackage(bytes, DEFAULT_LIMITS, ["presentation"]);
  if (!o.ok) throw new Error(o.refusal.reason);
  return o.doc;
}

function text(doc: OpenDocument, part: string): string {
  const x = partXml(doc, part as PartName);
  if (x?.ok !== true) throw new Error(`${part} is not in the file`);
  return x.xml.text;
}

/** The bridge deck without its notes master and notes; `named`: the presentation still names the master. */
function bare(named = false): Uint8Array {
  const doc = opened(bridgeDeck());
  const cut = (part: PartName, ...finds: RegExp[]) => ({ part, text: finds.reduce((t, f) => t.replace(f, ""), text(doc, part)) });
  const edits = [
    cut("/[Content_Types].xml" as PartName, /<Override[^>]*notesMaster1\.xml[^>]*>/u, /<Override[^>]*notesSlide1\.xml[^>]*>/u, /<Override[^>]*theme2\.xml[^>]*>/u),
    cut(relsOf("/ppt/slides/slide2.xml"), /<Relationship [^>]*notesSlide1\.xml[^>]*>/u),
    ...(named ? [] : [cut(PRESENTATION, /<p:notesMasterIdLst>.*?<\/p:notesMasterIdLst>/u), cut(relsOf(PRESENTATION), /<Relationship [^>]*notesMaster1\.xml[^>]*>/u)]),
  ];
  const parts = [MASTER, relsOf(MASTER), NOTES, relsOf(NOTES), "/ppt/theme/theme2.xml"] as PartName[];
  const less = replaceParts(doc, edits);
  const out = less.ok ? withoutParts(less.doc, parts) : less;
  if (!out.ok) throw new Error(out.refusal.detail);
  return savePackage(out.doc);
}

/** `lines` typed under slide n's notes line. */
function say(file: string, n: number, ...lines: string[]): void {
  const path = slidePath(file, n);
  const was = readFileSync(path, "utf8");
  expect(was).toMatch(/^notes \{[a-z0-9]+\}:$/mu);
  writeFileSync(path, `${was.trimEnd()}\n${lines.map((l) => `  ${l}`).join("\n")}\n`);
}

/** What the saved file holds of notes masters: how many, whether listed after the slide masters, and its body face. */
function mastersIn(file: string): { files: number; listed: boolean; related: number; face: string } {
  const doc = opened(new Uint8Array(readFileSync(file)));
  const types = text(doc, "/[Content_Types].xml");
  const rels = text(doc, relsOf(PRESENTATION));
  const id = /<\/p:sldMasterIdLst><p:notesMasterIdLst><p:notesMasterId r:id="([^"]+)"\/><\/p:notesMasterIdLst>/u.exec(text(doc, PRESENTATION))?.[1];
  const master = new RegExp(`<Relationship [^>]*Id="${id ?? "none"}"[^>]*Target="([^"]+)"`, "u").exec(rels)?.[1];
  const theme = /theme\d+\.xml/u.exec(text(doc, relsOf(`/ppt/${master ?? "none"}`)))?.[0] ?? "none";
  return {
    files: types.match(/notesMaster\+xml/gu)?.length ?? 0,
    listed: id !== undefined,
    related: rels.match(/relationships\/notesMaster"/gu)?.length ?? 0,
    face: /<a:minorFont>\s*<a:latin typeface="([^"]+)"/u.exec(text(doc, `/ppt/theme/${theme}`))?.[1] ?? "",
  };
}

const ONE = { files: 1, listed: true, related: 1, face: "Calibri" };

describe("the first speaker notes of a deck with no notes master", () => {
  it("are in the file, those of two slides on one notes master, and so are the next save's", async () => {
    const file = written("Footbridge.pptx", bare());
    expect((await ao("open", file)).exit).toBe(0);
    say(file, 2, "Hand the photographs round", "Wait for the back row");
    say(file, 5, "Name who decides");
    expect(await ao("save", file)).toMatchObject({ exit: 0 });
    expect(notesOf(await reread(file, 2))).toMatch(/Hand the photographs round\n.*Wait for the back row/u);
    expect(notesOf(await reread(file, 5))).toContain("Name who decides");
    expect(mastersIn(file)).toEqual(ONE);

    say(file, 3, "Prices are from May");
    expect(await ao("save", file)).toMatchObject({ exit: 0 });
    expect(notesOf(await reread(file, 3))).toContain("Prices are from May");
    expect(mastersIn(file)).toEqual(ONE);
  });

  it("are in the file where they come with a new slide", async () => {
    const file = written("Footbridge.pptx", bare());
    await ao("open", file);
    writeFileSync(join(`${file}.ao`, "slides", "03a.md"), '# slide · layout "Title and Content"\ntitle: Who pays\ncontent:\n  • The parish\n  • The county\nnotes:\n  Say that the grant is not certain\n');
    expect(await ao("save", file)).toMatchObject({ exit: 0 });
    expect(notesOf(await reread(file, 4))).toContain("Say that the grant is not certain");
    expect(mastersIn(file)).toEqual(ONE);
  });

  it("are in the file where it names a notes master it does not hold", async () => {
    const file = written("Footbridge.pptx", bare(true));
    await ao("open", file);
    say(file, 2, NOTE);
    expect(await ao("save", file)).toMatchObject({ exit: 0 });
    expect(notesOf(await reread(file, 2))).toContain(NOTE);
    expect(mastersIn(file)).toEqual(ONE);
  });
});
