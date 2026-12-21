// A deck another program made keeps its title and author in a part of that program's naming, which the package's
// relationship reaches: deck.md shows them, a save writes a new one there, and find names the property once.
import { readFileSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, describe, expect, it } from "vitest";
import {
  CONTENT_TYPES_PART,
  DEFAULT_LIMITS,
  openPackage,
  packageParts,
  partXml,
  pptxStarter,
  replaceParts,
  savePackage,
} from "@agentic-office/service/core";
import type { OpenDocument } from "@agentic-office/contracts";
import type { PartName } from "@agentic-office/types";
import { ao } from "./testing/deck-folder.ts";
import { removeCopies, written } from "./testing/files.ts";

afterEach(removeCopies);

const PACKAGE = "http://schemas.openxmlformats.org/package/2006";
const CORE = "/package/services/metadata/core-properties/90ab3e.psmdcp" as PartName;

const opened = (bytes: Uint8Array): OpenDocument => {
  const o = openPackage(bytes, DEFAULT_LIMITS, ["presentation"]);
  if (!o.ok) throw new Error(o.refusal.detail);
  return o.doc;
};
const textOf = (doc: OpenDocument, part: string): string => {
  const x = partXml(doc, part);
  return x?.ok === true ? x.xml.text : "";
};

/** A new deck whose title, author and keywords are in a part as .NET's packaging names and writes it. */
function deck(): string {
  const doc = opened(pptxStarter());
  const rels = "/_rels/.rels" as PartName;
  const r = replaceParts(doc, [
    {
      part: CORE,
      text: `<coreProperties xmlns="${PACKAGE}/metadata/core-properties" xmlns:dc="http://purl.org/dc/elements/1.1/"><dc:title>Plover tally</dc:title><dc:creator>Orla Fenwray</dc:creator><keywords>dotterel</keywords></coreProperties>`,
    },
    {
      part: CONTENT_TYPES_PART,
      text: textOf(doc, CONTENT_TYPES_PART).replace(
        "</Types>",
        `<Override PartName="${CORE}" ContentType="application/vnd.openxmlformats-package.core-properties+xml"/></Types>`,
      ),
    },
    {
      part: rels,
      text: textOf(doc, rels).replace(
        "</Relationships>",
        `<Relationship Id="rP1" Type="${PACKAGE}/relationships/metadata/core-properties" Target="${CORE}"/></Relationships>`,
      ),
    },
  ]);
  if (!r.ok) throw new Error(r.refusal.detail);
  return written("Tally.pptx", savePackage(r.doc));
}

describe("a deck whose properties part .NET's packaging named", () => {
  it("shows its title and author in deck.md, and a save writes a new one where the others are", async () => {
    const file = deck();
    expect((await ao("open", file)).exit).toBe(0);
    const path = join(`${file}.ao`, "deck.md");
    const was = readFileSync(path, "utf8");
    expect(was).toMatch(/^title: Plover tally$/mu);
    expect(was).toMatch(/^author: Orla Fenwray$/mu);
    writeFileSync(path, was.replace(/^author: .*$/mu, "author: Sorrel Ackley"));
    const saved = await ao("save", file);
    expect({ exit: saved.exit, text: saved.text }).toMatchObject({ exit: 0 });
    const now = opened(new Uint8Array(readFileSync(file)));
    expect(textOf(now, CORE)).toContain("<dc:creator>Sorrel Ackley</dc:creator>");
    expect(packageParts(now).map((p) => p.name)).not.toContain("/docProps/core.xml");
  });

  it("has a word of its other properties found by the property's name", async () => {
    const file = deck();
    await ao("open", file);
    expect((await ao("find", file, "dotterel")).text).toContain("the file's keywords property");
  });
});
