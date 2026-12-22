// ao find gives the words of a deck wherever they stand, in its slides or its properties, with the folder open or
// closed.
import { readFileSync, rmSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import type { OpenDocument } from "@agentic-office/contracts";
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
import type { PartName } from "@agentic-office/types";
import { afterEach, describe, expect, it } from "vitest";
import { ao, edit } from "./testing/deck-folder.ts";
import { removeCopies, written } from "./testing/files.ts";

afterEach(removeCopies);

describe("in a closed deck", () => {
  it("finds a slide's words with no folder open, naming the slide", async () => {
    const file = written("Pellmore sorting.pptx", new Uint8Array());
    rmSync(file);
    expect((await ao("new", file)).exit).toBe(0);
    edit(file, 1, /\} title · /u, (l) => `${l.replace(/: *$/u, "")}: Pellmore sorting`);
    edit(file, 1, /\} subtitle · /u, (l) => `${l.replace(/: *$/u, "")}: the trays open in week 19`);
    expect((await ao("save", file)).exit).toBe(0);
    expect((await ao("close", file)).exit).toBe(0);
    const found = await ao("find", file, "week 19");
    expect(found.text).not.toMatch(/is nowhere/u);
    expect(found.text).toMatch(/^- slide 1 \(\S+\): "the trays open in week 19"$/mu);
    const none = await ao("find", file, "shelf ladder");
    expect(none.text).toMatch(/^"shelf ladder" is nowhere in Pellmore sorting\.pptx: /u);
  });
});

describe("in the file's properties", () => {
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
        text: `<coreProperties xmlns="${PACKAGE}/metadata/core-properties" xmlns:dc="http://purl.org/dc/elements/1.1/"><dc:title>Plover tally</dc:title><dc:creator>Tarn Loxley</dc:creator><keywords>dotterel</keywords></coreProperties>`,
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
      expect(was).toMatch(/^author: Tarn Loxley$/mu);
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
});
