// ao bring of comment threads: a reviewer's reply to a comment the file already has joins that thread, and a done
// flag the reviewer set on it is set in the file; a new comment comes with its replies; a tracked formatting change,
// which the bring does not carry, is named, as is a paragraph only one side holds with no tracked change saying so.
import { readFileSync, writeFileSync } from "node:fs";
import { afterEach, describe, expect, it } from "vitest";
import {
  CONTENT_TYPES_PART,
  DEFAULT_LIMITS,
  openPackage,
  partXml,
  replaceParts,
  savePackage,
} from "@agentic-office/service/core";
import type { PartName } from "@agentic-office/types";
import { runAo } from "./cli.ts";
import { bodyLines, removeCopies } from "./testing/files.ts";
import { mainXml, withComments, wordFile } from "./testing/word.ts";

afterEach(removeCopies);

const PERRIN = 'w:author="Perrin Ashgrove" w:date="2026-11-20T08:00:00Z"';
const ISOLDE = 'w:author="Isolde Varnham" w:date="2026-12-01T09:00:00Z"';
const TOBIN = 'w:author="Tobin Oakhurst" w:date="2026-12-02T10:30:00Z"';

const r = (t: string): string => `<w:r><w:t xml:space="preserve">${t}</w:t></w:r>`;
const p = (...runs: string[]): string => `<w:p>${runs.join("")}</w:p>`;
const marks = (ids: readonly number[], t: string): string =>
  ids.map((id) => `<w:commentRangeStart w:id="${id}"/>`).join("") +
  r(t) +
  ids
    .map((id) => `<w:commentRangeEnd w:id="${id}"/><w:r><w:commentReference w:id="${id}"/></w:r>`)
    .join("");
const note = (id: number, who: string, t: string, para: string): string =>
  `<w:comment w:id="${id}" ${who}><w:p w14:paraId="${para}"><w:r><w:t>${t}</w:t></w:r></w:p></w:comment>`;
const ex = (para: string, done: boolean, parent?: string): string =>
  `<w15:commentEx w15:paraId="${para}"${parent === undefined ? "" : ` w15:paraIdParent="${parent}"`} w15:done="${done ? 1 : 0}"/>`;

/** The file with a commentsExtended part of these entries, as Word writes threads and done flags. */
function withThreads(file: string, entries: string): void {
  const opened = openPackage(new Uint8Array(readFileSync(file)), DEFAULT_LIMITS);
  if (!opened.ok) throw new Error(opened.refusal.detail);
  const text = (part: PartName): string => {
    const read = partXml(opened.doc, part);
    return read?.ok === true ? read.xml.text : "";
  };
  const before = (s: string, add: string): string =>
    `${s.slice(0, s.lastIndexOf("</"))}${add}${s.slice(s.lastIndexOf("</"))}`;
  const rels = "/word/_rels/document.xml.rels" as PartName;
  const r2 = replaceParts(opened.doc, [
    {
      part: "/word/commentsExtended.xml" as PartName,
      text: `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w15:commentsEx xmlns:w15="http://schemas.microsoft.com/office/word/2012/wordml">${entries}</w15:commentsEx>`,
    },
    {
      part: rels,
      text: before(
        text(rels),
        '<Relationship Id="rIdThreads1" Type="http://schemas.microsoft.com/office/2011/relationships/commentsExtended" Target="commentsExtended.xml"/>',
      ),
    },
    {
      part: CONTENT_TYPES_PART,
      text: before(
        text(CONTENT_TYPES_PART),
        '<Override PartName="/word/commentsExtended.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.commentsExtended+xml"/>',
      ),
    },
  ]);
  if (!r2.ok) throw new Error(r2.refusal.detail);
  writeFileSync(file, savePackage(r2.doc));
}

const MEET = "The committee answers to the members at the ";
const LOST = "Lost property goes to the office by the slipway door.";

describe("ao bring, comment threads", () => {
  it("threads a reply under the file's own comment, sets the done flag the copy set, and brings a new thread whole", async () => {
    const file = wordFile(
      "Rules.docx",
      p(r(MEET), marks([1], "spring meeting"), r(".")) + p(r(LOST)),
    );
    withComments(file, note(1, PERRIN, "Is this still the date?", "0A0B0C01"));
    withThreads(file, ex("0A0B0C01", false));
    const isolde = wordFile(
      "Rules (Isolde).docx",
      p(r(MEET), marks([1, 2], "spring meeting"), r(".")) + p(r(LOST)),
    );
    withComments(
      isolde,
      note(1, PERRIN, "Is this still the date?", "0A0B0C01") +
        note(2, ISOLDE, "Yes, it stays in May.", "0A0B0C02"),
    );
    withThreads(isolde, ex("0A0B0C01", true) + ex("0A0B0C02", false, "0A0B0C01"));
    const tobin = wordFile(
      "Rules (Tobin).docx",
      p(r(MEET), marks([1], "spring meeting"), r(".")) +
        p(r("Lost property goes to the office by the "), marks([4, 5], "slipway door"), r(".")),
    );
    withComments(
      tobin,
      note(1, PERRIN, "Is this still the date?", "0A0B0C01") +
        note(4, TOBIN, "Which door is this?", "0A0B0C04") +
        note(5, TOBIN, "The east one, I think.", "0A0B0C05"),
    );
    withThreads(
      tobin,
      ex("0A0B0C01", false) + ex("0A0B0C04", false) + ex("0A0B0C05", false, "0A0B0C04"),
    );
    const said = await runAo(["bring", file, isolde, tobin], {});
    expect(said.exit, said.text).toBe(0);
    expect(said.text).toContain("- Rules (Isolde).docx: Isolde Varnham 0 changes, 1 comment");
    expect(said.text).toContain("- Rules (Tobin).docx: Tobin Oakhurst 0 changes, 2 comments");
    expect(said.text).toContain("Rules.docx now holds 0 pending changes and 4 comments.");
    const lines = bodyLines(file).filter((l) => l.includes("↳"));
    expect(lines).toEqual([
      '  ↳ resolved #1 by Perrin Ashgrove on "spring meeting": Is this still the date?',
      "  ↳ reply #1 by Isolde Varnham: Yes, it stays in May.",
      '  ↳ comment #2 by Tobin Oakhurst on "slipway door": Which door is this?',
      "  ↳ reply #2 by Tobin Oakhurst: The east one, I think.",
    ]);
  });

  it("names a tracked formatting change, and a paragraph only one side holds", async () => {
    const file = wordFile("Rules.docx", p(r(MEET + "spring meeting.")) + p(r(LOST)));
    const isolde = wordFile(
      "Rules (Isolde).docx",
      p(
        r(MEET),
        `<w:r><w:rPr><w:b/><w:rPrChange w:id="7" ${ISOLDE}><w:rPr/></w:rPrChange></w:rPr><w:t>spring meeting</w:t></w:r>`,
        r("."),
      ) +
        p(r(LOST)) +
        p(r("Boats are washed down after each outing.")),
    );
    const said = await runAo(["bring", file, isolde], {});
    expect(said.exit, said.text).toBe(0);
    expect(said.text).toContain(
      'In "The committee answers to the members at the…", Isolde Varnham (Rules (Isolde).docx) changed the formatting, tracked, which ao bring does not carry: not brought.',
    );
    expect(said.text).toContain(
      'Rules (Isolde).docx holds "Boats are washed down after each outing.", which the file lacks, and no tracked change inserts it: not brought.',
    );
    expect(mainXml(file)).not.toContain("w:rPrChange");
  });
});
