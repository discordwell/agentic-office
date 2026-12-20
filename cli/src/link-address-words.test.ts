// A save here cannot give a link another address. A line that tries is refused in a link's words, not formatting's,
// and the line it gives to write is the link as it was, which saves. A line that changes only a link's words, so that
// they read as another web address than the one it opens, saves with a note that says so.
import { readFileSync, writeFileSync } from "node:fs";
import { afterEach, expect, it } from "vitest";
import {
  DEFAULT_LIMITS,
  openPackage,
  partXml,
  replaceParts,
  savePackage,
} from "@agentic-office/service/core";
import type { PartName } from "@agentic-office/types";
import { runAo } from "./cli.ts";
import { bodyLines, editBody, removeCopies } from "./testing/files.ts";
import { wordFile } from "./testing/word.ts";

afterEach(removeCopies);

const RELS = "/word/_rels/document.xml.rels" as PartName;
const HYPERLINK = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink";

/** A Word file whose one paragraph holds a link to https://thrush.example/rooms, as Word writes an outside link. */
function linked(): string {
  const file = wordFile(
    "Tack room.docx",
    '<w:p><w:r><w:t xml:space="preserve">Book a stall at </w:t></w:r><w:hyperlink r:id="rIdLink1" w:history="1"><w:r><w:rPr><w:rStyle w:val="Hyperlink"/></w:rPr><w:t>thrush.example/rooms</w:t></w:r></w:hyperlink><w:r><w:t xml:space="preserve"> or ask at the gate.</w:t></w:r></w:p>',
  );
  const opened = openPackage(new Uint8Array(readFileSync(file)), DEFAULT_LIMITS);
  if (!opened.ok) throw new Error(opened.refusal.detail);
  const read = partXml(opened.doc, RELS);
  const rels = read?.ok === true ? read.xml.text : "";
  const link = `<Relationship Id="rIdLink1" Type="${HYPERLINK}" Target="https://thrush.example/rooms" TargetMode="External"/>`;
  const r = replaceParts(opened.doc, [{ part: RELS, text: rels.replace("</Relationships>", `${link}</Relationships>`) }]);
  if (!r.ok) throw new Error(r.refusal.detail);
  writeFileSync(file, savePackage(r.doc));
  return file;
}

it("refuses a link's new address in a link's words, and the line it gives to write saves", async () => {
  const file = linked();
  expect((await runAo(["open", file], {})).exit).toBe(0);
  const was = bodyLines(file).find((l) => l.includes("](https://thrush.example/rooms)"));
  expect(was).toBeDefined();
  editBody(file, (ls) => ls.map((l) => l.replaceAll("thrush.example", "plover.example")));
  const refused = await runAo(["save", file], {});
  expect(refused.exit).toBe(1);
  expect(refused.text).not.toContain("cannot change formatting");
  expect(refused.text).toContain("A save cannot add, change or take out a link here");
  expect(refused.text).toContain(`write instead: ${was ?? ""}`);
  editBody(file, (ls) => ls.map((l) => (l.includes("plover.example") ? (was ?? l) : l)));
  const again = await runAo(["save", file], {});
  expect(again.exit, again.text).toBe(0);
  expect(again.text).not.toContain("Not saved");
});

it("says so where a link's new words read as another web address than it opens", async () => {
  const file = linked();
  expect((await runAo(["open", file], {})).exit).toBe(0);
  editBody(file, (ls) => ls.map((l) => l.replace("[thrush.example/rooms]", "[plover.example/rooms]")));
  const saved = await runAo(["save", file], {});
  expect(saved.exit, saved.text).toBe(0);
  expect(saved.text).toContain(
    "the link's words now read as another web address than the one it opens, written in its ( )",
  );
  const plain = await (async () => {
    expect((await runAo(["open", file, "--fresh"], {})).exit).toBe(0);
    editBody(file, (ls) => ls.map((l) => l.replace("Book a stall", "Book a box")));
    return runAo(["save", file], {});
  })();
  expect(plain.exit, plain.text).toBe(0);
  expect(plain.text).not.toContain("another web address");
});
