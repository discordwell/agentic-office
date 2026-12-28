// What a file keeps of its own pages beside them, the picture of its first page and the list of its titles, after a
// change, a join and a make: Office makes both anew as it saves, and neither may keep what somebody took out.
import { CONTENT_TYPES_PART, DEFAULT_LIMITS, openPackage, packageParts, partXml, replaceParts, savePackage, type PartEdit } from "@agentic-office/service/core";
import type { PartName } from "@agentic-office/types";
import { expect, test } from "vitest";
import { change, join, make, read, type Edit } from "./index.ts";
import { book } from "./testing/book.ts";
import { harbour } from "./testing/deck.ts";
import { HEADING, para, run, word } from "./testing/word.ts";

const BY = { author: "Ann Teal" };
const DOCS = "http://schemas.openxmlformats.org/officeDocument/2006";
type Group = readonly [label: string, titles: readonly string[]];
const opened = (file: Uint8Array) => {
  const r = openPackage(file, DEFAULT_LIMITS, ["wordprocessing", "spreadsheet", "presentation"]);
  if (!r.ok) throw new Error(r.refusal.detail);
  return r.doc;
};
const textOf = (file: Uint8Array, part: string): string => {
  const x = partXml(opened(file), part);
  return x?.ok === true ? x.xml.text : "";
};

/** The file as Office leaves it: with a picture of its first page, and these titles in its properties. */
function kept(file: Uint8Array, groups: readonly Group[]): Uint8Array {
  const doc = opened(file);
  const vector = (base: string, items: readonly string[]): string => `<vt:vector size="${items.length}" baseType="${base}">${items.join("")}</vt:vector>`;
  const pairs = groups.flatMap(([label, titles]) => [`<vt:variant><vt:lpstr>${label}</vt:lpstr></vt:variant>`, `<vt:variant><vt:i4>${titles.length}</vt:i4></vt:variant>`]);
  const app = `<Properties xmlns="${DOCS}/extended-properties" xmlns:vt="${DOCS}/docPropsVTypes"><HeadingPairs>${vector("variant", pairs)}</HeadingPairs><TitlesOfParts>${vector("lpstr", groups.flatMap(([, titles]) => titles.map((t) => `<vt:lpstr>${t}</vt:lpstr>`)))}</TitlesOfParts></Properties>`;
  const had = packageParts(doc).some((p) => p.name === "/docProps/app.xml");
  const put = (part: string, end: string, more: string): PartEdit => ({ part: part as PartName, text: textOf(file, part).replace(end, () => `${more}${end}`) });
  const related = `<Relationship Id="rIdPreview" Type="http://schemas.openxmlformats.org/package/2006/relationships/metadata/thumbnail" Target="docProps/thumbnail.jpeg"/>${had ? "" : `<Relationship Id="rIdApp" Type="${DOCS}/relationships/extended-properties" Target="docProps/app.xml"/>`}`;
  const types = `<Override PartName="/docProps/thumbnail.jpeg" ContentType="image/jpeg"/>${had ? "" : '<Override PartName="/docProps/app.xml" ContentType="application/vnd.openxmlformats-officedocument.extended-properties+xml"/>'}`;
  const made = replaceParts(doc, [{ part: "/docProps/thumbnail.jpeg" as PartName, bytes: new Uint8Array([255, 216, 255]) }, { part: "/docProps/app.xml" as PartName, text: app }, put("/_rels/.rels", "</Relationships>", related), put(CONTENT_TYPES_PART, "</Types>", types)]);
  if (!made.ok) throw new Error(made.refusal.detail);
  return savePackage(made.doc);
}
/** Whether the picture is there, and the titles, each group by its label. */
function record(file: Uint8Array): readonly [boolean, Record<string, string[]>] {
  const app = textOf(file, "/docProps/app.xml");
  const [pairs = "", titles = ""] = ["HeadingPairs", "TitlesOfParts"].map((n) => new RegExp(`<${n}>.*</${n}>`, "su").exec(app)?.[0] ?? "");
  const all = [...titles.matchAll(/<vt:lpstr>([^<]*)/gu)].map((m) => m[1] ?? "");
  const groups = [...pairs.matchAll(/<vt:lpstr>([^<]*).*?<vt:i4>(\d+)/gu)].map((m) => [m[1] ?? "", all.splice(0, Number(m[2]))] as const);
  return [packageParts(opened(file)).some((p) => p.name.includes("thumbnail")) || textOf(file, "/_rels/.rels").includes("thumbnail"), Object.fromEntries(groups)];
}
const changed = async (file: Uint8Array, edits: readonly Edit[]): Promise<Uint8Array> => {
  const r = await change(file, edits, BY);
  if (!r.ok) throw new Error(JSON.stringify(r.refused));
  return r.file;
};
const lineOf = async (file: Uint8Array, words: string): Promise<string> => {
  const r = await read(file);
  return (r.ok ? r.lines.find((l) => l.text.includes(words))?.line : undefined) ?? "";
};

const letter = kept(word(para(run("Boats of Weston"), { props: HEADING }) + para(run("Weston has two."))), [["Titel", [""]], ["Überschriften", ["Boats of Weston"]]]);
const fees = kept(book([{ name: "Weston", rows: [["Gig", 27]] }, { name: "Rates", rows: [[1]] }]), [["Arbeitsblätter", ["Weston", "Rates"]], ["Benannte Bereiche", ["Weston!Fees"]]]);
const plan = kept(harbour(), [["Fonts Used", ["Calibri"]], ["Theme", ["Harbour"]], ["Slide Titles", ["What Weston pays", "Fees by boat", "Visitors"]]]);

test("a change takes the picture of the first page out, and the list has the titles the file has now", async () => {
  const lowe = await changed(letter, [{ line: await lineOf(letter, "Boats of"), text: "# Boats of Lowe" }]);
  expect(record(lowe)).toEqual([false, { Titel: [""], Überschriften: ["Boats of Lowe"] }]);
  expect(record(await changed(fees, [{ renameSheet: "Weston", to: "Lowe" }]))).toEqual([false, { Arbeitsblätter: ["Lowe", "Rates"] }]);
  expect(record(await changed(plan, [{ line: await lineOf(plan, "Visitors"), words: "Guests" }]))).toEqual([false, { "Fonts Used": ["Calibri"], Theme: ["Harbour"], "Slide Titles": ["What changes", "Fees by boat", "Guests"] }]);
});

test("so does a join, and what make gives has neither of the file it was made of", async () => {
  for (const [file, edit] of [[letter, { line: await lineOf(letter, "has two"), text: "Lowe has two." }], [fees, { cell: "Rates!A1", value: 2 }], [plan, { line: await lineOf(plan, "Visitors"), words: "Guests" }]] as const) {
    const theirs = await changed(file, [edit]);
    const r = await join({ base: file, theirs, now: file }, BY);
    expect(r.ok && record(r.file)).toEqual(record(theirs));
    const copy = await make({ as: "copy", of: file, changes: "accept" });
    expect(copy.ok && [record(copy.file)[0], JSON.stringify(record(copy.file)[1]).includes("What Weston")]).toEqual([false, false]);
  }
});

test("a call that changes nothing gives the file back as it is", async () => {
  expect(record(await changed(plan, [{ line: await lineOf(plan, "Visitors"), words: "Visitors" }]))[0]).toBe(true);
});
