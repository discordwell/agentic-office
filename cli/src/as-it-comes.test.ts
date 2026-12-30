// A file as it comes to a command: one that does not open, one whose owner protects it, one that something else wrote
// while its folder was open, and one whose look a new file takes.
import { readdirSync, readFileSync, writeFileSync } from "node:fs";
import { dirname, join } from "node:path";
import { afterEach, expect, test } from "vitest";
import { DEFAULT_LIMITS, docxStarter, openPackage, packageParts, pptxStarter, xlsxStarter } from "@agentic-office/service/core";
import { compoundFile } from "../../engine/service/src/core/opc/packages.fixture.ts";
import { deckBytes } from "../../engine/service/src/core/pml/deck.fixture.ts";
import { decided } from "../../calls/src/testing/calls.ts";
import { edited, partOf, word } from "../../calls/src/testing/word.ts";
import { p } from "../../calls/src/testing/word-folder.ts";
import { runAo } from "./cli.ts";
import { removeCopies, written } from "./testing/files.ts";
import { ao, bytesAt, folderOf, folderText, LET, typed } from "./testing/kinds.ts";
import { openedOn } from "./testing/word-saved.ts";

afterEach(removeCopies);

const bytes = (text: string): Uint8Array => new TextEncoder().encode(text);
const LOCKED = compoundFile(["EncryptionInfo", "EncryptedPackage"]);

test("a file that does not open is answered in one line that says what it is and how it opens, by each command, and nothing is made", async () => {
  const whole = { docx: docxStarter("letter"), xlsx: xlsxStarter(), pptx: pptxStarter() };
  const cases: (readonly [name: string, bytes: Uint8Array, says: string])[] = Object.entries(whole).flatMap(([kind, of]) =>
    ([
      [of.slice(0, Math.round(of.length * 0.7)), "is cut short"],
      [new Uint8Array(), "is empty, 0 bytes"],
      [bytes("<html><body>Sign in to go on</body></html>"), "though its name says so: it holds plain text"],
      [bytes("%PDF-1.7\n"), "though its name says so: it is a PDF"],
      [LOCKED, "opens only with a password, and ao opens no such file"],
    ] as const).map(([was, says]) => [`tides.${kind}`, was, says] as const),
  );
  cases.push(["Skiffs.docx", bytes(String.raw`{\rtf1\ansi Skiffs for June}`), "is a Rich Text file, though its name says .docx. Name it Skiffs.rtf"]);
  cases.push(["Strict.pptx", deckBytes({ slides: [{ id: 256, part: 1, shapes: "" }], strict: true }), "is a Strict Open XML file, a form ao does not read: open it in PowerPoint or LibreOffice"]);
  for (const [name, was, says] of cases) {
    const path = written(name, was);
    const made = join(dirname(path), name.replace(/^\w+/u, "New"));
    const calls = [["open", path], ["look", path], ...(name.endsWith("xlsx") ? [] : [["new", made, "--like", path], ...(name.startsWith("Strict") ? [] : [["find", path, "tide"]])])];
    for (const call of calls) {
      // A program that draws nothing: the file is refused before it is asked.
      const { exit, text } = await runAo(call, { PATH: "", SOFFICE: "/bin/false" });
      expect([exit, text.trimEnd().split("\n").length], `${call[0]} ${text}`).toEqual([2, 1]);
      if (call[0] === "open") expect(text).toContain(`ao: ${name} `);
      if (call[0] !== "new") expect(text).toContain(says);
      expect(text).not.toMatch(/ver-|central directory|OLE2|\bat \w+ \(/u);
    }
    expect(readdirSync(dirname(path))).toEqual([name]);
  }
});

const protection = (edit: string, on = 1): Uint8Array => word(p(LET), { settings: `<w:documentProtection w:edit="${edit}" w:enforcement="${on}"/>` });

test("a Word file that its owner protects says in its guide and after a save what a person can do in it, and stays so; one that asks for tracking is tracked", async () => {
  for (const [edit, can] of [["readOnly", "a person can only read it until"], ["comments", "a person can only add comments until"], ["forms", "a person can only fill in its form fields until"], ["trackedChanges", "every edit is tracked until"]] as const) {
    const path = await openedOn(protection(edit), "Moorings.docx");
    expect(readFileSync(join(folderOf(path), "README.md"), "utf8")).toMatch(new RegExp(`^Protected in Word.*${can}`, "mu"));
    typed(path, LET, "Dunmarrow Sailing 12");
    const save = await ao("save", path);
    expect([save.exit, save.text.includes(can), partOf(bytesAt(path)).includes("<w:ins ")]).toEqual([0, true, edit === "trackedChanges"]);
    expect(partOf(bytesAt(path), "/word/settings.xml")).toContain(`w:edit="${edit}" w:enforcement="1"`);
  }
  expect(folderText(await openedOn(protection("forms", 0), "Moorings.docx"))).not.toContain("Protected in Word");
});

test("what something else wrote into a Word file that tracks changes, while its folder was open, comes in as tracked changes, and what they do not record is named", async () => {
  const was = word(["The fee is 40.00 a day.", "Bookings close on Friday.", "Cancel by noon for a refund."].map((t) => p(t)).join(""), { settings: "<w:trackRevisions/>" });
  const now = edited(was, "/word/document.xml", (x) => x.replace("40.00", "42.00").replace(p("Bookings close on Friday."), "").replace(p("Cancel by noon for a refund."), (l) => l + p("Helmets are free.")));
  const path = await openedOn(was, "Rates.docx");
  writeFileSync(path, edited(now, "/word/styles.xml", (x) => x.replace("</w:styles>", '<w:style w:type="paragraph" w:customStyle="1" w:styleId="Fine"><w:name w:val="Fine"/></w:style></w:styles>')));
  const open = await ao("open", path);
  expect([open.exit, open.text]).toEqual([0, expect.stringMatching(/your pending changes as "Agent"[\s\S]*Not tracked, kept as changed: style Fine/u)]);
  const words = (of: Uint8Array): string[] => [...partOf(of).matchAll(/<w:p\b[\s\S]*?<\/w:p>/gu)].map((m) => [...m[0].matchAll(/<w:t\b[^>]*>([^<]*)</gu)].map((t) => t[1]).join("")).filter((t) => t !== "");
  expect([words(await decided(bytesAt(path), "accept")), words(await decided(bytesAt(path), "reject"))]).toEqual([words(now), words(was)]);
  // An undo is no such change: the file is back byte for byte.
  await ao("close", path, "--discard");
  const again = await openedOn(was, "Rates.docx");
  typed(again, "40.00", "41.00");
  await ao("save", again);
  await ao("undo", again);
  expect(bytesAt(again)).toEqual(was);
});

const PACKAGE = "http://schemas.openxmlformats.org/package/2006";
const OFFICE = "http://schemas.openxmlformats.org/officeDocument/2006";
/** The file with this part more, which its root relationships name as of `type`. */
const withPart = (of: Uint8Array, name: string, type: string, kind: string, text: string): Uint8Array =>
  edited(
    edited(edited(of, name, () => text), "/[Content_Types].xml", (x) => x.replace("</Types>", `<Override PartName="${name}" ContentType="application/vnd.openxmlformats-${kind}+xml"/></Types>`)),
    "/_rels/.rels",
    (x) => x.replace(new RegExp(`<Relationship [^>]*${type}[^>]*/>`, "u"), "").replace("</Relationships>", `<Relationship Id="rP${name.length}" Type="${type}" Target="${name}"/></Relationships>`),
  );

test("a new Word file takes another's look and nothing of its properties, whatever parts hold them, but for one that its header shows", async () => {
  const header = `<w:p><w:fldSimple w:instr=" DOCPROPERTY  winch  \\* MERGEFORMAT "><w:r><w:t>Q-88</w:t></w:r></w:fldSimple></w:p>`;
  const core = `<k:coreProperties xmlns:k="${PACKAGE}/metadata/core-properties" xmlns:d="http://purl.org/dc/elements/1.1/"><d:title>Spring tidesheet</d:title><d:creator>Ansel Rudge</d:creator><k:category>Slipway papers</k:category></k:coreProperties>`;
  const property = (pid: number, name: string, value: string): string => `<property fmtid="{D5CDD505-2E9C-101B-9397-08002B2CF9AE}" pid="${pid}" name="${name}"><vt:lpwstr>${value}</vt:lpwstr></property>`;
  const custom = `<Properties xmlns="${OFFICE}/custom-properties" xmlns:vt="${OFFICE}/docPropsVTypes">${property(2, "Client", "Tarn Loxley")}${property(3, "Winch", "Q-88")}</Properties>`;
  const house = withPart(
    withPart(word(p(LET), { header }), "/package/services/metadata/core-properties/5d0c.psmdcp", `${PACKAGE}/relationships/metadata/core-properties`, "package.core-properties", core),
    "/docProps/custom2.xml",
    `${OFFICE}/relationships/custom-properties`,
    "officedocument.custom-properties",
    custom,
  );
  const other = await openedOn(house, "House.docx");
  expect(folderText(other)).toMatch(/^File properties: .*title "Spring tidesheet".*author "Ansel Rudge"/mu);
  const path = join(dirname(other), "Page.docx");
  expect((await ao("new", path, "--like", other)).exit).toBe(0);
  const all = (of: Uint8Array): string => {
    const open = openPackage(of, DEFAULT_LIMITS);
    return open.ok ? packageParts(open.doc).map((part) => part.xml?.text ?? "").join("\n") : "";
  };
  const PLANTED = ["Spring tidesheet", "Ansel Rudge", "Slipway papers", "Tarn Loxley", "Skelby", 'name="Winch"', "Q-88"];
  expect([house, bytesAt(path)].map((of) => PLANTED.filter((w) => all(of).includes(w)))).toEqual([PLANTED, PLANTED.slice(5)]);
});
