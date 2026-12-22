// A save whose file would hold a part no parser reads, or a sheet Excel repairs, here one the door is handed spoilt on
// purpose, writes nothing: the file stays as it was, the folder keeps the edits, and the answer names the part. So for each
// kind of Office file.
import { readdirSync, readFileSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, expect, it, vi } from "vitest";
import { DiskVersionDoor } from "@agentic-office/host/door";
import { DEFAULT_LIMITS, openPackage, partBytes, replaceParts, savePackage } from "@agentic-office/service/core";
import type { PartName } from "@agentic-office/types";
import { runAo } from "./cli.ts";
import { copied, removeCopies, written } from "./testing/files.ts";

afterEach(() => {
  vi.restoreAllMocks();
  removeCopies();
});

const NO_RENDERER = { PATH: "" };
const DRAWING = "/drawings/loose.vml" as PartName;
const SHEET = "/xl/worksheets/sheet1.xml" as PartName;
const made = (name: string, as: string): string => copied(join(import.meta.dirname, "testing", name), as);

/** A part of the file, and what it is to hold in place of its text. */
type Spoiling = readonly [PartName, (text: string) => string];
/** A drawing whose prefix nothing binds. */
const UNBOUND: Spoiling = [DRAWING, () => "<xml><v:shape/></xml>"];
/** A sheet with two lists of rows. */
const TWICE: Spoiling = [SHEET, (text) => text.replace("</worksheet>", "<sheetData/></worksheet>")];

function spoilt(bytes: Uint8Array, [part, to]: Spoiling): Uint8Array {
  const opened = openPackage(bytes, DEFAULT_LIMITS, ["wordprocessing", "spreadsheet", "presentation"]);
  if (!opened.ok) throw new Error(opened.refusal.detail);
  const held = partBytes(opened.doc, part);
  const text = held?.ok === true ? new TextDecoder().decode(held.bytes) : "";
  const r = replaceParts(opened.doc, [{ part, bytes: new TextEncoder().encode(to(text)) }]);
  if (!r.ok) throw new Error(r.refusal.detail);
  return savePackage(r.doc);
}

async function deck(): Promise<string> {
  const file = join(written("empty.txt", new Uint8Array()), "..", "Talk.pptx");
  const r = await runAo(["new", file], NO_RENDERER);
  expect(r.exit, r.text).toBe(0);
  return file;
}

const CRATES = (): string => made("openpyxl-note.xlsx", "Crates.xlsx");
const LOOSE = `leave ${DRAWING} so that no program opens it whole (line 1, column 6: prefix v is not bound`;
const KINDS: readonly (readonly [string, () => string | Promise<string>, RegExp, string | RegExp, string, Spoiling, string])[] = [
  ["workbook", CRATES, /^sheets\/Crates\.md$/u, "Upper", "Middle", UNBOUND, LOOSE],
  ["document", () => made("python-docx-lists.docx", "Lists.docx"), /^body\.md$/u, "Reasons:", "Causes:", UNBOUND, LOOSE],
  ["deck", deck, /^slides\/01.*\.md$/u, /^(?:title:.*)?$/mu, "title: Spring rota", UNBOUND, LOOSE],
  ["workbook with a sheet Excel repairs", CRATES, /^sheets\/Crates\.md$/u, "Upper", "Middle", TWICE, `leave ${SHEET} so that no program opens it whole (it holds <sheetData> twice)`],
];

it.each(KINDS)("a %s is not saved so", async (_, make, name, from, to, spoiling, says) => {
  const file = await make();
  await runAo(["open", file], NO_RENDERER);
  const was = readFileSync(file);
  const at = join(`${file}.ao`, readdirSync(`${file}.ao`, { recursive: true, encoding: "utf8" }).find((f) => name.test(f)) ?? "");
  const text = readFileSync(at, "utf8");
  const edited = text.replace(from, to);
  writeFileSync(at, edited);
  const real = DiskVersionDoor.prototype.commitWrite;
  vi.spyOn(DiskVersionDoor.prototype, "commitWrite").mockImplementation(function (this: DiskVersionDoor, input) {
    return real.call(this, { ...input, bytes: spoilt(input.bytes, spoiling) });
  });
  const r = await runAo(["save", file], NO_RENDERER);
  expect(r.exit).toBe(1);
  expect(r.text).toMatch(/^Not saved: \S+ is as it was/u);
  expect(r.text).toContain(says);
  expect(readFileSync(file).equals(was)).toBe(true);
  expect(readFileSync(at, "utf8")).toBe(edited);
  vi.restoreAllMocks();
  const again = await runAo(["save", file], NO_RENDERER);
  expect(again.exit, again.text).toBe(0);
});
