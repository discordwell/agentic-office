// ao mcp through its service: a PDF, a Word file, a deck and a workbook, each opened by path as its folder, edited,
// saved and, but the Word file, taken back.
import {
  appendFileSync,
  copyFileSync,
  mkdtempSync,
  readFileSync,
  rmSync,
  writeFileSync,
} from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import { LEFT_OVER } from "@agentic-office/service/ao";
import { afterEach, describe, expect, it } from "vitest";
import { aoServer, type AoServer } from "./mcp.ts";
import { edit } from "./testing/deck-folder.ts";
import { generatedDeck } from "./testing/decks.ts";
import { removeCopies, written } from "./testing/files.ts";
import { pdfBytes, stream } from "./testing/pdf-bytes.ts";
import { mainXml, wordFile } from "./testing/word.ts";

/** One Letter page of one Helvetica line. */
const memo = (): Uint8Array =>
  pdfBytes([
    "<< /Type /Catalog /Pages 2 0 R >>",
    "<< /Type /Pages /Kids [3 0 R] /Count 1 >>",
    "<< /Type /Page /Parent 2 0 R /MediaBox [0 0 612 792] /Contents 4 0 R /Resources << /Font << /F1 5 0 R >> >> >>",
    stream("", "BT /F1 11 Tf 72 700 Td (Rent rises in May.) Tj ET"),
    "<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica /Encoding /WinAnsiEncoding >>",
  ]);

const TASKS = join(import.meta.dirname, "../../bench/tasks/dev");
const dirs: string[] = [];
const servers: AoServer[] = [];
afterEach(async () => {
  for (const s of servers.splice(0)) await s.close();
  for (const d of dirs.splice(0)) rmSync(d, { recursive: true, force: true });
  removeCopies();
});

/** A server with no soffice to find, so no page is drawn. */
function server(): AoServer {
  const s = aoServer({ PATH: "" });
  servers.push(s);
  return s;
}

function copied(task: string, input: string, name: string): string {
  const dir = mkdtempSync(join(tmpdir(), "ao-mcp-"));
  dirs.push(dir);
  const file = join(dir, name);
  copyFileSync(join(TASKS, task, input), file);
  return file;
}

async function text(s: AoServer, tool: string, args: Record<string, unknown>): Promise<string> {
  const answer = await s.service.call(tool, args);
  expect({ tool, isError: answer.isError, text: answer.text }).toMatchObject({ isError: false });
  return answer.text;
}

describe("ao mcp on a PDF", () => {
  it("lays it out as a folder, saves its notes and takes the save back, with no typed PDF tool listed", async () => {
    const dir = mkdtempSync(join(tmpdir(), "ao-mcp-"));
    dirs.push(dir);
    const file = join(dir, "Memo.pdf");
    writeFileSync(file, memo());
    const seed = readFileSync(file);
    const s = server();
    const opened = await text(s, "open", { path: file });
    expect(opened).toContain("notes.md");
    expect(s.service.tools.map((t) => t.name).filter((n) => n.startsWith("pdf_"))).toEqual([]);
    appendFileSync(join(`${file}.ao`, "notes.md"), 'on page 1 "Rent rises": Since when?\n');
    expect(await text(s, "save", { path: file })).toMatch(/^Saved Memo\.pdf: 1 note/u);
    expect(readFileSync(file).equals(seed)).toBe(false);
    expect(await text(s, "undo", { path: file })).toMatch(/^Undone/u);
    expect(readFileSync(file).equals(seed)).toBe(true);
    expect(await text(s, "close", { path: file })).toMatch(/^Closed/u);
  });
});

describe("ao mcp on a Word file", () => {
  // The command line's --track and --author, which a request for a person's tracked changes needs.
  it("saves edits as tracked changes by the author open and save name, in a file that does not track", async () => {
    const file = wordFile("Notice.docx", "<w:p><w:r><w:t>Rent rises in May.</w:t></w:r></w:p>");
    const s = server();
    await text(s, "open", { path: file, track: true, author: "Dana Okafor" });
    const body = join(`${file}.ao`, "body.md");
    writeFileSync(body, readFileSync(body, "utf8").replace("in May", "in June"));
    await text(s, "save", { path: file, track: true, author: "Dana Okafor" });
    const xml = mainXml(file);
    expect({
      inserted: /<w:ins\b[^>]*w:author="Dana Okafor"/u.test(xml),
      deleted: /<w:del\b[^>]*w:author="Dana Okafor"/u.test(xml),
    }).toEqual({ inserted: true, deleted: true });
  });
});

describe("ao mcp on a deck", () => {
  it("lays it out as a folder, saves a line, finds words, takes the save back and closes, with no typed deck tool listed", async () => {
    const file = written("Deck.pptx", generatedDeck("briefing.6"));
    const seed = readFileSync(file);
    const s = server();
    const opened = await text(s, "open", { path: file });
    expect({
      guide: opened.includes("as a folder"),
      typed: s.service.tools.map((t) => t.name).filter((n) => /^(deck|doc)_/u.test(n)),
    }).toEqual({ guide: true, typed: [] });
    edit(
      file,
      2,
      /^\{[a-z0-9]+\} title\b.*: /u,
      (l) => `${l.split(": ")[0] ?? ""}: Rent rises in May`,
    );
    const saved = await text(s, "save", { path: file });
    const found = await text(s, "find", { path: file, words: "Rent rises" });
    expect({
      saved: saved.split("\n")[0],
      found: found
        .split("\n")
        .some((l) => /^- slides\/02-[a-z0-9]+\.md line \d+: .*Rent rises in May/u.test(l)),
      changed: !readFileSync(file).equals(seed),
    }).toEqual({ saved: "Saved Deck.pptx: 1 change written.", found: true, changed: true });
    expect(await text(s, "undo", { path: file })).toMatch(/^Undone/u);
    expect(readFileSync(file).equals(seed)).toBe(true);
    expect(await text(s, "close", { path: file })).toMatch(/^Closed/u);
  });
});

describe("ao mcp on a workbook", () => {
  // A workbook is served by its folder, as the command line serves it, so its open adds no tool to the list.
  it("lays it out as a folder and adds no tool, saves a changed cell, takes the save back and closes", async () => {
    const file = copied("q-budget-new-department", "authored.xlsx", "Budget.xlsx");
    const seed = readFileSync(file);
    const s = server();
    const before = s.service.tools.map((t) => t.name);
    const opened = await text(s, "open", { path: file });
    // The opened text holds the workbook's own words, so only ao's own texts are held to LEFT_OVER.
    const served = [
      s.service.instructions,
      ...s.service.tools.map((t) => `${t.name}: ${t.description}`),
    ];
    expect({
      tools: s.service.tools.map((t) => t.name),
      guide: opened.includes("Its guide, README.md, follows"),
      typedNamed: opened.match(/\b(?:sheet|doc)_[a-z]+\b/gu) ?? [],
      leftOver: served.filter((t) => LEFT_OVER.test(t)).map((t) => t.match(LEFT_OVER)?.[0]),
    }).toEqual({ tools: before, guide: true, typedNamed: [], leftOver: [] });
    const at = join(`${file}.ao`, "sheets/Assumptions.md");
    const lines = readFileSync(at, "utf8").split("\n");
    writeFileSync(at, lines.map((l) => (l.startsWith("B5: ") ? "B5: 4%" : l)).join("\n"));
    const saved = await text(s, "save", { path: file });
    expect({
      receipt: /sheets\/Assumptions\.md line \d+: B5 3(\.0+)?% → 4%/u.test(saved),
      changed: !readFileSync(file).equals(seed),
    }).toEqual({ receipt: true, changed: true });
    expect(await text(s, "undo", { path: file })).toMatch(/^Undone/u);
    expect(readFileSync(file).equals(seed)).toBe(true);
    expect(await text(s, "close", { path: file })).toMatch(/^Closed/u);
  });
});
