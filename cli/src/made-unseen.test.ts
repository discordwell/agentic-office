// A Word file, a workbook or a deck made with ao new whose pages nobody looked at is shown once before its work is
// called done: its first close draws them, names the drawings and closes nothing, and ao pending does the same before a
// turn ends. One that was looked at, one that was there before, one still empty and one nothing here can draw get no
// word. A stand-in soffice answers with pages of its own, so the drawings need no LibreOffice.
import { existsSync, mkdtempSync, readFileSync, readdirSync, rmSync, statSync, utimesSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { aoServer } from "./mcp.ts";
import { cannedSoffice, removeCanned } from "./testing/canned-soffice.ts";
import { slidePath } from "./testing/deck-folder.ts";
import { editBody, inserted, removeCopies } from "./testing/files.ts";
import { textPdf } from "./testing/toc.ts";
import { wordFile } from "./testing/word.ts";

const dirs: string[] = [];
afterEach(() => {
  removeCopies();
  removeCanned();
  for (const d of dirs.splice(0)) rmSync(d, { recursive: true, force: true });
});
const folder = (): string => {
  const d = mkdtempSync(join(tmpdir(), "ao-unseen-"));
  dirs.push(d);
  return d;
};
/** An environment whose soffice draws two pages, or the one with none, and its count of drawings. */
const drawing = (pages = [["Harvest supper"], ["Who brings what"]]) => cannedSoffice([textPdf(pages)]);

/** The PNG files the lines name, by name. */
const named = (text: string): string[] => [...new Set([...text.matchAll(/([\w-]+\.png)/gu)].map((m) => m[1] ?? ""))];
const drawingsOf = (file: string): string[] =>
  readdirSync(`${file}.pages`)
    .sort()
    .map((f) => join(`${file}.pages`, f));
/** Marks a drawing as read a while after it was drawn, as a disk that notes reads does. */
const readOf = (path: string): void => utimesSync(path, new Date(statSync(path).mtimeMs + 5000), statSync(path).mtime);
/** Whether this disk notes that a file was read. */
function notesReads(dir: string): boolean {
  const path = join(dir, "read-me");
  writeFileSync(path, "words");
  utimesSync(path, new Date(2001, 1, 1), new Date(2002, 1, 1));
  readFileSync(path);
  return statSync(path).atimeMs > new Date(2003, 1, 1).getTime();
}

async function letter(env: NodeJS.ProcessEnv): Promise<string> {
  const file = join(folder(), "Supper.docx");
  await runAo(["new", file], env);
  editBody(file, (lines) => ["# Harvest supper", "Bring a plate and a chair.", ...lines]);
  return file;
}
async function talk(env: NodeJS.ProcessEnv): Promise<string> {
  const file = join(folder(), "Supper.pptx");
  await runAo(["new", file], env);
  const slide = slidePath(file, 1);
  writeFileSync(slide, readFileSync(slide, "utf8").replace(/^(\{\w+\} title · .*: ?)$/mu, "$1Harvest supper"));
  return file;
}

describe("a file made and never looked at", () => {
  it("is drawn by its first close, which says where the pages are and closes nothing", async () => {
    const { env, sent } = drawing();
    const file = await letter(env);
    expect((await runAo(["save", file], env)).exit).toBe(0);
    const n = sent().length;
    const held = await runAo(["close", file], env);
    const lines = held.text.split("\n");
    expect(held.exit).toBe(1);
    expect(lines[0]).toBe("Not closed yet: Supper.docx was made in this work and none of its pages was looked at. This is how they look:");
    expect(named(held.text)).toEqual(["page-01.png", "page-02.png"]);
    expect(lines.at(-1)).toBe(
      'Look at each and mend what the person who gets it would send back, or run ao close "Supper.docx" again, which closes it as it is.',
    );
    expect(sent().length).toBeGreaterThan(n);
    expect(drawingsOf(file).length).toBe(2);
    const closed = await runAo(["close", file], env);
    expect({ exit: closed.exit, folder: existsSync(`${file}.ao`), pages: existsSync(`${file}.pages`) }).toEqual({
      exit: 0,
      folder: false,
      pages: false,
    });
  });

  it("is so with a workbook and at the end of a save with --close", async () => {
    const { env } = drawing([["Hive"]]);
    const file = join(folder(), "Hives.xlsx");
    await runAo(["new", file], env);
    writeFileSync(join(`${file}.ao`, "sheets/Sheet1.md"), "A1: Hive\nB1: Jars\nA2: Alder\nB2: 12\n");
    const held = await runAo(["save", file, "--close"], env);
    expect(held.exit).toBe(1);
    expect(held.text).toContain("Not closed yet: Hives.xlsx was made in this work and none of its pages was looked at.");
    expect(named(held.text)).toEqual(["page-01.png"]);
    expect((await runAo(["close", file], env)).exit).toBe(0);
  });

  it("closes at once when a look drew it and a page was read", async () => {
    const { env } = drawing();
    const file = await letter(env);
    await runAo(["save", file], env);
    await runAo(["look", file], env);
    readOf(join(`${file}.pages`, "page-02.png"));
    expect((await runAo(["close", file], env)).text).toMatch(/^Closed: /u);
  });

  it("closes at once when one reader looked before a later save drew it anew", async () => {
    const { env } = drawing([["Harvest supper"]]);
    const file = await talk(env);
    await runAo(["save", file], env);
    for (const png of drawingsOf(file)) readOf(png);
    const slide = slidePath(file, 1);
    writeFileSync(slide, readFileSync(slide, "utf8").replace("Harvest supper", "Harvest supper at seven"));
    const closed = await runAo(["save", file, "--close"], env);
    expect(closed.text).not.toContain("Not closed yet");
    expect(closed.exit).toBe(0);
  });
});

describe("a deck made and never looked at, whose saves name drawings of its slides", () => {
  const HELD = "Not closed yet: Supper.pptx was made in this work and none of its slides was looked at. This is how they look:";

  it("is held at the end of the save that made it, which draws no slide of its own", async () => {
    const { env } = drawing([["Harvest supper"]]);
    const file = await talk(env);
    const held = await runAo(["save", file, "--close"], env);
    expect(held.exit).toBe(1);
    expect(held.text).toContain(HELD);
    expect(named(held.text)).toHaveLength(1);
    expect((await runAo(["close", file], env)).exit).toBe(0);
  });

  it("is held at a close of its own where the disk tells that no drawing was read", async () => {
    const { env } = drawing([["Harvest supper"]]);
    const file = await talk(env);
    await runAo(["save", file], env);
    const closed = await runAo(["close", file], env);
    if (!notesReads(folder())) return expect(closed.exit).toBe(0);
    expect(closed.text.split("\n")[0]).toBe(HELD);
    expect(named(closed.text)).toHaveLength(1);
  });
});

describe("no word", () => {
  it("of a file that was there before, of one still empty, and where nothing draws it", async () => {
    const { env } = drawing();
    const old = wordFile("Old.docx", "<w:p><w:r><w:t>Rent rises in May.</w:t></w:r></w:p>");
    await runAo(["open", old], env);
    editBody(old, inserted("in May", "Tell the tenants."));
    await runAo(["save", old], env);
    expect((await runAo(["close", old], env)).exit).toBe(0);
    const empty = join(folder(), "Empty.docx");
    await runAo(["new", empty], env);
    expect((await runAo(["close", empty], env)).exit).toBe(0);
    const undrawn = await letter({ PATH: "" });
    await runAo(["save", undrawn], { PATH: "" });
    expect((await runAo(["close", undrawn], { PATH: "" })).exit).toBe(0);
  });
});

describe("ao pending on a file the session made", () => {
  const session = (env: NodeJS.ProcessEnv, id: string, dir: string): NodeJS.ProcessEnv => ({
    ...env,
    CLAUDE_CODE_SESSION_ID: id,
    AO_DATA: join(dir, "data"),
  });

  it("shows its pages once, to that session alone, and nothing while the folder holds edits", async () => {
    const { env } = drawing();
    const dir = folder();
    const mine = session(env, "supper", dir);
    const file = await letter(mine);
    const pending = (id = "supper") => runAo(["pending", "--session", id], session(env, id, dir));
    expect((await pending()).text).toContain("holds edits no save took");
    await runAo(["save", file], mine);
    await runAo(["open", file], session(env, "other", dir));
    expect((await pending("other")).exit).toBe(0);
    const held = await pending();
    expect(held.exit).toBe(1);
    expect(held.text).toContain("Supper.docx was made in this work and none of its pages was looked at. This is how they look:");
    expect(named(held.text)).toEqual(["page-01.png", "page-02.png"]);
    expect(held.text).toContain("Look at each and mend what the person who gets it would send back: they are not shown again.");
    expect((await pending()).exit).toBe(0);
  });

  it("draws nothing at a stop it lets go, nor after it", async () => {
    const { env, sent } = drawing();
    const dir = folder();
    const mine = session(env, "supper", dir);
    const file = await letter(mine);
    await runAo(["save", file], mine);
    const n = sent().length;
    expect((await runAo(["pending", "--session", "supper", "--saving"], mine)).exit).toBe(0);
    expect((await runAo(["pending", "--session", "supper"], mine)).exit).toBe(0);
    expect(sent()).toHaveLength(n);
  });
});

describe("over MCP", () => {
  it("a close carries the pages as images, and one whose look carried them closes", async () => {
    const { env } = drawing();
    const server = aoServer(env);
    const file = await letter(env);
    await server.service.call("save", { path: file });
    const held = await server.service.call("close", { path: file });
    expect(held.text).toContain("none of its pages was looked at");
    expect(held.images).toHaveLength(2);
    expect((await server.service.call("close", { path: file })).text).toMatch(/^Closed: /u);
    const seen = await letter(env);
    await server.service.call("save", { path: seen });
    await server.service.call("look", { path: seen });
    expect((await server.service.call("close", { path: seen })).text).toMatch(/^Closed: /u);
    await server.close();
  });
});
