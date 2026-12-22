// A save writes over the file a person gave. ao close and ao save take --original, a name the file as it was given is
// left under in the folder, never over one that stands; and a close says once that it is gone from there, with the
// command that puts it there.
import { copyFileSync, existsSync, mkdirSync, readdirSync, readFileSync, rmSync, writeFileSync } from "node:fs";
import { dirname, join } from "node:path";
import { XSheet } from "@agentic-office/bench/generator/xlsx";
import { afterEach, describe, expect, it, vi } from "vitest";
import { runAo } from "./cli.ts";
import { aoServer, type AoServer } from "./mcp.ts";
import { bookFile } from "./testing/books.ts";
import { ao, edit } from "./testing/deck-folder.ts";
import { footerDeck } from "./testing/decks.ts";
import { editBody, removeCopies, written } from "./testing/files.ts";
import { textPdf } from "./testing/page-files.ts";
import { wordFile } from "./testing/word.ts";

const servers: AoServer[] = [];
afterEach(async () => {
  vi.useRealTimers();
  for (const s of servers.splice(0)) await s.close();
  removeCopies();
});

const para = (t: string): string => `<w:p><w:r><w:t xml:space="preserve">${t}</w:t></w:r></w:p>`;
const note = (): string =>
  wordFile("Oars.docx", para("Six oars hang in the shed.") + para("Two are cracked."));
const edited = (file: string, from: string, to: string): void =>
  editBody(file, (lines) => lines.map((l) => l.replace(from, to)));
const inFolder = (file: string): string[] => readdirSync(dirname(file)).sort();
const beside = (file: string, name: string): string => join(dirname(file), name);
const GONE = "as you got it";

/** A file of each kind, and one edit of its folder. */
const KINDS: readonly (readonly [string, string, () => string, (file: string) => void])[] = [
  ["a Word file", ".docx", note, (file) => edited(file, "Six", "Seven")],
  [
    "a workbook",
    ".xlsx",
    () => {
      const s = new XSheet("Oars");
      s.line(1, 1, [{ v: "Oars" }, { v: 6 }]);
      return bookFile("Oars.xlsx", [s]);
    },
    (file) => {
      const sheet = join(`${file}.ao`, "sheets/Oars.md");
      writeFileSync(sheet, readFileSync(sheet, "utf8").replace(/\b6\b/u, "7"));
    },
  ],
  [
    "a deck",
    ".pptx",
    () => written("Oars.pptx", footerDeck()),
    (file) => edit(file, 1, /Findings/u, (l) => l.replace("Findings", "Counts")),
  ],
  [
    "a PDF",
    ".pdf",
    () => written("Oars.pdf", textPdf([{ lines: ["Oars one"] }, { lines: ["Oars two"] }])),
    (file) => {
      const order = join(`${file}.ao`, "page-order.md");
      const lines = readFileSync(order, "utf8").split("\n");
      writeFileSync(order, lines.filter((l) => !l.includes("page 2 ·")).join("\n"));
    },
  ],
];

describe.each(KINDS)("%s as it was given", (_, ext, made, change) => {
  it("is left in the folder under the name the close gives", async () => {
    const file = made();
    const given = readFileSync(file);
    await ao("open", file);
    change(file);
    const save = await ao("save", file);
    expect(save.exit, save.text).toBe(0);
    const now = readFileSync(file);
    const close = await ao("close", file, "--original", `Oars as sent${ext}`);
    expect(close.exit, close.text).toBe(0);
    expect(inFolder(file)).toEqual([`Oars as sent${ext}`, `Oars${ext}`].sort());
    expect(readFileSync(beside(file, `Oars as sent${ext}`)).equals(given)).toBe(true);
    expect(readFileSync(file).equals(now)).toBe(true);
    expect(close.text).toContain(`Left in the folder: "Oars as sent${ext}", which is Oars${ext} as this work first opened it.`);
  });

  it("is left by a save that closes, which then says nothing is gone", async () => {
    const file = made();
    const given = readFileSync(file);
    await ao("open", file);
    change(file);
    const save = await ao("save", file, "--close", "--original", "Oars as sent");
    expect(save.exit, save.text).toBe(0);
    expect(inFolder(file)).toEqual([`Oars as sent${ext}`, `Oars${ext}`].sort());
    expect(readFileSync(beside(file, `Oars as sent${ext}`)).equals(given)).toBe(true);
    expect(save.text).not.toContain(GONE);
  });

  it("is said to be gone by the first close, once, with the command that puts it there after that too", async () => {
    const file = made();
    const given = readFileSync(file);
    await ao("open", file);
    change(file);
    expect((await ao("save", file)).text).not.toContain(GONE);
    const first = await ao("close", file);
    const said = first.text.split("\n").filter((l) => l.includes(GONE));
    expect(said, first.text).toHaveLength(1);
    expect(said[0]).toContain(`ao close "Oars${ext}" --original "Oars (original)"`);
    expect(said[0]?.split(" ").length).toBeLessThanOrEqual(30);
    await ao("open", file);
    const back = readFileSync(file);
    const undone = await ao("undo", file);
    expect(readFileSync(file).equals(back), undone.text).toBe(false);
    change(file);
    expect((await ao("save", file, "--close")).text).not.toContain(GONE);
    const close = await ao("close", file, "--original", "Oars (original)");
    expect(close.exit, close.text).toBe(0);
    expect(readFileSync(beside(file, `Oars (original)${ext}`)).equals(given)).toBe(true);
  });
});

describe("the file as it was given", () => {
  it("is what the first open found, after many saves, closes and a script's change between", async () => {
    const file = note();
    const given = readFileSync(file);
    await ao("open", file);
    writeFileSync(file, readFileSync(wordFile("Oars.docx", para("Six oars hang in the loft."))));
    await ao("open", file);
    for (let k = 1; k <= 12; k += 1) {
      await ao("open", file);
      edited(file, k === 1 ? "Six" : `No ${k - 1}`, `No ${k}`);
      const save = await ao("save", file, ...(k % 4 === 0 ? ["--close"] : []));
      expect(save.exit, save.text).toBe(0);
      expect(save.text.includes(GONE)).toBe(k === 4);
    }
    await ao("close", file, "--original", "Oars as sent.docx");
    expect(readFileSync(beside(file, "Oars as sent.docx")).equals(given)).toBe(true);
  });

  it("never goes over a file that stands, and then nothing is saved or closed", async () => {
    const file = note();
    const given = readFileSync(file);
    writeFileSync(beside(file, "Oars old.docx"), "theirs");
    await ao("open", file);
    edited(file, "Six", "Seven");
    for (const name of ["Oars old.docx", "Oars.docx"]) {
      const save = await ao("save", file, "--close", "--original", name);
      expect({ exit: save.exit, same: readFileSync(file).equals(given) }, save.text).toEqual({ exit: 1, same: true });
      expect(save.text).toContain(`Not saved: "${name}" is in the folder already and stays as it is.`);
    }
    await ao("save", file);
    const close = await ao("close", file, "--original", "Oars old.docx");
    expect({ exit: close.exit, open: existsSync(`${file}.ao`) }, close.text).toEqual({ exit: 1, open: true });
    expect(close.text).toContain('Not closed: "Oars old.docx" is in the folder already');
    expect(readFileSync(beside(file, "Oars old.docx"), "utf8")).toBe("theirs");
  });

  it("may be asked for twice", async () => {
    const file = note();
    await ao("open", file);
    edited(file, "Six", "Seven");
    await ao("save", file, "--close", "--original", "Oars as sent");
    const again = await ao("close", file, "--original", "Oars as sent");
    expect(again.exit, again.text).toBe(0);
    expect(again.text).toContain('Left in the folder: "Oars as sent.docx"');
    expect(inFolder(file)).toEqual(["Oars as sent.docx", "Oars.docx"]);
  });

  it("takes a path into the file's own folder, and no other", async () => {
    const file = note();
    await ao("open", file);
    edited(file, "Six", "Seven");
    await ao("save", file);
    mkdirSync(beside(file, "kept"));
    const other = await ao("close", file, "--original", beside(file, "kept/Oars.docx"));
    expect({ exit: other.exit, open: existsSync(`${file}.ao`) }, other.text).toEqual({ exit: 1, open: true });
    expect(other.text).toContain("Not closed: --original takes a name in the folder of Oars.docx");
    expect((await ao("close", file, "--original", beside(file, "Oars as sent.docx"))).exit).toBe(0);
    expect(existsSync(beside(file, "Oars as sent.docx"))).toBe(true);
  });

  it("is not left where nothing was saved over it, and the close says so", async () => {
    const file = note();
    await ao("open", file);
    const close = await ao("close", file, "--original", "Oars as sent");
    expect(close.exit, close.text).toBe(0);
    expect(close.text).toContain("No original left: Oars.docx is as it was given.");
    expect(inFolder(file)).toEqual(["Oars.docx"]);
  });

  it("is not said to be gone where a copy of it stands in the folder", async () => {
    const file = note();
    copyFileSync(file, beside(file, "Oars from the club.docx"));
    await ao("open", file);
    edited(file, "Six", "Seven");
    expect((await ao("save", file, "--close")).text).not.toContain(GONE);
  });

  it("is not said to be gone by a close with nothing saved, and is where a script wrote over it", async () => {
    const file = note();
    await ao("open", file);
    expect((await ao("save", file, "--close")).text).not.toContain(GONE);
    await ao("open", file);
    writeFileSync(file, readFileSync(wordFile("Oars.docx", para("Six oars hang in the loft."))));
    expect((await ao("close", file, "--discard")).text).toContain(GONE);
  });

  it("is not said to be gone by a close that is refused", async () => {
    const file = note();
    await ao("open", file);
    edited(file, "Six", "Seven");
    await ao("save", file);
    edited(file, "Seven", "Eight");
    const refused = await ao("close", file);
    expect(refused.text).toContain("Not closed");
    expect(refused.text).not.toContain(GONE);
    expect((await ao("save", file, "--close")).text).toContain(GONE);
  });

  it("is none of a file ao new made, closed and opened again too", async () => {
    const file = beside(note(), "Racks.docx");
    await ao("new", file);
    await ao("close", file);
    await ao("open", file);
    writeFileSync(join(`${file}.ao`, "body.md"), "Four racks stand by the door.\n");
    const save = await ao("save", file, "--close");
    expect(save.text).toContain("Saved Racks.docx");
    expect(save.text).not.toContain(GONE);
    const close = await ao("close", file, "--original", "Racks as sent");
    expect(close.text).toContain("No original left: Racks.docx was made in this work.");
    expect(inFolder(file)).toEqual(["Oars.docx", "Racks.docx"]);
  });

  it("is still the first one where a script wrote over the file between a close and the next open", async () => {
    const file = note();
    const given = readFileSync(file);
    await ao("open", file);
    edited(file, "Six", "Seven");
    await ao("save", file, "--close");
    writeFileSync(file, readFileSync(wordFile("Oars.docx", para("Seven oars hang in the loft."))));
    await ao("open", file);
    const close = await ao("close", file, "--original", "Oars (original)");
    expect(close.exit, close.text).toBe(0);
    expect(readFileSync(beside(file, "Oars (original).docx")).equals(given)).toBe(true);
  });

  it("is left where the file itself is gone", async () => {
    const file = note();
    const given = readFileSync(file);
    await ao("open", file);
    edited(file, "Six", "Seven");
    await ao("save", file);
    rmSync(file);
    const close = await ao("close", file, "--discard", "--original", "Oars as sent");
    expect(close.text).toContain('Left in the folder: "Oars as sent.docx"');
    expect(readFileSync(beside(file, "Oars as sent.docx")).equals(given)).toBe(true);
  });

  it("is no reason for a save to stop where the file changed on disk before the session's first command", async () => {
    const file = note();
    await runAo(["open", file], { PATH: "", CLAUDE_CODE_SESSION_ID: "shed-one" });
    edited(file, "Six", "Seven");
    writeFileSync(file, readFileSync(wordFile("Oars.docx", para("Six oars hang in the loft."))));
    const save = await runAo(["save", file], { PATH: "", CLAUDE_CODE_SESSION_ID: "shed-two" });
    expect(save.text).toContain("Not saved: Oars.docx changed on disk since the folder was laid out");
  });

  it("is each session's own", async () => {
    const file = note();
    const as = (id: string, ...args: string[]) => runAo(args, { PATH: "", CLAUDE_CODE_SESSION_ID: id });
    await as("shed-one", "open", file);
    edited(file, "Six", "Seven");
    expect((await as("shed-one", "save", file)).text).toContain("Saved Oars.docx");
    const given = readFileSync(file);
    await as("shed-two", "open", file);
    edited(file, "Seven", "Eight");
    expect((await as("shed-two", "save", file, "--close")).text).toContain(GONE);
    await as("shed-two", "close", file, "--original", "Oars before");
    expect(readFileSync(beside(file, "Oars before.docx")).equals(given)).toBe(true);
  });

  it("is kept for a day after the close, and then said not to be held", async () => {
    const file = note();
    await ao("open", file);
    edited(file, "Six", "Seven");
    await ao("save", file, "--close");
    vi.useFakeTimers({ toFake: ["Date"], now: Date.now() + 25 * 60 * 60_000 });
    const close = await ao("close", file, "--original", "Oars as sent");
    expect(close.text).toContain("No original left: ao holds no earlier Oars.docx.");
    expect(inFolder(file)).toEqual(["Oars.docx"]);
  });
});

describe("over MCP", () => {
  const call = (tool: string, args: Record<string, unknown>) => {
    const s = aoServer({ PATH: "" });
    servers.push(s);
    return s.service.call(tool, args);
  };

  it("a save that closes and a close leave the original too, and the first close says it is gone", async () => {
    const file = note();
    const given = readFileSync(file);
    await call("open", { path: file });
    edited(file, "Six", "Seven");
    expect((await call("save", { path: file, close: true })).text).toContain(GONE);
    await call("open", { path: file });
    edited(file, "Two", "Three");
    const save = await call("save", { path: file, close: true, original: "Oars as sent" });
    expect(save.text).toContain('Left in the folder: "Oars as sent.docx"');
    const close = await call("close", { path: file, original: "Oars, first" });
    expect(close.isError, close.text).toBe(false);
    for (const name of ["Oars as sent.docx", "Oars, first.docx"])
      expect(readFileSync(beside(file, name)).equals(given)).toBe(true);
  });

  it("a name that stands is refused, and an original of another kind", async () => {
    const file = note();
    writeFileSync(beside(file, "Oars old.docx"), "theirs");
    await call("open", { path: file });
    expect((await call("close", { path: file, original: "Oars old.docx" })).text).toContain('Not closed: "Oars old.docx"');
    expect((await call("close", { path: file, original: 4 })).text).toContain("cannot take original as given");
    expect(existsSync(`${file}.ao`)).toBe(true);
  });
});
