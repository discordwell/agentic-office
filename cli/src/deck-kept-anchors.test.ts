// A deck folder laid out from an anchor map kept outside it (kept-anchors.ts: an earlier open of the same bytes, the
// same file before a close, or the starter of an earlier new deck) holds that map itself. Kept maps live in the temp
// folder, where the store prunes them and a cleaner may remove them, so every later command of the folder (a save
// through the command line or ao mcp, a look, an undo) names the anchors its files show once the kept one is gone.
import { readdirSync, readFileSync, rmSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import { afterEach, describe, expect, it } from "vitest";
import { versionAt } from "@agentic-office/host/door";
import { runAo } from "./cli.ts";
import { aoServer } from "./mcp.ts";
import { ao, edit, reread } from "./testing/deck-folder.ts";
import { generatedDeck } from "./testing/decks.ts";
import { copied, removeCopies, written } from "./testing/files.ts";
import { drawing } from "./testing/toc.ts";

afterEach(removeCopies);

const TITLE = /^\{[a-z0-9]+\} title\b.*: /u;
const WORDS = ": Words the agent wrote";
const retitled = (l: string): string => `${l.split(": ")[0] ?? ""}${WORDS}`;
const SAVED = { head: "Saved Deck.pptx: 1 change written.", inFile: true };

/** The map kept for a deck's version removed, as the store's pruning or a temp-folder cleaner leaves it. */
const dropKeptMap = (version: string): void =>
  rmSync(join(tmpdir(), "ao-anchors", `${version}.json`), { force: true });

/** briefing.3, which no other test opens: removing its kept map leaves every other test's alone. */
const bytes = (): Uint8Array => generatedDeck("briefing.3");

/** A folder of briefing.3 laid out from the map an earlier open of the same bytes kept, by `open`. */
async function openedFromKeptMap(
  open: (file: string) => Promise<unknown> = (f) => ao("open", f),
): Promise<string> {
  await ao("open", written("Deck.pptx", bytes()));
  const file = written("Deck.pptx", bytes());
  await open(file);
  return file;
}

/** Slide 2's title changed and saved by `save` once the kept map is gone: the save's head and the file's words. */
async function savedWithoutKeptMap(
  file: string,
  save: (file: string) => Promise<{ readonly text: string }> = (f) => ao("save", f),
): Promise<{ head: string | undefined; inFile: boolean }> {
  dropKeptMap(versionAt(file));
  edit(file, 2, TITLE, retitled);
  const head = (await save(file)).text.split("\n")[0];
  return { head, inFile: (await reread(file, 2)).includes(WORDS) };
}

/** The anchors the folder's slide files are named by and name. */
function anchorsOf(file: string): string[] {
  const dir = join(`${file}.ao`, "slides");
  return readdirSync(dir)
    .flatMap((n) => [n, ...(readFileSync(join(dir, n), "utf8").match(/\{[a-z0-9]+\}/gu) ?? [])])
    .sort();
}

describe("a deck folder laid out from a kept anchor map keeps its anchors once that map is gone", () => {
  it("saves a file of the same bytes as one opened before", async () => {
    expect(await savedWithoutKeptMap(await openedFromKeptMap())).toEqual(SAVED);
  });

  it("saves a file closed and opened again", async () => {
    const file = written("Deck.pptx", bytes());
    await ao("open", file);
    await ao("close", file);
    await ao("open", file);
    expect(await savedWithoutKeptMap(file)).toEqual(SAVED);
  });

  it("saves through ao mcp a file ao mcp opened", async () => {
    const s = aoServer({ PATH: "" });
    try {
      const file = await openedFromKeptMap((f) => s.service.call("open", { path: f }));
      const saved = await savedWithoutKeptMap(file, (f) => s.service.call("save", { path: f }));
      expect(saved).toEqual(SAVED);
    } finally {
      await s.close();
    }
  });

  it("saves a new deck made from the starter an earlier new deck was made from", async () => {
    const free = (): string => {
      const at = written("New.pptx", new Uint8Array());
      rmSync(at);
      return at;
    };
    await ao("new", free());
    const file = free();
    await ao("new", file);
    dropKeptMap(versionAt(file));
    writeFileSync(
      join(`${file}.ao`, "slides/01a.md"),
      '# slide · layout "Title and Content"\ntitle: A first point\ncontent:\n  One thing\n',
    );
    const head = (await ao("save", file)).text.split("\n")[0];
    const copy = copied(file, "Copy.pptx");
    await ao("open", copy);
    const slides = join(`${copy}.ao`, "slides");
    const inFile = readdirSync(slides).some((n) =>
      readFileSync(join(slides, n), "utf8").includes("One thing"),
    );
    expect({ head, inFile }).toEqual({
      head: expect.stringMatching(/^Saved New\.pptx: /u),
      inFile: true,
    });
  });

  it("draws each slide ao look draws at the path its file names, and saves after", async () => {
    const file = await openedFromKeptMap();
    dropKeptMap(versionAt(file));
    await runAo(["look", file], drawing([["1"], ["2"], ["3"]]));
    const named = readdirSync(join(`${file}.ao`, "slides"))
      .map((n) => `${/^\d+-([a-z0-9]+)\.md$/u.exec(n)?.[1] ?? n}.png`)
      .sort();
    const drawn = readdirSync(`${file}.pages`).filter((n) => n.endsWith(".png"));
    expect({ drawn: drawn.sort(), ...(await savedWithoutKeptMap(file)) }).toEqual({
      drawn: named,
      ...SAVED,
    });
  });

  it("lays the folder out again with the same anchors when ao undo takes a save back", async () => {
    const file = await openedFromKeptMap();
    const [before, opened] = [anchorsOf(file), versionAt(file)];
    edit(file, 2, TITLE, retitled);
    await ao("save", file);
    dropKeptMap(opened);
    const undo = await ao("undo", file);
    expect({ exit: undo.exit, anchors: anchorsOf(file) }).toEqual({ exit: 0, anchors: before });
  });
});
