// ao new <file.pptx> --from <old.ppt> or .odp: LibreOffice makes the deck, and ao holds each slide's words and notes
// of both files against each other with readers of its own. testing/from-old/mooring.fodp holds, by hand, three slides,
// the last one hidden, with 28 words, 9 words of notes, a table, a picture and a comment.
import { existsSync, readFileSync } from "node:fs";
import { dirname, join } from "node:path";
import { fileURLToPath } from "node:url";
import { gunzipSync } from "node:zlib";
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { withPart } from "./testing/book-part.ts";
import { cannedSoffice, removeCanned } from "./testing/canned-soffice.ts";
import { removeCopies, written } from "./testing/files.ts";

afterEach(removeCanned);
afterEach(removeCopies);

const OLD = fileURLToPath(new URL("./testing/from-old/", import.meta.url));
const stored = (name: string): Uint8Array => new Uint8Array(readFileSync(join(OLD, name)));
/** The .ppt is kept packed: LibreOffice writes half a megabyte of nothing into it. */
const old = (name: string): Uint8Array => (name.endsWith(".ppt") ? new Uint8Array(gunzipSync(stored(`${name}.gz`))) : stored(name));
const today = (): Uint8Array => stored("mooring.pptx");
const beside = (file: string, name: string): string => join(dirname(file), name);

describe("ao new --from an old deck", () => {
  it.each(["mooring.ppt", "mooring.odp"])("makes a deck of %s and holds every slide's words against the old one's", async (name) => {
    const source = written(name, old(name));
    const made = beside(source, "mooring new.pptx");
    const said = await runAo(["new", made, "--from", source], cannedSoffice([today()], "pptx").env);
    expect(said.text).toContain(`Made mooring new.pptx from ${name} with LibreOffice 24.2. ${name} is as it was.`);
    expect(said.text).toContain(
      "Counted in both files and the same: 3 slides (1 hidden), 28 words on them, 9 words of notes, 1 table, 1 picture, 1 comment.",
    );
    expect(said.exit).toBe(0);
    expect(said.text).toContain("Not compared: where things stand on a slide, fonts, colours, animations");
    expect(existsSync(`${made}.ao`)).toBe(true);
    expect(new Uint8Array(readFileSync(source))).toEqual(old(name));
  });

  it("names the slide whose words, or whose notes, differ", async () => {
    const source = written("mooring.ppt", old("mooring.ppt"));
    for (const [made, line] of [
      [withPart(today(), "ppt/slides/slide2.xml", "Tovrin", ""), '- 1 word of slide 2: "Tovrin"'],
      [withPart(today(), "ppt/notesSlides/notesSlide1.xml", "spare lines", "spare rope"), '- 1 word of the notes of slide 1: "lines"'],
      [withPart(today(), "ppt/slides/slide3.xml", 'show="0"', ""), "- slide 3 is hidden in the old file and shown now"],
    ] as const) {
      const file = beside(source, `${line.length}.pptx`);
      const said = await runAo(["new", file, "--from", source], cannedSoffice([made], "pptx").env);
      expect(said.exit).toBe(1);
      expect(said.text).toContain(line);
    }
  });

  it("refuses a deck that opens only with a password, by name, with nothing made", async () => {
    const locked = old("mooring.ppt");
    // The mark of an open deck in its Current User stream ([MS-PPT] 2.3.2), and the one of a scrambled deck.
    const at = Buffer.from(locked).indexOf(Buffer.from([0x5f, 0xc0, 0x91, 0xe3]));
    locked.set([0xdf, 0xc4, 0xd1, 0xf3], at);
    const source = written("locked.ppt", locked);
    const soffice = cannedSoffice([today()], "pptx");
    const said = await runAo(["new", beside(source, "a.pptx"), "--from", source], soffice.env);
    expect(said).toEqual({
      exit: 2,
      text: "ao: locked.ppt opens only with a password, and ao opens no such file. Nothing was made. Open it in PowerPoint, save a copy without the password, and give ao that copy.",
    });
    expect(soffice.sent()).toEqual([]);
  });
});

it.each([["open", "mooring.ppt"], ["save", "mooring.odp"], ["look", "mooring.ppt"]])(
  "ao %s %s gives the line that makes a deck, and the line works as written",
  async (verb, name) => {
    const source = written(name, old(name));
    const said = await runAo([verb, source], cannedSoffice([today()], "pptx").env);
    expect(said.exit).toBe(2);
    expect(said.text).not.toContain("\n");
    const line = /ao (new) "([^"]+)" (--from) "([^"]+)"$/u.exec(said.text);
    expect(line?.slice(1)).toEqual(["new", beside(source, "mooring.pptx"), "--from", source]);
    expect((await runAo(line?.slice(1) ?? [], cannedSoffice([today()], "pptx").env)).exit).toBe(0);
  },
);

it("a PDF asked of an old deck is answered with the line that makes a deck first", async () => {
  const source = written("mooring.odp", old("mooring.odp"));
  const said = await runAo(["new", beside(source, "a.pdf"), "--from", source], { PATH: "" });
  expect(said.exit).toBe(2);
  expect(said.text).toContain(`Make a deck from it first, ao new "${beside(source, "mooring.pptx")}" --from "${source}", and give that file.`);
});
