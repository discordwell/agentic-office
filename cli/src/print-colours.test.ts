// Pictures in print colours (CMYK). LibreOffice reads their inks as plain RGB, whatever colours the profile they carry
// gives them, so a drawing showed a press's teal as lime green. They reach it in the screen colours their profile
// gives; one with no profile is left to its guess, and the look says so. The file on disk keeps its pictures.
import { readFileSync, rmSync, writeFileSync } from "node:fs";
import { dirname, join } from "node:path";
import { afterEach, describe, expect, it } from "vitest";
import { DEFAULT_LIMITS, openPackage, packageParts, partBytes } from "@agentic-office/service/core";
import { decodePng } from "@agentic-office/service/core/pdf/projection";
import { runAo } from "./cli.ts";
import { cannedSoffice, removeCanned } from "./testing/canned-soffice.ts";
import { ao, edit, pieceAdded, reread } from "./testing/deck-folder.ts";
import { bodyLines, removeCopies, written } from "./testing/files.ts";
import { flatCmykProfile, solidJpeg } from "./testing/jpeg.ts";
import { pdfBytes, stream } from "./testing/pdf-bytes.ts";
import { pictureBook, pictureWord, solidTiff, type Picture } from "./testing/printed-pictures.ts";

afterEach(() => {
  removeCopies();
  removeCanned();
});

/**
 * 80% cyan, 20% magenta, 50% yellow and 10% black under a made press's profile, as Pillow wrote it: LittleCMS draws it
 * 89BAA6 (testing/profiled/make.py), and its inks read as plain RGB are 2EB772.
 */
const PRESS: Picture = {
  name: "press.jpg",
  bytes: new Uint8Array(readFileSync(join(import.meta.dirname, "testing/profiled/cmyk-v4.jpg"))),
};
/** Full cyan and half yellow as a TIFF, under a profile that prints every ink at L* 53.59, sRGB's 808080. */
const SCAN: Picture = { name: "scan.tif", bytes: solidTiff(24, 12, [255, 0, 128, 0], flatCmykProfile([53.59, 0, 0])) };
/** The same, its strip packed as a JPEG. */
const PACKED: Picture = {
  name: "packed.tif",
  bytes: solidTiff(24, 16, [255, 0, 128, 0], flatCmykProfile([53.59, 0, 0]), solidJpeg(24, 16, [255, 0, 128, 0])),
};
/** The same inks as a JPEG, with nothing to say which colours they are. */
const BARE: Picture = { name: "bare.jpg", bytes: solidJpeg(24, 16, [0, 255, 127, 255], 0) };
const RGB: Picture = { name: "screen.jpg", bytes: solidJpeg(24, 16, [120, 110, 140]) };

const page = (): Uint8Array =>
  pdfBytes([
    "<< /Type /Catalog /Pages 2 0 R >>",
    "<< /Type /Pages /Kids [3 0 R] /Count 1 >>",
    "<< /Type /Page /Parent 2 0 R /MediaBox [0 0 595 842] /Contents 4 0 R >>",
    stream("", "0 0 m"),
  ]);

/** A package's pictures by name. */
function picturesIn(bytes: Uint8Array): Map<string, Uint8Array> {
  const opened = openPackage(bytes, DEFAULT_LIMITS, ["wordprocessing", "spreadsheet", "presentation"]);
  if (!opened.ok) throw new Error(opened.refusal.detail);
  const { doc } = opened;
  return new Map(
    packageParts(doc)
      .filter((p) => p.name.includes("/media/"))
      .map((p) => {
        const b = partBytes(doc, p.name);
        if (b?.ok !== true) throw new Error(p.name);
        return [p.name.slice(p.name.lastIndexOf("/") + 1), b.bytes];
      }),
  );
}

/** Whether a PNG's middle pixel is within three steps of the colour, in each of red, green and blue. */
function drawnAs(png: Uint8Array | undefined, rgb: readonly [number, number, number]): boolean | string {
  if (png?.[0] !== 0x89) return "not a PNG";
  const { width, height, rgb: px } = decodePng(png);
  const at = 3 * ((height >> 1) * width + (width >> 1));
  const is = [px[at] ?? 0, px[at + 1] ?? 0, px[at + 2] ?? 0];
  return is.every((v, k) => Math.abs(v - (rgb[k] ?? 0)) <= 3) || is.join(" ");
}

const GUESS = "the colours drawn here are LibreOffice's guess, and another program can show others.";

describe("a picture in print colours", () => {
  it.each([
    ["Word file", "Swatches.docx", pictureWord],
    ["workbook", "Swatches.xlsx", pictureBook],
  ])("reaches LibreOffice in the colours its profile gives, in a %s, and stays as it is in the file", async (_, name, made) => {
    const file = made(name, "Quarry tiles", [PRESS, SCAN, PACKED, BARE, RGB]);
    const before = readFileSync(file);
    const canned = cannedSoffice([page()]);
    const looked = await runAo(["look", file], canned.env);
    expect(looked.exit, looked.text).toBe(0);
    const sent = picturesIn(canned.sent()[0] ?? new Uint8Array());
    expect({
      press: drawnAs(sent.get("press.jpg"), [0x89, 0xba, 0xa6]),
      scan: drawnAs(sent.get("scan.tif"), [0x80, 0x80, 0x80]),
      packed: drawnAs(sent.get("packed.tif"), [0x80, 0x80, 0x80]),
    }).toEqual({ press: true, scan: true, packed: true });
    expect(sent.get("bare.jpg")).toEqual(BARE.bytes);
    expect(sent.get("screen.jpg")).toEqual(RGB.bytes);
    expect(readFileSync(file).equals(before)).toBe(true);
  });

  it("reaches it so in a deck, for a look, a save's drawing and the pages of a PDF", async () => {
    const file = written("Swatches.pptx", new Uint8Array());
    rmSync(file);
    await ao("new", file);
    writeFileSync(join(dirname(file), "press.jpg"), PRESS.bytes);
    pieceAdded(file, 1, "picture · x 1.00 y 2.00 w 3.00 h 1.50: press.jpg\n  alt: A swatch");
    const canned = cannedSoffice([page()]);
    const saved = await runAo(["save", file], canned.env);
    expect(saved.exit, saved.text).toBe(0);
    await runAo(["look", file, "--pages", "1"], canned.env);
    await runAo(["new", join(dirname(file), "Swatches.pdf"), "--from", file], canned.env);
    const sent = canned.sent().map((b) => [...picturesIn(b).values()].map((x) => drawnAs(x, [0x89, 0xba, 0xa6])));
    expect(sent.length).toBeGreaterThanOrEqual(3);
    expect(sent.flat().filter((x) => x !== true)).toEqual([]);
    expect([...picturesIn(new Uint8Array(readFileSync(file))).values()].some((x) => Buffer.from(x).equals(PRESS.bytes))).toBe(true);
  });

  it("is named so on its line, and one with no profile as that too", async () => {
    const word = pictureWord("Swatches.docx", "Quarry tiles", [PRESS, BARE, RGB]);
    await runAo(["open", word], {});
    expect(bodyLines(word).filter((l) => l.includes("⟦picture")).map((l) => l.replace(/^\{\w+\} /u, ""))).toEqual([
      '⟦picture "Swatch 1", print colours (CMYK), alt text "A swatch"⟧',
      '⟦picture "Swatch 2", print colours (CMYK) with no colour profile, alt text "A swatch"⟧',
      '⟦picture "Swatch 3", alt text "A swatch"⟧',
    ]);
    const book = pictureBook("Swatches.xlsx", "Quarry tiles", [PRESS, SCAN, BARE, RGB]);
    const opened = await runAo(["open", book], {});
    expect(opened.text).toContain("(4 pictures, 2 in print colours (CMYK), 1 in print colours (CMYK) with no colour profile)");
  });

  it("is named so on a slide's line, which a save takes with or without it", async () => {
    const file = written("Swatches.pptx", new Uint8Array());
    rmSync(file);
    await ao("new", file);
    writeFileSync(join(dirname(file), "press.jpg"), PRESS.bytes);
    pieceAdded(file, 1, "picture · x 1.00 y 2.00 w 3.00 h 1.50: press.jpg\n  alt: A swatch");
    await ao("save", file);
    const line = (await reread(file, 1)).split("\n").find((l) => l.includes(' picture "')) ?? "";
    expect(line).toMatch(/ · print colours \(CMYK\)$/u);
    edit(file, 1, / picture "/u, (l) => l.replace(" · print colours (CMYK)", ""));
    const same = await ao("save", file);
    expect(same.exit, same.text).toBe(0);
    await ao("open", file, "--fresh");
    edit(file, 1, / picture "/u, (l) => l.replace("x 1.00", "x 2.00"));
    expect((await ao("save", file)).exit).toBe(0);
    expect(await reread(file, 1)).toMatch(/ picture "[^\n]* x 2\.00 [^\n]* · print colours \(CMYK\)\n/u);
  });

  it("is said to be LibreOffice's guess where it has no profile, once a session", async () => {
    const file = pictureWord("Swatches.docx", "Quarry tiles", [PRESS, BARE]);
    const { env } = cannedSoffice([page()]);
    await runAo(["open", file], {});
    const first = await runAo(["look", file], env);
    expect(first.text).toContain(`1 picture, named on its line, is in print colours (CMYK) with no colour profile: ${GUESS}`);
    expect((await runAo(["look", file], env)).text).not.toContain("guess");
    const known = pictureWord("Known.docx", "Quarry tiles", [PRESS, RGB]);
    expect((await runAo(["look", known], env)).text).not.toContain("guess");
    const deck = written("Swatches.pptx", new Uint8Array());
    rmSync(deck);
    await ao("new", deck);
    writeFileSync(join(dirname(deck), "bare.jpg"), BARE.bytes);
    pieceAdded(deck, 1, "picture · x 1.00 y 2.00 w 3.00 h 1.50: bare.jpg\n  alt: A swatch");
    await ao("save", deck);
    expect((await runAo(["look", deck, "--pages", "1"], env)).text).toContain(
      `slide 1: a picture there is in print colours (CMYK) with no colour profile: ${GUESS}`,
    );
  });
});
