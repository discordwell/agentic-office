// A box a save changes to fit a long value is the form's own again once a later value fits without it: a one-line box
// set to wrap is one line again, a box widened in its printed cell takes its own width back, and the receipt says so.
// What the form itself sets is never undone: a box that wrapped as the file came in, or that another tool set to wrap.
import { readFileSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { removeCopies, written } from "./testing/files.ts";
import { appended, lastBody, pdfBytes, stream } from "./testing/pdf-bytes.ts";

afterEach(removeCopies);

const LABEL = "Implement lent";
const LONG =
  "Billhook with its leather sheath, both whetstones, the spare ash handle and the tin of blade oil";
const SHORT = "Billhook and one whetstone";
const RECT = "120 206 280 222";
/** A ruled cell with room beside the box, and a value that needs some of it. */
const ROOMY = "116 202 270 24";
const WIDE = "Billhook, leather sheath, both whetstones and blade oil";
const WRAPS = 4096;

/** The one field's body, set at 8 pt Helvetica, with `keys` of its own. */
const field = (keys: string, value: string, rect: string): string =>
  `<< /Type /Annot /Subtype /Widget /FT /Tx /T (lent) /Rect [${rect}] /DA (/Helv 8 Tf 0 g) /V (${value}) /F 4 /P 3 0 R ${keys} >>`;

/** A lending slip with one text box, 160 by 16 pt but for `rect`; `cell`, the rectangle ruled round it. */
const slip = (keys = "", cell = "120 206 160 16", rect = RECT): Uint8Array =>
  pdfBytes([
    "<< /Type /Catalog /Pages 2 0 R /AcroForm << /Fields [6 0 R] /DA (/Helv 8 Tf 0 g) /DR << /Font << /Helv 5 0 R >> >> >> >>",
    "<< /Type /Pages /Kids [3 0 R] /Count 1 >>",
    "<< /Type /Page /Parent 2 0 R /MediaBox [0 0 400 300] /Contents 4 0 R /Resources << /Font << /F1 5 0 R >> >> /Annots [6 0 R] >>",
    stream(
      "",
      `BT /F1 14 Tf 40 250 Td (Lending slip) Tj ET\nBT /F1 9 Tf 40 213 Td (${LABEL}) Tj ET\n0.5 w ${cell} re S`,
    ),
    "<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica /Encoding /WinAnsiEncoding >>",
    field(keys, "Dibber", rect),
  ]);

const fieldLine = (file: string): string =>
  readFileSync(join(`${file}.ao`, "fields.md"), "utf8")
    .split("\n")
    .find((l) => l.includes(`} ${LABEL}`)) ?? "";

/** Writes `value` on the field's line, saves, and gives the receipt's line for the field. */
async function save(file: string, value: string): Promise<string> {
  const path = join(`${file}.ao`, "fields.md");
  const line = fieldLine(file);
  const at = line.includes("]:") ? line.indexOf("]:") + 2 : line.indexOf(":") + 1;
  writeFileSync(
    path,
    readFileSync(path, "utf8").replace(line, `${line.slice(0, at)} ${value}`.trimEnd()),
  );
  const said = await runAo(["save", file], {});
  expect({ exit: said.exit, refused: said.text.includes("Not written") }).toEqual({
    exit: 0,
    refused: false,
  });
  return said.text.split("\n").find((l) => l.includes(` ${LABEL}: `)) ?? "";
}

/** The field's own flags (null where it has none), box and size, as the saved file last writes them. */
function held(file: string): { flags: number | null; rect: string; size: number } {
  const body = lastBody(readFileSync(file), 6);
  const ff = /\/Ff\s+(\d+)/u.exec(body)?.[1];
  return {
    flags: ff === undefined ? null : Number(ff),
    rect: /\/Rect\s*\[\s*([^\]]*?)\s*\]/u.exec(body)?.[1] ?? "",
    size: Number(/\/DA\s*\([^)]*?([\d.]+)\s+Tf/u.exec(body)?.[1] ?? "0"),
  };
}

async function opened(bytes: Uint8Array): Promise<string> {
  const file = written("Slip.pdf", bytes);
  expect((await runAo(["open", file], {})).exit).toBe(0);
  return file;
}

const again = async (file: string): Promise<void> => {
  expect((await runAo(["close", file], {})).exit).toBe(0);
  expect((await runAo(["open", file], {})).exit).toBe(0);
};

describe("a one-line box a save set to wrap", () => {
  it.each([
    ["in one session", false],
    ["with the folder closed between", true],
  ])("is one line again when a later value fits, %s", async (_, closed) => {
    const file = await opened(slip());
    expect(await save(file, LONG)).toContain("now set to wrap");
    expect(held(file).flags).toBe(WRAPS);
    if (closed) await again(file);

    const line = await save(file, SHORT);
    expect(held(file)).toEqual({ flags: null, rect: RECT, size: 8 });
    expect(fieldLine(file)).toBe(`${/^\{\w+\}/u.exec(fieldLine(file))?.[0]} ${LABEL}: ${SHORT}`);
    expect(line).toContain("its box is one line again, as the form had it");
    expect(line).not.toMatch(/to fit|set to wrap/u);
  });

  it("keeps the flags the form gave it, and is one line again when it is emptied too", async () => {
    const file = await opened(slip("/Ff 2"));
    await save(file, LONG);
    expect(held(file).flags).toBe(WRAPS + 2);
    const line = await save(file, "");
    expect(held(file).flags).toBe(2);
    expect(line).toContain("its box is one line again, as the form had it");
  });

  it("goes on wrapping, and says so, while a later value needs it", async () => {
    const file = await opened(slip());
    await save(file, LONG);
    const line = await save(file, `${LONG} too`);
    expect(held(file).flags).toBe(WRAPS);
    expect(line).toContain("now set to wrap");
    expect(line).not.toContain("one line again");
    // The form's own flag is still known after a second long value.
    await save(file, SHORT);
    expect(held(file).flags).toBeNull();
  });
});

describe("a box a save widened in its printed cell", () => {
  it("is said to be widened by the save that did it, and by no later one that leaves it so", async () => {
    const file = await opened(slip("", ROOMY));
    expect(await save(file, WIDE)).toContain("its box widened within the printed cell it sits in");
    await again(file);
    const line = await save(file, WIDE.replace("both", "four"));
    expect(line).toContain("four whetstones");
    expect(line).not.toMatch(/widened|grown/u);
    expect(held(file).rect).not.toBe(RECT);
  });

  it("takes the form's own width back when a later value fits it", async () => {
    const file = await opened(slip("", ROOMY));
    const wide = await save(file, WIDE);
    expect(wide).toContain("its box widened within the printed cell it sits in");
    expect(held(file).rect).not.toBe(RECT);
    await again(file);

    const line = await save(file, SHORT);
    expect(held(file)).toEqual({ flags: null, rect: RECT, size: 8 });
    expect(line).toContain("its box is the size the form gave it again");
  });

  it("takes it back with its one line, where a save did both", async () => {
    const rect = "120 206 280 230";
    const file = await opened(slip("", "116 202 180 32", rect));
    await save(file, LONG);
    const both = held(file);
    expect({ flags: both.flags, moved: both.rect !== rect }).toEqual({ flags: WRAPS, moved: true });

    const line = await save(file, SHORT);
    expect(held(file)).toEqual({ flags: null, rect, size: 8 });
    expect(line).toContain("its box is one line again, as the form had it");
  });
});

describe("a box that wraps by no doing of ao's", () => {
  it("goes on wrapping when it wrapped as the file came in", async () => {
    const file = await opened(slip(`/Ff ${WRAPS}`));
    await save(file, LONG);
    await again(file);
    const line = await save(file, SHORT);
    expect(held(file).flags).toBe(WRAPS);
    expect(fieldLine(file)).toContain("[wraps]");
    expect(line).not.toContain("one line again");
  });

  it("goes on wrapping when another tool set it to, after a save of ao's that widened it", async () => {
    const file = await opened(slip("", ROOMY));
    await save(file, WIDE);
    expect((await runAo(["close", file], {})).exit).toBe(0);
    const body = lastBody(readFileSync(file), 6);
    const set = body.replace(/>>\s*$/u, `/Ff ${WRAPS} >>`);
    writeFileSync(file, appended(readFileSync(file), [[6, set]]));

    expect((await runAo(["open", file], {})).exit).toBe(0);
    const line = await save(file, SHORT);
    // The width was ao's to give back; the flag is the other tool's.
    expect({ flags: held(file).flags, rect: held(file).rect }).toEqual({ flags: WRAPS, rect: RECT });
    expect(line).not.toContain("one line again");
  });
});
