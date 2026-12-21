// A page of a filled form brought into another PDF keeps what its own form sets its boxes: a short value written there
// after a long one is drawn at that form's size, width and one line, and the receipt says so. A size is said to be the
// form's only where the form sets one.
import { readFileSync, writeFileSync } from "node:fs";
import { dirname, join } from "node:path";
import { afterEach, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { besides, folderLines, removeFolders } from "./testing/page-files.ts";
import { pdfBytes, stream } from "./testing/pdf-bytes.ts";

afterEach(removeFolders);

const LONG =
  "Mattock with its spare ash handle, the wedge, both files for the blade and the canvas cover";

interface Box {
  readonly label: string;
  readonly name: string;
  /** The size the form sets, 0 for automatic. */
  readonly size: number;
  readonly rect: string;
  /** The printed cell the box sits in, `x y w h`. */
  readonly cell: string;
}

/** A form of one page with one box beside its printed label. */
const form = ({ label, name, size, rect, cell }: Box, print = 9): Uint8Array =>
  pdfBytes([
    "<< /Type /Catalog /Pages 2 0 R /AcroForm << /Fields [6 0 R] /DR << /Font << /Helv 5 0 R >> >> >> >>",
    "<< /Type /Pages /Kids [3 0 R] /Count 1 >>",
    "<< /Type /Page /Parent 2 0 R /MediaBox [0 0 400 300] /Contents 4 0 R /Resources << /Font << /F1 5 0 R >> >> /Annots [6 0 R] >>",
    stream("", `BT /F1 ${print} Tf 40 213 Td (${label}) Tj ET\n0.5 w ${cell} re S`),
    "<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica /Encoding /WinAnsiEncoding >>",
    `<< /Type /Annot /Subtype /Widget /P 3 0 R /F 4 /Rect [${rect}] /FT /Tx /T (${name}) /V (Dibber) /DA (/Helv ${size} Tf 0 g) >>`,
  ]);
const LENT: Box = {
  label: "Implement lent",
  name: "entry",
  size: 8,
  rect: "120 206 280 222",
  cell: "120 206 160 16",
};
const AUTOMATIC: Box = { ...LENT, label: "Implement due", size: 0 };
/** A box narrower than its printed cell. */
const NARROW: Box = { ...LENT, rect: "120 206 190 220", cell: "110 200 270 24" };
const HOST: Box = { ...LENT, label: "Keeper of keys", name: "keeper" };

/** `values` written after the labels of fields.md, and the folder saved: what the save says. */
async function filled(file: string, values: Readonly<Record<string, string>>): Promise<string> {
  const path = join(`${file}.ao`, "fields.md");
  const lines = readFileSync(path, "utf8")
    .split("\n")
    .map((l) => {
      const key = Object.keys(values).find((k) => l.includes(`} ${k}`));
      if (key === undefined) return l;
      const at = l.includes("]:") ? l.indexOf("]:") + 2 : l.indexOf(":") + 1;
      return `${l.slice(0, at)} ${values[key] ?? ""}`;
    });
  writeFileSync(path, lines.join("\n"));
  const said = await runAo(["save", file], {});
  expect({ exit: said.exit, refused: said.text.includes("Not written") }).toEqual({
    exit: 0,
    refused: false,
  });
  return said.text;
}

/** Each field's box, wrap and size as the saved file holds them last, by its name. */
function boxes(file: string): Record<string, { rect: string; wraps: boolean; size: number }> {
  const text = readFileSync(file, "latin1");
  const last = new Map(
    [...text.matchAll(/(?:^|\s)(\d+) 0 obj\s*([\s\S]*?)\s*endobj/gu)].map((m) => [m[1], m[2] ?? ""]),
  );
  return Object.fromEntries(
    [...last.values()].flatMap((body) => {
      const name = /\/T \(([^)]*)\)/u.exec(body)?.[1];
      if (name === undefined) return [];
      const rect = /\/Rect\s*\[\s*([^\]]*?)\s*\]/u.exec(body)?.[1] ?? "";
      const size = Number(/\/DA\s*\([^)]*?([\d.]+)\s+Tf/u.exec(body)?.[1]);
      return [[name, { rect, wraps: (Number(/\/Ff\s+(\d+)/u.exec(body)?.[1] ?? 0) & 4096) !== 0, size }]];
    }),
  );
}

/** Each file in one new folder, those of `long` filled with that value, saved and closed. */
async function lentWith(
  files: Readonly<Record<string, Uint8Array>>,
  long: Readonly<Record<string, string>>,
): Promise<Record<string, string>> {
  const paths = besides(files);
  for (const [name, value] of Object.entries(long)) {
    const file = paths[name] ?? "";
    await runAo(["open", file], {});
    await filled(file, { Implement: value });
    await runAo(["close", file], {});
  }
  return paths;
}

const lineOf = (said: string, label: string): string =>
  said.split("\n").find((l) => l.includes(` ${label}: `)) ?? "";

it("starts a value from its own form's size and one line on a page brought into another PDF", async () => {
  const f = await lentWith({ "Slip.pdf": form(LENT), "Rules.pdf": form(HOST) }, { "Slip.pdf": LONG });
  const host = f["Rules.pdf"] ?? "";
  await runAo(["open", host], {});
  const order = join(`${host}.ao`, "page-order.md");
  writeFileSync(order, [...folderLines(host, "page-order.md"), 'page 1 of "Slip.pdf"', ""].join("\n"));
  expect((await runAo(["save", host], {})).exit).toBe(0);
  // The page came as it was drawn: the long value small, on several lines.
  expect(boxes(host)["entry"]?.wraps).toBe(true);

  const said = lineOf(await filled(host, { "Implement lent": "Mattock" }), "Implement lent");
  expect(boxes(host)["entry"]).toEqual({ rect: LENT.rect, wraps: false, size: 8 });
  expect(said).toContain("its box is one line again, as the form had it");
  expect(said).toContain("text size set back to the form's 8 pt");
});

it("keeps each form's own settings in a new PDF of filled forms that share a field name", async () => {
  const f = await lentWith(
    { "One.pdf": form(LENT), "Two.pdf": form(AUTOMATIC), "Three.pdf": form({ ...NARROW, label: "Implement kept" }) },
    { "One.pdf": LONG, "Two.pdf": LONG, "Three.pdf": "Mattock with its spare ash handle" },
  );
  const from = Object.values(f);
  const made = join(dirname(from[0] ?? ""), "All.pdf");
  expect((await runAo(["new", made, "--from", ...from], {})).exit).toBe(0);
  expect(boxes(made)["entry 3"]?.rect).not.toBe(NARROW.rect);

  const said = await filled(made, {
    "Implement lent": "Mattock",
    "Implement due": "Mattock",
    "Implement kept": "Mattock",
  });
  expect(boxes(made)).toEqual({
    entry: { rect: LENT.rect, wraps: false, size: 8 },
    "entry 2": { rect: AUTOMATIC.rect, wraps: false, size: 0 },
    "entry 3": { rect: NARROW.rect, wraps: false, size: 8 },
  });
  expect(lineOf(said, "Implement due")).toContain("text size set back to automatic, as the form sets it");
  expect(lineOf(said, "Implement kept")).toContain("its box is the size the form gave it again");
});

it("does not call an automatic size drawn under the print beside it one the form sets", async () => {
  const low = { rect: "120 208 280 219", cell: "120 208 160 11" };
  const f = await lentWith(
    { "Fixed.pdf": form({ ...LENT, ...low }, 11), "Automatic.pdf": form({ ...AUTOMATIC, ...low }, 11) },
    {},
  );
  const said: string[] = [];
  for (const [i, file] of Object.values(f).entries()) {
    await runAo(["open", file], {});
    said.push(lineOf(await filled(file, { Implement: "Mattock" }), ["Implement lent", "Implement due"][i] ?? ""));
  }
  expect(said[0]).toContain("drawn at 8 pt as the form sets it, under the 11 pt text printed beside it");
  expect(said[1]).toMatch(/drawn at [\d.]+ pt \(the form's size is automatic\), under the 11 pt text/u);
});
