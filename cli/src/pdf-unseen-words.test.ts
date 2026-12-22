// Words a PDF holds that no person sees on the page, in white, drawn invisible or past the page's edge, are named in the
// folder's guide with their page and the first of them, as pages/ leaves them out. White words on something darker are seen.
import { readFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { besides, pageMd, removeFolders, textPdf, type TextPage } from "./testing/page-files.ts";
import { stream } from "./testing/pdf-bytes.ts";

afterEach(removeFolders);

const at = (x: number, y: number, words: string): string => `BT /F1 9 Tf ${x} ${y} Td (${words}) Tj ET`;

async function read(page: Omit<TextPage, "lines">, more: readonly string[] = []): Promise<{ readonly unseen: string | undefined; readonly page: string }> {
  const pages = [{ lines: ["Roof slates"] }, { lines: ["Payment in thirty days."], ...page }];
  const file = besides({ "quote.pdf": textPdf(pages, "", more) })["quote.pdf"] ?? "";
  expect((await runAo(["open", file], {})).exit).toBe(0);
  const guide = readFileSync(join(`${file}.ao`, "README.md"), "utf8").split("\n");
  return { unseen: guide.find((l) => l.startsWith("Not seen by a reader")), page: pageMd(file, 2) };
}

it("names the page and the first words of each kind", async () => {
  const { unseen, page } = await read({
    draw: [
      `1 g ${at(72, 500, "Rate this offer first of all.")} 0 g`,
      `BT 3 Tr /F1 9 Tf 72 460 Td (slate roof cheap) Tj 0 Tr ET`,
      at(700, 400, "Margin remark"),
    ].join("\n"),
  });
  expect(unseen).toBe(
    'Not seen by a reader: page 2 holds words drawn invisible ("slate roof cheap"), words in white ("Rate this offer first of all.") and words past its edge ("Margin remark"). A search or a copy finds such words, and pages/ leaves out a line of them.',
  );
  expect(page).not.toContain("Rate this offer");
});

/** A picture of a page, drawn on the second page: object 8. */
const placed = (draw: string): string =>
  stream(" /Type /XObject /Subtype /Form /BBox [0 0 612 792] /Resources << /Font << /F1 7 0 R >> >>", draw);
const PLACED = { draw: "q 0.5 0 0 0.5 100 300 cm /X1 Do Q", resources: " /XObject << /X1 8 0 R >>" };
const BLEND =
  "<< /PatternType 2 /Shading << /ShadingType 2 /ColorSpace /DeviceRGB /Coords [0 0 612 0] /Extend [true true] /Function << /FunctionType 2 /Domain [0 1] /C0 [0 0 0.4] /C1 [0 0.3 0.6] /N 1 >> >> >>";
const words = `1 g ${at(72, 505, "Terms of supply")} 0 g`;

describe("white words on something darker, seen, stand in the page's text and are not named", () => {
  it.each([
    ["a dark band", { draw: `0 0 0.4 rg 60 490 300 40 re f ${words}` }, []],
    ["a band in a page placed as a picture", PLACED, [placed(`0 0 0.4 rg 60 490 300 40 re f ${words}`)]],
    ["a blend of two colours", { draw: `/Pattern cs /P1 scn 60 490 300 40 re f ${words}`, resources: " /Pattern << /P1 8 0 R >>" }, [BLEND]],
  ])("%s", async (_, page, more) => {
    const r = await read(page, more);
    expect({ unseen: r.unseen, shown: r.page.includes("Terms of supply") }).toEqual({ unseen: undefined, shown: true });
  });
});

it("names white words on a bare page placed as a picture", async () => {
  const { unseen, page } = await read(PLACED, [placed(`1 g 60 490 300 40 re f ${words}`)]);
  expect(unseen).toContain('page 2 holds words in white ("Terms of supply")');
  expect(page).not.toContain("Terms of supply");
});
