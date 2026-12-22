// A layer switched off in a PDF stays off in the file its pages go into: ao new --from and a page-order.md line that
// brings pages in draw each page as its own file draws it, and the receipt names the layers that are off.
import { readFileSync, writeFileSync } from "node:fs";
import { dirname, join } from "node:path";
import { afterEach, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { besides, removeFolders, textPdf } from "./testing/page-files.ts";
import { unmarkedPicture } from "./testing/unmarked-picture.ts";

afterEach(removeFolders);

const onLayer = (name: string, words: string, y: number): string =>
  `/OC /${name} BDC BT /F1 28 Tf 72 ${y} Td (${words}) Tj ET EMC`;

/** One page that prints its line and draws one layer that is on and one that is off (objects 6 and 7). */
const layered = (line: string, config: string): Uint8Array =>
  textPdf(
    [
      {
        lines: [line],
        draw: [onLayer("On", `${line} plan`, 500), onLayer("Off", "Not to be sent", 400)].join("\n"),
        resources: " /Properties << /On 6 0 R /Off 7 0 R >>",
      },
    ],
    ` /OCProperties << /OCGs [6 0 R 7 0 R] /D << ${config} >> >>`,
    ["<< /Type /OCG /Name (Kerbstones) >>", "<< /Type /OCG /Name (Kept back) >>"],
  );
const quillet = layered("Quillet yard", "/Order [6 0 R 7 0 R] /OFF [7 0 R]");
const ossel = layered("Ossel lane", "/BaseState /OFF /ON [6 0 R]");
const cover = textPdf([{ lines: ["A cover"] }]);

/** The page as ao draws it, by PDFium. */
const drawn = (file: string, page: number): string =>
  unmarkedPicture(join(`${file}.pages`, `page-0${String(page)}.png`));

const OFF =
  'Switched off as before: the layer "Kept back" of "quillet.pdf"; the layer "Kept back" of "ossel.pdf". What they hold does not show or print, but it is in';

it("draws each page of a new PDF as its own file draws it, and names the layers that are off", async () => {
  const f = besides({ "cover.pdf": cover, "quillet.pdf": quillet, "ossel.pdf": ossel });
  const [a = "", b = "", c = ""] = Object.values(f);
  for (const source of [a, b, c]) await runAo(["open", source], {});
  const made = join(dirname(a), "binder.pdf");
  const said = await runAo(["new", made, "--from", a, b, c], {});
  expect(said.exit).toBe(0);
  expect([1, 2, 3].map((n) => drawn(made, n) === drawn([a, b, c][n - 1] ?? "", 1))).toEqual([true, true, true]);
  expect(said.text).toContain(`${OFF} binder.pdf`);
});

it("draws a page brought into another file as its own file draws it, each file's layers as they were", async () => {
  const f = besides({ "quillet.pdf": quillet, "ossel.pdf": ossel });
  const [own = "", other = ""] = Object.values(f);
  await runAo(["open", other], {});
  await runAo(["open", own], {});
  const before = drawn(own, 1);
  const order = join(`${own}.ao`, "page-order.md");
  writeFileSync(order, `${readFileSync(order, "utf8")}page 1 of "ossel.pdf"\n`);
  const said = await runAo(["save", own], {});
  expect(said.exit).toBe(0);
  expect([drawn(own, 1) === before, drawn(own, 2) === drawn(other, 1)]).toEqual([true, true]);
  expect(said.text).toContain('Switched off as before: the layer "Kept back" of quillet.pdf; the layer "Kept back" of "ossel.pdf".');
});
