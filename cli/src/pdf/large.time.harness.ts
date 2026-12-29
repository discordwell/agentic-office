// Large PDFs: hundreds of full pages laid out, hundreds of fields filled in one save, and a join past what ao opens.
import { existsSync, readFileSync, readdirSync, writeFileSync } from "node:fs";
import { dirname, join } from "node:path";
import { pdf, textField, type Page } from "@agentic-office/calls/pdf/testing/pdf";
import { afterEach, expect, it } from "vitest";
import { runAo } from "../cli.ts";
import { besides, removeFolders } from "../testing/page-files.ts";

afterEach(removeFolders);

const many = <T>(n: number, of: (k: number) => T): T[] => Array.from({ length: n }, (_, k) => of(k));
const put = (files: Readonly<Record<string, Uint8Array>>): string[] => Object.values(besides(files));

it("a PDF of 410 full pages is laid out, every page of it", async () => {
  const [file = ""] = put({ "Buoys.pdf": pdf(many(410, (p): Page => ({ text: many(200, (k) => ({ at: [50, 20 + 4 * k], words: `Buoy ${p + 1}.${k + 1}`, size: k % 2 === 0 ? 4 : 3 })) }))) });
  expect((await runAo(["open", file], {})).exit).toBe(0);
  expect([readdirSync(join(`${file}.ao`, "pages")).filter((f) => f.endsWith(".md")).length, readFileSync(join(`${file}.ao`, "pages/410.md"), "utf8").includes("Buoy 410.180")]).toEqual([410, true]);
}, 60_000);

it("540 fields are filled in one save", async () => {
  const page = (p: number): Page => ({ text: many(30, (k) => ({ at: [72, 60 + 24 * k], words: `Berth ${30 * p + k + 1}:` })), on: many(30, (k) => ({ box: [150, 48 + 24 * k, 250, 16], keys: textField(`berth${30 * p + k + 1}`) })) });
  const [file = ""] = put({ "Berths.pdf": pdf(many(18, page)) });
  await runAo(["open", file], {});
  const fields = join(`${file}.ao`, "fields.md");
  writeFileSync(fields, readFileSync(fields, "utf8").replace(/^(\{\w+\} Berth (\d+):).*$/gmu, "$1 The lugger Tern $2"));
  expect(await runAo(["save", file], {})).toMatchObject({ exit: 0, text: expect.stringMatching(/^Saved Berths\.pdf: 540 fields, /mu) });
}, 60_000);

it("a join past the 3,000 pages that ao opens is written whole and said to be unseen, and a page list that would make a file one is not saved", async () => {
  const plots = (field: string): Uint8Array => pdf(many(1600, (k): Page => ({ text: [{ at: [72, 80], words: `${field} plot ${k + 1}` }] })));
  const [north = "", south = ""] = put({ "North.pdf": plots("North"), "South.pdf": plots("South") });
  const made = join(dirname(north), "Survey.pdf");
  expect([await runAo(["new", made, "--from", north, south], {}), existsSync(`${made}.ao`)]).toMatchObject([{ exit: 0, text: expect.stringContaining("Survey.pdf is written whole, but ao cannot open it: it has 3200 pages") }, false]);
  await runAo(["open", north], {});
  const was = readFileSync(north);
  const list = join(`${north}.ao`, "page-order.md");
  writeFileSync(list, `${readFileSync(list, "utf8")}all of "South.pdf"\n`);
  expect([await runAo(["save", north], {}), readFileSync(north).equals(was)]).toMatchObject([{ exit: 1, text: expect.stringContaining("the file with these pages would be too large") }, true]);
}, 60_000);
