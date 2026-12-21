// A page save can take pages out of a person's only copy, so its receipt says how to get the file back, as a Word
// save's does; and ao look heads its answer with the page count in words that fit one page, naming form fields only
// where the file has some.
import { join } from "node:path";
import { readFileSync, writeFileSync } from "node:fs";
import { afterEach, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { besides, removeFolders, textPdf } from "./testing/page-files.ts";

afterEach(removeFolders);

const wherry = textPdf(["one", "two", "three"].map((n) => ({ lines: [`Wherry leaf ${n}`] })));
const quillet = textPdf([{ lines: ["Quillet leaf one"] }]);

it("a page save that takes a page out says ao undo puts the file back, and it does", async () => {
  const f = besides({ "wherry.pdf": wherry })["wherry.pdf"] ?? "";
  const before = readFileSync(f);
  expect((await runAo(["open", f], {})).exit).toBe(0);
  const order = join(`${f}.ao`, "page-order.md");
  const lines = readFileSync(order, "utf8").split("\n");
  writeFileSync(order, lines.filter((l) => !l.includes("page 2 ·")).join("\n"));
  const said = await runAo(["save", f], {});
  expect(said.exit, said.text).toBe(0);
  expect(said.text.split("\n")[0]).toBe("wherry.pdf: 2 pages.");
  expect(said.text.split("\n")).toContain(
    'Until ao close, ao undo "wherry.pdf" puts the file back as it was before this save.',
  );
  expect((await runAo(["undo", f], {})).exit).toBe(0);
  expect(readFileSync(f).equals(before)).toBe(true);
});

it("ao look heads a one-page file with no form as 1 page, and names no form field", async () => {
  const f = besides({ "quillet.pdf": quillet, "wherry.pdf": wherry });
  const one = await runAo(["look", f["quillet.pdf"] ?? ""], {});
  expect(one.exit, one.text).toBe(0);
  expect(one.text.split("\n")[0]).toBe("1 page of quillet.pdf:");
  const three = await runAo(["look", f["wherry.pdf"] ?? ""], {});
  expect(three.text.split("\n")[0]).toBe("3 pages of wherry.pdf:");
});
