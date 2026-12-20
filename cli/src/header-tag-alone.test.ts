// A header's or footer's [ ] written alone on its line in header-footer.md, its words on the lines under it, is read
// as that header's or footer's lines, one paragraph each, as the one-line form "[section 1 · header] words" is: the
// save makes them, the receipt lists them, and the folder lays them out in the one-line form.
import { readFileSync, rmSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { removeCopies, written } from "./testing/files.ts";
import { mainXml } from "./testing/word.ts";

afterEach(removeCopies);

/** The words of each paragraph of the part a section's reference of `kind` names. */
function partWords(file: string, kind: "header" | "footer"): string[] {
  const id = new RegExp(`<w:${kind}Reference w:type="default" r:id="(\\w+)"`, "u").exec(mainXml(file))?.[1];
  const rels = mainXml(file, "/word/_rels/document.xml.rels");
  const target = new RegExp(`Id="${id ?? "none"}"[^>]*Target="([^"]+)"`, "u").exec(rels)?.[1];
  const xml = target === undefined ? "" : mainXml(file, `/word/${target}`);
  return [...xml.matchAll(/<w:p[ >][\s\S]*?<\/w:p>/gu)].map((p) =>
    [...p[0].matchAll(/<w:(?:t|instrText)(?: [^>]*)?>([^<]*)</gu)].map((t) => t[1]).join(""),
  );
}

async function kilnLog(): Promise<string> {
  const file = written("kiln log.docx", new Uint8Array());
  rmSync(file);
  expect((await runAo(["new", file], {})).exit).toBe(0);
  writeFileSync(join(`${file}.ao`, "body.md"), "The kiln at Skerrin cools overnight.\n");
  expect((await runAo(["save", file], {})).exit).toBe(0);
  return file;
}

it("makes a header and a footer from a [ ] alone on its line and the words under it", async () => {
  const file = await kilnLog();
  const hf = join(`${file}.ao`, "header-footer.md");
  writeFileSync(hf, "[section 1 · header]\nSkerrin kiln log\n[section 1 · footer]\n⟦field PAGE⟧\n");
  const saved = await runAo(["save", file], {});
  expect(saved.exit, saved.text).toBe(0);
  expect(saved.text).toContain(
    'header-footer.md line 2: new header of its section, in the Header style: "Skerrin kiln log"',
  );
  expect(saved.text).toContain("header-footer.md line 4: new footer of its section");
  expect(partWords(file, "header")).toEqual(["Skerrin kiln log"]);
  expect(partWords(file, "footer").join("")).toContain(" PAGE ");
  const lines = readFileSync(hf, "utf8").split("\n").map((l) => l.replace(/^\{[0-9a-z]{6}\} /u, ""));
  expect(lines.slice(0, 2)).toEqual([
    "[section 1 · header] Skerrin kiln log",
    '[section 1 · footer] ⟦field PAGE: "1"⟧',
  ]);
});

it("reads each line under a [ ] alone as one paragraph of it, its look words on each, until the next [ ]", async () => {
  const file = await kilnLog();
  const hf = join(`${file}.ao`, "header-footer.md");
  writeFileSync(
    hf,
    "[section 1 · header · right-aligned]\nSkerrin kiln log\nfiring book two\n[section 1 · footer]\nkept by the potter\n",
  );
  const saved = await runAo(["save", file], {});
  expect(saved.exit, saved.text).toBe(0);
  expect(partWords(file, "header")).toEqual(["Skerrin kiln log", "firing book two"]);
  expect(partWords(file, "footer")).toEqual(["kept by the potter"]);
  const lines = readFileSync(hf, "utf8").split("\n").map((l) => l.replace(/^\{[0-9a-z]{6}\} /u, ""));
  expect(lines.slice(0, 3)).toEqual([
    "[section 1 · header · right-aligned] Skerrin kiln log",
    "[section 1 · header · right-aligned] firing book two",
    "[section 1 · footer] kept by the potter",
  ]);
});
