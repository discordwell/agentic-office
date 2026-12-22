// A style line written for a style only the save's new list items take is written in that save, and stands once in
// styles.md, under the list's marker with the list's bullet; the next save finds nothing to write.
import { readFileSync, rmSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { editBody, removeCopies, written } from "./testing/files.ts";
import { mainXml } from "./testing/word.ts";

afterEach(removeCopies);

interface Look {
  readonly size: string | undefined;
  readonly after: string | undefined;
}

/** The size in half-points and the space after in twips the styles part gives a style. */
const lookOf = (file: string, style: string): Look => {
  const xml = mainXml(file, "/word/styles.xml");
  const own = new RegExp(`<w:style [^>]*w:styleId="${style}"[^>]*>([\\s\\S]*?)</w:style>`, "u");
  const body = own.exec(xml)?.[1] ?? "";
  return {
    size: /<w:sz w:val="(\d+)"/u.exec(body)?.[1],
    after: /<w:spacing [^>]*w:after="(\d+)"/u.exec(body)?.[1],
  };
};

it("a List Bullet line is written with the list's first items and stands under the list's marker", async () => {
  const file = written("Hedge tasks.docx", new Uint8Array());
  rmSync(file);
  expect((await runAo(["new", file], {})).exit).toBe(0);
  editBody(file, (ls) => [
    "- Trim the yew.",
    "- Feed the hens.",
    ...ls.filter((l) => l.includes("⟦end of the document⟧")),
  ]);
  const styles = join(`${file}.ao`, "styles.md");
  const had = readFileSync(styles, "utf8").split("\n");
  const at = had.findIndex((l) => l.startsWith("no marker"));
  had.splice(at + 1, 0, "[List Bullet]   Calibri 10 · 2 pt after");
  writeFileSync(styles, had.join("\n"));
  const first = await runAo(["save", file], {});
  expect({ exit: first.exit, look: lookOf(file, "ListBullet") }, first.text).toEqual({
    exit: 0,
    look: { size: "20", after: "40" },
  });
  const now = readFileSync(styles, "utf8").split("\n");
  expect(now.filter((l) => /List Bullet · .*Calibri 10 · 2 pt after/u.test(l))).toHaveLength(1);
  expect((await runAo(["save", file], {})).text).toMatch(/^Nothing to save/u);
});
