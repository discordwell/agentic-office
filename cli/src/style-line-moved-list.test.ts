// A style line written for a style only the save's new list items take waits, moved to that style's line under the
// list's marker; the line ao moved keeps the list's bullet there, so the next save writes the style as the line says.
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

it("a List Bullet line ao moved under the list's marker is written by the next save", async () => {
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
  expect(first.text).toContain("the next save writes it");
  const again = await runAo(["save", file], {});
  expect({ exit: again.exit, look: lookOf(file, "ListBullet") }, again.text).toEqual({
    exit: 0,
    look: { size: "20", after: "40" },
  });
});
