// A save that writes a new body and, in the same edit, style lines whose style no paragraph of the file had, leaves
// those lines out, since a new paragraph takes its style's look only once saved. The receipt says why, and styles.md
// keeps each line's look as the agent wrote it, under the marker the new body gives its style, so the next save writes
// it: the receipt names each such line as moved, at the number it has now, with the line as the agent wrote it.
import { readFileSync, rmSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { editBody, removeCopies, written } from "./testing/files.ts";
import { mainXml } from "./testing/word.ts";

afterEach(removeCopies);

/** The size, in half-points, a style of the file's styles part sets. */
const sizeOf = (file: string, style: string): string | undefined => {
  const xml = mainXml(file, "/word/styles.xml");
  const own = new RegExp(`<w:style [^>]*w:styleId="${style}"[^>]*>([\\s\\S]*?)</w:style>`, "u").exec(xml);
  return /<w:sz w:val="(\d+)"/u.exec(own?.[1] ?? "")?.[1];
};

it("keeps style lines written with a new body as written, and the next save writes them", async () => {
  const file = written("Flume notes.docx", new Uint8Array());
  rmSync(file);
  expect((await runAo(["new", file], {})).exit).toBe(0);
  editBody(file, (ls) => [
    "[Title] GAUGE BOARD",
    "[Title] LOCK KEEPER",
    "[Title] PADDLES",
    "[Normal] The paddles were greased.",
    "[Normal] The board was read at noon.",
    ...ls.filter((l) => l.includes("⟦end of the document⟧")),
  ]);
  const styles = join(`${file}.ao`, "styles.md");
  const had = readFileSync(styles, "utf8");
  const normal = had.split("\n").find((l) => l.startsWith("no marker   Normal ·"));
  expect(normal).toBeDefined();
  writeFileSync(
    styles,
    had.replace(
      normal ?? "",
      "no marker   Normal · Calibri 12 · 8 pt after · line 1.5\n[Title]     Calibri 12 bold · centered",
    ),
  );
  const saved = await runAo(["save", file], {});
  expect(saved.text).not.toContain("Not written, and left in your files as you wrote them:");
  expect(saved.text).toContain(
    "Not written, and moved in your files to its style's line, under the marker the file now gives that style; the next save writes it:",
  );
  const kept = readFileSync(styles, "utf8").split("\n");
  const titleAt = kept.indexOf("no marker   Title · Calibri 12 bold · centered") + 1;
  const normalAt = kept.indexOf("[Normal]    Calibri 12 · 8 pt after · line 1.5") + 1;
  expect([titleAt > 0, normalAt > 0]).toEqual([true, true]);
  expect(saved.text).toContain(
    `styles.md line ${normalAt}: No paragraph the file had keeps the style Normal`,
  );
  expect(saved.text).toContain(`styles.md line ${titleAt}: No paragraph the file had keeps the style Title`);
  expect(saved.text).toContain("  you wrote: [Title]     Calibri 12 bold · centered");
  expect(saved.text).toContain("  you wrote: no marker   Normal · Calibri 12 · 8 pt after · line 1.5");
  const again = await runAo(["save", file], {});
  expect(again.exit, again.text).toBe(0);
  expect([sizeOf(file, "Normal"), sizeOf(file, "Title")]).toEqual(["24", "24"]);
});
