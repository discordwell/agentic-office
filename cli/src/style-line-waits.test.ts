// A save that writes a new body and, in the same edit, a style line for a style the file does not define yet, leaves
// that line out, since the style takes a look only once a save defines it. The receipt says why, and styles.md keeps
// the line's look as the agent wrote it, under the marker the new body gives its style, so the next save writes it:
// the receipt names the line as moved, at the number it has now, with the line as the agent wrote it.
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

it("keeps a style line for a style the file does not define yet as written, and the next save writes it", async () => {
  const file = written("Flume notes.docx", new Uint8Array());
  rmSync(file);
  expect((await runAo(["new", file], {})).exit).toBe(0);
  editBody(file, (ls) => [
    "[Heading 4] GAUGE BOARD",
    "[Heading 4] LOCK KEEPER",
    "[Normal] The paddles were greased.",
    ...ls.filter((l) => l.includes("⟦end of the document⟧")),
  ]);
  const styles = join(`${file}.ao`, "styles.md");
  const had = readFileSync(styles, "utf8");
  expect(had).not.toContain("Heading 4");
  const typed = "[Heading 4]  Calibri 13 bold · centered";
  const unused = "Defined, on no line yet:";
  writeFileSync(styles, had.replace(unused, `${typed}\n${unused}`));
  const saved = await runAo(["save", file], {});
  expect(saved.text).not.toContain("Not written, and left in your files as you wrote them:");
  expect(saved.text).toContain(
    "Not written, and moved in your files to its style's line, under the marker the file now gives that style; the next save writes it:",
  );
  const kept = readFileSync(styles, "utf8").split("\n");
  const at = kept.indexOf("####        Heading 4 · Calibri 13 bold · centered") + 1;
  expect(at).toBeGreaterThan(0);
  expect(saved.text).toContain(
    `styles.md line ${at}: No paragraph the file had keeps the style Heading 4`,
  );
  expect(saved.text).toContain(`  you wrote: ${typed}`);
  const again = await runAo(["save", file], {});
  expect(again.exit, again.text).toBe(0);
  expect(sizeOf(file, "Heading4")).toBe("26");
});
