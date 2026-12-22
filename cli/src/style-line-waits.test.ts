// A save that writes a new body and, in the same edit, a style line for a style the file does not define yet writes
// both: the style is read as the save adds it, so its line changes it from that, and styles.md then shows the line's
// look under the marker the new body gives its style.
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

it("writes a style line for a style the file does not define yet in the save that writes its lines", async () => {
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
  expect(saved.exit, saved.text).toBe(0);
  expect(saved.text).not.toContain("Not written");
  expect(sizeOf(file, "Heading4")).toBe("26");
  const kept = readFileSync(styles, "utf8").split("\n");
  // The style's own spacing and keeps, which the typed line did not say, stay.
  expect(kept).toContain(
    "####        Heading 4 · Calibri 13 bold · 2 pt before · line 1.08 · keep with next · keep lines together · centered · 2 lines",
  );
  expect(kept).not.toContain(typed);
});
