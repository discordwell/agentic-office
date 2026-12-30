// A Word file's own properties, which name a work, a person or an organisation: the last line of styles.md shows them,
// and what is typed in its quotes is written where Word reads it.
import { expect, test } from "vitest";
import { edited } from "../testing/word.ts";
import { file, p, saved, written } from "../testing/word-folder.ts";

const line = (folder: ReadonlyMap<string, string>): string => folder.get("styles.md")?.split("\n").find((l) => l.startsWith("File properties: ")) ?? "";
const styles = (...pairs: readonly (readonly [string | RegExp, string])[]) => ({ "styles.md": written(...pairs) });

test("a file that has none shows them empty, and a save makes the parts that keep them, writes each and clears it again", async () => {
  const s = await saved(file(p("Ask at the hut.")), (l) => l);
  expect(line(s.folder.before)).toBe('File properties: title "" · author "" · last modified by "" · company "" · subject "" · manager "" · language "en-US"');
  const all = { title: "Pond survey", author: "R. Quill", "last modified by": "T. Marsh", company: "Fallow Trust", subject: "Newt counts", manager: "H. Wren" };
  const set = await saved(s.file, styles(...Object.entries(all).map(([name, to]) => [`${name} ""`, `${name} "${to}"`] as const)));
  const core = set.xml("/docProps/core.xml"), app = set.xml("/docProps/app.xml");
  for (const part of ["<dc:title>Pond survey<", "<dc:creator>R. Quill<", "<cp:lastModifiedBy>T. Marsh<", "<dc:subject>Newt counts<"]) expect(core).toContain(part);
  for (const part of ["<Company>Fallow Trust<", "<Manager>H. Wren<"]) expect(app).toContain(part);
  expect(set.lines).toEqual(["Ask at the hut."]);
  // A template made from the file keeps nobody's name.
  const cleared = await set.again(styles([/"(?:R\. Quill|T\. Marsh|H\. Wren|Fallow Trust)"/gu, '""'], ["Pond survey", "Survey"]));
  expect(cleared.xml("/docProps/core.xml") + cleared.xml("/docProps/app.xml")).not.toMatch(/Quill|Marsh|Wren|Fallow/u);
  expect(line(cleared.folder.after)).toContain('title "Survey" · author "" · last modified by "" · company "" · subject "Newt counts" · manager ""');
});

test("keywords, a description and a category stand on the line where the file has them, or are typed there; long ones stay off it", async () => {
  const named = await saved(file(p("Ask at the hut.")), styles(['title ""', 'title "Yard rules"']));
  const holding = (core: string): Uint8Array => edited(named.file, "/docProps/core.xml", (xml) => xml.replace("</cp:coreProperties>", `${core}</cp:coreProperties>`));
  const held = holding("<cp:keywords>keys, Ulvar Brisk</cp:keywords><dc:description>Changes go to Ulvar Brisk</dc:description><cp:category/>");
  const s = await saved(held, styles(['keywords "keys, Ulvar Brisk"', 'keywords "keys, Ysolt Fenn"'], ['description "Changes go to Ulvar Brisk"', 'description ""'], ['manager "" · ', 'manager "" · category "Yard" · ']));
  expect(line(s.folder.before)).toContain('manager "" · keywords "keys, Ulvar Brisk" · description "Changes go to Ulvar Brisk" · language');
  expect(s.xml("/docProps/core.xml")).toMatch(/<cp:keywords>keys, Ysolt Fenn<[\s\S]*<cp:category>Yard</u);
  expect(line(s.folder.after)).toMatch(/keywords "keys, Ysolt Fenn" · (?!.*description).*category "Yard"/u);
  const long = await saved(holding(`<cp:keywords>${"yard, ".repeat(60)}</cp:keywords><dc:description>Kept in the hut.\nAsk there.</dc:description>`), (l) => l);
  expect(line(long.folder.before)).toContain('manager "" · language');
});
