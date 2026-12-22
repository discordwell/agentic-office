// A page number typed over the one a PAGEREF field shows, in a list that no contents field holds: the entry keeps its
// own field, which then shows the number typed, whatever other entries show that one too. A ⟦field …⟧ typed on a new
// line copies no field where two that read so lead to two places.
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { bodyLines, editBody, inserted, removeCopies } from "./testing/files.ts";
import { line, marked, numberedFile, ref, refsLead } from "./testing/numbered-refs.ts";
import { fld, run } from "./testing/toc.ts";
import { mainXml } from "./testing/word.ts";

afterEach(removeCopies);

const page = (name: string, shown: string): string =>
  `${fld("begin")}<w:r><w:instrText xml:space="preserve"> PAGEREF ${name} \\h </w:instrText></w:r>${fld("separate")}${run(shown)}${fld("end")}`;
const entry = (words: string, name: string, shown: string): string =>
  line(`<w:hyperlink w:anchor="${name}" w:history="1">${run(words)}<w:r><w:tab/></w:r>${page(name, shown)}</w:hyperlink>`);
const slip = (): string =>
  numberedFile("Slip rules.docx", [
    entry("Berths", "_Ref201", "4"),
    entry("Fees", "_Ref202", "5"),
    entry("Notices", "_Ref203", "5"),
    line(marked("_Ref201", "Berths"), "PierHead"),
    line(marked("_Ref202", "Fees"), "PierHead"),
    line(marked("_Ref203", "Notices"), "PierHead"),
    line(run("Ask at the desk.")),
  ]);
/** Each page field of the file, the bookmark it leads to and the number it shows, pending deletions left out. */
const pages = (file: string): string[] =>
  [...mainXml(file).replace(/<w:del [\s\S]*?<\/w:del>/gu, "").matchAll(/ PAGEREF (\S+)[\s\S]*?"separate"\/><\/w:r>([\s\S]*?)<w:r><w:fldChar w:fldCharType="end"/gu)].map(
    (m) => `${m[1] ?? ""} ${[...(m[2] ?? "").matchAll(/<w:t(?: [^>]*)?>([^<]*)</gu)].map((t) => t[1]).join("")}`,
  );
const typed =
  (words: string, was: string, now: string) =>
  (lines: string[]): string[] =>
    lines.map((l) => (l.includes(words) && l.includes("PAGEREF") ? l.replace(`PAGEREF: "${was}"`, `PAGEREF: "${now}"`) : l));

for (const track of [[], ["--track"]] as const)
  describe(`a page number typed over a page field's${track.length === 0 ? "" : ", tracked"}`, () => {
    it.each([["5", "that other entries show"], ["6", "that no other shows"]])("%s, %s, is shown by the entry's own field", async (now) => {
      const file = slip();
      expect((await runAo(["open", file], {})).exit).toBe(0);
      editBody(file, typed("Berths", "4", now));
      const r = await runAo(["save", file, ...track], {});
      expect(r.exit, r.text).toBe(0);
      expect(pages(file)).toEqual([`_Ref201 ${now}`, "_Ref202 5", "_Ref203 5"]);
      expect(r.text).toContain(`its page number "4" reads "${now}" now`);
      expect(bodyLines(file).some((l) => l.includes("Berths") && l.includes(`⟦field PAGEREF: "${now}"⟧`))).toBe(true);
    });

    it("on each of two entries keeps both fields", async () => {
      const file = slip();
      expect((await runAo(["open", file], {})).exit).toBe(0);
      editBody(file, (ls) => typed("Fees", "5", "4")(typed("Berths", "4", "5")(ls)));
      const r = await runAo(["save", file, ...track], {});
      expect(r.exit, r.text).toBe(0);
      expect(pages(file)).toEqual(["_Ref201 5", "_Ref202 4", "_Ref203 5"]);
    });
  });

describe("a field typed on a new line", () => {
  it("is no copy of a page field where two that read so lead to two places, and is refused with what to write", async () => {
    const file = slip();
    expect((await runAo(["open", file], {})).exit).toBe(0);
    editBody(file, inserted("Ask at the desk", 'The fees are on page ⟦field PAGEREF: "5"⟧.'));
    const r = await runAo(["save", file], {});
    expect(r.exit).toBe(1);
    expect(r.text).toContain('⟦field PAGEREF: "5"⟧ is not a field a save can copy here');
    expect(r.text).toContain("where all that show it lead to one place");
    expect(pages(file)).toEqual(["_Ref201 4", "_Ref202 5", "_Ref203 5"]);
  });

  it("leads by its number where two references that read so lead to two places", async () => {
    const file = numberedFile("Pier rules.docx", [
      line(marked("_Ref301", "Boats"), "PierHead"),
      line(`${run("The desk is told as clause ")}${ref("_Ref301 \\r", "2")}${run(" says.")}`),
      line(marked("_Ref302", "Swimming"), "PierHead"),
      line(`${run("No one swims but as clause ")}${ref("_Ref302 \\r", "2")}${run(" says.")}`),
    ]);
    expect((await runAo(["open", file], {})).exit).toBe(0);
    editBody(file, inserted("No one swims", 'Rods are kept as clause ⟦field REF: "2"⟧ says.'));
    const r = await runAo(["save", file], {});
    expect(r.exit, r.text).toBe(0);
    expect(refsLead(file).at(-1)).toBe("_Ref302");
  });
});
