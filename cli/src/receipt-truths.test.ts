// Two receipt lines say only what is true. A line made a row of a new table is a deletion and an insertion, "each
// tracked as such" only in a tracked save. A date the file held when the session first laid it out is the file's,
// though an earlier save of the session took it out, so the date check names it not; a date nothing gave it still names.
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { editBody, removeCopies } from "./testing/files.ts";
import { wordFile } from "./testing/word.ts";

afterEach(removeCopies);

const p = (t: string, style?: string): string =>
  `<w:p>${style === undefined ? "" : `<w:pPr><w:pStyle w:val="${style}"/></w:pPr>`}<w:r><w:t xml:space="preserve">${t}</w:t></w:r></w:p>`;
const td = (t: string): string =>
  `<w:tc><w:tcPr><w:tcW w:w="4000" w:type="dxa"/></w:tcPr>${p(t)}</w:tc>`;

describe("a moved line's note", () => {
  for (const track of [false, true])
    it(`says the deletion and insertion are tracked only in a tracked save${track ? " (tracked)" : " (direct)"}`, async () => {
      const file = wordFile(
        "Club news.docx",
        [p("Club news", "Title"), p("Meet on the green.")].join(""),
      );
      await runAo(["open", file, ...(track ? ["--track"] : [])], {});
      editBody(file, (ls) =>
        ls.map((l) =>
          l.replace(
            /^(\{[0-9a-z]{6}\}) (Meet on the green\.)$/u,
            "$1 | $2 | Rendez-vous au parc. |",
          ),
        ),
      );
      const saved = await runAo(["save", file], {});
      expect(saved.exit).toBe(0);
      const note = saved.text.split("\n").find((l) => l.includes("became a row of a new table"));
      expect(note).toBeDefined();
      if (track) expect(note).toContain("each tracked as such");
      else expect(note).not.toMatch(/tracked/u);
    });
});

describe("the dates a save wrote that the file gives nowhere", () => {
  it("leave out a date the file held before an earlier save of the session took it out", async () => {
    const table = `<w:tbl><w:tblPr><w:tblW w:w="8000" w:type="dxa"/></w:tblPr><w:tblGrid><w:gridCol w:w="4000"/><w:gridCol w:w="4000"/></w:tblGrid><w:tr>${td("14 May 2027")}${td("Hall")}</w:tr><w:tr>${td("21 May 2027")}${td("Green")}</w:tr></w:tbl>`;
    const file = wordFile(
      "Club news.docx",
      [p("Club news", "Title"), p("Dates below."), table, p("Bye.")].join(""),
    );
    await runAo(["open", file], {});
    editBody(file, (ls) => ls.filter((l) => !l.includes("|") && !l.includes("⟦table")));
    expect((await runAo(["save", file], {})).exit).toBe(0);
    editBody(file, (ls) =>
      ls.flatMap((l) =>
        l.includes("Dates below.") ? [l, "| 14 May 2027 | Hall |", "| 2 June 2027 | Barn |"] : [l],
      ),
    );
    const saved = await runAo(["save", file], {});
    expect(saved.exit).toBe(0);
    const named = saved.text.split("\n").filter((l) => /^- body\.md line \d+: "/u.test(l));
    expect(named.join("\n")).not.toContain("14 May 2027");
    expect(named.join("\n")).toContain("2 June 2027");
  });
});
