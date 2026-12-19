// A table's look written into its ⟦table · …⟧ is refused, and the line the refusal gives to write instead keeps the
// [ ] the agent wrote and takes the look words from ⟦ ⟧ into it, so that line, saved, gives the table that look.
import { rmSync } from "node:fs";
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { bodyLines, editBody, removeCopies, written } from "./testing/files.ts";
import { mainXml } from "./testing/word.ts";

afterEach(removeCopies);

describe("a table's look written inside ⟦table · …⟧", () => {
  it("is refused with a line to write that keeps the agent's [ ] and takes the look into it", async () => {
    const file = written("Ponds.docx", new Uint8Array());
    rmSync(file);
    expect((await runAo(["new", file], {})).exit).toBe(0);
    editBody(file, (ls) => [
      "Ponds.",
      "| Pond | Water |",
      "| Toad pond | Deep |",
      "| Fern bank | Shallow |",
      ...ls.filter((l) => l.includes("⟦end of the document⟧")),
    ]);
    expect((await runAo(["save", file], {})).exit).toBe(0);
    const head = bodyLines(file).find((l) => l.includes("⟦table ·")) ?? "";
    const m = /^(\{\w{6}\}) \[([^\]]*)\] (⟦table · 3 rows × 2 columns · header row · Table Grid⟧)$/u.exec(head);
    expect(m).not.toBeNull();
    const [, anchor = "", look = "", raw = ""] = m ?? [];
    const wrote = `${anchor} [${look} · no header row] ⟦table · 3 rows × 2 columns · Normal Table⟧`;
    editBody(file, (ls) => ls.map((l) => (l === head ? wrote : l)));
    const out = await runAo(["save", file], {});
    expect(out.exit).toBe(1);
    expect(out.text).toContain(
      "is a table: its ⟦table · …⟧ stays as it was, and its look, a table style's name too, goes in the [ ] before ⟦table⟧.",
    );
    const instead = `${anchor} [${look} · no header row · Normal Table] ${raw}`;
    expect(out.text).toContain(`write instead: ${instead}`);
    editBody(file, (ls) => ls.map((l) => (l === wrote ? instead : l)));
    const again = await runAo(["save", file], {});
    expect(again.text).not.toMatch(/Not saved|Not written/u);
    expect(again.exit).toBe(0);
    const table = /<w:tbl>[\s\S]*?<\/w:tbl>/u.exec(mainXml(file))?.[0] ?? "";
    expect(table).toContain('<w:tblStyle w:val="TableNormal"/>');
    expect(table).not.toContain("<w:tblHeader/>");
  });
});
