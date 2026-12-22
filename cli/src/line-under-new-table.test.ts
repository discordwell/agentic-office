// The line under a new table stands off the table, whether it is typed plain or with the tag of the style it has anyway.
import { afterEach, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { editBody, removeCopies, written } from "./testing/files.ts";
import { mainXml } from "./testing/word.ts";
import { rmSync } from "node:fs";

afterEach(removeCopies);

for (const tag of ["", "[Normal] "])
  it(`has space above it, typed ${tag === "" ? "plain" : "with [Normal]"}`, async () => {
    const file = written("Looms.docx", new Uint8Array());
    rmSync(file);
    expect((await runAo(["new", file], {})).exit).toBe(0);
    editBody(file, (ls) => [
      `${(ls[0] ?? "").trim()} ${tag}The looms in use.`,
      "| Loom | Width |",
      "| Upright | 120 |",
      `${tag}Both were oiled in spring.`,
      ...ls.filter((l) => l.includes("⟦end of")),
    ]);
    const saved = await runAo(["save", file], {});
    expect(saved.exit, saved.text).toBe(0);
    const under = mainXml(file).split("</w:tbl>")[1]?.split("Both were")[0] ?? "";
    expect(Number(/w:before="(\d+)"/u.exec(under)?.[1] ?? 0)).toBeGreaterThan(0);
  });
