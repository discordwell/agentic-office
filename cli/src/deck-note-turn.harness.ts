// A save that changes only the letter case of a slide's title says nothing of the slide's empty lower part, which the
// deck had when the folder was opened. It runs the real soffice, SOFFICE or the one on the PATH.
import { readdirSync, readFileSync, rmSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, expect, it } from "vitest";
import { sofficeOf } from "@agentic-office/host/soffice";
import { runAo } from "./cli.ts";
import { removeCopies, written } from "./testing/files.ts";

afterEach(removeCopies);

const ao = async (...args: string[]): Promise<{ exit: number; text: string }> => {
  const soffice = sofficeOf(process.env);
  if (soffice === null) throw new Error("the harness needs LibreOffice: set SOFFICE to its soffice");
  return runAo(args, { PATH: process.env["PATH"] ?? "", SOFFICE: soffice });
};

it("says nothing of a slide's empty lower part from before the save", async () => {
  const file = written("Tench ponds.pptx", new Uint8Array());
  rmSync(file);
  await ao("new", file);
  // Three alike slides, so the drawing tells the master's own marks from each slide's content.
  for (const n of [2, 3, 4]) {
    const slide = [
      '# slide · layout "Title and Content"',
      `title: Tench Ospery Vintrel ${n}`,
      "content:",
      "  • Duckweed netted each fortnight.",
      "  • Spawn counted in the shallows.",
      "  • Weirs cleared after rain.",
    ];
    writeFileSync(join(`${file}.ao`, "slides", `0${n}.md`), `${slide.join("\n")}\n`);
  }
  // A file ao new made that nobody looked at closes at the second call, after its slides are shown.
  await ao("save", file, "--close");
  expect((await ao("close", file)).exit).toBe(0);
  await ao("open", file);
  const dir = join(`${file}.ao`, "slides");
  const name = readdirSync(dir).find((f) => f.startsWith("02-")) ?? "";
  const path = join(dir, name);
  const text = readFileSync(path, "utf8");
  writeFileSync(path, text.replace("Tench Ospery Vintrel 2", "Tench ospery vintrel 2"));
  const saved = await ao("save", file);
  const note = saved.text
    .split("\n")
    .find((l) => l.startsWith("- slide 2: ") && l.includes("is empty"));
  const retitled = saved.text.includes('"Tench ospery vintrel 2"');
  const drawn = saved.text.includes("The slides this save changed, as a viewer draws them");
  expect({ retitled, drawn, note }).toEqual({ retitled: true, drawn: true, note: undefined });
});
