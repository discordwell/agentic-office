// A text box wholly off the slide draws none of its words, so a save's layout notes never measure it by the place a
// bullet on the slide draws the same words. It runs the real soffice, SOFFICE or the one on the PATH.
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

it("says nothing of where an off-slide box's words are drawn when a bullet on the slide holds the same words", async () => {
  const file = written("lawn bid.pptx", new Uint8Array());
  rmSync(file);
  await ao("new", file);
  const theme = readFileSync(join(`${file}.ao`, "theme.md"), "utf8");
  const layout = /^- "([^"]+)": title, content · /mu.exec(theme)?.[1] ?? "";
  writeFileSync(
    join(`${file}.ao`, "slides", "02.md"),
    [
      `# slide · layout "${layout}"`,
      "title: lawn contract to Lisk Brede",
      "content:",
      "  • score: 81.0 of 100",
      "  • cuts 23,400 a year against the current contract",
      "text box · x -3.40 y 2.00 w 3.00 h 1.20 · text 14 pt: Corve 41,200 – too low? ask the board first",
      "",
    ].join("\n"),
  );
  await ao("save", file);
  const dir = join(`${file}.ao`, "slides");
  const path = join(dir, readdirSync(dir).find((f) => f.startsWith("02-")) ?? "");
  const box = /^(\{[a-z0-9]+\}) text box /mu.exec(readFileSync(path, "utf8"))?.[1] ?? "{none}";
  writeFileSync(
    path,
    readFileSync(path, "utf8")
      .replace("cuts 23,400 a year", "cuts [masked: clause 7] a year")
      .replace("Corve 41,200 – too low? ask the board first", "[masked: clause 7] and [masked: clause 9]"),
  );
  const saved = await ao("save", file);
  expect(readFileSync(path, "utf8")).toContain("[masked: clause 7] and [masked: clause 9]");
  expect(saved.text.split("\n").filter((l) => l.includes(`the text of ${box} `))).toEqual([]);
});
