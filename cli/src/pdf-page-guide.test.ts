// What ao tells an agent about a PDF's pages where it reads before it acts: ao with no arguments names the form that
// makes a PDF of other PDFs' pages, and that form as written makes it; a PDF folder's README.md names page-order.md
// and what its lines do; the skill's description names the page work and the join, and ao mcp's new tool takes the
// PDFs it names.
import { readFileSync } from "node:fs";
import { dirname, join } from "node:path";
import { afterEach, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { aoServer, type AoServer } from "./mcp.ts";
import { besides, folderLines, removeFolders, textPdf } from "./testing/page-files.ts";

const servers: AoServer[] = [];
afterEach(async () => {
  for (const s of servers.splice(0)) await s.close();
  removeFolders();
});

const two = (): Record<string, string> =>
  besides({
    "tarn.pdf": textPdf([{ lines: ["Tarn leaf one"] }, { lines: ["Tarn leaf two"] }]),
    "brackle.pdf": textPdf([{ lines: ["Brackle leaf one"] }]),
  });

const SKILL = readFileSync(
  join(import.meta.dirname, "../../plugin/skills/office/SKILL.md"),
  "utf8",
);
const description = /description: "(.*)"/u.exec(SKILL)?.[1] ?? "";

it("ao with no arguments names ao new with --from for a PDF, and the form as written makes it in that order", async () => {
  const usage = await runAo([], {});
  const line = usage.text.split("\n").find((l) => l.includes("ao new <file.pdf>")) ?? "";
  expect(line).toMatch(/ao new <file\.pdf> --from <a\.pdf> <b\.pdf>\.\.\. +make a PDF of those PDFs' pages in that order/u);
  const f = two();
  const made = join(dirname(f["tarn.pdf"] ?? ""), "oxbow.pdf");
  const said = await runAo(["new", made, "--from", f["brackle.pdf"] ?? "", f["tarn.pdf"] ?? ""], {});
  expect({ exit: said.exit, first: said.text.split("\n")[0] }).toEqual({ exit: 0, first: "oxbow.pdf: 3 pages." });
});

it("a PDF folder's README.md names page-order.md once, with what a line of it does", async () => {
  const f = two();
  expect((await runAo(["open", f["tarn.pdf"] ?? ""], {})).exit).toBe(0);
  const named = folderLines(f["tarn.pdf"] ?? "", "README.md").filter((l) => l.includes("page-order.md"));
  expect(named).toEqual([
    "page-order.md is the pages in order: move, delete or turn a line, add a `new page` or another PDF's.",
  ]);
  expect(folderLines(f["tarn.pdf"] ?? "", "page-order.md").filter((l) => !l.startsWith("#"))).toHaveLength(2);
});

it("the skill's description names the page work and the join, and ao mcp's new tool takes the PDFs it names", async () => {
  expect(description).toContain("reorder, take out, turn or split pages, join PDFs");
  expect(description).toContain("(`ao new <x.pdf> --from <files>`)");
  const s = aoServer({ PATH: "" });
  servers.push(s);
  const tool = s.service.tools.find((t) => t.name === "new");
  expect(tool?.description).toContain("`from`: PDFs whose pages, in that order, make a new .pdf.");
  const f = two();
  const made = join(dirname(f["tarn.pdf"] ?? ""), "oxbow.pdf");
  const answer = await s.service.call("new", { path: made, from: [f["tarn.pdf"], f["brackle.pdf"]] });
  expect({ isError: answer.isError, first: answer.text.split("\n")[0] }).toEqual({
    isError: false,
    first: "oxbow.pdf: 3 pages.",
  });
});
