// ao new <file.docx> --from <file.pdf>: words set bold among others are one bold run, the spaces between them with them,
// as a person who selects them and sets them bold makes. The page is drawn by hand.
import { readFileSync } from "node:fs";
import { afterAll, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { drawnPdf, words } from "./testing/drawn-pdf.ts";
import { removeCopies, written } from "./testing/files.ts";

afterAll(removeCopies);

it("bold words among others are one bold run", async () => {
  const pdf = written(
    "oars.pdf",
    drawnPdf([
      [
        words(72, 80, "The oars are counted when the boat comes in,", "F 11"),
        words(72, 94, "and all eight of them", "B 11"),
        words(192, 94, "go back on the wall.", "F 11"),
      ],
    ]),
  );
  const docx = pdf.replace(/\.pdf$/u, ".docx");
  expect((await runAo(["new", docx, "--from", pdf], { PATH: "" })).exit).toBe(0);
  expect(readFileSync(`${docx}.ao/body.md`, "utf8").split("\n")[0]?.replace(/^\{\w+\} /u, "")).toBe(
    "The oars are counted when the boat comes in, **and all eight of them** go back on the wall.",
  );
}, 120_000);
