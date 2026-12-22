// Words in a run that holds an empty w:rPr, as LibreOffice and other programs write one, take a link, marks and a
// colour in a tracked save as words in a run with none do, and Reject gives them back plain.
import { afterEach, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { bodyLines, editBody, removeCopies } from "./testing/files.ts";
import { decided, par, run } from "./testing/word-links.ts";
import { mainXml, wordFile } from "./testing/word.ts";

afterEach(removeCopies);

const PLAIN = "Ten berths are let by the year.";
const EMPTY = ["<w:rPr/>", "<w:rPr></w:rPr>", ""];
const TYPED = ["[Ten berths](https://moorings.example/fees)", "**Ten berths**", "[Ten berths]{colour C00000}"];

it.each(EMPTY.flatMap((rPr) => TYPED.map((words) => [words, rPr || "no w:rPr", rPr] as const)))(
  "%s in a run with %s",
  async (words, _, rPr) => {
    const file = wordFile("Moorings.docx", par(run(PLAIN, rPr)) + par(run("Closed at dusk.", rPr)));
    await runAo(["open", file], {});
    editBody(file, (ls) => ls.map((l) => l.replace("Ten berths", words)));
    const out = await runAo(["save", file, "--track"], {});
    expect(out.exit, out.text).toBe(0);
    expect(bodyLines(file)[0]).toContain(words);
    expect(mainXml(file)).toContain("<w:rPrChange");
    const back = decided(file, "reject");
    expect(back).not.toMatch(/w:(?:rStyle|b|color|u)[ />]/u);
  },
);
