// A * with no partner on its line is a literal star, as Word's folder reads it: a new slide's words, a new table's
// cell, and an edited line, cell or note of a slide the deck holds save with the star. \* is still a star, and a pair
// of ** still marks its words bold.
import { readFileSync, rmSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, expect, it } from "vitest";
import { DEFAULT_LIMITS, openPackage, partXml } from "@agentic-office/service/core";
import { ao, edit, reread } from "./testing/deck-folder.ts";
import { removeCopies, written } from "./testing/files.ts";

afterEach(removeCopies);

async function newDeck(name: string, slide: readonly string[]): Promise<string> {
  const file = written(name, new Uint8Array());
  rmSync(file);
  await ao("new", file);
  writeFileSync(join(`${file}.ao`, "slides/01a.md"), `${slide.join("\n")}\n`);
  return file;
}

/** Slide 2's runs as the file holds them: each run's words, with a b when the run is bold. */
function runsOf(file: string): string[] {
  const opened = openPackage(new Uint8Array(readFileSync(file)), DEFAULT_LIMITS, ["presentation"]);
  if (!opened.ok) throw new Error("the deck does not open");
  const read = partXml(opened.doc, "/ppt/slides/slide2.xml");
  const xml = read?.ok === true ? read.xml.text : "";
  return [...xml.matchAll(/<a:r>(?:<a:rPr\b([^>]*)>)?[\s\S]*?<a:t>([^<]*)<\/a:t>/gu)].map(
    (m) => `${/\bb="1"/u.test(m[1] ?? "") ? "b " : ""}${m[2] ?? ""}`,
  );
}

it("saves a new slide whose words hold a lone star, an escaped star and a bold pair", async () => {
  const file = await newDeck("Sluice rota.pptx", [
    '# slide · layout "Title and Content"',
    "title: Sluice rota",
    "content:",
    "  Each \\*starred\\* gate is read twice",
    "  A **firm** rule for gate 4",
    "  Open sluice* gates at dawn",
    "table · x 0.92 y 5.20 w 6.00 h 1.00",
    "  | Gate | Turns |",
    "  | North | 2*3 a day |",
  ]);
  const saved = await ao("save", file);
  const runs = runsOf(file);
  expect({
    exit: saved.exit,
    notSaved: /Not saved|Not written/u.test(saved.text),
    starred: runs.includes("Each *starred* gate is read twice"),
    bold: runs.includes("b firm"),
    lone: runs.includes("Open sluice* gates at dawn"),
    cell: runs.includes("2*3 a day"),
    again: (await ao("save", file)).text,
  }).toEqual({
    exit: 0,
    notSaved: false,
    starred: true,
    bold: true,
    lone: true,
    cell: true,
    again: expect.stringMatching(/Nothing to save/u),
  });
});

it("saves a lone star written into a line, a cell and the notes of a slide the deck holds", async () => {
  const file = await newDeck("Weir checks.pptx", [
    '# slide · layout "Title and Content"',
    "title: Weir checks",
    "content:",
    "  Open the gates at dawn",
    "table · x 0.92 y 5.20 w 6.00 h 1.00",
    "  | Gate | Turns |",
    "  | North | 2 a day |",
    "notes:",
    "Walk the weir first.",
  ]);
  if ((await ao("save", file)).exit !== 0) throw new Error("the slide was not added");
  edit(file, 2, /• Open the gates at dawn$/u, (l) => l.replace("the gates", "sluice* gates"));
  edit(file, 2, /\} North \|/u, (l) => l.replace("North |", "North* |"));
  edit(file, 2, /\} Walk the weir first\.$/u, (l) => l.replace("weir first", "weir* first"));
  const saved = await ao("save", file);
  const runs = runsOf(file);
  const notes = (await reread(file, 2)).split("\n").map((l) => l.trim());
  expect({
    exit: saved.exit,
    notSaved: /Not saved|Not written/u.test(saved.text),
    line: runs.includes("Open sluice* gates at dawn"),
    cell: runs.includes("North*"),
    notes: notes.some((l) => /^\{[a-z0-9]+\} Walk the weir\\?\* first\.$/u.test(l)),
  }).toEqual({ exit: 0, notSaved: false, line: true, cell: true, notes: true });
});
