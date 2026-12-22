// A save that deletes a slide gives those after it another number: its receipt names each changed slide's file as the
// folder has it now, so its number is the one a viewer counts.
import { readdirSync, rmSync } from "node:fs";
import { join } from "node:path";
import { afterEach, expect, it } from "vitest";
import type { GSlide } from "@agentic-office/bench/generator/pptx";
import { ao, edit, slidePath } from "./testing/deck-folder.ts";
import { removeCopies, written } from "./testing/files.ts";
import { boxOf, smallDeck, titleOf } from "./testing/small-deck.ts";

afterEach(removeCopies);

it("names a changed slide by its file's new name after a slide before it is deleted", async () => {
  const slide = (title: string, line: string): GSlide => ({ layout: "Title Only", pieces: [titleOf(title), boxOf("Line", 3, line)] });
  const file = written(
    "Quay.pptx",
    smallDeck("Quay", [slide("Lorries", "Counted at the gate"), slide("Cars", "Counted by lane"), slide("Bikes", "Counted twice")]),
  );
  await ao("open", file);
  edit(file, 3, /Counted twice$/u, (l) => l.replace("twice", "once"));
  rmSync(slidePath(file, 1));
  const { exit, text } = await ao("save", file);
  expect(exit).toBe(0);
  const last = readdirSync(join(`${file}.ao`, "slides")).sort().at(-1) ?? "";
  expect(last).toMatch(/^02-/u);
  expect(text).toMatch(new RegExp(`^- slides/${last} line \\d+: .*Counted`, "mu"));
  expect(text).not.toMatch(/slides\/03-/u);
});
