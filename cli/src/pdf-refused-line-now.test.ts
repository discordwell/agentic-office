// A save lays notes.md out anew, so a line may stand elsewhere after it: the receipt names each line by its number in
// notes.md as the save leaves it, a refused line with its first words too, so an edit by that number finds it.
import { readFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { removeCopies, written } from "./testing/files.ts";
import { addNotes, letterPage } from "./testing/pdf-written.ts";

afterEach(removeCopies);

it("names a refused note line by where the save leaves it, with its first words", async () => {
  const file = written(
    "Pinfold.pdf",
    letterPage([
      "0 g BT /F1 11 Tf 72 700 Td (The dovecote roof lets in rain.) Tj ET",
      "0 g BT /F1 11 Tf 72 640 Td (The wicket gate is off its hinge.) Tj ET",
    ]),
  );
  expect((await runAo(["open", file], {})).exit).toBe(0);
  // The refused line sits between two that the save writes and lays out again in the page's order.
  addNotes(file, [
    'on page 1 "The wicket gate": Ask who mends it.',
    'on page 1 "The paddock fence": Count the posts.',
    'on page 1 "The dovecote roof": Get a price for slates.',
  ]);
  const r = await runAo(["save", file], {});
  expect(r.exit).toBe(1);
  const named = /notes\.md line (\d+)( \(`[^`]*`\))? new note: "The paddock fence" is not on page 1/u.exec(r.text);
  expect(named, r.text).not.toBeNull();
  const lines = readFileSync(join(`${file}.ao`, "notes.md"), "utf8").split("\n");
  expect(lines[Number(named?.[1]) - 1]).toBe('on page 1 "The paddock fence": Count the posts.');
  expect(named?.[2]).toMatch(/^ \(`on page 1 "The paddock fence"/u);
  // The notes the save wrote are named where it laid them out.
  for (const words of ["The wicket gate", "The dovecote roof"]) {
    const at = new RegExp(`notes\\.md line (\\d+): a note added on page 1, on "${words}"`, "u").exec(r.text);
    expect(lines[Number(at?.[1]) - 1]).toContain(`highlight on "${words}"`);
  }
});
