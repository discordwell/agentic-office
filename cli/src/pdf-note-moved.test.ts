// A note is moved by deleting its line and writing its text on other words. Where the save refuses the new line, the
// note stays where it was, as a refused line leaves the file as it was, and the receipt says it was not removed.
import { readFileSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { removeCopies, written } from "./testing/files.ts";
import { addNotes, letterPage } from "./testing/pdf-written.ts";

afterEach(removeCopies);

const PAGE = letterPage([
  "BT /F1 11 Tf 72 700 Td (The east hedge needs laying by March.) Tj ET",
  "BT /F1 11 Tf 72 682 Td (The stile by the ford is loose.) Tj ET",
]);
const TEXT = "Ask who pays for the stile.";

describe("a note whose line is replaced by its text on other words", () => {
  it("stays where it was when the save refuses the new line, as the receipt says", async () => {
    const file = written("Bridleway.pdf", PAGE);
    const notes = join(`${file}.ao`, "notes.md");
    expect((await runAo(["open", file], {})).exit).toBe(0);
    addNotes(file, [`on page 1 "stile by the ford": ${TEXT}`]);
    expect((await runAo(["save", file], {})).text).toMatch(/a note added on page 1/u);
    const text = readFileSync(notes, "utf8");
    const old = text.split("\n").find((l) => l.endsWith(TEXT)) ?? "";
    expect(old).toMatch(/^\{\w{6}\} page 1, highlight on "stile by the ford"/u);

    writeFileSync(notes, text.replace(old, `on page 1 "the old stile": ${TEXT}`));
    const said = await runAo(["save", file], {});
    expect(said.text).toMatch(/Not written:\n[^]*"the old stile" is not on page 1/u);
    expect(said.text).not.toMatch(/a note removed/u);
    expect(said.text).toMatch(/\{\w{6}\}: not removed/u);

    expect((await runAo(["open", file, "--fresh"], {})).exit).toBe(0);
    const kept = readFileSync(notes, "utf8").split("\n").filter((l) => l.endsWith(TEXT));
    expect(kept).toHaveLength(1);
    expect(kept[0]).toMatch(/^\{\w{6}\} page 1, highlight on "stile by the ford"/u);
  });
});
