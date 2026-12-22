// What ao pending hands over before a turn of a Claude Code session ends: the faults the session's own saves left in a
// file, once, each with its place, what a viewer sees and what to write. A clean file, a fault the file came with, one
// that was mended, another session's and one handed over before are not named. On decks of text boxes, 7.00 × 0.60 in.
import { existsSync, mkdtempSync, renameSync, rmSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import { afterEach, beforeAll, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { edit } from "./testing/deck-folder.ts";
import { removeCopies, written } from "./testing/files.ts";
import { boxOf, smallDeck, titleOf } from "./testing/small-deck.ts";

let dir = "";
beforeAll(() => {
  dir = mkdtempSync(join(tmpdir(), "ao-hand-over-"));
  return () => rmSync(dir, { recursive: true, force: true });
});
afterEach(removeCopies);

const env = (session: string): NodeJS.ProcessEnv => ({
  PATH: "",
  CLAUDE_CODE_SESSION_ID: session,
  AO_DATA: join(dir, "data"),
});
const ao = (session: string, ...args: string[]): Promise<{ exit: number; text: string }> => runAo(args, env(session));
const pending = (session: string, ...flags: string[]) => ao(session, "pending", "--session", session, ...flags);

const LONG = "The ferry carried fewer lorries than the winter before, and the quay stood empty on most Mondays";
/** Slide 1 as `first` leaves it; slide 2 with two boxes, one under the other. */
const deck = (upper = "Lorries by month"): Uint8Array =>
  smallDeck("Quay", [
    { layout: "Title Only", pieces: [titleOf("The quay in winter")] },
    {
      layout: "Title Only",
      pieces: [titleOf("Lorries"), boxOf("Upper", 2, upper), boxOf("Lower", 2.7, "Counted at the gate")],
    },
  ]);
/** The upper box's words made three lines long, which run over the box under it. */
const longer = (file: string): void =>
  edit(file, 2, /Lorries by month$/u, (l) => l.replace("Lorries by month", `${LONG}, ${LONG}`));

describe("ao pending, on the faults a session's saves left", () => {
  it("names each once: its slide and words, what a viewer sees, and what to write", async () => {
    const file = written("Quay.pptx", deck());
    await ao("one", "open", file);
    longer(file);
    await ao("one", "save", file);
    const [first, second] = [await pending("one"), await pending("one")];
    const lines = first.text.split("\n");
    expect({
      exit: first.exit,
      head: lines[0]?.endsWith("Quay.pptx still has 1 fault that saves of this work left in it:"),
      fault: /^- slide 2, text box "The ferry carried fewer lorries .*…": its words run \d\.\d\d in past their box\. In slides\/02-[a-z0-9]+\.md line \d+ (?:add|write|move) /u.test(lines[1] ?? ""),
      last: lines.at(-1),
      second: second.exit,
    }).toEqual({
      exit: 1,
      head: true,
      fault: true,
      last: "A receipt named it. Mend it and save, or say in your reply why it stays: it is not listed again.",
      second: 0,
    });
  });

  it("names none in a clean file, none the file came with, and none of a file only opened", async () => {
    const clean = written("Clean.pptx", deck());
    await ao("two", "open", clean);
    edit(clean, 1, /The quay in winter$/u, (l) => l.replace("winter", "spring"));
    const old = written("Old.pptx", deck(`${LONG}, ${LONG}`));
    await ao("two", "open", old);
    edit(old, 1, /The quay in winter$/u, (l) => l.replace("winter", "spring"));
    const read = written("Read.pptx", deck(`${LONG}, ${LONG}`));
    await ao("two", "open", read);
    const saves = [await ao("two", "save", clean), await ao("two", "save", old)].map((s) => s.exit);
    expect({ saves, pending: (await pending("two")).exit }).toEqual({ saves: [0, 0], pending: 0 });
  });

  it("names none that a later save mended, and one such a save made", async () => {
    const file = written("Quay.pptx", deck());
    await ao("three", "open", file);
    longer(file);
    await ao("three", "save", file);
    edit(file, 2, /The ferry carried/u, (l) => l.replace(/The ferry carried.*$/u, "Fewer lorries"));
    await ao("three", "save", file);
    const mended = await pending("three");
    edit(file, 2, /Counted at the gate$/u, (l) => l.replace("gate", `gate. ${LONG}, ${LONG}, ${LONG}`));
    await ao("three", "save", file);
    const made = await pending("three");
    expect({ mended: mended.exit, made: made.exit, names: made.text.includes('text box "Counted at the gate.') }).toEqual({
      mended: 0,
      made: 1,
      names: true,
    });
  });

  it("names none to another session, and none of a file taken back, moved or changed since", async () => {
    const [undone, moved] = [written("Undone.pptx", deck()), written("Moved.pptx", deck())];
    for (const file of [undone, moved]) {
      await ao("four", "open", file);
      longer(file);
      await ao("four", "save", file);
    }
    await ao("five", "open", moved);
    const other = await pending("five");
    await ao("four", "undo", undone);
    renameSync(moved, `${moved}.old`);
    const after = await pending("four");
    expect({ other: other.exit, there: existsSync(`${moved}.ao`), after: after.exit }).toEqual({
      other: 0,
      there: true,
      after: 0,
    });
  });

  it("holds no later turn for a fault that stood when a held turn was let go", async () => {
    const file = written("Quay.pptx", deck());
    await ao("six", "open", file);
    longer(file);
    await ao("six", "save", file);
    const letGo = await pending("six", "--saving");
    const later = await pending("six");
    expect([letGo.exit, later.exit]).toEqual([0, 0]);
  });
});
