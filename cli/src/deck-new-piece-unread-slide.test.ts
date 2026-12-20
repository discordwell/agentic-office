// A new piece's fact that names the piece by the name a read of its slide gives, a chart's series colour, is not sent
// with no name where that read is refused: the save names the read's reason and asks to save again.
import { rmSync } from "node:fs";
import { afterEach, expect, it } from "vitest";
import { pathsOf, readHost } from "@agentic-office/host/state";
import { openDeckTurn, type DeckTurn } from "./deck/engine.ts";
import { folderDiff } from "./deck/diff-deck.ts";
import { folderNow, readBase } from "./deck/folder.ts";
import { sendAll } from "./deck/send.ts";
import { heldBy } from "./deck/waits.ts";
import { aoPorts } from "./ports.ts";
import { ao, pieceAdded } from "./testing/deck-folder.ts";
import { removeCopies, written } from "./testing/files.ts";

afterEach(removeCopies);

/** The turn with each read sent as a read of slide 9, which a deck of one slide refuses. */
function refusingReads(t: DeckTurn): DeckTurn {
  const read: DeckTurn["s"]["read"] = (_input, call, render) =>
    t.s.read({ slides: "9" }, call, render);
  return { ...t, s: { ...t.s, read } };
}

it("refuses a new chart's series colour with the read's reason and a save again, where its slide's read is refused", async () => {
  const file = written("Towpath.pptx", new Uint8Array());
  rmSync(file);
  await ao("new", file);
  pieceAdded(
    file,
    1,
    [
      "chart column · x 8.80 y 1.40 w 4.00 h 3.00",
      "  title: Barges by month",
      "  categories: first · second · third",
      '  series "Barges": 3 · 8 · 6 · colour 2E7D32',
    ].join("\n"),
  );
  const p = pathsOf(file);
  const [host, base] = [readHost(p), readBase(p)];
  if (host === null || base === null) throw new Error("the deck is not open");
  const diff = folderDiff(base, folderNow(p));
  const ports = aoPorts({ PATH: "" });
  const t = openDeckTurn(p, host, ports);
  try {
    const head = await t.s.read({ slides: "1" }, t.call(), t.render);
    if (!("projection" in head)) throw new Error("the deck was not read");
    const draft = head.projection.header.draft;
    const sent = await sendAll(refusingReads(t), diff.changes, diff.deleted, draft, heldBy([]));
    expect({
      written: sent.written.map((c) => c.what),
      refused: sent.refused.map((r) => `${r.change.what}: ${r.why}`),
    }).toEqual({
      written: ["a column chart added"],
      refused: [
        expect.stringMatching(
          /^\{[a-z0-9]+\} series "Barges" coloured 2E7D32: its piece was added, but the read of its slide was refused: .*"9".*; save again to write this$/u,
        ) as unknown,
      ],
    });
  } finally {
    await t.close();
    await ports.close();
  }
});
