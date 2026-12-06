// A save's receipt prints the line of each piece it added or placed itself, as the folder now holds it, and `ao
// look --near` lists every piece whose ink lies near a slide's edge, so an agent need not look up a line the save
// has just written, or measure a drawing's ink with a script of its own. Generated decks.
import { readFileSync } from "node:fs";
import { afterEach, describe, expect, it } from "vitest";
import { ao, pieceAdded, slidePath } from "./testing/deck-folder.ts";
import { generatedDeck } from "./testing/decks.ts";
import { removeCopies, written } from "./testing/files.ts";

afterEach(removeCopies);

const HEAD = "The pieces this save added or placed itself, each line as the folder now holds it:";

/** The `- file line N: text` lines under the receipt's head, each with what that line of its file holds now. */
function listed(file: string, text: string): { said: string; holds: string }[] {
  const lines = text.split("\n");
  const at = lines.indexOf(HEAD);
  if (at < 0) return [];
  const out: { said: string; holds: string }[] = [];
  for (const l of lines.slice(at + 1)) {
    const m = /^- (slides\/\S+) line (\d+): (.*)$/u.exec(l);
    if (m === null) break;
    const now = readFileSync(`${file}.ao/${m[1] ?? ""}`, "utf8").split("\n");
    out.push({ said: m[3] ?? "", holds: (now[Number(m[2]) - 1] ?? "").trim() });
  }
  return out;
}

describe("a save's receipt", () => {
  it("prints the line of a piece it added, anchor and box included, as that line of the folder holds it", async () => {
    const file = written("Deck.pptx", generatedDeck("briefing.6"));
    await ao("open", file);
    pieceAdded(file, 3, "text box · x 1.00 y 6.20 w 4.00 h 0.40: Figures held back");
    const saved = await ao("save", file);
    const lines = listed(file, saved.text);
    expect({
      exit: saved.exit,
      one: lines.length,
      added:
        /^\{[a-z0-9]{6}\} text box · x 1\.00 y 6\.20 w 4\.00 h 0\.40\b.*: Figures held back$/u.test(
          lines[0]?.said ?? "",
        ),
      same: lines.every((l) => l.said === l.holds),
    }).toEqual({ exit: 0, one: 1, added: true, same: true });
  });
});

describe("ao look --near", () => {
  it("lists the pieces whose words lie within the distance of an edge, and no other", async () => {
    const file = written("Deck.pptx", generatedDeck("briefing.6"));
    await ao("open", file);
    pieceAdded(file, 3, "text box · x 0.05 y 3.00 w 3.00 h 0.40: Close to the left");
    await ao("save", file);
    const near = await ao("look", file, "--near", "0.3", "--pages", "3");
    const box = /^(\{[a-z0-9]{6}\}) text box · [^\n]*: Close to the left$/mu.exec(
      readFileSync(slidePath(file, 3), "utf8"),
    )?.[1];
    const named = near.text.split("\n").filter((l) => l.startsWith("- "));
    // Each distance a line names is past the edge or under the 0.3 in asked.
    const within = (l: string): boolean =>
      [...l.matchAll(/([\d.]+) in (from|past) the \w+ edge/gu)].every(
        (m) => m[2] === "past" || Number(m[1]) < 0.3,
      ) && / in (?:from|past) the \w+ edge/u.test(l);
    expect({
      exit: near.exit,
      within: named.length > 0 && named.every(within),
      box: named.some(
        (l) => box !== undefined && l.includes(box) && / from the left edge/u.test(l),
      ),
    }).toEqual({ exit: 0, within: true, box: true });
  });
});
