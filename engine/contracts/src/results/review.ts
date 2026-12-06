// doc.review's list: one entry per pending change with its key, kind, author, date and block, the block named by its
// place as a receipt names it and by its words around the change, so the model picks keys from the list alone.
import type { RevisionEntry } from "../revisions.ts";
import type { ListedBlock, RevisionList } from "../tools/outputs.ts";
import { KIND_WORDS, plural, storyName, turnLine } from "../view/lines.ts";
import { drop, fit, keep, placeText, type Line } from "./text.ts";

/** The words of a block an entry quotes at most: from a few before the change, cut at word boundaries. */
const AROUND = 12;
const BEFORE = 3;

const wordsOf = (t: string): string[] => t.split(" ").filter((w) => w !== "");

function around(text: string, change: string): string {
  const words = wordsOf(text);
  const at = change === "" ? -1 : text.indexOf(change);
  const first = at < 0 ? 0 : wordsOf(text.slice(0, at)).length;
  const from = Math.max(0, Math.min(first - BEFORE, words.length - AROUND));
  return words.slice(from, from + AROUND).join(" ");
}

function entryLines(e: RevisionEntry, block: ListedBlock | undefined): Line[] {
  const at = block === undefined ? "" : ` (${placeText(block.place)})`;
  const where = e.anchor === null ? storyName(e.story) : `{${e.anchor}}${at}`;
  const who = e.author === "" ? "no author" : e.author;
  const shape = e.shape === null ? "" : ` · cannot be decided: ${e.shape.replaceAll("_", " ")}`;
  const words = block === undefined ? "" : around(block.text, e.text);
  const said = [
    ...(e.text === "" ? [] : [`"${e.text}"`]),
    ...(words === "" ? [] : [`block text: "${words}"`]),
  ];
  return [
    keep(
      `${e.key} · ${KIND_WORDS[e.kind]} · ${who} · ${e.date === "" ? "no date" : e.date} · in ${where}${shape}`,
    ),
    ...(said.length === 0 ? [] : [drop(`  ${said.join(" · ")}`)]),
  ];
}

export function renderRevisionList(list: RevisionList, budget: number): string {
  const blocks = new Map(list.blocks.map((b) => [b.anchor, b]));
  return fit(
    [
      keep(
        `REVISIONS "${list.doc}" · draft ${list.draft} · ${plural(list.revisions.length, "pending change")}`,
      ),
      ...list.revisions.flatMap((e) =>
        entryLines(e, e.anchor === null ? undefined : blocks.get(e.anchor)),
      ),
      keep(turnLine(list.turn)),
      keep(
        `END revisions · send doc.review with action "accept" or "reject", base ${list.draft} and the keys you choose`,
      ),
    ],
    budget,
  );
}
