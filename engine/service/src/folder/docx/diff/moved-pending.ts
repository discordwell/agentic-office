// A moved line whose paragraph holds pending changes. The move takes the words the line shows to their new place: a
// direct one would take another author's insertion out of their change, and leave the words of a deletion behind in the
// line after the old place, so each waits for a decision. An accept goes with the move. So does the reject of an
// insertion, whose words the line then goes without (plan/decided.ts); a deletion's words, which no line shows, do not
// move, so its reject goes before the move, in a save of its own.
import type { PendingChange } from "@agentic-office/contracts";
import { tokensMatchText } from "@agentic-office/contracts/marks";
import { KIND_WORDS, pendingLine } from "@agentic-office/contracts/view";
import { authorless } from "./attach-lines.ts";
import type { BaseEntry, BaseView } from "./base.ts";
import { lineText } from "./line.ts";
import { goesWhole } from "./moved-line.ts";
import { readAttach } from "../parse/attach.ts";
import { wordsOut } from "./reject-edit.ts";
import { insertionFate, placeOf } from "./reject-reading.ts";
import type { Entry, Seq } from "./seq.ts";

/** Why a save cannot move a line, what else to do, and the line that saves where there is one. */
export interface Unmoved {
  readonly why: string;
  readonly or: string;
  readonly instead: string | null;
}

/** What the ↳ lines under block `b` decide of its pending change `p`; null where they leave it pending. */
function decisionOf(seq: Seq, b: BaseEntry, p: PendingChange): "accept" | "reject" | null {
  for (const a of seq.attach) {
    const f = a.owner === b.anchor ? readAttach(a.raw) : null;
    if (f?.k !== "pending" || f.verb === "pending") continue;
    const same = p.yours ? f.yours : f.author === p.author;
    // A changed look's line ends in what it changes, which the fact leaves out: the whole line is compared.
    const words = f.text === p.text || authorless(a.raw) === authorless(pendingLine(p).replace(/^↳ /u, ""));
    if (same && f.kind === KIND_WORDS[p.kind] && words) return f.verb;
  }
  return null;
}

/** The line of a rejected insertion's words `p` still in a line the move changes, without them. */
function stillHeld(e: Entry, b: BaseEntry, p: PendingChange): Unmoved | null {
  if (e.line.kind !== "block" || b.line.kind !== "block") return null;
  const [was, now] = [tokensMatchText(b.line.text), tokensMatchText(e.line.text)];
  if (was === now && goesWhole(b, e.line, e.kind)) return null;
  if (insertionFate(was, now, p, true) === "taken" || !now.includes(p.text)) return null;
  const words = placeOf(now, p) === null ? null : wordsOut(e.line.text, p.text);
  return {
    why: `the reject takes "${p.text}" out of it and the line you wrote still has those words`,
    or: "or write it here without them",
    instead: words === null ? null : lineText({ ...e.line, text: words }),
  };
}

const accepted = (p: PendingChange): string =>
  pendingLine(p).replace(/^↳ (your )?pending /u, "↳ $1accept ");
const named = (p: PendingChange): string => `pending ${p.kind} ("${p.text}")`;

/** The changes in a line a direct save moves that no ↳ line decides; `ps` holds one at least. */
function undecided(ps: readonly PendingChange[]): Unmoved {
  const [p] = ps as readonly [PendingChange];
  const who = `it holds ${p.yours ? "your" : `${p.author === "" ? "no author" : p.author}'s`}`;
  const write = `or write ${ps.map(accepted).join(" and ")} under it in this save`;
  // An insertion's words written as a new line would be the save's, and the old line's deletion would take them too.
  const instead = null;
  if (ps.every((x) => x.kind === "insertion"))
    return {
      why: `${who} ${named(p)}, which a move would take out of their change undecided`,
      or: `${write}, and its words move as yours`,
      instead,
    };
  if (ps.every((x) => x.kind === "deletion"))
    return {
      why: `${who} ${named(p)}, whose words a move would leave in the line after its old place`,
      or: `${write}, and those words are gone`,
      instead,
    };
  return {
    why: `${who} ${ps.map(named).join(" and ")}, which a move would take apart undecided`,
    or: `${write}, and the line moves as it reads`,
    instead,
  };
}

/**
 * Why the save cannot move row `b` of a table, which a new row like it and its own row's deletion rebuild: a reject
 * under it changes the old row's words or look, which the new row has as the line shows them. null when none does.
 */
export function heldByReject(view: BaseView, seq: Seq, b: BaseEntry): Unmoved | null {
  for (const id of b.cells?.flat() ?? []) {
    const block = view.base.blocks.get(id)?.block;
    const p = (block !== undefined && "text" in block ? block.pending : []).find(
      (x) => decisionOf(seq, b, x) === "reject",
    );
    if (p !== undefined)
      return {
        why: `the reject under it changes the row at its old place (${KIND_WORDS[p.kind]}${p.text === "" ? "" : ` "${p.text}"`})`,
        or: "and move it in a save after this one, which moves it as the reject leaves it",
        instead: null,
      };
  }
  return null;
}

/** Why the save cannot move the line of block `b` for a change pending in it, or null when it can. */
export function heldByPending(
  view: BaseView,
  seq: Seq,
  e: Entry,
  b: BaseEntry,
): Unmoved | null {
  if (!("text" in b.block)) return null;
  const left: PendingChange[] = [];
  for (const p of b.block.pending) {
    if ((p.kind !== "insertion" && p.kind !== "deletion") || p.carried === true) continue;
    const choice = decisionOf(seq, b, p);
    // The save's own insertion is its own at the new place too.
    const settled = choice !== null || (p.yours && p.kind === "insertion");
    if (!settled && view.tracked !== true) left.push(p);
    if (choice !== "reject") continue;
    if (p.kind === "deletion")
      return {
        why: `the reject under it puts "${p.text}" back at the line's old place`,
        or: "and move it in a save after this one, which takes those words along",
        instead: null,
      };
    const held = stillHeld(e, b, p);
    if (held !== null) return held;
  }
  return left.length === 0 ? null : undecided(left);
}
