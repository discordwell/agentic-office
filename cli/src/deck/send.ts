// A save's writes: the folder's changes as the typed tools' calls in the turn the save runs, one call a tool (one a
// change for doc.insert and deck.place, and for an add that makes a new piece), in TOOL_ORDER; then the new slides'
// follow-ups, each with the anchor its slide's add gave; then the new pieces' follow-ups, each with the anchor and
// name its piece's add gave. A refused call drops the change its reason names and goes again; a reason that
// names none holds for every change of the call. A deletion that waits for a line that takes what it deletes elsewhere
// is not sent once that line is refused (waits.ts).
import type { DeckApplied, Refused, RefusalReason } from "@agentic-office/contracts";
import { renderRefusal } from "@agentic-office/contracts/results";
import { OPS_KEY, stepOf, TOOL_ORDER, type Change } from "./change.ts";
import type { DeckTool, DeckTurn } from "./engine.ts";
import { nameToken, pieceToken } from "./new-piece.ts";
import { newToken } from "./new-slide.ts";
import { andCarried, waited, type Holds } from "./waits.ts";

/** Ops a call sends at most: a deck call holds up to 400. */
const CHUNK = 300;

export interface Sent {
  readonly written: readonly Change[];
  /** Ops the engine said the draft already held: the save reads each back from the file all the same. */
  readonly unchanged: readonly Change[];
  readonly refused: readonly { readonly change: Change; readonly why: string }[];
  readonly applied: readonly DeckApplied[];
  /** Each new slide's file, with the anchor its add gave. */
  readonly made: ReadonlyMap<string, string>;
  /** Each new piece an add made, by its key (new-piece.ts), with the anchor its add gave. */
  readonly pieces: ReadonlyMap<string, MadePiece>;
}

/** A new piece an add made: the agent's line it came from, its anchor, and its slide's number, which a read names. */
export interface MadePiece {
  readonly file: string;
  readonly line: number;
  readonly anchor: string;
  /** Its slide's anchor, or its number where the add names none: a deletion before it renumbers the slide. */
  readonly slide: string;
}

/** What the folder writes instead, where the engine's reason names a tool's call. */
const INSTEAD: readonly (readonly [RegExp, string])[] = [
  [
    /marks it is given differ/u,
    "a line's **…** and *…* are its words' bold and italic: put them at a word's ends, and change them in one save and the words around them in the next",
  ],
  [
    /^outside_group_box/u,
    "a member stays inside its group's box: keep it inside, or add a piece to a row of members with a new line among them (the row keeps its span); moving or sizing the group's line moves and scales every member with it",
  ],
  [/^expected_text_mismatch/u, "the file holds other words there than the folder showed"],
  [
    /through merged table cells/u,
    "add or move a row or column before or after the cells a merge spans, not between them; a row or column that holds merged cells stays",
  ],
  [
    /^markup_in_text/u,
    "its words hold a tag in angle brackets other than the marks <u>, <sup> and <sub>, which a slide's text does not carry: write the words without it",
  ],
  [
    /^ambiguous_occurrence/u,
    "the words occur more than once in this piece, counting its text the folder does not show, so the save cannot tell which to change",
  ],
];

/** A sentence that names a typed tool or its call, which a folder's user has neither of. */
const TOOL_WORDS = /\b(?:deck|doc|sheet|pdf)_[a-z]+\b|\bSend match text only\b/u;

/**
 * The engine's reason in the folder's words: the lines after its head, up to the call it would send instead, the
 * turn's ledger and the END line, which name the typed tools, less any other sentence that names one; then what to
 * write in the folder, where known.
 */
function reasonOf(t: DeckTurn, tool: DeckTool, r: Refused): string {
  const lines = renderRefusal(r, tool, 4_000, t.render).split("\n").slice(1);
  const kept: string[] = [];
  for (const l of lines) {
    if (/^\s*(?:next:|turn so far|END\b|Send instead|displaced|changed since)/u.test(l)) break;
    kept.push(l.split(/ Send instead:| next: /u)[0] ?? "");
  }
  const why = kept
    .join(" ")
    .replace(/\s+/gu, " ")
    .replace(/\bitem \d+ of the call\b/gu, "the line")
    // A save sets the marks of whole words a line keeps at its start and end, not of one among changed words.
    .replace(
      /doc\.format changes the marks of words that stay/gu,
      "a save sets no marks on part of a word, nor on a word among words it changes",
    )
    // A typed call's input paths name nothing in the folder: the line is the input.
    .replace(/^invalid_input: \d+ problems? with the input\.\s*/u, "")
    .replace(/\bops\[\d+\](?:\.[\w[\]]+)*: /gu, "")
    .split(/(?<=\.) /u)
    .filter((s) => !TOOL_WORDS.test(s))
    .join(" ")
    .trim();
  const instead = INSTEAD.find(([re]) => re.test(why))?.[1];
  // A reason all in the typed calls' words still says what refused it.
  if (why === "") return r.reason.code.replaceAll("_", " ");
  // The engine's code, which heads its reason, is a word of the typed calls: the folder's reason is the words after it.
  const words = why.replace(/^[a-z][a-z0-9]*(?:_[a-z0-9]+)+: /u, "");
  return instead === undefined ? words : `${words.replace(/\.$/u, "")}; ${instead}`;
}

/**
 * A move or size a connector's join refuses, in the folder's words: the piece its line moved, what joins it, and the
 * box to write back. Each line's move goes as a call of its own, and a join moves only when every piece it joins and
 * the connector move as one, so no save moves a joined piece or a connector by its line.
 */
function joinedWhy(r: Extract<RefusalReason, { code: "connected_piece" }>, c: Change): string {
  const moved = c.anchors[0] ?? "";
  const joins = r.connectors.map(String);
  const list = joins.map((a) => `{${a}}`).join(", ");
  const what = joins.includes(moved)
    ? `{${moved}} is a connector, glued at its ends to the pieces it joins`
    : r.anchor === moved
      ? `{${moved}} is joined by ${joins.length === 1 ? "connector" : "connectors"} ${list}`
      : joins.includes(r.anchor)
        ? `{${moved}} is joined by connector {${r.anchor}}`
        : `{${moved}} is joined to {${r.anchor}} by a connector`;
  const back = c.was === undefined || c.was === "" ? "its line's box as it was" : `\`${c.was}\``;
  return `${what}, and a save moves or sizes no connector nor a piece one joins, as the join would break: write ${back} back on its line, where the file keeps it`;
}

/** Every string a reason holds, at any depth. */
function strings(x: unknown, out: string[] = []): string[] {
  if (typeof x === "string") out.push(x);
  else if (Array.isArray(x)) for (const y of x) strings(y, out);
  else if (typeof x === "object" && x !== null) for (const y of Object.values(x)) strings(y, out);
  return out;
}

/**
 * The op a refusal names: by its index, by the anchor the reason is of, by an issue's path, or by the first change
 * that names an anchor the reason holds (one it found the words in, say).
 */
export function namedOp(r: RefusalReason, changes: readonly Change[]): number | null {
  const n = changes.length;
  const rec = r as unknown as Record<string, unknown>;
  if (r.code === "batch_overlap") return r.second < n ? r.second : null;
  if (typeof rec.index === "number" && rec.index < n) return rec.index;
  const { anchor } = rec;
  const own =
    typeof anchor === "string" ? changes.findIndex((c) => c.anchors.includes(anchor)) : -1;
  if (own >= 0) return own;
  for (const s of strings(rec)) {
    const m = /\b(?:ops|edits|targets|blocks)\.?\[?(\d+)\]?/u.exec(s);
    if (m !== null && Number(m[1]) < n) return Number(m[1]);
  }
  const named = new Set(strings(rec));
  const hits = changes.flatMap((c, i) => (c.anchors.some((a) => named.has(a)) ? [i] : []));
  return hits.length >= 1 ? (hits[0] ?? null) : null;
}

/** A text with each token put to what it stands for (`names`, token to text); null when one is left. */
function resolvedText(text: string, names: ReadonlyMap<string, string>): string | null {
  let out = text;
  for (const [token, value] of names) out = out.replaceAll(token, value);
  return /@(?:new|piece|name):/u.test(out) ? null : out;
}

/** Each new slide's token, to the anchor its add gave. */
const slideNames = (made: ReadonlyMap<string, string>): Map<string, string> =>
  new Map([...made].map(([file, anchor]) => [newToken(file), anchor]));

interface State {
  draft: number;
  readonly written: Change[];
  readonly unchanged: Change[];
  readonly refused: { change: Change; why: string }[];
  readonly applied: DeckApplied[];
  readonly made: Map<string, string>;
  readonly pieces: Map<string, MadePiece>;
}

/** The slides a deck.slides call added, each new file with its anchor, in the order of the adds it sent. */
function noteAdds(out: DeckApplied, sent: readonly Change[], made: Map<string, string>): void {
  const adds = sent.filter((c) => "add" in c.op || "duplicate" in c.op);
  const slides = out.slides.filter((s) => s.change === "added" || s.change === "duplicated");
  adds.forEach((c, i) => {
    const s = slides[i];
    const file = c.at.file;
    if (s !== undefined) made.set(file, s.anchor);
  });
}

/**
 * A slide op names its slide by the anchor the layout gave it; its title is only the engine's guard. When the engine
 * holds another title for that slide than the folder computed, the op goes again with the engine's own, once.
 */
function slideTitleFixed(
  tool: DeckTool,
  r: RefusalReason,
  left: readonly Change[],
): Change[] | null {
  if (tool !== "deck.slides" || r.code !== "expected_text_mismatch") return null;
  const k = left.findIndex(
    (c) =>
      c.anchors.includes(r.anchor) &&
      typeof c.op.expect === "string" &&
      c.op.expect !== r.blockText,
  );
  const hit = left[k];
  if (hit === undefined || r.expect !== hit.op.expect) return null;
  return left.map((c, i) => (i === k ? { ...c, op: { ...c.op, expect: r.blockText } } : c));
}

/** A new picture: deck.picture's `add`, where its other ops are `targets`. */
const isPictureAdd = (c: Change): boolean =>
  c.tool === "deck.picture" && "image" in c.op && "slide" in c.op;

/** deck.style's file op, which the engine takes only in a call of its own, beside no op that changes text. */
const isFileOp = (c: Change): boolean => c.tool === "deck.style" && "file" in c.op;
/** A theme op goes first, so a piece's colour written as the theme's new one is held as that theme colour. */
const isThemeOp = (c: Change): boolean => c.tool === "deck.style" && "theme" in c.op;

async function call(
  t: DeckTurn,
  st: State,
  tool: DeckTool,
  changes: readonly Change[],
): Promise<void> {
  const key = changes[0] !== undefined && isPictureAdd(changes[0]) ? "add" : OPS_KEY[tool];
  let left = [...changes];
  while (left.length > 0) {
    const input =
      key === null
        ? { base: st.draft, ...left[0]?.op }
        : { base: st.draft, [key]: left.map((c) => c.op) };
    const out = await t.write(tool, input);
    if (out.outcome === "applied") {
      st.draft = out.draft.after;
      st.applied.push(out);
      st.written.push(...left);
      if (tool === "deck.slides") noteAdds(out, left, st.made);
      const add = left.length === 1 ? left[0] : undefined;
      const piece = out.made.find((m) => m.kind === "piece");
      if (add?.makes !== undefined && add.at.line !== null && piece !== undefined)
        st.pieces.set(add.makes, {
          file: add.at.file,
          line: add.at.line,
          anchor: piece.anchor,
          slide: add.slide ?? String(piece.slide),
        });
      return;
    }
    const fixed = slideTitleFixed(tool, out.reason, left);
    if (fixed !== null) {
      left = fixed;
      continue;
    }
    const why = reasonOf(t, tool, out);
    const k = left.length === 1 ? 0 : namedOp(out.reason, left);
    // A line the engine finds already as it asks: its op goes, to be read back from the file, and the rest is sent again.
    if (out.reason.code === "no_change" && k !== null) {
      const hit = left[k];
      if (hit !== undefined) st.unchanged.push(hit);
      left = left.filter((_, i) => i !== k);
      continue;
    }
    // A reason that names no op of several: each goes alone, so only the ones at fault are named.
    if (k === null && left.length > 1) {
      for (const c of left) await call(t, st, tool, [c]);
      return;
    }
    if (k === null) {
      st.refused.push(...left.map((change) => ({ change, why })));
      return;
    }
    const hit = left[k];
    if (hit !== undefined)
      st.refused.push({
        change: hit,
        why: out.reason.code === "connected_piece" ? joinedWhy(out.reason, hit) : why,
      });
    left = left.filter((_, i) => i !== k);
  }
}

/**
 * Changes in rounds where no two name the same target, since a call refuses two ops on one unit; a change goes after
 * the last round that names one of its units, so a line moved after another that moves goes once that one has.
 */
function rounds(changes: readonly Change[]): Change[][] {
  const out: { changes: Change[]; targets: Set<string> }[] = [];
  for (const c of changes) {
    // Every unit an op names counts: a bullet moved after another and that other's level are two ops on it.
    const names = c.anchors.filter((a) => a !== "");
    const last = out.findLastIndex((x) => names.some((a) => x.targets.has(a)));
    let r = out[last + 1];
    if (r === undefined) {
      r = { changes: [], targets: new Set() };
      out.push(r);
    }
    r.changes.push(c);
    for (const a of names) r.targets.add(a);
  }
  return out.map((r) => r.changes);
}

async function byTool(t: DeckTurn, st: State, changes: readonly Change[], holds: Holds): Promise<void> {
  for (const step of TOOL_ORDER) {
    // A change that waits for one an earlier call refused is not sent (waits.ts).
    const all = waitedOn(
      st,
      changes.filter((c) => stepOf(c) === step),
      holds,
    );
    const tool = all[0]?.tool;
    if (tool === undefined) continue;
    // An add that makes a new piece goes alone, so the anchor its call made is that piece's.
    const alone = (c: Change): boolean => OPS_KEY[tool] === null || c.makes !== undefined;
    for (const mine of [
      all.filter((c) => !alone(c) && isThemeOp(c)),
      all.filter((c) => !alone(c) && !isPictureAdd(c) && !isFileOp(c) && !isThemeOp(c)),
      all.filter((c) => !alone(c) && isFileOp(c)),
      all.filter((c) => !alone(c) && isPictureAdd(c)),
    ])
      for (const round of rounds(mine))
        for (let i = 0; i < round.length; i += CHUNK)
          await call(t, st, tool, round.slice(i, i + CHUNK));
    for (const c of all.filter(alone)) await call(t, st, tool, [c]);
  }
}

/** Each change put to what its tokens stand for, or refused as `why` when its slide or piece was not made. */
function resolved(
  st: State,
  changes: readonly Change[],
  names: ReadonlyMap<string, string>,
  why: string,
): Change[] {
  const out: Change[] = [];
  for (const c of changes) {
    const op = resolvedText(JSON.stringify(c.op), names);
    if (op === null) st.refused.push({ change: c, why });
    else
      out.push({
        ...c,
        op: JSON.parse(op) as Record<string, unknown>,
        what: resolvedText(c.what, names) ?? c.what,
        anchors: c.anchors.map((a) => resolvedText(a, names) ?? a),
        slide: c.slide === null ? null : (resolvedText(c.slide, names) ?? c.slide),
        from: c.from ?? c,
      });
  }
  return out;
}

/** Each made piece's token to its anchor and its name token to its name in the file, which a read of its slide gives. */
async function pieceNames(
  t: DeckTurn,
  pieces: ReadonlyMap<string, MadePiece>,
): Promise<Map<string, string>> {
  const names = new Map<string, string>();
  for (const n of new Set([...pieces.values()].map((p) => p.slide))) {
    const out = await t.s.read({ slides: n }, t.call(), t.render);
    if ("outcome" in out || !("projection" in out)) continue;
    for (const s of out.projection.slides)
      for (const p of s.pieces) names.set(p.anchor, p.file.name);
  }
  return new Map(
    [...pieces].flatMap(([key, p]) => [
      [pieceToken(key), p.anchor],
      // The name goes inside an op's JSON text, so it is put there as a JSON string's characters.
      [nameToken(key), JSON.stringify(names.get(p.anchor) ?? "").slice(1, -1)],
    ]),
  );
}

/**
 * The changes but the deletions that wait for what a line not written holds (waits.ts), each of those refused: `holds`,
 * the diff's, and the changes refused so far.
 */
function waitedOn(st: State, changes: readonly Change[], holds: Holds): Change[] {
  const out = waited(changes, andCarried(holds, st.refused.map((r) => r.change)));
  st.refused.push(...out.held);
  return out.sent;
}

export async function sendAll(
  t: DeckTurn,
  changes: readonly Change[],
  deleted: ReadonlySet<string>,
  draft: number,
  holds: Holds,
): Promise<Sent> {
  const st: State = {
    draft,
    written: [],
    unchanged: [],
    refused: [],
    applied: [],
    made: new Map(),
    pieces: new Map(),
  };
  const live = waitedOn(
    st,
    changes.filter((c) => c.slide === null || !deleted.has(c.slide) || "delete" in c.op),
    holds,
  );
  // A copy is made of the slide as the base holds it, as the copy's file was, before the save changes the original.
  const copies = live.filter((c) => c.tool === "deck.slides" && "duplicate" in c.op);
  await byTool(t, st, copies, holds);
  await byTool(
    t,
    st,
    live.filter((c) => c.after === null && !copies.includes(c)),
    holds,
  );
  // After the slides are in place: a new slide's own ops, and the sections, which `after` "" marks.
  const keys = new Set(live.flatMap((c) => (c.makes === undefined ? [] : [c.makes])));
  const later = live.filter((c) => c.after !== null && !keys.has(c.after));
  const why = "its slide was not added, so this was not written";
  await byTool(t, st, resolved(st, waitedOn(st, later, holds), slideNames(st.made), why), holds);
  // Then a new piece's own facts, once its add has made it.
  const facts = live.filter((c) => c.after !== null && keys.has(c.after));
  if (facts.length === 0) return st;
  const names = new Map([...slideNames(st.made), ...(await pieceNames(t, st.pieces))]);
  const gone = "its piece was not added, so this was not written";
  await byTool(t, st, resolved(st, facts, names, gone), holds);
  return st;
}
