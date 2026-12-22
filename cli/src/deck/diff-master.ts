// master.md compared with the base: a new picture on every master or on one, a piece there moved, sized, given another
// alt text or deleted, and the words the masters and layouts draw. What a save writes on a master is a picture and a
// piece's box, words and alt text; every other changed line is named with what does what it asks.
import { plainOf, type InchBox, type Known, type PieceNode } from "@agentic-office/service/ao/deck";
import { blockLines } from "./blocks.ts";
import { centredSaid } from "./centred.ts";
import { change, q, sameBox, sameInch, type At, type Change, type Problem } from "./change.ts";
import { isFlagLine } from "./line-says.ts";
import { exampleIn, MASTER_MD, masterDoc, type MasterDoc, type MasterSection } from "./master-text.ts";
import { pictureChanges, picturesTaken } from "./master-pictures.ts";
import { wordChanges, wordsChange, wordsTaken } from "./master-words.ts";
import { boxSaid } from "./say-inches.ts";

/** The deck's masters as the base knows them. */
export interface MastersBase {
  readonly labels: readonly string[];
  /** Each piece's anchor in master.md, with the anchors of the masters' own pieces it stands for. */
  readonly pieces: readonly (readonly [string, readonly string[]])[];
}

/** One line of master.md's changes as deck.picture takes it (DeckMasterOp). */
const masterOp = (
  at: At,
  what: string,
  op: Readonly<Record<string, unknown>>,
  anchors: readonly string[],
): Change => change(at, what, "deck.picture", { masters: op }, anchors, null);

/** Whether a change writes on the slide masters. */
export const isMasterOp = (c: Change): boolean => c.tool === "deck.picture" && "masters" in c.op;

/** Whether it deletes a master's piece, whose line is the base's. */
export const isMasterRemove = (c: Change): boolean =>
  isMasterOp(c) && "remove" in (c.op.masters as object);

const sent = (b: InchBox): Record<string, number> => ({ x: b.x, y: b.y, w: b.w, h: b.h });

interface Ctx {
  readonly masters: MastersBase;
  /** master.md as the folder laid it out. */
  readonly base: string;
  readonly problems: Problem[];
}

function added(c: Ctx, s: MasterSection, p: PieceNode): Change[] {
  const at = { file: MASTER_MD, line: p.line, lines: blockLines([p]) };
  const no = (why: string): Change[] => {
    c.problems.push({ at, why });
    return [];
  };
  if (p.anchor !== null)
    return no(
      `{${p.anchor}} is no piece of a master: a picture goes on a master from its file beside the deck, as \`${exampleIn(c.base)}\``,
    );
  if (p.kind !== "picture")
    return no(
      `a save puts pictures on a master, no other piece: \`${exampleIn(c.base)}\`; words for every slide are deck.md's \`footer:\` line, a piece for one slide goes in its file in slides/`,
    );
  const image = (p.text ?? "").trim();
  if (p.box === null || image === "")
    return no(
      `a new picture gives its box and the image file, by its path from the deck's folder: \`${exampleIn(c.base)}\`, then \`alt:\` under it`,
    );
  const op = {
    image,
    alt: plainOf(p.alt?.text ?? ""),
    at: sent(p.box),
    ...(s.label === null ? {} : { on: [s.label] }),
  };
  const where =
    s.label !== null
      ? `the master ${q(s.label)}`
      : c.masters.labels.length === 1
        ? "the slide master"
        : `all ${c.masters.labels.length} slide masters`;
  return [masterOp(at, `picture ${image} put on ${where}${centredSaid(p.box)}`, op, [])];
}

/** The box asked, a picture's kept at its aspect where the line gives it one new side. */
function boxAsked(was: InchBox, now: InchBox, picture: boolean): InchBox {
  const [wide, tall] = [!sameInch(was.w, now.w), !sameInch(was.h, now.h)];
  if (!picture || wide === tall) return now;
  return wide ? { ...now, h: (was.h * now.w) / was.w } : { ...now, w: (was.w * now.h) / was.h };
}

/** What a save does not write of a piece there: all its line says but its box, its words and its alt text. */
const fixed = (p: PieceNode): string =>
  JSON.stringify([p.label, p.facts, p.text === null, p.paras.map((x) => x.text)]);

function edited(c: Ctx, was: PieceNode, now: PieceNode): Change[] {
  const a = now.anchor ?? "";
  const at = { file: MASTER_MD, line: now.line, lines: blockLines([now]) };
  const pieces = c.masters.pieces.find(([x]) => x === a)?.[1] ?? [a];
  if (fixed(was) !== fixed(now))
    c.problems.push({
      at,
      why: `{${a}}: a save writes a master's piece's box, the words its line ends with and its \`alt:\`, and deletes it with its line; the rest of it is read only, and is changed in PowerPoint, in its slide master view`,
    });
  const out: Change[] = [];
  if (was.box !== null && now.box !== null && !sameBox(was.box, now.box)) {
    const box = boxAsked(was.box, now.box, /^picture\b/u.test(was.label));
    out.push({
      ...masterOp(at, `{${a}} moved to ${boxSaid(box)}`, { pieces, at: sent(box) }, [a]),
      was: boxSaid(was.box),
    });
  }
  if (was.text !== null && now.text !== null && was.text !== now.text)
    out.push(wordsChange(at, a, was.text, now.text));
  const [altWas, altNow] = [was.alt?.text ?? "", now.alt?.text];
  if (altNow !== undefined && altNow !== altWas) {
    const alt = plainOf(altNow);
    out.push(
      masterOp({ ...at, line: now.alt?.line ?? now.line }, `{${a}} alt: ${q(alt)}`, { pieces, alt }, [a]),
    );
  }
  return out;
}

const labelled = (labels: readonly string[], label: string | null): string | null | undefined =>
  label === null ? null : labels.find((l) => l.toLowerCase() === label.trim().toLowerCase());

/** Each section with its master's label as the deck has it; a section of no master is named and left out. */
function known(c: Ctx, doc: MasterDoc): MasterSection[] {
  return doc.sections.flatMap((s) => {
    const label = labelled(c.masters.labels, s.label);
    if (label !== undefined) return [{ ...s, label }];
    c.problems.push({
      at: { file: MASTER_MD, line: s.line, lines: blockLines(s.pieces) },
      why: `the deck has no master ${q(s.label ?? "")}: its masters are ${c.masters.labels.map((l) => q(l)).join(", ")}; lines for every slide go above the first \`##\``,
    });
    return [];
  });
}

/** The pieces whose lines are gone while the file still heads the place they stood in: those the agent deleted. */
function gone(c: Ctx, was: MasterDoc, now: MasterDoc, here: ReadonlySet<string>): Change[] {
  const heads = new Set(now.sections.flatMap((s) => s.label ?? []));
  return was.sections.flatMap((s) => {
    const stands = s.label === null ? now.headed : heads.has(s.label);
    if (!stands) return [];
    return s.pieces.flatMap((p) => {
      const a = p.anchor ?? "";
      if (here.has(a)) return [];
      const pieces = c.masters.pieces.find(([x]) => x === a)?.[1] ?? [a];
      const at = { file: MASTER_MD, line: null };
      return [masterOp(at, `{${a}} ${p.label} deleted from the slide master${pieces.length === 1 ? "" : "s"}`, { pieces, remove: true }, [a])];
    });
  });
}

/** Changed lines that are no piece's: ao's own. */
function readOnly(c: Ctx, was: MasterDoc, now: MasterDoc): void {
  const had = new Set(was.others.map((o) => o.text.trim()));
  const line = now.others.find((o) => !had.has(o.text.trim()) && !isFlagLine(o.text));
  if (line === undefined) return;
  c.problems.push({
    at: { file: MASTER_MD, line: line.line },
    why: `this line is ao's own, or no form master.md takes, and is back as ao writes it: a new picture is a line \`${exampleIn(c.base)}\``,
    back: true,
  });
}

export function masterChanges(
  masters: MastersBase,
  base: string,
  now: string | undefined,
  size: Known["size"],
  problems: Problem[],
): Change[] {
  if (now === undefined || now === base) return [];
  const c: Ctx = { masters, base, problems };
  const names: Known = {
    pieces: new Set(masters.pieces.map(([a]) => a)),
    bullets: new Map(),
    ...(size === undefined ? {} : { size }),
  };
  const [drew, draws] = [picturesTaken(base), picturesTaken(now)];
  const [had, has] = [wordsTaken(drew.rest), wordsTaken(draws.rest)];
  const [was, is] = [masterDoc(had.rest, names), masterDoc(has.rest, names)];
  const before = new Map(
    was.sections.flatMap((s) =>
      s.pieces.flatMap((p) => (p.anchor === null ? [] : [[p.anchor, { p, label: s.label }] as const])),
    ),
  );
  problems.push(...is.strays.map((s) => ({ at: { file: MASTER_MD, line: s.line }, why: s.why })));
  readOnly(c, was, is);
  const out: Change[] = [];
  const here = new Set<string>();
  for (const s of known(c, is))
    for (const p of s.pieces) {
      const old = p.anchor === null ? undefined : before.get(p.anchor);
      if (old === undefined) out.push(...added(c, s, p));
      else if (old.label === s.label) out.push(...edited(c, old.p, p));
      else
        problems.push({
          at: { file: MASTER_MD, line: p.line, lines: blockLines([p]) },
          why: `{${p.anchor ?? ""}} stays on ${old.label === null ? "every master" : `the master ${q(old.label)}`}: a line moved to another part of master.md moves no piece; write a new picture's line there, \`${exampleIn(base)}\`, and delete this one`,
        });
      if (p.anchor !== null) here.add(p.anchor);
    }
  // A line refused or read as none still stands: its piece is not deleted.
  for (const m of now.matchAll(/^\s*\{([a-z0-9]+)\}/gmu)) here.add(m[1] ?? "");
  return [...out, ...gone(c, was, is, here), ...wordChanges(had, has, problems), ...pictureChanges(drew, draws, problems)];
}
