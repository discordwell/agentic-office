// Each copy lined up with the file, paragraph by paragraph, on what each holds with its own tracked changes rejected
// (core/compare's aligner). A paragraph both hold alike in that view gives the copy's changes to it; one they hold
// otherwise, or one only one side holds, was changed without tracking and is named, never guessed at.
import { align } from "../compare/align.ts";
import { revisionsOf } from "../revisions/registry/index.ts";
import { isDeletion, type Atom, type Rev } from "./atoms.ts";
import { rejectedKeys, rejectedText, type Body, type Group, type Unit } from "./blocks.ts";
import { changesOf, type Change, type MoveOf } from "./changes.ts";
import type { CopyComments } from "./comments.ts";
import { fileKey } from "./comments.ts";
import type { Left } from "./report.ts";
import { laid, unitEdits, type Laid, type UnitEdits } from "./slots.ts";

export interface PartIn {
  readonly copy: number;
  readonly edits: UnitEdits;
  readonly changes: readonly Change[];
}

export interface UnitIn {
  readonly unit: Unit;
  readonly group: Group;
  readonly laid: Laid;
  readonly parts: PartIn[];
}

export interface CopyIn {
  readonly body: Body;
  readonly comments: CopyComments;
  readonly moveOf: MoveOf;
}

/** A unit's first words, which name it in the receipt. */
export const firstWords = (text: string): string => {
  const t = text.replace(/\s+/gu, " ").trim();
  if (t.length <= 48) return t;
  const cut = t.lastIndexOf(" ", 48);
  return `${t.slice(0, cut > 20 ? cut : 47).trimEnd()}…`;
};

const lastMark = (g: Group): Rev | null => g.paras.at(-1)?.mark ?? null;
const removes = (r: Rev | null): boolean =>
  r !== null && (r.kind === "del" || r.kind === "moveFrom");

/** The file's pending changes, by their w:ids, and its comments, that copies do not hold as the file does. */
class Lacked {
  readonly changes = new Set<string>();
  readonly comments = new Set<string>();

  add(lost: readonly Atom[]): void {
    for (const a of lost) {
      if (a.k === "mark" && (a.kind === "start" || a.kind === "end" || a.kind === "ref"))
        this.comments.add(a.id ?? "");
      if (a.k === "mark") continue;
      for (const w of a.chain) if (w.rev !== null) this.changes.add(w.rev.id);
      if (a.k === "split" && a.p.mark !== null) this.changes.add(a.p.mark.id);
    }
  }
}

/** One line for all a copy lacks: how many of the file's pending changes, as the folder lists them, and comments. */
function lacks(file: Body, copy: number, lacked: Lacked): Left[] {
  if (lacked.changes.size === 0 && lacked.comments.size === 0) return [];
  const keyOf = new Map(
    revisionsOf(file.doc).entries.flatMap((e) => e.elements.map((f) => [f.id, e.key] as const)),
  );
  const changes = new Set([...lacked.changes].map((id) => keyOf.get(id) ?? id)).size;
  return [{ k: "lacks", copy, changes, comments: lacked.comments.size }];
}

const FORMAT = /<w:(?:rPrChange|pPrChange)\b[^>]*?\sw:author=(["'])([^"']*)\1/u;

/** The author of a tracked formatting change the copy makes to the group's words or paragraphs, or null. */
function formatted(file: Laid, copy: Laid, fg: Group, cg: Group): string | null {
  const rPr = (a: Atom | undefined): string =>
    a !== undefined && a.k !== "split" && a.run !== null ? a.run.rPr : "";
  for (const [i, c] of copy.r.entries()) {
    const m = FORMAT.exec(rPr(c));
    if (m !== null && !FORMAT.test(rPr(file.r[i]))) return m[2] ?? "";
  }
  const m = FORMAT.exec(cg.paras.at(-1)?.pPr ?? "");
  return m !== null && !FORMAT.test(fg.paras.at(-1)?.pPr ?? "") ? (m[2] ?? "") : null;
}

/** Every copy lined up with the file: the units the copies change, and what is named and not brought. */
export interface Paired {
  readonly units: Map<number, UnitIn>;
  readonly left: Left[];
  /** Per copy: the file's unit index to the copy's. */
  readonly pairs: ReadonlyMap<number, number>[];
  /** "copy:unit" for each unit a line of `left` names for that copy. */
  readonly excused: Set<string>;
  /** The file's unit each line of `left` about one paragraph is about. */
  readonly at: ReadonlyMap<Left, number>;
}

export function paired(file: Body, copies: readonly CopyIn[]): Paired {
  const units = new Map<number, UnitIn>();
  const left: Left[] = [];
  const pairsOf: ReadonlyMap<number, number>[] = [];
  const excused = new Set<string>();
  const at = new Map<Left, number>();
  const about = (u: { index: number }, l: Left): void => {
    left.push(l);
    at.set(l, u.index);
  };
  const texts = file.units.filter((u) => u.cls === "text");
  copies.forEach(({ body, comments, moveOf }, k) => {
    const pairs = align(file.units, body.units, false);
    const paired = texts.filter((u) => pairs.has(u.index)).length;
    if (paired * 2 < texts.length) {
      left.push({ k: "other_document", copy: k });
      pairsOf.push(new Map());
      return;
    }
    pairsOf.push(pairs);
    const taken = new Set(pairs.values());
    const lacked = new Lacked();
    for (const u of texts) {
      const c = body.units[pairs.get(u.index) ?? -1];
      const fg = u.group;
      if (fg === null) continue;
      if (c === undefined || c.group === null) {
        if (u.text.trim() !== "") about(u, { k: "only_file", copy: k, text: firstWords(u.text) });
        continue;
      }
      const cg = c.group;
      if (rejectedKeys(fg.atoms).join("\u0000") !== rejectedKeys(cg.atoms).join("\u0000")) {
        about(u, {
          k: "untracked",
          copy: k,
          file: rejectedText(fg.atoms),
          theirs: rejectedText(cg.atoms),
        });
        excused.add(`${k}:${u.index}`);
        continue;
      }
      const into = units.get(u.index) ?? { unit: u, group: fg, laid: laid(fg.atoms), parts: [] };
      const theirs = laid(cg.atoms);
      const edits = unitEdits(into.laid, theirs, fileKey, comments.key);
      const styled = formatted(into.laid, theirs, fg, cg);
      if (styled !== null)
        about(u, { k: "format", copy: k, author: styled, where: firstWords(u.text) });
      const fm = lastMark(fg);
      const cm = lastMark(cg);
      const mark = removes(cm) && !removes(fm) ? cm : null;
      const lost = [...edits.lost];
      const where = firstWords(u.text);
      if (removes(fm) && !removes(cm))
        lost.push({ k: "split", p: fg.paras.at(-1) as Group["paras"][number], chain: [] });
      if (lost.length > 0 || edits.struck.length > 0) excused.add(`${k}:${u.index}`);
      lacked.add(lost);
      const struck = edits.struck[0];
      if (struck !== undefined)
        about(u, {
          k: "pending",
          change: {
            copy: k,
            author: struck.chain.findLast(isDeletion)?.rev?.author ?? "",
            deleted: edits.struck.map((a) => (a.k === "char" ? a.ch : "")).join(""),
            inserted: "",
          },
          other: null,
          where,
          noted: false,
        });
      const changes = changesOf(k, u.index, edits, into.laid, mark, moveOf);
      const adds = edits.added.some((p) => p.length > 0);
      if (changes.length === 0 && !adds) continue;
      into.parts.push({ copy: k, edits, changes });
      units.set(u.index, into);
    }
    left.push(...lacks(file, k, lacked));
    for (const c of body.units) {
      if (taken.has(c.index)) continue;
      if (c.cls === "text" && c.text.trim() !== "")
        left.push({ k: "only_copy", copy: k, text: firstWords(c.text) });
      if (c.cls === "table" && c.text === "" && c.added.length > 0)
        left.push({ k: "new_table", copy: k });
    }
  });
  return { units, left, pairs: pairsOf, excused, at };
}
