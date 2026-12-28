// The anchors of the agent's own making in a Word file's folder. A line headed by an anchor a sign or two off that of a
// line which is on no line now is that line, mistyped: it is read under its own. Any other anchor that no line of the
// document has is none: its line is read as written with none, a new one, or, where it says just what a line that is on
// no line now said, that one. Words that a template has in braces, "{tenant} pays", are no anchor, and stay for the
// parser to refuse. The receipt says how the lines were read.
import { isNear } from "@agentic-office/deck/near-anchors";
import { isBody } from "./layout.ts";

type Files = ReadonlyMap<string, string>;
export interface AnchorsRead {
  /** The files as they are meant, each line in its place. */
  readonly over: Files;
  /** The receipt's lines on it. */
  readonly said: readonly string[];
}

/** An anchor where one goes, before a line's words: after its marker or [ ] too, where one is often written. */
const HEAD = /^([ \t]*(?:- |#{1,9} |\[[^\]]*\] )*)\{([0-9A-Za-z][\w-]{0,11})\}(?= |$)/u;
/** A line that is a table's row, whose cells' paragraphs may start with anchors. */
const ROW = /^[ \t]*(?:\{\w+\} +)?(?:\[[^\]]*\] )?\| /u;
const CELL = /(?<=(?:^|[^\\])[|¶] )\{([0-9A-Za-z][\w-]{0,11})\} /gu;
const DESCRIPTIONS = new Set(["README.md", "styles.md"]);

/** What a line starts with that is its own, where words that go on after a name in braces do not. */
const STARTS = /^\s*(?:[-#|[⟦⟨"“'‘(\d]|\p{Lu})/u;
/** A word with a number, as a template's "{party1}"; an agent's names a piece of a document, "{line1}". */
const NUMBERED_WORD = /^(?=.*[aeiouy])(?!.*(.)\1\1)[a-z]{3,}[_-]?\d+$/u;
const PIECE = /^(?:new|line|para|row|item|head|text|cell|block|list|table|note|add|added|ins|insert|anchor)[_-]?\d+$/u;
/** Words in braces, but for a look's { } and the anchor a [like {…}] names. */
const BRACED = /(?<!\]|like )\\?\{[\p{L}\d][\p{L}\d _.-]*\\?\}/u;

/** The anchors a text's lines and cells start with. */
function anchorsIn(text: string): string[] {
  return text.split("\n").flatMap((l) => {
    const head = HEAD.exec(l)?.[2];
    const cells = ROW.test(l) ? [...l.matchAll(CELL)].map((m) => m[1] ?? "") : [];
    return head === undefined ? cells : [head, ...cells];
  });
}

/** Whether words of the text stand in braces, at a line's start too; `known`: the document's anchors. */
const template = (text: string, known: ReadonlySet<string>): boolean =>
  text.split("\n").some((l) => {
    const [head = "", , name = ""] = HEAD.exec(l) ?? [];
    const rest = l.slice(head.length);
    if (!known.has(name) && NUMBERED_WORD.test(name) && !(PIECE.test(name) && STARTS.test(rest))) return true;
    return BRACED.test(ROW.test(l) ? rest.replace(CELL, "") : rest);
  });

/** Six signs that no word is: a number among its letters, no vowel, or one letter three times over. */
const NO_WORD = /^(?=[0-9a-z]{6}$)(?=.*[a-z])(?:(?=.*\d)|[^aeiouy]+$|.*(.)\1\1)/u;
/** Whether a name in braces that no line has is an anchor made up, and no words of the line's. */
function madeUp(name: string, rest: string, braces: boolean): boolean {
  const word = NUMBERED_WORD.test(name);
  if (word && !PIECE.test(name)) return false;
  if (NO_WORD.test(name) && !word) return true;
  return !braces && STARTS.test(rest) && /^(?=.*\d)(?=.*[a-z])[0-9a-z_-]+$/u.test(name);
}

/** Line numbers as runs, "4-9, 11". */
function runs(lines: readonly number[]): string {
  const out: [number, number][] = [];
  for (const n of [...new Set(lines)].sort((a, b) => a - b)) {
    const last = out.at(-1);
    if (last?.[1] === n - 1) last[1] = n;
    else out.push([n, n]);
  }
  return out.map(([a, b]) => (a === b ? `${a}` : `${a}-${b}`)).join(", ");
}

interface Read {
  readonly file: string;
  readonly line: number;
  readonly typed: string;
  /** The anchor it was mistyped for; null: it is none. */
  readonly as: string | null;
}

function saidOf(reads: readonly Read[]): string[] {
  const where = (all: readonly Read[]): string =>
    [...Map.groupBy(all, (r) => r.file)]
      .map(([file, rs]) => {
        const lines = runs(rs.map((r) => r.line));
        return `${file} line${/\D/u.test(lines) ? "s" : ""} ${lines}`;
      })
      .join(", ");
  const made = reads.filter((r) => r.as === null);
  const names = [...new Set(made.map((r) => r.typed))];
  const are = names.length === 1 ? " is no anchor" : ` and ${names.length - 1} more are no anchors`;
  const how =
    made.length === 1
      ? "its line was read as written with none, and a save gives it its own"
      : "their lines were read as written with none, and a save gives each its own";
  return [
    ...reads.flatMap((r) =>
      r.as === null
        ? []
        : [
            `- note: ${where([r])}: {${r.typed}} is no anchor of this document: ` +
              `read as {${r.as}}, which is on no other line`,
          ],
    ),
    ...(made.length === 0 ? [] : [`- note: ${where(made)}: {${names[0] ?? ""}}${are} of this document: ${how}`]),
  ];
}

type Gone = ReadonlyMap<string, string | null>;
const groupOf = (file: string): string => (isBody(file) ? "body" : file);

/** A line's anchor where it starts the line, and what the line says after it. */
function headed(l: string): { readonly name: string; readonly said: string } | null {
  const [head, lead, name = ""] = HEAD.exec(l) ?? [];
  return head === undefined || lead !== "" ? null : { name, said: l.slice(head.length) };
}

/** What the agent's files hold beside the folder as it was laid out. */
interface Beside {
  /** Every { } of the folder that has an anchor's form, and those its lines and cells start with. */
  readonly known: ReadonlySet<string>;
  readonly stands: readonly string[];
  /** The anchors that no line of the document has, as typed. */
  readonly unknown: readonly string[];
  readonly braces: boolean;
  /** The anchors of a file's group that are on no line now, each with what its line said after it. */
  readonly gone: (file: string) => Gone;
}

function besideOf(base: Files, now: Files, typed: readonly (readonly [string, string])[]): Beside {
  const known = new Set(
    [...base.values()].flatMap((t) => [...t.matchAll(/\{([0-9a-z]{6})\}/gu)].map((m) => m[1] ?? "")),
  );
  const here = new Set([...now.values()].flatMap(anchorsIn));
  const files = Map.groupBy([...base], ([f]) => groupOf(f));
  const gone = (file: string): Gone => {
    const texts = (files.get(groupOf(file)) ?? []).map(([, t]) => t);
    const said = texts.flatMap((t) => t.split("\n").flatMap((l) => headed(l) ?? []));
    const all = [
      ...texts.flatMap(anchorsIn).map((a) => [a, null] as const),
      ...said.map((h) => [h.name, h.said] as const),
    ];
    return new Map(all.filter(([a]) => !here.has(a)));
  };
  return {
    known,
    stands: [...base.values()].flatMap(anchorsIn),
    unknown: typed.flatMap(([, t]) => anchorsIn(t).filter((a) => !known.has(a))),
    braces: [...base, ...typed].some(([f, t]) => !DESCRIPTIONS.has(f) && template(t, known)),
    gone,
  };
}

/** With more lines gone than this the body is written anew, and no one line's anchor is mistyped. */
const FEW = 500;
/** The one anchor on no line now that `name` is mistyped for. */
function mistyped(b: Beside, gone: Gone, name: string): string | null {
  if (gone.size > FEW) return null;
  const [one, ...more] = [...gone.keys()].filter((a) => isNear(a, name.toLowerCase()));
  if (one === undefined || more.length > 0) return null;
  return b.unknown.filter((a) => isNear(one, a.toLowerCase())).length === 1 ? one : null;
}

/** The lines on no line now that each say the same as a line with an anchor made up, by place, as many as those. */
function sameLines(b: Beside, gone: Gone, lines: readonly string[]): Map<number, string> {
  const taken = new Set(b.unknown.map((a) => mistyped(b, gone, a)));
  const was = Map.groupBy([...gone].filter(([a, said]) => said !== null && !taken.has(a)), ([, said]) => said);
  const now = Map.groupBy(
    lines.flatMap((l, i) => {
      const h = headed(l);
      return h === null || b.known.has(h.name) || mistyped(b, gone, h.name) !== null ? [] : [{ i, said: h.said }];
    }),
    (x) => x.said,
  );
  return new Map(
    [...now].flatMap(([said, at]) => {
      const them = was.get(said) ?? [];
      return them.length === at.length ? at.map((x, k) => [x.i, them[k]?.[0] ?? ""] as const) : [];
    }),
  );
}

/** One file's lines as they are meant, and how each anchor made up was read. */
function fileRead(b: Beside, file: string, text: string): { readonly text: string; readonly reads: readonly Read[] } {
  const reads: Read[] = [];
  const gone = b.gone(file);
  const lines = text.split("\n");
  const same = sameLines(b, gone, lines);
  /** The { } as it is meant, null where it stays as typed. */
  const meant = (name: string, rest: string, i: number, whole: string | undefined): string | null => {
    if (b.known.has(name)) return null;
    const as = mistyped(b, gone, name);
    // One a sign off an anchor that still stands was typed after it.
    if (as === null && !madeUp(name, rest, b.braces) && !b.stands.some((a) => isNear(a, name))) return null;
    reads.push({ file, line: i + 1, typed: name, as });
    const read = as ?? whole;
    return read === undefined ? "" : `{${read}} `;
  };
  const read = lines.map((l, i) => {
    const [head, lead = "", name = ""] = HEAD.exec(l) ?? [];
    const rest = head === undefined ? l : l.slice(head.length);
    const as = head === undefined ? null : meant(name, rest, i, same.get(i));
    const line = as === null ? l : `${lead}${as}${rest.replace(/^ /u, "")}`;
    if (!ROW.test(line)) return line;
    return line.replace(CELL, (m, a: string, at: number) => meant(a, line.slice(at + m.length), i, undefined) ?? m);
  });
  return { text: read.join("\n"), reads };
}

/** `now`, the agent's files, as a save reads them beside `base`, the folder laid out; `mine`: those it may change. */
export function anchorsMeant(base: Files, now: Files, mine: (path: string) => boolean): AnchorsRead {
  const typed = [...now].filter(([f, t]) => !DESCRIPTIONS.has(f) && mine(f) && base.has(f) && base.get(f) !== t);
  const beside = besideOf(base, now, typed);
  if (beside.unknown.length === 0) return { over: new Map(), said: [] };
  const files = typed.map(([f, t]) => [f, fileRead(beside, f, t)] as const).filter(([, r]) => r.reads.length > 0);
  return {
    over: new Map(files.map(([f, r]) => [f, r.text])),
    said: files.length === 0 ? [] : saidOf(files.flatMap(([, r]) => r.reads)),
  };
}

/** A save's receipt with those lines before its others, or after a refusal's. */
export function withAnchorsRead(receipt: string, said: readonly string[]): string {
  const lines = receipt.split("\n");
  const at = lines[0]?.startsWith("Saved ") === true ? lines.findIndex((l) => l.startsWith("- ")) : -1;
  return lines.toSpliced(at < 0 ? lines.length : at, 0, ...said).join("\n");
}
