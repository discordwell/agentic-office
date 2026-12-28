// A HYPERLINK field read as the link it is (ECMA-376 17.16.5.25), so its words and its address show and change as a
// w:hyperlink's do. Word writes this form for a link made while changes are tracked, and other programs write it too.
// Only a field whose codes stand in runs of their own around plain words reads so; any other stays a field.
import type { LinkField, Piece } from "./model.ts";
import { attr, children, text, type Named } from "./names.ts";

/** What a HYPERLINK field's code says: its address, "" for none, its \l place in the file, and its other switches. */
interface LinkCode {
  readonly address: string;
  readonly place: string;
  readonly rest: string;
}

/** A field code's words: a quoted argument as its text, its \\ and \" taken back, and any other word as it is. */
const WORD = /"((?:[^"\\]|\\.)*)"|(\S+)/gu;

function codeOf(instr: string): LinkCode | null {
  if (/[{}]/u.test(instr)) return null;
  const words = [...instr.matchAll(WORD)].map((m) => ({
    raw: m[0],
    text: m[1] === undefined ? m[0] : m[1].replace(/\\(.)/gu, "$1"),
    quoted: m[1] !== undefined,
  }));
  if (words[0]?.text.toUpperCase() !== "HYPERLINK") return null;
  let address = "";
  let place = "";
  const rest: string[] = [];
  for (let i = 1; i < words.length; i++) {
    const w = words[i];
    if (w === undefined) continue;
    const next = words[i + 1];
    if (!w.quoted && /^\\[lot]$/iu.test(w.raw) && next !== undefined) {
      if (w.raw.toLowerCase() === "\\l") place = next.text;
      else rest.push(w.raw, next.raw);
      i++;
    } else if (!w.quoted && w.raw.startsWith("\\")) rest.push(w.raw);
    else if (address === "") address = w.text;
    else return null;
  }
  return address === "" && place === "" ? null : { address, place, rest: rest.join(" ") };
}

/** Where a HYPERLINK code leads, as a link's target is shown; null for a code of another field or none. */
export function linkCodeTarget(instr: string): string | null {
  const c = codeOf(instr);
  return c === null ? null : `${c.address}${c.place === "" ? "" : `#${c.place}`}`;
}

const quoted = (s: string): string => `"${s.replace(/["\\]/gu, "\\$&")}"`;

/** The code with another target, its switches kept but a screen tip that says the address it no longer has. */
export function retargetedCode(instr: string, target: string): string {
  const had = codeOf(instr);
  const old = had?.address ?? "";
  const rest = (had?.rest ?? "").replace(/\\o "((?:[^"\\]|\\.)*)"/iu, (all: string, tip: string) =>
    old !== "" && tip.includes(old) ? "" : all,
  );
  const to = target.startsWith("#") ? `\\l ${quoted(target.slice(1))}` : quoted(target);
  return ` HYPERLINK ${to} ${rest}`.replace(/\s+$/u, "").concat(" ");
}

const CODE_TEXT = new Set(["w:instrText", "w:delInstrText"]);
const CODE_RUN = new Set(["w:rPr", "w:fldChar", "w:instrText"]);

/** The runs from `first` to `last`, beside each other, each holding only a field's codes; null for any other content. */
function codeRuns(n: Named, first: number, last: number): number[] | null {
  const parent = n.t.parent[first] ?? -1;
  if (first < 0 || last < first || n.t.parent[last] !== parent) return null;
  const between = children(n, parent).filter((c) => c >= first && c <= last);
  const only = between.every(
    (c) =>
      n.name[c] === "w:r" &&
      children(n, c).every(
        (x) => CODE_RUN.has(n.name[x] ?? "") && attr(n, x, "w", "dirty") === undefined,
      ),
  );
  return only ? between : null;
}

const plain = (pieces: readonly Piece[]): boolean =>
  pieces.length > 0 &&
  pieces.every((p) => p.k === "text" || p.k === "tab" || p.k === "break" || p.k === "mark");

/**
 * The field as a link piece, its words the field's result; null where it is no link a line can show and a save can
 * write: `separate` is the run of its separate marker, or -1.
 */
export function linkOfField(
  n: Named,
  f: Piece,
  separate: number,
): Extract<Piece, { k: "link" }> | null {
  const target = f.k === "field" ? linkCodeTarget(f.instr) : null;
  if (
    f.k !== "field" ||
    target === null ||
    f.box !== undefined ||
    f.revs.some((r) => r.kind === "del" || r.kind === "moveFrom") ||
    !plain(f.result)
  )
    return null;
  let field: LinkField;
  if (f.construct === "field.simple") field = { instr: f.instr, last: f.at, end: f.at };
  else {
    if (codeRuns(n, f.at, separate) === null || codeRuns(n, f.end, f.end) === null) return null;
    if (n.t.parent[f.at] !== n.t.parent[f.end]) return null;
    field = { instr: f.instr, last: separate, end: f.end };
  }
  return { k: "link", at: f.at, target, children: f.result, field };
}

/** A complex field being read: the runs of its codes, what they say, and how deep in fields of its own it is. */
interface OpenCode {
  readonly runs: number[];
  instr: string;
  depth: number;
  coded: boolean;
  plain: boolean;
}

/**
 * The tags of a paragraph's HYPERLINK fields: the runs of each complex one's codes, and each simple one itself. As a
 * w:hyperlink's, no revision records them.
 */
export function linkCodes(n: Named, p: number): ReadonlySet<number> {
  const out = new Set<number>();
  const isLink = (instr: string): boolean => linkCodeTarget(instr) !== null;
  let open: OpenCode | null = null;
  for (let i = p + 1; i < (n.t.pair[p] ?? p); i++) {
    if (n.name[i] === "w:fldSimple" && isLink(attr(n, i, "w", "instr") ?? "")) out.add(i);
    if (n.name[i] !== "w:r") continue;
    const kids = children(n, i);
    const marks = kids.map((c) => attr(n, c, "w", "fldCharType"));
    if (open === null && marks.includes("begin"))
      open = { runs: [], instr: "", depth: 0, coded: true, plain: true };
    if (open === null) continue;
    if (open.coded || marks.includes("end")) open.runs.push(i);
    if (open.coded)
      open.instr += kids.map((c) => (CODE_TEXT.has(n.name[c] ?? "") ? text(n, c) : "")).join("");
    if (marks.includes("begin")) open.depth += 1;
    if (open.depth > 1) open.plain = false;
    if (marks.includes("separate") && open.depth === 1) open.coded = false;
    if (marks.includes("end")) open.depth -= 1;
    if (open.depth > 0) continue;
    if (open.plain && isLink(open.instr)) for (const r of open.runs) out.add(r);
    open = null;
  }
  return out;
}
