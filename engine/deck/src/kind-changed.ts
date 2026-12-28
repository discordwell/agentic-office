// A standing piece's line that names another kind of piece, with that kind's own lines under it: `{a1b2c3} content:
// table` over rows, `{a1b2c3} content: pieces · row` over cards, `{a1b2c3} chart column · …` over categories and series
// where a table stood. No piece becomes another kind, so the lines are a new piece's in the old one's place, which goes
// with what it held: the line is read without its anchor, in the old piece's box where it gives none. So are rows put
// under a content line in place of its words.
import { parseSlide, type PieceNode } from "@agentic-office/service/ao/deck";
import type { Noted } from "./change.ts";
import { knownOf, type DeckBase } from "./folder.ts";
import { nameOf } from "./kinds.ts";
import { formLine, takesWords } from "./placeholder-form.ts";
import { boxText } from "./refits.ts";
import { ownFiles } from "./repeats.ts";
import { anchorsUnder } from "./waits.ts";

const IMAGE = /\.(?:png|jpe?g|gif)$/iu;

/** What a piece holds, by the word a new one's line starts with. */
function kindOf(p: PieceNode): string {
  if (p.rows.length > 0) return "table";
  if (p.chart !== null) return "chart";
  if (/(?:^| · )picture\b/u.test(p.label)) return "picture";
  return p.members.length > 0 ? "pieces" : "words";
}

/** The kind of the whole new piece a line with no anchor and the lines under it write; null for words or for less. */
function wholeNew(p: PieceNode | undefined): string | null {
  const form = p === undefined || p.anchor !== null ? null : p.kind === "placeholder" ? formLine(p) : p;
  if (form === null) return null;
  const has: Readonly<Record<string, boolean>> = {
    table: form.rows.length > 0,
    chart: form.chart !== null && form.chart.series.length > 0,
    pieces: form.items.length > 0,
    drawing: form.drawn.length > 0,
    picture: IMAGE.test((form.text ?? "").trim()),
  };
  return has[form.kind ?? ""] === true ? form.kind : null;
}

/** The line, its anchor taken off, that a new piece in place of `was` has; null where it still names `was`. */
function asNew(was: PieceNode, line: string, next: string, isPlace: boolean): string | null {
  const said = line.replace(/^\{\w+\}\s*/u, "");
  const name = nameOf(was);
  if (isPlace && new RegExp(`^${name}(?: ·|:|$)`, "u").test(said)) {
    const after = /^[^:]*:\s*(\S.*)$/u.exec(said)?.[1];
    if (after !== undefined) return `${name}: ${after}`;
    return /^\s*\|/u.test(next) && kindOf(was) === "words" ? `${name}: table` : null;
  }
  if (!/^(?:table|chart (?:bar|column|line|pie)|pieces|drawing|picture)\b/u.test(said)) return null;
  if (was.box === null || / x -?\d/u.test(said)) return said;
  const [head = said, ...rest] = said.split(/(?=:)/u);
  return `${head} · ${boxText(was.box)}${rest.join("")}`;
}

/** The agent's files with each such line a new piece's. */
export function kindsChanged(
  base: DeckBase,
  files: ReadonlyMap<string, string>,
  refused: ReadonlySet<string>,
): { readonly files: ReadonlyMap<string, string>; readonly noted: readonly Noted[] } {
  const out = new Map(files);
  const noted: Noted[] = [];
  const known = knownOf(base);
  const places = new Set(Object.values(base.layouts).flat());
  for (const [file, doc] of ownFiles(base, files, refused)) {
    const s = base.slides.find((x) => x.anchor === doc.head?.anchor);
    const text = files.get(file) ?? "";
    if (s === undefined || text === base.files[s.file]) continue;
    const old = new Map(parseSlide(base.files[s.file] ?? "", known, base.layouts).pieces.map((p) => [p.anchor, p] as const));
    let lines = text.split("\n");
    for (const p of doc.pieces) {
      const was = p.anchor === null ? undefined : old.get(p.anchor);
      if (was === undefined || takesWords(nameOf(was)) || anchorsUnder([p]).some((a) => a !== p.anchor)) continue;
      const line = asNew(was, lines[p.line - 1] ?? "", lines[p.line] ?? "", places.has(nameOf(was)));
      if (line === null) continue;
      const tried = lines.with(p.line - 1, line);
      const kind = wholeNew(parseSlide(tried.join("\n"), known, base.layouts).pieces.find((x) => x.line === p.line));
      if (kind === null || kind === kindOf(was)) continue;
      lines = tried;
      const is = kind === "pieces" ? "new pieces are" : `a new ${kind} is`;
      noted.push({ at: { file, line: p.line }, note: `{${p.anchor ?? ""}}'s line now names another kind of piece: ${is} written in its place, and {${p.anchor ?? ""}} goes with what it held` });
    }
    out.set(file, lines.join("\n"));
  }
  return { files: out, noted };
}
