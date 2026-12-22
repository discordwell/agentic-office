// The lines of a piece the save's next pass copies onto a slide this one added (whole-copy.ts copiesLater), as they stand
// in the folder in between. They were typed as the folder showed the piece before the save, and a slide added can change
// what a line leaves unsaid, the colours deck.md calls usual, so each line the save keeps for the next pass gets the
// anchor of the piece's own and the facts it left alone as the new layout shows them there: else the next pass reads
// them as asked and takes the copy's fill off. A line of a piece the same save changes stays as it was typed.
import { allPieces, parseSlide } from "@agentic-office/service/ao/deck";
import type { Problem } from "./change.ts";
import { knownOf, type DeckBase } from "./folder.ts";
import { keptPieceLine } from "./kept-line.ts";
import { anchoredAs, blockOf } from "./like-lines.ts";

const anchorOf = (line: string): string => /^\s*\{([a-z0-9]+)\}/u.exec(line)?.[1] ?? "";

/** The lines of `anchor`'s piece on its slide as `base` laid it out. */
function linesOf(base: DeckBase, anchor: string): { readonly file: string; readonly lines: string[] } | undefined {
  const slide = base.slides.find((s) => (base.files[s.file] ?? "").includes(`{${anchor}} `));
  const text = base.files[slide?.file ?? ""] ?? "";
  const p = allPieces(parseSlide(text, knownOf(base), base.layouts).pieces).find((x) => x.anchor === anchor);
  return slide === undefined || p === undefined
    ? undefined
    : { file: slide.file, lines: blockOf(text.split("\n").slice(p.line - 1, p.last)) };
}

/** The base's files before the save and after this pass, and the agent's. */
export interface LaterCtx {
  readonly base: DeckBase;
  readonly now: DeckBase;
  readonly agent: ReadonlyMap<string, string>;
  /** The folder's file of the slide a problem's line stands on now, and its text. */
  readonly fileOf: (q: Problem) => string | undefined;
  readonly textOf: (file: string) => string | undefined;
}

/** Those slides' files with such lines, for each problem of `later` that names the piece its lines are a copy `of`. */
export function laterLines(c: LaterCtx, later: readonly Problem[]): Map<string, string> {
  const out = new Map<string, string>();
  for (const q of later) {
    const file = c.fileOf(q);
    const text = file === undefined ? undefined : (out.get(file) ?? c.textOf(file));
    const [was, is] = [linesOf(c.base, q.of ?? ""), linesOf(c.now, q.of ?? "")];
    if (file === undefined || text === undefined || was === undefined || is === undefined) continue;
    const typed = (c.agent.get(q.at.file) ?? "").split("\n").filter((_, i) => q.at.lines?.includes(i + 1) === true);
    const own = c.agent.get(was.file) ?? "";
    const [old, fresh] = [was.lines, is.lines].map((ls) => new Map(ls.map((l) => [anchorOf(l), l] as const)));
    const lines = anchoredAs(blockOf(typed), was.lines).map((l) => {
      const [o, f] = [old?.get(anchorOf(l)), fresh?.get(anchorOf(l))];
      if (o === undefined || f === undefined || (own.includes(`{${anchorOf(l)}}`) && !own.split("\n").includes(o))) return l;
      return keptPieceLine(o, l, f);
    });
    out.set(file, text.replace(typed.join("\n"), () => lines.join("\n")));
  }
  return out;
}
