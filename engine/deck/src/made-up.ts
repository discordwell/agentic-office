// The anchors of the agent's own making on a slide that stands. A line headed by an anchor a sign or two off one of the
// slide's that is on no line now, of the same kind, is that piece's, mistyped: it is read under its own. Any other such
// line that starts a piece is a new piece's, typed as the lines beside it stand, and its anchor is its name for the
// arrows of the same save (ao/deck parse.ts `called`); those made up before its paragraphs name nothing and are left
// out, and so are those before a paragraph or a row of a piece that stands (made-up-lines.ts, made-up-rows.ts). The receipt says how each was read.
import { parseSlide } from "@agentic-office/service/ao/deck";
import type { Noted } from "./change.ts";
import { knownOf, type DeckBase } from "./folder.ts";
import { linesMeant } from "./made-up-lines.ts";
import { rowsMeant } from "./made-up-rows.ts";
import { isNear, listed } from "./near-anchors.ts";

const LINE = /^\{([a-z0-9]+)\} (.*)$/u;
/** An anchor before the words of a line under a piece's. */
const UNDER = /^(\s+)\{([a-z0-9]+)\} /u;
/** What a piece's line says before its box: its name. */
const nameIn = (rest: string): string => rest.split(/ · |: /u)[0] ?? "";

/** The slide's pieces whose anchors are on no line of `text`, each with its name. */
function goneFrom(text: string, was: string, pieces: ReadonlySet<string>): Map<string, string> {
  const lines = was.split("\n").flatMap((l) => {
    const [, a = "", rest = ""] = LINE.exec(l) ?? [];
    return pieces.has(a) && !text.includes(`{${a}}`) ? [[a, nameIn(rest)] as const] : [];
  });
  return new Map(lines);
}

function fileRead(base: DeckBase, file: string, text: string): { readonly text: string; readonly noted: readonly Noted[] } {
  const head = /^\s*#\s*\{([a-z0-9]+)\}/u.exec(text)?.[1];
  const slide = base.slides.find((s) => s.anchor === head);
  if (slide === undefined) return { text, noted: [] };
  const known = knownOf(base);
  const gone = goneFrom(text, base.files[slide.file] ?? "", known.pieces);
  const noted: Noted[] = [];
  const lines = text.split("\n").map((l, i) => {
    const [, a = "", rest = ""] = LINE.exec(l) ?? [];
    if (a === "" || known.anchors?.has(a) === true) return l;
    const near = [...gone].filter(([g, name]) => isNear(g, a) && name === nameIn(rest)).map(([g]) => g);
    if (near.length !== 1) return l;
    noted.push({ at: { file, line: i + 1 }, note: `{${a}} is no anchor of this deck: read as {${near[0] ?? ""}}, which is on no other line` });
    return `{${near[0] ?? ""}} ${rest}`;
  });
  const rows = rowsMeant(file, lines, base.files[slide.file] ?? "", { pieces: known.pieces, anchors: known.anchors ?? new Set() });
  noted.push(...rows.noted);
  const named = parseSlide(rows.lines.join("\n"), known, base.layouts).pieces.filter((p) => p.called !== undefined);
  const under = (n: number): boolean => named.some((p) => n > p.line && n <= p.last);
  const own = rows.lines.map((l, i) => (under(i + 1) ? l.replace(UNDER, (m, gap: string, a: string) => (known.anchors?.has(a) === true ? m : gap)) : l));
  const paras = linesMeant(file, own, base.files[slide.file] ?? "", known.anchors ?? new Set());
  noted.push(...paras.noted);
  const names = named.map((p) => `{${p.called ?? ""}}`);
  const said =
    names.length === 1
      ? `${names[0] ?? ""} is no anchor of this deck: read as the name of a new piece, which gets an anchor of its own`
      : `${listed(names)} are no anchors of this deck: read as the names of new pieces, which get anchors of their own`;
  if (names.length > 0) noted.push({ at: { file, line: named[0]?.line ?? null }, note: said });
  return { text: paras.lines.join("\n"), noted };
}

export function anchorsMeant(
  base: DeckBase,
  files: ReadonlyMap<string, string>,
): { readonly files: ReadonlyMap<string, string>; readonly noted: readonly Noted[] } {
  const read = [...files].map(([file, text]) =>
    [file, file.startsWith("slides/") && text !== base.files[file] ? fileRead(base, file, text) : { text, noted: [] }] as const,
  );
  return { files: new Map(read.map(([file, x]) => [file, x.text])), noted: read.flatMap(([, x]) => x.noted) };
}
