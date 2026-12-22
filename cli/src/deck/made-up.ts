// The anchors of the agent's own making on a slide that stands. A line headed by an anchor a sign or two off one of the
// slide's that is on no line now, of the same kind, is that piece's, mistyped: it is read under its own. Any other such
// line that starts a piece is a new piece's, typed as the lines beside it stand, and its anchor is its name for the
// arrows of the same save (ao/deck parse.ts `called`). The receipt says how each was read.
import { parseSlide } from "@agentic-office/service/ao/deck";
import type { Noted } from "./change.ts";
import { knownOf, type DeckBase } from "./folder.ts";

const LINE = /^\{([a-z0-9]+)\} (.*)$/u;
/** What a piece's line says before its box: its name. */
const nameIn = (rest: string): string => rest.split(/ · |: /u)[0] ?? "";

/** Whether two anchors differ in one sign or two, or one has a sign more. */
function isNear(a: string, b: string): boolean {
  if (a.length === b.length) return [...a].filter((c, i) => c !== b[i]).length <= 2;
  const [long, short] = a.length > b.length ? [a, b] : [b, a];
  return long.length === short.length + 1 && [...long].some((_, i) => long.slice(0, i) + long.slice(i + 1) === short);
}

/** The slide's pieces whose anchors are on no line of `text`, each with its name. */
function goneFrom(text: string, was: string, pieces: ReadonlySet<string>): Map<string, string> {
  const lines = was.split("\n").flatMap((l) => {
    const [, a = "", rest = ""] = LINE.exec(l) ?? [];
    return pieces.has(a) && !text.includes(`{${a}}`) ? [[a, nameIn(rest)] as const] : [];
  });
  return new Map(lines);
}

const listed = (names: readonly string[]): string =>
  names.length < 2 ? names.join("") : `${names.slice(0, -1).join(", ")} and ${names.at(-1) ?? ""}`;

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
  const read = lines.join("\n");
  const named = parseSlide(read, known, base.layouts).pieces.filter((p) => p.called !== undefined);
  const names = named.map((p) => `{${p.called ?? ""}}`);
  const said =
    names.length === 1
      ? `${names[0] ?? ""} is no anchor of this deck: read as the name of a new piece, which gets an anchor of its own`
      : `${listed(names)} are no anchors of this deck: read as the names of new pieces, which get anchors of their own`;
  return { text: read, noted: names.length === 0 ? noted : [...noted, { at: { file, line: named[0]?.line ?? null }, note: said }] };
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
