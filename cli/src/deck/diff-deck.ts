// The whole folder compared with the base: deck.md's properties, each slide file that stays (diff-slide.ts), slides
// deleted, moved, hidden or put in another section, and new slide files (new-slide.ts). The files' name order is the
// deck's order; each file's head line names its slide.
import {
  allPieces,
  FOOTER_KEY,
  lineTail,
  parseSlide,
  plainOf,
  PROPS,
  SIZE_KEY,
  sizeOf,
  withoutRepeats,
  type SlideDoc,
} from "@agentic-office/service/ao/deck";
import { change, q, sameInch, type Change, type Problem } from "./change.ts";
import { keptInOrder } from "./diff-paras.ts";
import { themeChanges } from "./diff-theme.ts";
import { parasOf, slideChanges, titleIn } from "./diff-slide.ts";
import { knownOf, type DeckBase, type SlideBase } from "./folder.ts";
import { newSlide, newToken } from "./new-slide.ts";
import { copyChange } from "./copy.ts";
import { landings, sectionOps, type Placed } from "./sections.ts";

export interface FolderDiff {
  readonly changes: readonly Change[];
  readonly problems: readonly Problem[];
  /** Slides the folder deletes, by anchor: no other op names them. */
  readonly deleted: ReadonlySet<string>;
  /** Each new slide's file, in the deck's order. */
  readonly added: readonly string[];
}

interface Now {
  readonly file: string;
  readonly doc: SlideDoc;
  /** The base slide the file holds, or null for a new slide. */
  readonly slide: SlideBase | null;
  /** For a second file of a slide: the slide it copies. */
  readonly copyOf: SlideBase | null;
}

/** deck.md's line of a text piece's usual colours (departs.ts), which a piece line that names none has. */
const USUAL = /^A text piece's words are (.+), unless its line names other colours\.$/mu;

/** A line of deck.md a save reads: the slide size, the three properties and the footer. */
const PROP_LINE = /^(title|author|language|slide size|footer):/u;

/** deck.md's lines other than its properties, which a save does not read: each changed one named. */
function readOnlyLines(base: string, now: string | undefined, problems: Problem[]): void {
  if (now === undefined) return;
  const other = (t: string): string[] => t.split("\n").filter((l) => !PROP_LINE.test(l));
  const had = new Set(other(base));
  const line = now.split("\n").findIndex((l) => !PROP_LINE.test(l) && !had.has(l));
  if (line >= 0)
    problems.push({
      at: { file: "deck.md", line: line + 1 },
      why: "deck.md's slide list is read only: change a slide in its own file in slides/, move it by renaming that file, and its section on its file's first line",
    });
}

const readProps = (t: string): Map<string, string> =>
  new Map(
    t.split("\n").flatMap((l) => {
      const m = /^(title|author|language|slide size|footer): ?(.*)$/u.exec(l);
      return m === null ? [] : [[m[1] ?? "", lineTail(m[2] ?? "")] as const];
    }),
  );

/** A changed slide size line: the deck's new size, which the masters and layouts follow. */
function sizeChange(base: string, now: string | undefined, problems: Problem[]): Change[] {
  if (now === undefined) return [];
  const [was, is] = [readProps(base).get(SIZE_KEY), readProps(now).get(SIZE_KEY)];
  if (is === undefined || is === was) return [];
  const at = {
    file: "deck.md",
    line: now.split("\n").findIndex((l) => l.startsWith(`${SIZE_KEY}:`)) + 1,
  };
  const [b, n] = [sizeOf(was ?? ""), sizeOf(is)];
  if (n === null) {
    problems.push({
      at,
      why: `${q(is)} is no slide size: write its width and height in inches, as \`${SIZE_KEY}: ${was ?? ""}\` did`,
    });
    return [];
  }
  if (b !== null && sameInch(b.w, n.w) && sameInch(b.h, n.h)) return [];
  const what = `slide size set to ${n.w.toFixed(2)} × ${n.h.toFixed(2)} in`;
  return [change(at, what, "deck.style", { file: { size: { w: n.w, h: n.h } } }, [], null)];
}

function propChanges(base: string, now: string | undefined, problems: Problem[]): Change[] {
  if (now === undefined) return [];
  const [b, n] = [readProps(base), readProps(now)];
  const changed = (k: string): string | undefined => {
    const v = n.get(k);
    return v !== undefined && v !== (b.get(k) ?? "") ? plainOf(v) : undefined;
  };
  const lineOf = (k: string): number => now.split("\n").findIndex((l) => l.startsWith(`${k}:`)) + 1;
  const file: Record<string, string> = {};
  for (const k of PROPS) {
    const v = changed(k);
    if (v !== undefined) file[k] = v;
  }
  const keys = Object.keys(file);
  const out =
    keys.length === 0
      ? []
      : [
          change(
            { file: "deck.md", line: lineOf(keys[0] ?? "") },
            keys.map((k) => `${k} set to "${file[k] ?? ""}"`).join(", "),
            "deck.style",
            { file },
            [],
            null,
          ),
        ];
  // The footer is an op of its own, so a deck with no place for one refuses its line alone.
  const footer = changed(FOOTER_KEY);
  const at = { file: "deck.md", line: lineOf(FOOTER_KEY) };
  if (footer === "")
    problems.push({
      at,
      why: "a save writes a footer's words, and takes none away: delete a slide's footer line in its file to take its footer out",
    });
  else if (footer !== undefined)
    out.push(change(at, `footer set to "${footer}"`, "deck.style", { file: { footer } }, [], null));
  return out;
}

/** The footer deck.md's line sets in this save, as the line writes it; null when it sets none. */
function footerSet(base: string, now: string | undefined): string | null {
  const is = now === undefined ? undefined : readProps(now).get(FOOTER_KEY);
  const was = readProps(base).get(FOOTER_KEY) ?? "";
  return is === undefined || is === "" || is === was ? null : is;
}

/**
 * A slide as the save's word edits find it once deck.md's footer is written (its op goes before them): each footer of
 * one paragraph whose line the save changes holds the footer's words, so a line that says them is no change of its
 * own, and other words replace them. A footer line left as it was stays out of the save.
 */
function withFooter(base: SlideDoc, now: SlideDoc, footer: string): SlideDoc {
  const said = new Map(now.pieces.map((p) => [p.anchor, p.text] as const));
  return {
    ...base,
    pieces: base.pieces.map((p) =>
      /^footer\b/u.test(p.label) && p.text !== null && (said.get(p.anchor) ?? p.text) !== p.text
        ? { ...p, text: footer }
        : p,
    ),
  };
}

/** The slide files now, in name order, each with the base slide its head names. */
function slidesNow(base: DeckBase, files: ReadonlyMap<string, string>, problems: Problem[]): Now[] {
  const known = knownOf(base);
  const byAnchor = new Map(base.slides.map((s) => [s.anchor, s] as const));
  const seen = new Set<string>();
  const out: Now[] = [];
  for (const file of [...files.keys()].filter((f) => f.startsWith("slides/")).sort()) {
    const text = files.get(file) ?? "";
    const was = base.slides.find((s) => s.file === file);
    // A slide's file emptied but not deleted, as a script that opened it and failed leaves it: the slide stays as it was.
    if (text.trim() === "" && was !== undefined) {
      problems.push({
        at: { file, line: null },
        why: `the file is empty, so slide {${was.anchor}} stays as it was: to delete the slide, delete its file; else write its lines`,
      });
      seen.add(was.anchor);
      const doc = parseSlide(base.files[file] ?? "", known, base.layouts);
      out.push({ file, doc, slide: was, copyOf: null });
      continue;
    }
    const doc = parseSlide(text, known, base.layouts);
    const a = doc.head?.anchor ?? null;
    const slide = a === null ? null : (byAnchor.get(a) ?? null);
    if (a !== null && slide === null) {
      problems.push({
        at: { file, line: 1 },
        why: `{${a}} is no slide of this deck: a new slide's head line has no anchor`,
      });
      continue;
    }
    // A second file of one slide is a copy of it (copy.ts).
    const copy = a !== null && seen.has(a);
    if (a !== null) seen.add(a);
    out.push({ file, doc, slide: copy ? null : slide, copyOf: copy ? slide : null });
  }
  return out;
}

const titleOf = (s: SlideBase): string => s.title ?? "untitled";

/** A base slide's file, parsed. */
type WasOf = (s: SlideBase) => SlideDoc | undefined;

/** Moves of the slides that stay, each after the slide before it in the new order; then adds, in order. */
function orderOps(base: DeckBase, now: readonly Now[], wasOf: WasOf): Change[] {
  const index = new Map(base.slides.map((s, i) => [s.anchor, i] as const));
  const staying = now.filter((x) => x.slide !== null);
  const kept = keptInOrder(staying.map((x) => index.get(x.slide?.anchor ?? "") ?? 0));
  const out: Change[] = [];
  staying.forEach((x, i) => {
    if (kept.has(i) || x.slide === null) return;
    const prev = staying[i - 1]?.slide?.anchor ?? "start";
    const op = {
      move: x.slide.anchor,
      expect: titleIn(x.doc, wasOf(x.slide), x.slide.title),
      after: prev,
    };
    out.push(
      change(
        { file: x.file, line: 1 },
        `slide {${x.slide.anchor}} moved ${prev === "start" ? "to the start" : `after {${prev}}`}`,
        "deck.slides",
        op,
        [x.slide.anchor],
        x.slide.anchor,
      ),
    );
  });
  return out;
}

function hides(now: readonly Now[], wasOf: WasOf): Change[] {
  return now.flatMap((x) => {
    const s = x.slide;
    const hidden = x.doc.head?.hidden ?? false;
    if (s === null || hidden === s.hidden) return [];
    const verb = hidden ? "hide" : "unhide";
    return [
      change(
        { file: x.file, line: 1 },
        `slide {${s.anchor}} ${hidden ? "hidden" : "shown again"}`,
        "deck.slides",
        { [verb]: s.anchor, expect: titleIn(x.doc, wasOf(s), s.title) },
        [s.anchor],
        s.anchor,
      ),
    ];
  });
}

export function folderDiff(base: DeckBase, files: ReadonlyMap<string, string>): FolderDiff {
  const problems: Problem[] = [];
  const known = knownOf(base);
  const baseDocs = new Map(
    base.slides.map(
      (s) =>
        [s.file, { slide: s.anchor, doc: parseSlide(base.files[s.file] ?? "", known) }] as const,
    ),
  );
  const now = withoutRepeats(slidesNow(base, files, problems));
  const kept = new Set(now.flatMap((x) => (x.slide === null ? [] : [x.slide.anchor])));
  const deleted = new Set(base.slides.filter((s) => !kept.has(s.anchor)).map((s) => s.anchor));
  const staying = now.filter((x) => x.slide !== null);
  const piecesNow = new Map(
    staying.flatMap((x) =>
      allPieces(x.doc.pieces).flatMap((p) =>
        p.anchor === null ? [] : [[p.anchor, x.file] as const],
      ),
    ),
  );
  // A piece's line not read keeps the paragraphs it holds, its own anchor's too: its refusal names them (diff-slide.ts).
  const present = new Set(
    staying.flatMap((x) => {
      const strays = x.doc.strays.flatMap((s) => (s.piece === undefined ? [] : [s.piece]));
      return [
        ...allPieces([...x.doc.pieces, ...strays]).flatMap((p) => p.paras),
        ...strays,
        ...(x.doc.notes?.paras ?? []),
      ].flatMap((p) => (p.anchor === null ? [] : [p.anchor]));
    }),
  );
  const paras = parasOf(baseDocs);
  const gone = new Set(
    [...paras.keys()].filter((a) => !present.has(a) && !deleted.has(paras.get(a)?.slide ?? "")),
  );
  const names = new Map(base.names);
  const members = new Set(
    [...baseDocs.values()].flatMap((d) =>
      allPieces(d.doc.pieces).flatMap((p) => p.members.map((m) => m.anchor ?? "")),
    ),
  );
  const deckMd = base.files["deck.md"] ?? "";
  const usual = USUAL.exec(deckMd)?.[1];
  const changes: Change[] = [
    ...propChanges(deckMd, files.get("deck.md"), problems),
    ...sizeChange(deckMd, files.get("deck.md"), problems),
    ...themeChanges(base.files["theme.md"] ?? "", files.get("theme.md"), problems),
  ];
  readOnlyLines(base.files["deck.md"] ?? "", files.get("deck.md"), problems);
  const footer = footerSet(deckMd, files.get("deck.md"));
  for (const x of staying) {
    const s = x.slide;
    const b = s === null ? undefined : baseDocs.get(s.file);
    if (s === null || b === undefined) continue;
    const ctx = {
      file: x.file,
      slide: s.anchor,
      names,
      paras,
      gone,
      members,
      piecesNow,
      title: s.title,
      layouts: base.layouts,
      usual: usual === undefined ? null : `words ${usual}`,
    };
    const was = footer === null ? b.doc : withFooter(b.doc, x.doc, footer);
    changes.push(...slideChanges(ctx, was, x.doc, problems));
  }
  for (const s of base.slides.filter((x) => deleted.has(x.anchor)))
    changes.push(
      change(
        { file: s.file, line: null },
        `slide {${s.anchor}} deleted: ${titleOf(s)}`,
        "deck.slides",
        { delete: s.anchor, expect: titleOf(s), links: "remove" },
        [s.anchor],
        s.anchor,
      ),
    );
  const wasOf: WasOf = (s) => baseDocs.get(s.file)?.doc;
  const moves = orderOps(base, now, wasOf);
  changes.push(...moves, ...hides(now, wasOf));
  const added = new Map<string, string>();
  now.forEach((x, i) => {
    if (x.slide !== null) return;
    const prev = now[i - 1];
    const after =
      prev === undefined
        ? { after: "start" }
        : prev.slide === null
          ? {}
          : { after: prev.slide.anchor };
    const of = x.copyOf;
    // The duplicate copies the slide as the base holds it, before the save's other ops (send.ts), as the copy's file
    // was: the copy's own changes then go onto the new slide in the save's second pass (copies.ts).
    const original = of === null ? undefined : baseDocs.get(of.file)?.doc;
    if (of !== null && original !== undefined) {
      const title = titleIn(original, original, of.title);
      const dup = copyChange(x.file, { anchor: of.anchor, title }, original, x.doc);
      changes.push({
        ...dup,
        op: { ...dup.op, ...("after" in after && after.after !== "start" ? after : {}) },
      });
      added.set(x.file, titleIn(x.doc, original, of.title));
      return;
    }
    const made = newSlide(x.file, x.doc, base, problems);
    if (made.add === null) return;
    changes.push({ ...made.add, op: { ...made.add.op, ...after } }, ...made.follow);
    added.set(x.file, made.title);
  });
  const moved = new Set(moves.flatMap((m) => m.anchors));
  const placed = now.flatMap((x): Placed[] => {
    const s = x.slide;
    const head = x.doc.head?.section ?? null;
    if (s !== null)
      return [
        {
          file: x.file,
          ref: s.anchor,
          title: titleIn(x.doc, wasOf(s), s.title),
          head,
          base: s.section,
          isNew: false,
          moved: moved.has(s.anchor),
        },
      ];
    const title = added.get(x.file);
    return title === undefined
      ? []
      : [
          {
            file: x.file,
            ref: newToken(x.file),
            title,
            head,
            base: null,
            isNew: true,
            moved: false,
          },
        ];
  });
  const baseNames = base.slides.flatMap((s) => (s.section === null ? [] : [s.section]));
  // A moved slide whose head names the section beside where it lands goes into that section with its move.
  const land = landings(placed);
  const landed = changes.map((c) => {
    const s = typeof c.op.move === "string" ? land.get(c.op.move) : undefined;
    return s === undefined || c.tool !== "deck.slides" ? c : { ...c, op: { ...c.op, section: s } };
  });
  landed.push(...sectionOps(baseNames, placed));
  return { changes: landed, problems, deleted, added: [...added.keys()] };
}
