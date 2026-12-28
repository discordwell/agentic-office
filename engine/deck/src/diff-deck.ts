// The whole folder compared with the base: deck.md's properties, each slide file that stays (diff-slide.ts), slides
// deleted, moved, hidden or put in another section, and new slide files (new-slide.ts). The files' name order is the
// deck's order; each file's head line names its slide.
import { allPieces, parseSlide, type PieceNode, type SlideDoc } from "@agentic-office/service/ao/deck";
import { groupsAbove } from "./box-move.ts";
import { waitingForCopies } from "./cut-later.ts";
import { change, q, type Change, type Problem } from "./change.ts";
import { keptInOrder, parasOf } from "./diff-paras.ts";
import { cellsOf, cellsUnder } from "./diff-table.ts";
import { codedColumns } from "./states.ts";
import { footerWords, footSet, footerSet, propChanges, readOnlyLines, sizeChange, withFooter } from "./diff-props.ts";
import { masterChanges } from "./diff-master.ts";
import { themeChanges } from "./diff-theme.ts";
import { slideChanges, titleIn } from "./diff-slide.ts";
import { knownOf, type DeckBase, type SlideBase } from "./folder.ts";
import { slidesNow, type Now } from "./slides-now.ts";
import { asAdded, isFoot, newSlideGets, shownOn, type InOrder } from "./comes.ts";
import { MASTER_MD } from "./master-text.ts";
import { numberSaid } from "./new-slide-said.ts";
import { newSlide, newToken } from "./new-slide.ts";
import { namedFor } from "./heads.ts";
import { unitsOf } from "./waits.ts";
import { copyChange } from "./copy.ts";
import { kindsHeld } from "./kinds.ts";
import type { CopiedCells, CopiedPieces } from "./repeats.ts";
import { waitingElsewhere, type Staying } from "./replaces.ts";
import { flagsShown, headWhys, hidingIn } from "./line-says.ts";
import { flagsHome } from "./put-back.ts";
import { landings, sectionOps, splitOf, unsplit, type Placed } from "./sections.ts";
import { elsewhere, homesOf } from "./elsewhere.ts";
import { groundChange, mediaIn } from "./ground.ts";
import { shapeLooks } from "./shape-looks.ts";
import { lookChange } from "./starter-look.ts";
import { standsAfter } from "./stands-after.ts";
import { headsOf, stillTyped } from "./still-typed.ts";
import { rowsUnread } from "./chart-said.ts";
import { copiesLater, sourcesOf } from "./whole-copy.ts";

export interface FolderDiff {
  readonly changes: readonly Change[];
  readonly problems: readonly Problem[];
  /** The lines that leave out colours their pieces keep: no fault (change.ts `stays`). */
  readonly stays: readonly Problem[];
  /** Slides the folder deletes, by anchor: no other op names them. */
  readonly deleted: ReadonlySet<string>;
  /** Each new slide's file, in the deck's order. */
  readonly added: readonly string[];
}

/** deck.md's line of a text piece's usual colours (departs.ts), which a piece line that names none has. */
const USUAL = /^A text piece's words are (.+?)(, its own fill)?, unless its line names other colours\.$/mu;

/**
 * What deck.md says is drawn behind a text piece's words where the piece has no fill of its own: the usual colours'
 * `on`, or null where the pieces that have them are each filled with it, so nothing says what is behind a new one.
 */
function behindOf(deckMd: string): string | null {
  const m = USUAL.exec(deckMd);
  return m === null || m[2] !== undefined ? null : (/ on (\S+)/u.exec(m[1] ?? "")?.[1] ?? null);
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

function grounds(base: DeckBase, now: readonly Now[], wasOf: WasOf, problems: Problem[]): Change[] {
  const media = mediaIn(base.files);
  return now.flatMap((x) => {
    const s = x.slide;
    if (s === null || x.doc.head === null) return [];
    const at = { file: x.file, slide: s.anchor, expect: titleIn(x.doc, wasOf(s), s.title), media };
    return groundChange(at, wasOf(s)?.head?.background ?? null, x.doc.head.background, problems);
  });
}

/** `asks`: the save writes a change, so a problem said only where it asks nothing else (change.ts `alone`) is not said. */
const sorted = (problems: readonly Problem[], asks: boolean): Pick<FolderDiff, "problems" | "stays"> => {
  const quiet = asks || problems.some((q) => q.kept !== true && q.alone !== true);
  return {
    problems: problems.filter((q) => q.kept !== true && !(quiet && q.alone === true)),
    stays: problems.filter((q) => q.kept === true),
  };
};

/**
 * `refused`: why each file refused whole is (heads.ts); `copied`: the cells its new cells copy, `pieces` the pieces
 * its new pieces' lines are copied from (repeats.ts); `later`: a save's later pass, which goes on from what the one
 * before it wrote, `copies` the slides that one copied.
 */
export function folderDiff(
  base: DeckBase,
  files: ReadonlyMap<string, string>,
  refused: ReadonlyMap<string, string> = new Map(),
  copied: CopiedCells = new Map(),
  later = false,
  pieces: CopiedPieces = new Map(),
  copies?: ReadonlySet<string>,
  onlyAsked = false,
): FolderDiff {
  const problems: Problem[] = [];
  const known = knownOf(base, files.get("deck.md"));
  const baseDocs = new Map(
    base.slides.map(
      (s) =>
        [s.file, { slide: s.anchor, doc: parseSlide(base.files[s.file] ?? "", known) }] as const,
    ),
  );
  const read = slidesNow(base, files, refused, problems, copies, onlyAsked);
  problems.push(...rowsUnread(base, files));
  // A refused file of no slide's makes none; what stands on it still stands.
  const now = read.filter((x) => x.slide !== null || !x.refused);
  const kept = new Set(now.flatMap((x) => (x.slide === null ? [] : [x.slide.anchor])));
  const deleted = new Set(base.slides.filter((s) => !kept.has(s.anchor)).map((s) => s.anchor));
  const staying = now.filter((x) => x.slide !== null);
  const shown = base.slides.flatMap((slide) => {
    const d = baseDocs.get(slide.file);
    return d === undefined ? [] : [{ slide, doc: d.doc }];
  });
  const homes = homesOf(shown, deleted, base.layouts);
  const sources = sourcesOf(shown, base.files, base.layouts);
  // Another slide's pieces whose lines stand on a new or a copied slide's file.
  const onNew = new Set(
    read.flatMap((x) =>
      x.slide !== null
        ? []
        : allPieces(x.doc.pieces).flatMap((p) => {
            const home = p.anchor === null ? undefined : homes.get(p.anchor);
            return p.anchor === null || home === undefined || home.slide.anchor === x.copyOf?.anchor ? [] : [p.anchor];
          }),
    ),
  );
  const baseHeads = headsOf(Object.values(base.files));
  const typed = staying.map((x) => [x.file, stillTyped(baseHeads, files.get(x.file) ?? "", x.doc)] as const);
  const piecesNow = new Map([
    ...typed.flatMap(([file, as]) => as.map((a) => [a, file] as const)),
    ...staying.flatMap((x) =>
      allPieces(x.doc.pieces).flatMap((p) => (p.anchor === null ? [] : [[p.anchor, x.file] as const])),
    ),
  ]);
  // A piece's line not read keeps the paragraphs it holds, its own anchor's too: its refusal names them (diff-slide.ts).
  // A paragraph's line under a new piece's line is moved there: it is gone where it was, and its deletion waits for the
  // new piece, which holds its words (replaces.ts). A new placeholder's line is not a move: a slide's title written
  // again over its old paragraph line is named as the slide's own (placeholders.ts).
  const isNew = (p: PieceNode): boolean =>
    p.kind !== "placeholder" && (p.anchor === null || !known.pieces.has(p.anchor));
  const present = new Set([
    ...typed.flatMap(([, as]) => as),
    ...staying.flatMap((x) => {
      const strays = x.doc.strays.flatMap((s) => (s.piece === undefined ? [] : [s.piece]));
      return [
        ...allPieces(x.doc.pieces).flatMap((p) => (isNew(p) ? [] : p.paras)),
        ...allPieces(strays).flatMap((p) => p.paras),
        ...strays,
        ...(x.doc.notes?.paras ?? []),
      ].flatMap((p) => (p.anchor === null ? [] : [p.anchor]));
    }),
  ]);
  const cells = cellsOf([...baseDocs].map(([file, d]) => ({ file, doc: d.doc })));
  const cellsNow = cellsUnder(read.map((x) => x.doc));
  // A table deleted from a slide that stays is gone before the rows of others are written, a deleted slide's is not.
  const coded = codedColumns([...baseDocs].map(([file, d]) => ({ file, doc: d.doc }))).filter((x) =>
    x.cells.some((y) => piecesNow.has(y.of?.table ?? "") || deleted.has(baseDocs.get(y.of?.file ?? "")?.slide ?? "")),
  );
  const paras = parasOf(baseDocs, known.bullets);
  const gone = new Set(
    [...paras.keys()].filter((a) => !present.has(a) && !deleted.has(paras.get(a)?.slide ?? "")),
  );
  const names = new Map(base.names);
  const members = new Map([...baseDocs.values()].flatMap((d) => groupsAbove(d.doc.pieces)));
  const held = kindsHeld([...baseDocs].map(([file, d]) => [file, d.doc] as const));
  const deckMd = base.files["deck.md"] ?? "";
  const usual = USUAL.exec(deckMd)?.[1];
  const behind = behindOf(deckMd);
  const looks = shapeLooks([...baseDocs.values()].map((d) => d.doc), usual === undefined || behind !== null ? null : `words ${usual}`, base.files["theme.md"] ?? "", known.bullets);
  const masterMd = base.files[MASTER_MD] ?? "";
  const themed = themeChanges(base.files["theme.md"] ?? "", files.get("theme.md"), masterMd, problems);
  const changes: Change[] = [
    ...propChanges(deckMd, files.get("deck.md"), problems),
    ...sizeChange(deckMd, files.get("deck.md"), problems),
    ...lookChange(deckMd, files.get("deck.md"), themed, problems),
    ...themed,
    ...masterChanges(base.masters, masterMd, files.get(MASTER_MD), known.size, problems),
  ];
  const titled = staying.flatMap(({ slide: s, doc }) =>
    s === null ? [] : [{ file: s.file, was: s.title, now: titleIn(doc, baseDocs.get(s.file)?.doc, s.title) }],
  );
  const heads = now.map((x) => x.doc.head?.section ?? null);
  readOnlyLines(deckMd, files.get("deck.md"), { titled, heads, master: masterMd }, problems);
  const footer = footerSet(deckMd, files.get("deck.md"));
  const footerNow = footerWords(deckMd, files.get("deck.md"));
  const foot = footSet(deckMd, files.get("deck.md"));
  const sides: Staying[] = [];
  const flags = flagsShown(Object.values(base.files));
  const hiding = hidingIn(base.files["theme.md"] ?? "");
  for (const x of staying) {
    const s = x.slide;
    const b = s === null ? undefined : baseDocs.get(s.file);
    if (s === null || b === undefined || x.refused) continue;
    const ctx = {
      file: x.file,
      slide: s.anchor,
      names,
      paras,
      gone,
      size: known.size ?? null,
      members,
      cells,
      cellsNow,
      copied,
      coded: onlyAsked ? [] : coded,
      onlyAsked,
      ...{ piecesNow, typed: new Set(typed.flatMap(([, as]) => as)) },
      onNew,
      homes,
      lines: (files.get(x.file) ?? "").split("\n"),
      ...{ pieces, sources, standing: x.doc.pieces },
      title: s.title,
      layouts: base.layouts,
      footers: base.footers,
      held,
      usual: usual === undefined ? null : `words ${usual}`,
      usualBacks: base.usualBacks,
      behind,
      looks,
      grounds: base.grounds,
      filled: base.filled === null ? null : new Set(base.filled),
      flags,
      footer: footerNow,
    };
    const head = { file: x.file, place: now.indexOf(x) + 1, renamed: x.file !== s.file, hiding: { layout: x.doc.head?.layout ?? null, all: hiding } };
    if (b.doc.head !== null && x.doc.head !== null) problems.push(...headWhys(head, b.doc.head, x.doc.head));
    const was = footer === null ? b.doc : withFooter(b.doc, x.doc, footer);
    const is = flagsHome(was, x.doc);
    changes.push(...slideChanges(ctx, was, is, problems));
    sides.push({ file: x.file, base: was, now: is });
  }
  // A deleted slide waits for the lines that hold its anchors on other files, and for a new slide written in its file.
  const standing = new Set([...read.flatMap((x) => unitsOf(x.doc)), ...pieces.values()]);
  for (const s of base.slides.filter((x) => deleted.has(x.anchor))) {
    const was = baseDocs.get(s.file)?.doc;
    const away = [
      ...([...files.keys()].some((f) => namedFor(base, f) === s) ? [s.anchor] : []),
      ...(was === undefined ? [] : unitsOf(was).filter((a) => standing.has(a))),
    ];
    changes.push({
      ...change(
        { file: s.file, line: null },
        `slide {${s.anchor}} deleted: ${titleOf(s)}`,
        "deck.slides",
        { delete: s.anchor, expect: titleOf(s), links: "remove" },
        [s.anchor],
        s.anchor,
      ),
      ...(away.length > 0 ? { waits: away } : {}),
    });
  }
  const wasOf: WasOf = (s) => baseDocs.get(s.file)?.doc;
  const moves = orderOps(base, now, wasOf);
  changes.push(...moves, ...hides(now, wasOf), ...grounds(base, now, wasOf, problems));
  const added = new Map<string, string>();
  // Each slide's number, date and footer as the save's adds find them, a new slide's as it gets them (comes.ts).
  const shownAs = (s: SlideBase, x?: { readonly doc: SlideDoc }): InOrder => {
    const was = baseDocs.get(s.file)?.doc;
    return { layout: s.layout, shows: was === undefined ? null : shownOn(was, x?.doc ?? was, footer), added: false };
  };
  const { order, at } = asAdded(base.slides, now, deleted, shownAs);
  now.forEach((x, i) => {
    if (x.slide !== null) return;
    const prev = now[i - 1];
    const stands = standsAfter(now, i);
    const of = x.copyOf;
    // The duplicate copies the slide as the base holds it, before the save's other ops (send.ts), as the copy's file
    // was: the copy's own changes then go onto the new slide in the save's second pass (copies.ts).
    const original = of === null ? undefined : baseDocs.get(of.file)?.doc;
    if (of !== null && original !== undefined) {
      order[at[i] ?? i] = { layout: of.layout, shows: shownOn(original, x.doc, footer), added: true };
      const title = titleIn(original, original, of.title);
      changes.push({ ...copyChange(x.file, { anchor: of.anchor, title }, original, x.doc), stands });
      added.set(x.file, titleIn(x.doc, original, of.title));
      // Its lines of other slides' pieces hold those pieces' slides here; its second pass says them (verbs.ts). Another
      // slide's number holds none (foot-lines.ts).
      elsewhere(x.file, of.anchor, { ...x.doc, pieces: x.doc.pieces.filter((p) => !isFoot(p)) }, homes, problems);
      return;
    }
    const from = problems.length;
    const layout = x.doc.head?.layout ?? "";
    const gets = newSlideGets(order, at[i] ?? i, layout, base, foot, footerNow);
    // A slide put among others is placed by its file's name alone: the receipt says after which slide it went.
    const before = prev?.slide === null ? added.get(prev.file) : undefined;
    const put =
      now[i + 1] === undefined
        ? ""
        : prev === undefined
          ? ", at the start"
          : prev.slide !== null
            ? `, after {${prev.slide.anchor}} ${q(titleOf(prev.slide))}`
            : before === undefined
              ? ""
              : `, after the new slide ${q(before)}`;
    const where = `${put}${numberSaid({ file: x.file, asked: x.doc.head?.number ?? null, place: i + 1, count: now.length })}`;
    const placing = { ...base, media: mediaIn(base.files), gets, hiding, footer: footerNow, behind, looks, held };
    const lines = (files.get(x.file) ?? "").split("\n");
    const { doc, later } = copiesLater({ file: x.file, lines, sources, layouts: base.layouts }, x.doc, piecesNow);
    problems.push(...later);
    const made = newSlide(x.file, doc, { ...placing, copies: later.length > 0 }, problems, where);
    order[at[i] ?? i] = { layout, shows: made.shows, added: true };
    // A row or paragraph moved onto a new slide is deleted where it was only with the slide's add, as is the slide
    // whose file it is written in.
    const named = namedFor(base, x.file);
    const onIt = [...unitsOf(x.doc), ...(named === undefined ? [] : [named.anchor])];
    if (made.add === null) {
      const refused = problems.splice(from).map((q) => ({ ...q, holds: onIt }));
      problems.push(...refused);
      return;
    }
    changes.push({ ...made.add, stands, carries: onIt }, ...made.follow);
    added.set(x.file, made.title);
  });
  // A deletion whose words a new line on another slide holds waits for that line (replaces.ts).
  const fresh = read.flatMap((x) => (x.slide === null && x.copyOf === null ? [{ file: x.file, now: x.doc }] : []));
  const waiting = waitingElsewhere(sides, fresh, changes, problems, pieces);
  changes.splice(0, changes.length, ...waitingForCopies(shown, waiting, problems));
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
  // Heads that ask for a section in two places move no slide and set no section (sections.ts).
  const split = splitOf(placed, base.slides.map((s) => s.section));
  if (split !== null) {
    const still = unsplit(split, placed, changes);
    problems.push(...still.problems);
    const made = [...added.keys()].filter((f) => !still.out.has(f));
    return { changes: still.changes, ...sorted(problems, later || still.changes.length > 0), deleted, added: made };
  }
  const baseNames = base.slides.flatMap((s) => (s.section === null ? [] : [s.section]));
  // A moved slide whose head names the section beside where it lands goes into that section with its move.
  const land = landings(placed);
  const landed = changes.map((c) => {
    const s = typeof c.op.move === "string" ? land.get(c.op.move) : undefined;
    return s === undefined || c.tool !== "deck.slides" ? c : { ...c, op: { ...c.op, section: s } };
  });
  landed.push(...sectionOps(baseNames, placed));
  return { changes: landed, ...sorted(problems, later || landed.length > 0), deleted, added: [...added.keys()] };
}
