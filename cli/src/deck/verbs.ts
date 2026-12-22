// ao open, save and close on a deck, each one turn of the file's session. Open lays the folder out and prints its
// guide, deck.md, theme.md and as many slide files as fit; again on an unchanged file it keeps the agent's edits; on a
// file a person changed it lays the file out anew and names the edits it could not keep. Save writes the changed lines,
// reads the file back (and puts it back as it was when it holds none of them, or writes it again without those it does
// not hold when it holds others: outcome.ts), prints the receipt of what the file holds and lays the folder out from
// it, with each line it did not write kept as the agent wrote it, then draws the slides it changed until the call's
// limit; it refuses when the file changed since the layout. What a copied slide or shape still asks, a next pass writes.
import { existsSync, readFileSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import type { VersionId } from "@agentic-office/files";
import { DiskVersionDoor } from "@agentic-office/host/door";
import { fileNamed, foldersOf } from "../named-file.ts";
import { faultsTakenUp } from "../kept-undo.ts";
import { aoPorts, type Ports } from "../ports.ts";
import { newHost } from "@agentic-office/host/session";
import { limitOf, type Limit } from "../limit.ts";
import {
  pathsOf,
  readHost,
  type HostRecord,
  type Paths,
  type Undo,
} from "@agentic-office/host/state";
import {
  closeFolder,
  closedAfter,
  closedUnless,
  cleared,
  folderThere,
  nothingOpen,
  withAsked,
  type Asked,
  type Said,
} from "../verbs.ts";
import { keepFaults, type StillFault } from "../still-faults.ts";
import { withStrays } from "../astray.ts";
import { withScratchNote } from "../working.ts";
import { asRead } from "./as-read.ts";
import type { At, Problem } from "./change.ts";
import { freshSlides, untitledLine } from "./blank-fields.ts";
import { layCopies, nextOf, NO_COPIES, type Next } from "./copies.ts";
import { copyLines } from "./copy-lines.ts";
import { cutLater, layCuts } from "./cut-later.ts";
import { laterLines } from "./later-lines.ts";
import { folderDiff, type FolderDiff } from "./diff-deck.ts";
import { goneSlides } from "./gone.ts";
import { DeckUnreadable, openDeckTurn, type DeckTurn } from "./engine.ts";
import { passOutcome } from "./outcome.ts";
import {
  folderNow,
  readBase,
  isEditable,
  unsavedOf,
  writeGuide,
  writeLayout,
  type DeckBase,
  type Layout,
} from "./folder.ts";
import { deckOpened, keptFiles } from "./lines.ts";
import { keepOpened, oversAtOpen, standingIn } from "./faults.ts";
import { faultLines, namedLast, stillOpen } from "./last-lines.ts";
import { deckLeft } from "./left-faults.ts";
import { deckUntrue, lastLines } from "./left-untrue.ts";
import { workLeft } from "./work.ts";
import { laidOut, laidOutNow } from "./laid-out.ts";
import { keptAnew } from "./opened-again.ts";
import { lostIn } from "./lost.ts";
import { told } from "./told.ts";
import { andCarried, heldBy } from "./waits.ts";
import { drawSlides, NO_DRAWINGS, READ_ONE } from "./look.ts";
import { clearDrawings } from "./look-at.ts";
import { wholeLines } from "./whole-lines.ts";
import { withMadeDrawings } from "./made-drawing.ts";
import { withMadeTables } from "./made-table.ts";
import { cardsAhead } from "./cards-ahead.ts";
import { withMadeSizes } from "./made-size.ts";
import { cutFrom } from "./repeats.ts";
import type { Sent } from "./send.ts";
import { slidesApart } from "./slides-apart.ts";
import { withStays } from "./stays.ts";
import { writes } from "./writes.ts";
import { askedOf, touchedOf } from "./touched.ts";
import type { InkBefore } from "./bands.ts";
import { beforeOf, type Before } from "./lone-words.ts";

const said = (exit: Said["exit"], ...lines: string[]): Said => ({ exit, text: lines.join("\n") });

/** Passes of a save at most: copied slides' lines go in the second, those of the shapes it copies in the third. */
const PASSES = 3;

/**
 * One pass of a save: what the next pass must write, null where nothing is left; the faults its answer ends with, and
 * those of them to hand over (null: it read none); and the undo record it left, which the next pass widens to both, so
 * one undo takes the whole save back.
 */
type Pass = Said & {
  readonly again: Next | null;
  readonly open: readonly string[];
  readonly left: readonly StillFault[] | null;
  readonly wrote: Undo | null;
  /** The pieces whose lines the first pass did not find on their own slides (repeats.ts). */
  readonly cut?: ReadonlySet<string>;
  /** The slides whose empty space this pass left untold, with where their ink stood before the save (bands.ts). */
  readonly untold?: ReadonlyMap<string, readonly number[] | undefined>;
  /** Each line this pass or one before it left out, with why. */
  readonly told?: ReadonlySet<string>;
  /** The slides the save made, or was the first to fill (blank-fields.ts). */
  readonly fresh?: ReadonlySet<string>;
};
const once = (exit: Said["exit"], text: string): Pass => ({
  exit,
  text,
  again: null,
  open: [],
  left: null,
  wrote: null,
});
const withAuthor = (h: HostRecord, author: string | null): HostRecord => ({ ...h, author: author ?? h.author });

export async function deckOpen(
  file: string,
  asked: Asked,
  fresh: boolean,
  env: NodeJS.ProcessEnv,
): Promise<Said> {
  const p = pathsOf(file);
  if (!existsSync(p.file)) return said(2, `ao: no file ${p.file}`);
  const host = readHost(p);
  if (host === null && !fresh && folderThere(p))
    return said(
      2,
      `ao: ${p.folder} is there and holds no ao state: move it away, or run ao open --fresh`,
    );
  if (fresh) cleared(p, host);
  const h = withAsked(host ?? newHost(), asked);
  const base = fresh ? null : readBase(p);
  if (host === null && !fresh) faultsTakenUp(p);
  let layout: Layout;
  try {
    layout = await laidOutNow(p, h, env, base);
    if (base !== null && keptAnew(p, base, layout.base)) layout = await laidOutNow(p, h, env, null);
  } catch (error) {
    if (error instanceof DeckUnreadable)
      return said(2, `ao: ${p.name} cannot be opened: ${error.message}`);
    throw error;
  }
  keepOpened(p, layout.base, layout.overs, layout.own);
  if (base === null) {
    writeLayout(p, layout);
    const first = fresh
      ? [`The folder was laid out anew from ${p.name}; edits no save took are gone.`]
      : [];
    return deckOpened(p, layout, ...first);
  }
  const edits = unsavedOf(p, base);
  if (base.version === layout.base.version) {
    // The same version lays out the same files: with edits in the folder, all but its guide stays as the agent left it.
    if (edits.length === 0) writeLayout(p, layout);
    else writeGuide(p, layout);
    const state =
      edits.length === 0
        ? `${p.name} has not changed since the folder was laid out.`
        : `${p.folder}/ holds edits no save took: ${edits.join(", ")}. ${p.name} has not changed since.`;
    return deckOpened(p, layout, state);
  }
  writeLayout(p, layout);
  const lost =
    edits.length === 0
      ? []
      : [
          `Your unsaved edits in ${edits.join(", ")} were laid over by the file's changes and are gone: make them again.`,
        ];
  return deckOpened(
    p,
    layout,
    `${p.name} changed on disk since the folder was laid out: the folder now holds the file as it is.`,
    ...lost,
  );
}

/** What a save that does not close leaves beside the file until ao close: its folder, and its drawings if any. */
function beside(p: Paths): string[] {
  if (!existsSync(p.folder)) return [];
  const pages = existsSync(`${p.file}.pages`) ? ` and ${p.name}.pages/ stay` : " stays";
  return [`${p.name}.ao/${pages} beside ${p.name} until ao close.`];
}

export async function deckSave(
  file: string,
  author: string | null,
  env: NodeJS.ProcessEnv,
  close = false,
  limit: Limit = limitOf(env),
): Promise<Said> {
  const p = pathsOf(file);
  const was = readBase(p);
  let last = await saved(file, author, env, close, null, limit);
  let s: Said = last;
  for (let n = 1; last.again !== null && n < PASSES; n++) {
    const next = await saved(file, author, env, close, last, limit);
    if (next.text.startsWith("Nothing to")) break;
    s = {
      ...said(Math.max(s.exit, next.exit) as Said["exit"], s.text, last.again.head, next.text),
      // Each pass replaces only the drawings of its own slides: an MCP answer carries every pass's.
      drawn: {
        paths: [...new Set([...(s.drawn?.paths ?? []), ...(next.drawn?.paths ?? [])])],
        read: READ_ONE,
      },
    };
    last = next;
  }
  // The faults come last, after the drawings, from the file as the last pass left it.
  const work = last.left === null ? null : workLeft(p, env);
  const now = last.left === null ? null : readBase(p);
  const untrue = was === null || now === null ? null : deckUntrue(p, was, now, env, work?.over ?? false);
  if (last.left !== null) keepFaults(p, [...last.left, ...(work?.faults ?? []), ...(untrue?.faults ?? [])], env);
  const stays = close ? [] : beside(p);
  const whole = { ...s, text: [s.text, ...stays, ...(work?.lines ?? []), ...lastLines(last.open, untrue)].join("\n") };
  const known = (path: string): boolean => was === null || isEditable(path) || path in was.files;
  const ended = withScratchNote(file, withStrays(file, whole, known, goes));
  return close ? closedAfter(file, ended, env) : ended;
}

/** Where the words of a file a deck's folder does not have go, by its name. */
const goes = (f: string): string =>
  `Write a slide${/note/iu.test(f) ? "'s speaker notes in its own file, under its `notes` line" : " in a file of its own, slides/02a.md for one after slide 2"}`;

/** `prev`: the pass this one goes on from; null for a save's first. */
async function saved(
  file: string,
  author: string | null,
  env: NodeJS.ProcessEnv,
  close: boolean,
  prev: Pass | null,
  limit: Limit,
): Promise<Pass> {
  const only = prev?.again?.files ?? null; // a pass before this wrote or refused every other line
  const p = pathsOf(file);
  if (!existsSync(p.file)) return once(2, `ao: no file ${p.file}`);
  const host = readHost(p);
  const base = readBase(p);
  if (host === null || base === null)
    return once(2, `ao: no folder for ${p.name}: run ao open first`);
  const changed = `Not saved: ${p.name} changed on disk since the folder was laid out, and nothing was written. Run ao open on it to bring those changes into the folder; your edits stay.`;
  // The folder is laid out from the file, so it matches the file only while the file is the version it was laid from.
  if (new DiskVersionDoor(p, host.file, null).onDisk().version !== base.version)
    return once(1, changed);
  if (unsavedOf(p, base).length === 0)
    return once(0, `Nothing to save: no file of ${p.folder}/ differs from ${p.name}.`);
  const apart = prev === null ? slidesApart(p, base) : [];
  const cut = prev?.cut ?? cutFrom(base, folderNow(p));
  const { mine, noted, refused, whole, copied: cells, pieces } = asRead(base, folderNow(p), only, cut, (name) => fileNamed(foldersOf(p), name) !== null);
  const diff = folderDiff(base, mine, refused, cells, only !== null, pieces, prev?.again?.slides);
  const holds = heldBy(diff.problems);
  const ports = aoPorts(env, foldersOf(p), limit, undefined, p);
  try {
    const t = openDeckTurn(p, withAuthor(host, author), ports);
    const before = t.door.onDisk().version;
    if (before !== base.version) {
      await t.close();
      return once(1, changed);
    }
    // The receipt and the new layout are the file read back in a turn of its own, never the draft the save made; the
    // pieces' widths and words before it name the words a box it made or narrowed leaves alone, and a line it wrote
    // longer than its siblings (lone-words.ts).
    const was = beforeOf(
      Object.values(base.files),
      new Set(diff.changes.flatMap((c) => c.anchors)),
      oversAtOpen(p),
      Object.values(base.quiet).flat(),
    );
    const read = await passOutcome({
      p,
      host,
      base,
      mine,
      turned: await writes(t, diff.changes, diff.deleted, before, holds),
      before,
      joins: prev?.wrote ?? null,
      layOut: (keep) => laidOut(p, readHost(p) ?? host, ports, was, keep),
      // A deletion that waits for a line left out is held with it.
      again: (without, late) =>
        writes(
          openDeckTurn(p, withAuthor(host, author), ports),
          diff.changes.flatMap((c) => (without.has(c) ? [] : [late.has(c) ? { ...c, after: "" } : c])),
          diff.deleted,
          before,
          andCarried(holds, without),
        ),
    });
    const { layout, agent, after, wrote, respelled, already } = read;
    const { sent, failed, notSaved, unconfirmed: said } = read.turned;
    const touched = read.putBack ? new Set<string>() : touchedOf(sent, diff.deleted, base, layout);
    const done = withStays(withMadeSizes(withMadeTables(withMadeDrawings(read.done), layout), base, layout), base, layout);
    const { files: kept, moved } = keptFiles(
      agent,
      base,
      layout,
      done,
      diff.problems.map((q) => q.at),
      whole,
    );
    const copied = copyLines(agent, base, layout, done, kept);
    const laid = wholeLines(agent, base, layout, done, new Map([...kept, ...copied.texts]));
    const first = cardsAhead(base, layout, done, new Map([...kept, ...copied.texts, ...laid.texts]));
    writeLayout(p, layout, new Map([...kept, ...copied.texts, ...laid.texts, ...first.texts]));
    // A slide the save was asked to change keeps no older drawing: the save draws it below, or nothing does.
    clearDrawings(
      `${p.file}.pages`,
      askedOf(diff, base),
      layout.base.slides.map((s) => s.anchor),
    );
    const onto =
      prev === null && !notSaved && !read.putBack
        ? layCopies(p, mine, base, layout, sent.made)
        : NO_COPIES;
    const unconfirmed = read.putBack ? [] : said;
    const fileOf = (slide?: string): string[] => layout.base.slides.filter((s) => s.anchor === slide).map((s) => s.file);
    // A refusal names a new slide's file by the name the layout gave it (keptFiles); a copy's line, in the next pass.
    const added = (file: string): string | undefined =>
      notSaved || read.putBack ? undefined : sent.made.get(file);
    // A slide that stands takes such a line once the piece it is a copy of is there, copied by this pass, or the layout
    // whose place it goes in (diff-slide.ts, placeholder-form.ts).
    const grown = (file: string): string | undefined =>
      notSaved || read.putBack || !done.written.some((c) => c.at.file === file && (c.whole !== undefined || "layout" in c.op))
        ? undefined
        : base.slides.find((s) => s.file === file)?.anchor;
    // An arrow waits for the pieces this pass makes on its slide, once.
    const stands = (file: string): string | undefined =>
      prev !== null || notSaved || read.putBack ? undefined : base.slides.find((s) => s.file === file)?.anchor;
    const filled = ({ at, later: waits }: Problem): string | undefined => added(at.file) ?? (waits === "arrow" ? stands : grown)(at.file);
    const later = diff.problems.filter((q) => q.later !== undefined && filled(q) !== undefined);
    const filling = new Set(later.flatMap((q) => filled(q) ?? []));
    const untold = prev?.untold;
    const ink: InkBefore = (slide) => (untold?.has(slide) === true ? untold.get(slide) : base.ink[slide]);
    const next = new Set([...later, ...diff.problems.filter((q) => onto.answered.has(q.at.file))]);
    const textOf = (f: string): string | undefined => first.texts.get(f) ?? laid.texts.get(f) ?? copied.texts.get(f) ?? kept.get(f) ?? layout.files.get(f)?.text;
    const cuts = cutLater(done.refused, diff.problems, next, { base: layout.base, textOf });
    const waiting = laterLines({ base, now: layout.base, agent, fileOf: (q) => fileOf(filled(q))[0], textOf }, later);
    layCuts(p, new Map([...cuts.texts, ...waiting]));
    const problems = diff.problems.flatMap((q) => {
      if (onto.answered.has(q.at.file) || later.includes(q)) return [];
      const to = moved.get(q.at.file);
      return to === undefined ? [q] : [{ ...q, at: { ...q.at, file: to } }];
    });
    // A pass before this said the other files' (as-read.ts), and a line of these it left out, which stands as typed.
    const lineAt = (at: At): string => (mine.get(at.file) ?? "").split("\n")[(at.line ?? 0) - 1] ?? "";
    const own = (at: At, why: string): boolean =>
      (only?.has(at.file) ?? true) && prev?.told?.has(`${lineAt(at)}|${why}`) !== true;
    const leftOut = [...diff.problems.filter((q) => !later.includes(q)), ...cuts.refused.map((r) => ({ at: r.change.at, why: r.why }))];
    const standing = standingIn(p, base, layout.base);
    const fresh = freshSlides(base, layout.base, prev?.fresh);
    const receipt = told(p, base, layout, { ...diff, problems: problems.filter((q) => own(q.at, q.why)) }, {
      sent: { ...done, refused: cuts.refused.filter((r) => own(r.change.at, r.why)) },
      env,
      failed,
      unconfirmed,
      touched,
      filling,
      fresh,
      ink,
      respelled,
      mine,
      copies: prev?.again?.slides ?? null,
      already,
      noted: [...apart, ...noted],
      last: namedLast(standing),
    });
    const unmapped = onto.unmapped.map(
      (f) =>
        `- ${f}: the slide was copied with the words its line above names; its other changed words and the lines added or deleted on it were not written, since its pieces did not copy one for one: write them on the new slide's file`,
    );
    // Drawn last: the file and its folder are written, so the limit cuts only the drawing. A save that closes the
    // folder draws nothing, as its pages go with it, and says so.
    const quiet = notSaved || read.putBack || sent.written.length === 0;
    const drawn = quiet
      ? NO_DRAWINGS
      : close
        ? { ...NO_DRAWINGS, lines: [`The slides this save changed are not drawn, as it closes the folder: ao look "${p.file}" draws them.`] }
        : await drawSlides(read.turned.t, p.file, touched, { env, limit, lower: receipt.lower });
    // A slide whose deletion was not written stands (waits.ts).
    const stand = new Set(layout.base.slides.map((s) => s.anchor));
    const deleted = new Set([...diff.deleted].filter((a) => !stand.has(a)));
    const gone =
      deleted.size === 0 || after === before
        ? []
        : goneSlides(
            (await new DiskVersionDoor(p, host.file, null).read(host.file, before)).bytes,
            p.file,
            base,
            deleted,
          );
    const text = [receipt.text, ...gone, ...unmapped, ...drawn.lines].join("\n");
    const last = faultLines(standing);
    return {
      exit: unmapped.length > 0 ? 1 : receipt.exit,
      text,
      drawn: drawn.drawn,
      again: nextOf(onto, copied.again, laid.again, new Set([...[...filling].flatMap(fileOf), ...cuts.texts.keys()]), first.again),
      open: [...stillOpen(last, receipt.flagged, lostIn(base, mine, layout.base)), ...untitledLine(layout, fresh)],
      fresh,
      left: deckLeft(last, layout.base),
      wrote,
      cut,
      untold: new Map([...filling].map((slide) => [slide, ink(slide)])),
      told: new Set([...(prev?.told ?? []), ...leftOut.map((q) => `${lineAt(q.at)}|${q.why}`)]),
    };
  } finally {
    await ports.close();
  }
}

export async function deckClose(
  file: string,
  discard: boolean,
  env: NodeJS.ProcessEnv = process.env,
): Promise<Said> {
  const p = pathsOf(file);
  if (!existsSync(p.folder)) return nothingOpen(p);
  if (!folderThere(p)) return closeFolder(p);
  if (readHost(p) === null)
    return said(2, `ao: ${p.folder} holds no ao state: ao leaves it as it is`);
  const base = readBase(p);
  return discard || base === null ? closeFolder(p) : closedUnless(p, unsavedOf(p, base), env);
}
