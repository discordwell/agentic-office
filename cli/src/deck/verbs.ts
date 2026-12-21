// ao open, save and close on a deck, each one turn of the file's session. Open lays the folder out and prints its
// guide, deck.md, theme.md and as many slide files as fit; again on an unchanged file it keeps the agent's edits; on a
// file a person changed it lays the file out anew and names the edits it could not keep. Save writes the changed lines,
// reads the file back (and puts it back as it was when it holds none of them, or writes it again without those it does
// not hold when it holds others: outcome.ts), prints the receipt of what the file holds and lays the folder out from
// it, with each line it did not write kept as the agent wrote it, then draws the slides it changed until the call's
// limit; it refuses when the file changed since the layout. What a copied slide or shape still asks, a next pass writes.
import { existsSync, readFileSync, rmSync, writeFileSync } from "node:fs";
import { dirname, join } from "node:path";
import type { VersionId } from "@agentic-office/files";
import { DiskVersionDoor } from "@agentic-office/host/door";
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
import { filesUnder } from "@agentic-office/host/store";
import {
  closeFolder,
  closedAfter,
  closedUnless,
  folderThere,
  nothingOpen,
  type Said,
} from "../verbs.ts";
import { withScratchNote } from "../working.ts";
import { asRead } from "./as-read.ts";
import type { At } from "./change.ts";
import { copiedOnto, nextOf, NO_COPIES, type CopiedOnto, type Next } from "./copies.ts";
import { copyLines } from "./copy-lines.ts";
import { withDepartures } from "./departs.ts";
import { folderDiff, type FolderDiff } from "./diff-deck.ts";
import { standing } from "./diff-table-box.ts";
import { goneSlides } from "./gone.ts";
import { DeckUnreadable, openDeckTurn, wholeProjection, type DeckTurn } from "./engine.ts";
import { passOutcome } from "./outcome.ts";
import {
  folderNow,
  layoutOf,
  readBase,
  unsavedOf,
  writeLayout,
  type DeckBase,
  type Layout,
} from "./folder.ts";
import { keptFiles, openedLines } from "./lines.ts";
import { keepOpened, overflowing, oversAtOpen, stillOpen } from "./faults.ts";
import { lostIn } from "./lost.ts";
import { told } from "./told.ts";
import { andCarried, heldBy } from "./waits.ts";
import { drawSlides, NO_DRAWINGS, READ_ONE } from "./look.ts";
import { clearDrawings } from "./look-at.ts";
import { withMadeHeights } from "./made-height.ts";
import type { Sent } from "./send.ts";
import { writes } from "./writes.ts";
import { sizeWritten } from "./sized.ts";
import { beforeOf, type Before } from "./lone-words.ts";

const said = (exit: Said["exit"], ...lines: string[]): Said => ({ exit, text: lines.join("\n") });

/** Passes of a save at most: copied slides' lines go in the second, those of the shapes it copies in the third. */
const PASSES = 3;

/**
/**
 * One pass of a save: what the next pass must write, null where nothing is left; the faults its answer ends with; and
 * the undo record it left, which the next pass widens to both, so one undo takes the whole save back.
 */
type Pass = Said & {
  readonly again: Next | null;
  readonly open: readonly string[];
  readonly wrote: Undo | null;
};
const once = (exit: Said["exit"], text: string): Pass => ({
  exit,
  text,
  again: null,
  open: [],
  wrote: null,
});
const withAuthor = (h: HostRecord, author: string | null): HostRecord => ({
  ...h,
  author: author ?? h.author,
});

/** The file laid out as it is on disk now, from the projection whole, in a turn of its own. */
async function laidOut(
  p: Paths,
  host: HostRecord,
  ports: Ports,
  was: Before | null = null,
  keep: readonly VersionId[] = [],
  flagged: ReadonlySet<string> = new Set(),
): Promise<Layout> {
  const t = openDeckTurn(p, host, ports);
  const version = t.door.onDisk().version;
  const x = await wholeProjection(t);
  await t.close(keep);
  const d = withDepartures(x, new Uint8Array(readFileSync(p.file)), was, flagged);
  return { ...layoutOf(version, d.x, d), overs: d.overs };
}

async function laidOutNow(p: Paths, host: HostRecord, env: NodeJS.ProcessEnv, base: DeckBase | null): Promise<Layout> {
  const ports = aoPorts(env);
  try {
    return await laidOut(p, host, ports, null, [], overflowing(base));
  } finally {
    await ports.close();
  }
}

export async function deckOpen(
  file: string,
  author: string | null,
  fresh: boolean,
  env: NodeJS.ProcessEnv,
): Promise<Said> {
  const p = pathsOf(file);
  if (!existsSync(p.file)) return said(2, `ao: no file ${p.file}`);
  const host = readHost(p);
  if (host === null && folderThere(p))
    return said(
      2,
      `ao: ${p.folder} is there and holds no ao state: move it away, or run ao open --fresh`,
    );
  if (fresh) for (const path of filesUnder(p.folder)) rmSync(join(p.folder, path));
  const h = withAuthor(host ?? newHost(), author);
  const base = fresh ? null : readBase(p);
  let layout: Layout;
  try {
    layout = await laidOutNow(p, h, env, base);
  } catch (error) {
    if (error instanceof DeckUnreadable)
      return said(2, `ao: ${p.name} cannot be opened: ${error.message}`);
    throw error;
  }
  keepOpened(p, layout.base, layout.overs);
  if (base === null) {
    writeLayout(p, layout);
    const first = fresh
      ? [`The folder was laid out anew from ${p.name}; edits no save took are gone.`]
      : [];
    return said(0, ...first, ...openedLines(p, layout));
  }
  const edits = unsavedOf(p, base);
  if (base.version === layout.base.version) {
    // The same version lays out the same files: with edits in the folder, it stays as the agent left it.
    if (edits.length === 0) writeLayout(p, layout);
    const state =
      edits.length === 0
        ? `${p.name} has not changed since the folder was laid out.`
        : `${p.folder}/ holds edits no save took: ${edits.join(", ")}. ${p.name} has not changed since.`;
    return said(0, state, ...openedLines(p, layout));
  }
  writeLayout(p, layout);
  const lost =
    edits.length === 0
      ? []
      : [
          `Your unsaved edits in ${edits.join(", ")} were laid over by the file's changes and are gone: make them again.`,
        ];
  return said(
    0,
    `${p.name} changed on disk since the folder was laid out: the folder now holds the file as it is.`,
    ...lost,
    ...openedLines(p, layout),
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
  const stays = close ? [] : beside(pathsOf(file));
  const ended = withScratchNote(file, { ...s, text: [s.text, ...stays, ...last.open].join("\n") });
  return close ? closedAfter(file, ended) : ended;
}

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
  const { mine, noted, refused, whole } = asRead(base, folderNow(p), only);
  const diff = folderDiff(base, mine, refused);
  const holds = heldBy(diff.problems);
  // A new picture is made from an image file beside the deck.
  const ports = aoPorts(env, dirname(p.file), limit);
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
    const touched = read.putBack ? new Set<string>() : touchedOf(sent, diff.deleted, base);
    const done = withMadeHeights(read.done, layout);
    const left = standing(diff.problems, layout.base.files);
    const { files: kept, moved } = keptFiles(
      agent,
      base,
      layout,
      done,
      left.map((q) => q.at),
      whole,
    );
    const copied = copyLines(agent, base, layout, done, kept);
    writeLayout(p, layout, new Map([...kept, ...copied.texts]));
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
    // A refusal names a new slide's file by the name the layout gave it (keptFiles); a copy's line, in the next pass.
    const problems = left.flatMap((q) => {
      if (onto.answered.has(q.at.file)) return [];
      const to = moved.get(q.at.file);
      return to === undefined ? [q] : [{ ...q, at: { ...q.at, file: to } }];
    });
    const own = (at: At): boolean => only?.has(at.file) ?? true; // a pass before this said the others (as-read.ts)
    const receipt = told(p, base, layout, { ...diff, problems: problems.filter((q) => own(q.at)) }, {
      sent: { ...done, refused: done.refused.filter((r) => own(r.change.at)) },
      failed,
      unconfirmed,
      touched,
      respelled,
      mine,
      copies: prev?.again?.slides ?? null,
      already,
      noted,
    });
    const unmapped = onto.unmapped.map(
      (f) =>
        `- ${f}: the slide was copied with the words changed on its lines; the lines added or deleted on it were not written, since its pieces did not copy one for one: write them on the new slide's file`,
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
    return {
      exit: unmapped.length > 0 ? 1 : receipt.exit,
      text,
      drawn: drawn.drawn,
      again: nextOf(onto, copied.again),
      open: stillOpen(p, base, layout.base, receipt.flagged, lostIn(base, mine, layout.base)),
      wrote,
    };
  } finally {
    await ports.close();
  }
}

/** The slides a save's lines ask to change, by anchor, written or not. */
const askedOf = (diff: FolderDiff, base: DeckBase): string[] => [
  ...diff.changes.flatMap((c) => (c.slide === null ? [] : [c.slide])),
  ...diff.problems.flatMap((q) => base.slides.find((s) => s.file === q.at.file)?.anchor ?? []),
];

/**
 * The slides a save changed, by anchor: those its written changes are on, its new slides, and each slide a write left
 * not proven unchanged though no line on it changed. A new slide size changes every slide's drawing.
 */
const touchedOf = (sent: Sent, deleted: ReadonlySet<string>, base: DeckBase): Set<string> =>
  new Set([
    ...(sizeWritten(sent.written)
      ? base.slides.flatMap((s) => (deleted.has(s.anchor) ? [] : [s.anchor]))
      : []),
    ...sent.written.flatMap((c) => (c.slide === null || deleted.has(c.slide) ? [] : [c.slide])),
    ...sent.made.values(),
    ...sent.applied.flatMap((a) =>
      a.surfaces.flatMap((f) =>
        "slide" in f.surface && f.state !== "proven_unchanged" && !deleted.has(f.surface.slide)
          ? [f.surface.slide]
          : [],
      ),
    ),
  ]);

/** Each copied slide's file laid onto its new slide's, written into the folder for the save's second pass. */
function layCopies(
  p: Paths,
  mine: ReadonlyMap<string, string>,
  base: DeckBase,
  layout: Layout,
  made: ReadonlyMap<string, string>,
): CopiedOnto {
  const onto = copiedOnto(mine, base, layout, made);
  for (const [path, text] of onto.texts) writeFileSync(join(p.folder, path), text);
  return onto;
}

export function deckClose(file: string, discard: boolean): Said {
  const p = pathsOf(file);
  if (!existsSync(p.folder)) return nothingOpen(p);
  if (!folderThere(p)) return closeFolder(p);
  if (readHost(p) === null)
    return said(2, `ao: ${p.folder} holds no ao state: ao leaves it as it is`);
  const base = readBase(p);
  return closedUnless(p, discard || base === null ? [] : unsavedOf(p, base));
}
