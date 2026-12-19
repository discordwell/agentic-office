// ao open, save and close on a deck, each one turn of the file's session. Open lays the folder out and prints its
// guide, deck.md, theme.md and as many slide files as fit; again on an unchanged file it keeps the agent's edits; on a
// file a person changed it lays the file out anew and names the edits it could not keep. Save writes the changed lines,
// reads the file back, prints the receipt of what the file holds and lays the folder out from it, with each line it did
// not write kept as the agent wrote it, then draws the slides it changed until the call's limit; it refuses when the
// file changed since the layout.
import { existsSync, readFileSync, rmSync, writeFileSync } from "node:fs";
import { dirname, join } from "node:path";
import { statementText } from "@agentic-office/contracts/results";
import { DiskVersionDoor } from "@agentic-office/host/door";
import { aoPorts, type Ports } from "../ports.ts";
import { newHost } from "@agentic-office/host/session";
import { limitOf, type Limit } from "../limit.ts";
import {
  pathsOf,
  readHost,
  readUndos,
  writeUndos,
  type HostRecord,
  type Paths,
  type Undo,
} from "@agentic-office/host/state";
import { filesUnder } from "@agentic-office/host/store";
import { closeFolder, closedAfter, closedUnless, folderThere, type Said } from "../verbs.ts";
import { UNSOURCED, unsourcedDates } from "../dates-said.ts";
import { withScratchNote } from "../working.ts";
import { bandLines, spaceOnce } from "./bands.ts";
import type { Change } from "./change.ts";
import { copiedOnto, type CopiedOnto } from "./copies.ts";
import { withDepartures } from "./departs.ts";
import { folderDiff, type FolderDiff } from "./diff-deck.ts";
import { goneSlides } from "./gone.ts";
import { DeckUnreadable, openDeckTurn, wholeProjection, type DeckTurn } from "./engine.ts";
import { unheldOf, type ReadBack, type Respelled } from "./held.ts";
import {
  folderNow,
  layoutOf,
  readBase,
  unsavedOf,
  writeLayout,
  type DeckBase,
  type Layout,
} from "./folder.ts";
import { chartFitLines } from "./chart-fit.ts";
import { keptLinesOf, openedLines, withKept, withSettings } from "./lines.ts";
import { keepOpened, stillOpen } from "./faults.ts";
import { drawSlides, NO_DRAWINGS, READ_ONE } from "./look.ts";
import { clearDrawings } from "./look-at.ts";
import { overlapLines } from "./overlaps.ts";
import { placedLines } from "./placed.ts";
import { chartBooks, chartReadback } from "./readback.ts";
import { FINER, finerFigures } from "./rounding.ts";
import { deckReceipt, newFlags } from "./receipt.ts";
import { drawnNow, refitsOf } from "./refits.ts";
import { withMadeAnchors } from "./new-piece.ts";
import { withMadeHeights } from "./made-height.ts";
import { sendAll, type Sent } from "./send.ts";
import { sizedLines, sizeWritten } from "./sized.ts";
import { lineMoreLines } from "./unsure.ts";
import { beforeOf, type Before } from "./lone-words.ts";

const said = (exit: Said["exit"], ...lines: string[]): Said => ({ exit, text: lines.join("\n") });
const section = (head: string, lines: readonly string[]): string[] =>
  lines.length === 0 ? [] : [head, ...lines];

/**
 * One pass of a save: whether a second pass must write copied slides, the faults its answer ends with, and the undo
 * record it left, which a second pass widens to both, so one undo takes the whole save back.
 */
type Pass = Said & {
  readonly again: boolean;
  readonly open: readonly string[];
  readonly wrote: Undo | null;
};
const once = (exit: Said["exit"], text: string): Pass => ({
  exit,
  text,
  again: false,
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
): Promise<Layout> {
  const t = openDeckTurn(p, host, ports);
  const version = t.door.onDisk().version;
  const x = await wholeProjection(t);
  await t.close();
  const d = withDepartures(x, new Uint8Array(readFileSync(p.file)), was);
  return layoutOf(version, d.x, { deckLines: d.deckLines, bands: d.bands });
}

async function laidOutNow(p: Paths, host: HostRecord, env: NodeJS.ProcessEnv): Promise<Layout> {
  const ports = aoPorts(env);
  try {
    return await laidOut(p, host, ports);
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
    layout = await laidOutNow(p, h, env);
  } catch (error) {
    if (error instanceof DeckUnreadable)
      return said(2, `ao: ${p.name} cannot be opened: ${error.message}`);
    throw error;
  }
  keepOpened(p, layout.base);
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

/** A refused change whose line the agent wrote, which the new layout keeps; a refused deletion's line is the base's. */
const keepsLine = (c: Change): boolean =>
  c.tool !== "doc.delete" &&
  !["delete", "deleteRow", "deleteColumn", "remove"].some((k) => k in c.op);

/** The agent's files a save keeps lines of, laid onto the new layout's file of the same slide. */
function keptFiles(
  now: ReadonlyMap<string, string>,
  base: DeckBase,
  layout: Layout,
  sent: Sent,
  problemAts: readonly Change["at"][],
): Map<string, string> {
  const ats = [
    ...sent.refused.filter((r) => keepsLine(r.change)).map((r) => r.change.at),
    ...problemAts,
  ];
  const out = new Map<string, string>();
  const fileOfSlide = new Map(layout.base.slides.map((s) => [s.anchor, s.file] as const));
  for (const [file, lines] of keptLinesOf(ats)) {
    const mine = now.get(file);
    if (mine === undefined) continue;
    // deck.md and theme.md are laid out again whole, so the slide list names the files as they are now; a setting line
    // not written stays as the agent wrote it.
    if (file === "deck.md" || file === "theme.md") {
      const fresh = layout.files.get(file)?.text;
      if (fresh !== undefined) out.set(file, withSettings(fresh, mine, lines));
      continue;
    }
    const was = base.slides.find((s) => s.file === file)?.anchor;
    const made = was === undefined ? sent.made.get(file) : undefined;
    const anchor = was ?? made ?? /^#\s*\{([a-z0-9]+)\}/u.exec(mine)?.[1];
    const to = anchor === undefined ? undefined : fileOfSlide.get(anchor);
    const fresh = out.get(to ?? "") ?? layout.files.get(to ?? "")?.text ?? "";
    if (to === undefined) out.set(file, mine);
    else out.set(to, withKept(fresh, mine, lines, base.files[file] ?? "", made !== undefined));
  }
  return out;
}

async function current(t: DeckTurn): Promise<number> {
  const out = await t.s.read({ slides: "1" }, t.call(), t.render);
  if ("outcome" in out || !("projection" in out))
    throw new Error("the save could not read the deck");
  return out.projection.header.draft;
}

/** The words of each check the turn's deck fails, read after a close that wrote nothing for them. */
async function failedChecks(t: DeckTurn): Promise<string[]> {
  const r = await t.s.check({}, t.call());
  if ("outcome" in r) return ["a check of the file"];
  return r.results
    .filter((x) => x.state === "fail")
    .flatMap((x) => x.statements.map(statementText));
}

/**
 * What the save's lines came to, read from the file after the close: a close that wrote nothing makes every line
 * not written, with the check that stopped it; else each line the file does not hold is not written, with what the
 * file holds there. The rest are written.
 */
function outcomeOf(
  sent: Sent,
  failed: readonly string[],
  r: ReadBack,
): { readonly done: Sent; readonly respelled: readonly Respelled[] } {
  const why = "the save wrote nothing, since a check of the file failed (above)";
  const read =
    failed.length > 0
      ? {
          unheld: [...sent.written, ...sent.unchanged].map((change) => ({ change, why })),
          respelled: [],
        }
      : unheldOf(r, [...sent.written, ...sent.unchanged]);
  const out = new Set(read.unheld.map((u) => u.change));
  return {
    done: {
      ...sent,
      written: sent.written.filter((c) => !out.has(c)),
      refused: [...sent.refused, ...read.unheld],
    },
    respelled: read.respelled,
  };
}

export async function deckSave(
  file: string,
  author: string | null,
  env: NodeJS.ProcessEnv,
  close = false,
  limit: Limit = limitOf(env),
): Promise<Said> {
  const first = await saved(file, author, env, close, null, limit);
  // A copied slide's lines added or deleted, laid onto the new slide's file, are written by a second pass.
  const next = first.again ? await saved(file, author, env, close, first, limit) : null;
  const last = next === null || next.text.startsWith("Nothing to") ? first : next;
  const s: Said =
    last === first
      ? first
      : {
          ...said(
            Math.max(first.exit, last.exit) as Said["exit"],
            first.text,
            "Then the copied slides' added and deleted lines:",
            last.text,
          ),
          // Each pass replaces only the drawings of its own slides: an MCP answer carries both passes'.
          drawn: {
            paths: [...new Set([...(first.drawn?.paths ?? []), ...(last.drawn?.paths ?? [])])],
            read: READ_ONE,
          },
        };
  // The faults come last, after the drawings, from the file as the last pass left it.
  const ended = withScratchNote(file, { ...s, text: [s.text, ...last.open].join("\n") });
  return close ? closedAfter(file, ended) : ended;
}

/** `first`: the first pass, when this is the second, which writes the copied slides' lines. */
async function saved(
  file: string,
  author: string | null,
  env: NodeJS.ProcessEnv,
  close: boolean,
  first: Pass | null,
  limit: Limit,
): Promise<Pass> {
  const copies = first === null;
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
  const mine = folderNow(p);
  const diff = folderDiff(base, mine);
  // A new picture is made from an image file beside the deck.
  const ports = aoPorts(env, dirname(p.file), limit);
  try {
    const t = openDeckTurn(p, withAuthor(host, author), ports);
    const before = t.door.onDisk().version;
    if (before !== base.version) {
      await t.close();
      return once(1, changed);
    }
    const sent = await sendAll(t, diff.changes, diff.deleted, await current(t));
    const statement = await t.s.closeTurn("end_of_turn");
    const notSaved = statement.decks?.some((d) => d.applied === "failed_checks") === true;
    const failed = notSaved ? await failedChecks(t) : [];
    const touched = touchedOf(sent, diff.deleted, base);
    await t.close([before]);
    const after = t.door.onDisk().version;
    const joins = first?.wrote ?? null;
    let wrote = joins;
    if (after !== before) {
      wrote = { before: joins?.before ?? before, after };
      const undos = readUndos(p);
      writeUndos(p, [...(joins === null ? undos : undos.slice(0, -1)), wrote]);
    }
    // The receipt and the new layout are the file read back in a turn of its own, never the draft the save made; the
    // pieces' widths and words before it name the words a box it made or narrowed leaves alone, and a line it wrote
    // longer than its siblings (lone-words.ts).
    const was = beforeOf(Object.values(base.files));
    const layout = await laidOut(p, readHost(p) ?? host, ports, was);
    // A new piece's lines are the piece's once its add made it, whatever of them the save did not write.
    const pieces = [...sent.pieces.values()].filter((x) => layout.base.pieces.includes(x.anchor));
    const agent = withMadeAnchors(mine, pieces);
    const { done: held, respelled } = outcomeOf(sent, failed, {
      agent,
      base,
      disk: layout,
      made: sent.made,
      pieces: pieces.map((x) => x.anchor),
    });
    const done = withMadeHeights(held, layout);
    const kept = keptFiles(
      agent,
      base,
      layout,
      done,
      diff.problems.map((q) => q.at),
    );
    writeLayout(p, layout, kept);
    // A slide the save was asked to change keeps no older drawing: the save draws it below, or nothing does.
    clearDrawings(
      `${p.file}.pages`,
      askedOf(diff, base),
      layout.base.slides.map((s) => s.anchor),
    );
    const onto = copies && !notSaved ? layCopies(p, mine, base, layout, sent.made) : NO_COPIES;
    const unconfirmed = (statement.unconfirmed ?? []).map((u) => u.text);
    const receipt = told(p, base, layout, diff, {
      sent: done,
      failed,
      unconfirmed,
      touched,
      respelled,
      mine,
    });
    const unmapped = onto.unmapped.map(
      (f) =>
        `- ${f}: the slide was copied with the words changed on its lines; the lines added or deleted on it were not written, since its pieces did not copy one for one: write them on the new slide's file`,
    );
    // Drawn last: the file and its folder are written, so the limit cuts only the drawing.
    const drawn =
      close || notSaved || sent.written.length === 0
        ? NO_DRAWINGS
        : await drawSlides(t, p.file, touched, { env, limit, lower: receipt.lower });
    const gone =
      diff.deleted.size === 0 || after === before
        ? []
        : goneSlides(
            (await new DiskVersionDoor(p, host.file, null).read(host.file, before)).bytes,
            p.file,
            base,
            diff.deleted,
          );
    const text = [receipt.text, ...gone, ...unmapped, ...drawn.lines].join("\n");
    return {
      exit: unmapped.length > 0 ? 1 : receipt.exit,
      text,
      drawn: drawn.drawn,
      again: onto.texts.size > 0,
      open: stillOpen(p, base, layout.base, receipt.flagged),
      wrote,
    };
  } finally {
    await ports.close();
  }
}

const NO_COPIES: CopiedOnto = { texts: new Map(), unmapped: [] };

/** The slides a save's lines ask to change, by anchor, written or not. */
const askedOf = (diff: FolderDiff, base: DeckBase): string[] => [
  ...diff.changes.flatMap((c) => (c.slide === null ? [] : [c.slide])),
  ...diff.problems.flatMap((q) => base.slides.find((s) => s.file === q.at.file)?.anchor ?? []),
];

const textIn = (p: Paths, file: string): string => {
  const path = join(p.folder, file);
  return existsSync(path) ? readFileSync(path, "utf8") : "";
};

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

/** The receipt of a save, from what the file read back holds, and the slides' files when the save moved slides. */
function told(
  p: Paths,
  base: DeckBase,
  layout: Layout,
  diff: FolderDiff,
  x: {
    readonly sent: Sent;
    readonly failed: readonly string[];
    readonly unconfirmed: readonly string[];
    readonly touched: ReadonlySet<string>;
    readonly respelled: readonly Respelled[];
    /** The agent's files as the save read them. */
    readonly mine: ReadonlyMap<string, string>;
  },
): Said & { readonly lower: ReadonlySet<string>; readonly flagged: boolean } {
  const { sent } = x;
  const bands = x.failed.length > 0 ? [] : bandLines(base, layout, x.touched);
  const flags = newFlags(
    new Map(base.slides.map((s) => [s.anchor, base.files[s.file] ?? ""] as const)),
    new Map(
      layout.base.slides
        .filter((s) => x.touched.has(s.anchor))
        .map(
          (s) => [s.anchor, { file: s.file, text: layout.files.get(s.file)?.text ?? "" }] as const,
        ),
    ),
  );
  const once = spaceOnce(x.failed.length > 0 ? [] : flags, bands);
  const receipt = deckReceipt({
    name: p.name,
    sent,
    problems: diff.problems,
    flags: once.flags,
    slides: layout.base.slides.length,
    touched: x.touched.size,
    failed: x.failed,
    unconfirmed: x.unconfirmed,
    respelled: x.respelled.map((r) => ({ at: r.change.at, now: r.now })),
  });
  const moved =
    diff.added.length > 0 ||
    diff.deleted.size > 0 ||
    sent.written.some((c) => "move" in c.op && c.tool === "deck.slides");
  const order =
    moved && x.failed.length === 0
      ? ["The slides' files now:", ...layout.base.slides.map((s) => `  ${s.file}`)]
      : [];
  const back = chartReadback(sent.written, layout, x.mine);
  const books = chartBooks(sent.written, layout);
  // After a new slide size, the pieces the layouts refit are the size's lines' to name.
  const sized = x.failed.length > 0 ? [] : sizedLines(base, layout, sent.written);
  const refits =
    x.failed.length > 0 || sized.length > 0 ? [] : refitsOf(base, layout, sent.written, x.touched);
  const over = x.failed.length > 0 ? [] : overlapLines(base, layout, x.touched);
  const more = x.failed.length > 0 ? [] : lineMoreLines(base, layout, x.touched);
  const near = drawnNow(layout, sent.written);
  const drawnOtherwise = [
    ...sized,
    ...section("What it moved or sized, drawn near an edge:", near),
    ...section(
      "Words drawn over or under another piece on the slides it changed, each a fault to clear, whoever made it:",
      over,
    ),
    ...section(
      "Words a line more would put past an edge or over another piece, where the line breaks are unsure here, each a fault to clear:",
      more,
    ),
    ...section(
      UNSOURCED,
      x.failed.length > 0
        ? []
        : unsourcedDates(
            layout.base.slides
              .filter((s) => x.touched.has(s.anchor))
              .map((s) => ({ at: s.file, text: layout.files.get(s.file)?.text ?? "" })),
            Object.values(base.files),
          ).map((l) => `- ${l}`),
    ),
    ...section(
      FINER,
      x.failed.length > 0
        ? []
        : finerFigures(
            layout.base.slides
              .filter((s) => x.touched.has(s.anchor))
              .map((s) => ({ at: s.file, text: layout.files.get(s.file)?.text ?? "" })),
            base.files,
          ).map((l) => `- ${l}`),
    ),
    ...section("A chart draws these otherwise than written:", back),
    ...section(
      "A chart's text that fit and no longer fits at its new size (from its font's widths), to size or move on its line:",
      x.failed.length > 0 ? [] : chartFitLines(base, layout, sent.written),
    ),
    ...section("The charts' data:", books),
    ...section("Refit by the save, though no line moved or sized them:", refits),
    ...section(
      "Bands of a content area with no ink, a third of its height or more, on the slides it added or whose pieces it added, removed, moved, sized or filled (a ⚑ on the same space is named here alone). Empty space reads unfinished: fill each, or say in the reply why it stays:",
      bands.map((b) => b.line),
    ),
    ...section(
      "The pieces this save added or placed itself, each line as the folder now holds it:",
      x.failed.length > 0
        ? []
        : placedLines(base, x.mine, layout, x.touched, (f) => textIn(p, f), sized.length > 0),
    ),
  ];
  const all = sent.refused.length + diff.problems.length === 0;
  const flagged = once.flags.length > 0;
  return { ...said(all ? 0 : 1, receipt, ...drawnOtherwise, ...order), lower: once.lower, flagged };
}

export function deckClose(file: string, discard: boolean): Said {
  const p = pathsOf(file);
  if (!existsSync(p.folder)) return said(0, `Nothing to close: ${p.name} has no folder.`);
  if (!folderThere(p)) return closeFolder(p);
  if (readHost(p) === null)
    return said(2, `ao: ${p.folder} holds no ao state: ao leaves it as it is`);
  const base = readBase(p);
  return closedUnless(p, discard || base === null ? [] : unsavedOf(p, base));
}
