// One command's turn: Word's session over the file's door and the state folder's sidecar, and the folder session over
// it on the folder beside the file. The session runs in this process: no database, socket or broker. A folder laid
// out before is rebuilt quietly from the version it was laid out from, so the turn knows its base. The door holds the
// head there until a verb releases it: then a person's newer file is levelled in as in any turn.
import { randomBytes } from "node:crypto";
import { readFileSync } from "node:fs";
import {
  CONTROL_DECK_ARM,
  CONTROL_DECK_VIEW,
  CONTROL_SHEET_ARM,
  CONTROL_SHEET_VIEW,
  CONTROL_SWITCHES,
  NO_ATTACHMENTS,
  NO_CALCULATOR,
  NO_FONTS,
  NO_PDFIUM,
  NO_PDFJS,
  NO_RENDERER,
  CONTROL_PDF_ARM,
  CONTROL_PDF_VIEW,
  surfaceFor,
  type DocPolicy,
  type DocSession,
  type OwnList,
  type TurnStatement,
} from "@agentic-office/contracts";
import { expressibleOver, type FolderSwitches } from "@agentic-office/contracts/folder";
import { fileTracks } from "@agentic-office/service/ao";
import { DEFAULT_LIMITS } from "@agentic-office/service/core";
import {
  onlyOwnLines,
  openFolderSession,
  STYLES_FILE,
  type Layout,
  type OpenedFolderSession,
} from "@agentic-office/service/folder";
import { openDocSession } from "@agentic-office/service/session";
import type {
  AnchorId,
  ChangeMode,
  FileId,
  TurnId,
  TurnStamp,
  VersionId,
} from "@agentic-office/types";
import { newId, type Clock, type Entropy, type ToolActor } from "@agentic-office/ids";
import { regexRunner } from "@agentic-office/tools/regex";
import { DiskVersionDoor } from "./door.ts";
import { AO_AUTHOR, aoHost, NOBODY } from "./host.ts";
import {
  readKeptTables,
  readLayout,
  readOwnLists,
  readOwnTable,
  readTypedTables,
  readUndos,
  writeHost,
  writeLayout,
  type HostRecord,
  type Paths,
} from "./state.ts";
import { DiskFolderStore } from "./store.ts";

export { AO_AUTHOR };
/** The agent as the typed tools' sessions name it. */
export const AO_ACTOR: ToolActor = { principal: "local", kind: "agent", author: AO_AUTHOR };
const CLOCK: Clock = { now: () => new Date() };
const ENTROPY: Entropy = { bytes: (n) => new Uint8Array(randomBytes(n)) };

/**
 * What a save may write is what the typed write tools can send, and a save closes the turn with the built closing:
 * the record is read from the drafts, and no claim is asked for (built.ts). The folder's README.md speaks ao's words.
 */
export const SWITCHES: FolderSwitches = {
  shape: "person",
  fileChars: 12_000,
  // A form field's token with other words in its quotes fills it, by its place in the line (fill_place); a comment
  // line taken out deletes its thread (delete_comment), a box's ☐ written ☒ ticks it (set_check), a picture's alt
  // text changed in its token is written (set_alt), an equation's figures changed in its token rewrite it
  // (set_equation), a cross-reference's number changed in its token leads it there (set_ref), the words in a text box's quotes are its paragraphs' (set_box), styles.md's last line sets the
  // file's properties (set_properties), a section's line its page setup (set_section), and a new [^N] with its
  // notes.md line adds a note (insert_note): no typed tool sends these.
  expressible: new Set([
    ...expressibleOver(surfaceFor(CONTROL_SWITCHES).manifests.map((m) => m.name)),
    "fill_place",
    "delete_comment",
    "set_check",
    "set_alt",
    "set_equation",
    "set_ref",
    "set_box",
    "set_properties",
    "set_section",
    "insert_note",
    "set_link",
  ]),
  closing: "built",
  voice: "ao",
  newWordMarks: "typed",
  notes: "edit",
};

/**
 * Edits tracked or direct as `mode` says; no part is protected; the folder's texts are words (literalText). `lists` and
 * `table`: those of the file the document was made like. A save takes any number of operations: one line of a long
 * table is one for each of its cells, and has no parts to save apart.
 */
export const policyOf = (
  mode: ChangeMode,
  lists: readonly OwnList[],
  table: string | null,
  typed: boolean,
  author: string,
): DocPolicy => ({
  modeOf: () => mode,
  protectedParts: () => [],
  docArm: () => CONTROL_SWITCHES,
  sheetView: () => CONTROL_SHEET_VIEW,
  sheetArm: () => CONTROL_SHEET_ARM,
  deckView: () => CONTROL_DECK_VIEW,
  deckArm: () => CONTROL_DECK_ARM,
  pdfView: () => CONTROL_PDF_VIEW,
  pdfArm: () => CONTROL_PDF_ARM,
  maxOpsPerTurn: Number.MAX_SAFE_INTEGER,
  closing: "built",
  literalText: true,
  dropBlocks: true,
  ...(lists.length === 0 ? {} : { ownLists: lists }),
  ...(table === null ? {} : { ownTable: table }),
  // A tracked save's changes carry ao's name, so its comments do too: one hand has one name in a file.
  ...(author === AO_AUTHOR && mode !== "tracked" ? { commentsBy: NOBODY } : {}),
  ...(typed ? { tablesAsTyped: true as const } : {}),
});

export interface Turn {
  readonly file: FileId;
  readonly doc: DocSession;
  readonly folder: OpenedFolderSession;
  readonly store: DiskFolderStore;
  readonly door: DiskVersionDoor;
  /** The version the folder was laid out from, or null at the first open. */
  readonly laidOut: VersionId | null;
  /** The folder as the turn's session rendered it at its start, by path. */
  readonly base: ReadonlyMap<string, string>;
  /** Edits are tracked: the file's Track Changes setting is on, or --track asked. */
  readonly tracked: boolean;
  /** A stamp for tracked changes this command writes outside the session's own saves: the author and a new date. */
  stamp(): Promise<TurnStamp>;
  /**
   * Closes the turn, and keeps of the versions only the one the next turn goes on from, the file's, the grounds a look
   * and a check hold it against, ao undo's, and `also`.
   */
  close(also?: readonly VersionId[]): Promise<TurnStatement>;
}

export function newHost(): HostRecord {
  return {
    file: newId<"file">(CLOCK, ENTROPY),
    session: newId<"session">(CLOCK, ENTROPY),
    turns: 0,
    track: false,
    author: AO_AUTHOR,
  };
}

const isBody = (path: string): boolean => path === "body.md" || path.startsWith("body/");

/** The body files of a folder's files by path, in their order, and the file each anchored line is in. */
function layoutOf(files: ReadonlyMap<string, string>): Layout {
  const fileOf = new Map<AnchorId, string>();
  const paths = [...files.keys()].filter(isBody);
  for (const path of paths)
    for (const m of (files.get(path) ?? "").matchAll(/^\{([0-9a-z]{6})\}/gmu))
      if (m[1] !== undefined && !fileOf.has(m[1] as AnchorId)) fileOf.set(m[1] as AnchorId, path);
  return { paths, fileOf };
}

/** What turned tracking on, --track or the file's own Track Changes setting; undefined: edits are direct. */
const trackedBy = (p: Paths, host: HostRecord): FolderSwitches["trackedBy"] =>
  host.track ? "asked" : fileTracks(new Uint8Array(readFileSync(p.file))) ? "file" : undefined;

/**
 * A new turn: the folder is written at the first open, and rebuilt without a write after it, the body in the files
 * laid out before. After a save, `refusedIn` names the files holding a line it refused, and the body is laid out anew
 * unless that moves a block of theirs (render/split.ts splitOf).
 */
export async function openTurn(
  p: Paths,
  host: HostRecord,
  refusedIn?: ReadonlySet<string>,
  direct = false,
): Promise<Turn> {
  const turns = host.turns + 1;
  writeHost(p, { ...host, turns });
  const sidecar = aoHost().sidecar(p.file);
  const laidOut = (await sidecar.carried(host.session, host.file))?.version ?? null;
  const door = new DiskVersionDoor(p, host.file, laidOut);
  // `direct`: a turn that writes what Word writes untracked, as a page count it lays out, where edits are tracked too.
  const by = direct ? undefined : trackedBy(p, host);
  const actor = aoHost().actor(host.author);
  const doc = openDocSession(
    {
      door,
      sidecar,
      entropy: ENTROPY,
      clock: CLOCK,
      policy: policyOf(
        by === undefined ? "direct" : "tracked",
        readOwnLists(p),
        readOwnTable(p),
        readTypedTables(p),
        actor.author,
      ),
      limits: DEFAULT_LIMITS,
      regex: regexRunner,
      calculator: NO_CALCULATOR,
      fonts: NO_FONTS,
      renderer: NO_RENDERER,
      attachments: NO_ATTACHMENTS,
      pdfium: NO_PDFIUM,
      pdfjs: NO_PDFJS,
    },
    host.session,
    `turn-${turns}` as TurnId,
    actor,
  );
  const store = new DiskFolderStore(host.file, p.folder);
  if (laidOut !== null) store.quiet();
  const kept = laidOut === null ? null : readLayout(p);
  const layout =
    kept === null || kept.paths.length === 0
      ? null
      : refusedIn === undefined
        ? kept
        : { ...kept, refusedIn };
  const tables = readKeptTables(p);
  const folder = await openFolderSession(
    doc,
    store,
    {
      ...SWITCHES,
      ...(by ? { trackedBy: by } : {}),
      ...(host.guide === undefined ? {} : { guide: host.guide }),
      ...(aoHost().citations() === null ? {} : { cites: true as const }),
    },
    () => layout,
    () => tables,
  );
  const base = store.loud();
  writeLayout(p, layoutOf(store.last()));
  const close = async (also: readonly VersionId[] = []): Promise<TurnStatement> => {
    const statement = await doc.closeTurn("end_of_turn");
    const carried = (await sidecar.carried(host.session, host.file))?.version;
    // The grounds stay for ao look, which counts the seed's pages beside the file's, and ao check; each save's versions for ao undo.
    const keep = new Set([
      door.onDisk().version,
      ...(carried === undefined ? [] : [carried]),
      ...door.grounds(),
      ...readUndos(p).flatMap((u) => [u.before, u.after]),
      ...also,
    ]);
    door.keepOnly(keep);
    await sidecar.keepOnly(keep);
    return statement;
  };
  const stamp = (): Promise<TurnStamp> =>
    sidecar.allocateStamp(host.file, aoHost().actor(host.author).author, CLOCK.now());
  const tracked = by !== undefined;
  return { file: host.file, doc, folder, store, door, laidOut, base, tracked, stamp, close };
}

/** The files the agent may change whose text on disk is not the turn's base: edits no save has taken. */
export async function unsaved(t: Turn): Promise<string[]> {
  const now = new Map((await t.store.read(t.file)).map((f) => [f.path, f.text] as const));
  return [...t.base]
    .filter(([path, text]) => t.store.mayChange(path) && now.get(path) !== text)
    .map(([path]) => path);
}

/** Those of the unsaved files whose edits ask something of the file: not styles.md changed in ao's own lines alone. */
export async function asking(t: Turn): Promise<string[]> {
  const now = new Map((await t.store.read(t.file)).map((f) => [f.path, f.text] as const));
  const own = (path: string): boolean =>
    path === STYLES_FILE && onlyOwnLines(t.base.get(path) ?? "", now.get(path) ?? "");
  return (await unsaved(t)).filter((path) => !own(path));
}
