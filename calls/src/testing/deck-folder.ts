// A deck's folder in memory, as `ao open` lays it out: its files, lines of them typed otherwise, and the
// passes of the save of them, with what the save did not write and why.
import { randomBytes } from "node:crypto";
import {
  CONTROL_DECK_ARM,
  CONTROL_DECK_VIEW,
  CONTROL_PDF_ARM,
  CONTROL_PDF_VIEW,
  CONTROL_SHEET_ARM,
  CONTROL_SHEET_VIEW,
  CONTROL_SWITCHES,
  DECK_TABLE,
  docRender,
  NO_CALCULATOR,
  NO_PDFIUM,
  NO_PDFJS,
  NO_RENDERER,
  withClosing,
} from "@agentic-office/contracts";
import type { Change } from "@agentic-office/deck/change";
import type { Layout } from "@agentic-office/deck/folder";
import { laidFrom } from "@agentic-office/deck/laid-out";
import { PASSES, savePass, type Before, type DeckPlace } from "@agentic-office/deck/pass";
import type { DeckTurn } from "@agentic-office/deck/turn";
import type { FileId } from "@agentic-office/files";
import { newId, type Entropy } from "@agentic-office/ids";
import { SideStore } from "@agentic-office/runtime/ao";
import { DEFAULT_LIMITS } from "@agentic-office/service/core";
import { packMetrics } from "@agentic-office/service/core/fit";
import { openDeckSession } from "@agentic-office/service/engine";
import { callRenderer } from "@agentic-office/tools";
import { regexRunner } from "@agentic-office/tools/regex";
import type { CallId, TurnId } from "@agentic-office/types";
import { MemoryDoor } from "../door.ts";
import { openFile } from "../open.ts";

const ENTROPY: Entropy = { bytes: (n) => new Uint8Array(randomBytes(n)) };
const CLOCK = { now: () => new Date("2027-05-04T09:00:00Z") };
const RENDER = callRenderer("mcp", withClosing([...DECK_TABLE, docRender], "built"));

const [file, session] = [newId<"file">(CLOCK, ENTROPY), newId<"session">(CLOCK, ENTROPY)];

type Held = Awaited<ReturnType<ConstructorParameters<typeof SideStore>[0]["load"]>>;
interface Beside {
  readonly pictures: Readonly<Record<string, Uint8Array>>;
  /** The deck in whose look it was made. */
  readonly like: Uint8Array | null;
}
/** Where a save works, a turn on the bytes as the command's, and a place of the same state for a save after it. */
type Place = DeckPlace & { bytes(): Uint8Array; again(): Place };
function placeOf(bytes: Uint8Array, beside: Beside, had: Held = null): Place {
  const { pictures, like } = beside;
  let held = had;
  const door = new MemoryDoor({ id: file, open: openFile(bytes) }, "file.pptx");
  const names = Object.keys(pictures).map((name) => ({ name, file: `image:${name}` as FileId }));
  const attachments = {
    list: () => names,
    find: (name: string) => names.find((a) => a.name === name) ?? { nearest: [] },
    read: (f: FileId) => Promise.resolve({ name: f.slice(6), bytes: pictures[f.slice(6)] ?? new Uint8Array() }),
  };
  const deps = {
    ...{ door, attachments, entropy: ENTROPY, clock: CLOCK, limits: DEFAULT_LIMITS, regex: regexRunner, fonts: packMetrics() },
    ...{ calculator: NO_CALCULATOR, renderer: NO_RENDERER, pdfium: NO_PDFIUM, pdfjs: NO_PDFJS },
    sidecar: new SideStore({ load: () => Promise.resolve(structuredClone(had)), save: (h) => Promise.resolve(void (held = structuredClone(h))) }, CLOCK.now()),
    policy: {
      ...{ modeOf: () => "direct" as const, protectedParts: () => [], docArm: () => CONTROL_SWITCHES, closing: "built" as const },
      ...{ sheetView: () => CONTROL_SHEET_VIEW, sheetArm: () => CONTROL_SHEET_ARM, pdfView: () => CONTROL_PDF_VIEW, pdfArm: () => CONTROL_PDF_ARM },
      ...{ deckView: () => CONTROL_DECK_VIEW, deckArm: () => CONTROL_DECK_ARM, maxOpsPerTurn: Number.MAX_SAFE_INTEGER },
      ...{ literalText: true, wholeRead: true, everyLook: true, deckLike: () => like },
    },
  };
  let turns = 0;
  const open = (): DeckTurn => {
    const turn = ++turns;
    const s = openDeckSession(deps, session, `turn-${turn}` as TurnId, { principal: "local", kind: "person", author: "Ann Teal" });
    let calls = 0;
    const call = (): CallId => `call-${turn}-${++calls}` as CallId;
    return { s, render: RENDER, call, version: () => door.now().version, bytes: () => door.now().bytes, write: (tool, input) => s.write(tool, input, call()), close: async () => void (await s.closeTurn("end_of_turn")) };
  };
  return { own: null, overs: new Map(), layOut: laidFrom, open, there: (name) => name in pictures, wrote: () => undefined, putBack: (v) => Promise.resolve(door.putBack(v)), bytes: () => door.now().bytes, again: () => placeOf(door.now().bytes, beside, held) };
}

/** The line without its anchors. */
export const bare = (line: string): string => line.replace(/ ?\{[a-z0-9]+\}(?=:)|\{[a-z0-9]+\} ?/gu, "");

export class DeckFolder {
  readonly file: Uint8Array;
  readonly #place: Place;
  /** The folder as it was laid out, which a save is held against. */
  readonly layout: Layout;
  /** What the first layout found, which every save after it is held against. */
  readonly #first: Pick<Layout, "own" | "overs">;
  constructor(place: Place, layout: Layout, first: Pick<Layout, "own" | "overs"> = layout) {
    [this.#place, this.layout, this.#first, this.file] = [place, layout, first, place.bytes()];
  }
  /** Whether its file has the bytes of the other's. */
  same(other: DeckFolder): boolean {
    return Buffer.from(this.file).equals(other.file);
  }
  /** A file of the folder, a slide's by its number, as its lines. */
  lines(of: string | number): string[] {
    const path = typeof of === "string" ? of : (this.layout.base.slides[of - 1]?.file ?? "");
    const text = this.layout.files.get(path)?.text;
    if (text === undefined) throw new Error(`no file ${of}`);
    return text.trimEnd().split("\n");
  }
  /** A slide's lines with no anchors and no ⚑. */
  slide(n: number): string[] {
    return this.lines(n).filter((l) => !l.includes("⚑")).map(bare);
  }
  /** What the folder flags on a slide. */
  flags(n: number): string[] {
    return this.lines(n).filter((l) => l.includes("⚑")).map((l) => bare(l).trim());
  }
  /** The slides' files in their order. */
  get slides(): readonly string[] {
    return this.layout.base.slides.map((s) => s.file);
  }
  /** The anchor of the first line of a slide that holds these words. */
  anchor(n: number, words: string): string {
    const line = this.lines(n).find((l) => l.includes(words));
    const anchor = /\{([a-z0-9]+)\}/u.exec(line ?? "")?.[1];
    if (anchor === undefined) throw new Error(`no line of slide ${n} holds ${words}`);
    return `{${anchor}}`;
  }
  /** The folder saved with files typed anew: made of the lines each has, a new one of its text, or, as null, taken out. */
  async saved(typed: Readonly<Record<string, ((lines: string[]) => readonly string[]) | string | null>>): Promise<SavedFolder> {
    const files = new Map([...this.layout.files].flatMap(([path, f]) => (f.editable ? [[path, f.text] as const] : [])));
    for (const [name, to] of Object.entries(typed)) {
      const path = /^\d+$/u.test(name) ? (this.layout.base.slides[Number(name) - 1]?.file ?? "") : name;
      if (to === null) files.delete(path);
      else files.set(path, typeof to === "string" ? to : `${to(this.lines(path)).join("\n")}\n`);
    }
    const place = Object.assign(this.#place.again(), { own: this.#first.own ?? null, overs: this.#first.overs ?? new Map() });
    const not: string[] = [];
    const did: string[] = [];
    const written: Change[] = [];
    const noted: string[] = [];
    const mine = files;
    let [layout, given, prev]: [Layout, ReadonlyMap<string, string>, Before | null] = [this.layout, files, null];
    for (let n = 0; n < PASSES; n++) {
      const pass = await savePass(place, layout.base, given, prev);
      if (pass === null) throw new Error("the folder is of another version of the file");
      not.push(...pass.leftOut.map(({ at, why }) => `${bare((pass.mine.get(at.file) ?? "").split("\n")[(at.line ?? 0) - 1] ?? at.file).trim()} | ${why}`), ...pass.read.turned.failed);
      did.push(...pass.done.written.flatMap((c) => (c.quiet === true ? [] : [bare(c.what)])));
      written.push(...pass.done.written);
      noted.push(...pass.noted.map((x) => x.note));
      layout = pass.read.layout;
      given = new Map([...layout.files].flatMap(([path, f]) => (f.editable && !pass.files.has(path) ? [[path, f.text] as const] : [])).concat([...pass.files].flatMap(([path, text]) => (text === null ? [] : [[path, text] as const]))));
      if (pass.again === null) break;
      prev = { again: pass.again, cut: pass.cut };
    }
    return new SavedFolder(place, layout, this.#first, { not, did, noted, written, mine, left: given });
  }
}

export class SavedFolder extends DeckFolder {
  /** The lines the save did not write, each with why, those it wrote, and what it read otherwise than it was typed. */
  readonly not: readonly string[];
  readonly did: readonly string[];
  readonly noted: readonly string[];
  /** The changes the save made and the folder's files as they were typed, for what is said of a save. */
  readonly written: readonly Change[];
  readonly mine: ReadonlyMap<string, string>;
  /** The folder's files as the save leaves them, with the lines it did not write as they were typed. */
  readonly left: ReadonlyMap<string, string>;
  constructor(place: Place, layout: Layout, first: Pick<Layout, "own" | "overs">, of: Pick<SavedFolder, "not" | "did" | "noted" | "written" | "mine" | "left">) {
    super(place, layout, first);
    [this.not, this.did, this.noted, this.written, this.mine, this.left] = [of.not, of.did, of.noted, of.written, of.mine, of.left];
  }
}

/**
 * The deck's folder. `made`: as this work's own, so that every ⚑ shows, and not only those that come after the first
 * look; `pictures`: the files beside it; `like`: the deck in whose look it was made.
 */
export async function deckFolder(bytes: Uint8Array, { made = false, pictures = {}, like = null }: { readonly made?: boolean; readonly pictures?: Readonly<Record<string, Uint8Array>>; readonly like?: Uint8Array | null } = {}): Promise<DeckFolder> {
  const place = placeOf(bytes, { pictures, like });
  const none = { signs: new Map(), habits: new Set<string>(), faint: new Set<string>() };
  const layout = await laidFrom(place.open(), { base: null, own: made ? none : null, was: null, flagged: new Set(), keep: [] });
  return new DeckFolder(place, layout, made ? { own: none, overs: new Map() } : layout);
}
