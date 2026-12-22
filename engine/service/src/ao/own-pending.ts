// What a save did to the agent's own pending changes, read from the ↳ lines the folder shows under each line before it
// and after: a change that only undoes one of them leaves no mark, and a direct save's words inside one stay pending,
// so neither "tracked" nor "made directly" says how the file stands.
import type { LineAt } from "@agentic-office/contracts/folder";

/** `back`: it took back a pending change and left none in its place. `stays`: its words are pending still. */
export type OwnMark = "back" | "stays";
interface Line {
  readonly k: string;
  readonly at: LineAt;
  readonly anchor?: string | null;
}
/** The mark of a change's line, null for a change that touches no pending change of the agent's. */
export type OwnMarks = (c: Line) => OwnMark | null;

type Texts = ReadonlyMap<string, string>;
const OWN = /^\s*↳ your pending (.+)$/u;
const ATTACHED = /^\s*↳ /u;
/** How the pending insertion of a whole line reads: no words of another's go when the line goes. */
const OWN_LINE = "paragraph break insertion";
const LED = /^\{([0-9a-z]{6})\}/u;

/** Each {anchor} line's pending changes of the agent's, and each file's lines. */
function readOwn(texts: Texts): {
  readonly by: ReadonlyMap<string, readonly string[]>;
  readonly lines: ReadonlyMap<string, readonly string[]>;
} {
  const by = new Map<string, string[]>();
  const lines = new Map<string, readonly string[]>();
  for (const [file, text] of texts) {
    if (!file.endsWith(".md")) continue;
    const all = text.split("\n");
    lines.set(file, all);
    let on: string[] = [];
    for (const l of all) {
      const own = OWN.exec(l)?.[1];
      if (own !== undefined) on.push(own);
      else if (!ATTACHED.test(l)) {
        const anchor = LED.exec(l)?.[1];
        on = [];
        if (anchor !== undefined) by.set(anchor, on);
      }
    }
  }
  return { by, lines };
}

/** The items of `a` that `b` holds no equal of, each of `b` standing for one. */
function without(a: readonly string[], b: readonly string[]): string[] {
  const left = [...b];
  return a.filter((x) => {
    const k = left.indexOf(x);
    if (k >= 0) left.splice(k, 1);
    return k < 0;
  });
}

/** `was` and `now`: the folder's files before the save and after it; `tracked`: whether the save tracks its changes. */
export function ownPending(was: Texts, now: Texts, tracked: boolean): OwnMarks {
  const [before, after] = [readOwn(was), readOwn(now)];
  const markOf = (had: readonly string[], has: readonly string[]): OwnMark | null => {
    const fresh = without(has, had);
    if (fresh.length === 0) return without(had, has).length === 0 ? null : "back";
    return tracked ? null : "stays";
  };
  return (c) => {
    if (c.k === "deleted") {
      const had = before.by.get(c.anchor ?? "") ?? [];
      return had.some((l) => l.startsWith(OWN_LINE)) && !after.by.has(c.anchor ?? "") ? "back" : null;
    }
    if (c.k !== "text" && c.k !== "op") return null;
    const anchor = LED.exec(after.lines.get(c.at.file)?.[c.at.line - 1] ?? "")?.[1] ?? "";
    return markOf(before.by.get(anchor) ?? [], after.by.get(anchor) ?? []);
  };
}

/** What a change's line says after its words of the agent's own pending change it touched. */
export const ownText = (mark: OwnMark | null): string =>
  mark === null
    ? ""
    : mark === "back"
      ? " (takes back a pending change of yours, which leaves no mark of it)"
      : " (touches a pending change of yours, which stays pending)";

/**
 * How the changes `lines` stand in the file, as the save made them (`how`, "tracked as "Agent""), but for those that
 * took back a pending change or stay in one.
 */
export function ownHow(own: OwnMarks, lines: readonly Line[], how: string): string {
  const marks = lines.map(own);
  const back = marks.filter((m) => m === "back").length;
  const stays = marks.filter((m) => m === "stays").length;
  if (stays > 0) return `${how}, but for words in pending changes of yours, which stay tracked`;
  if (back === 0 || !how.startsWith("tracked")) return how;
  const what = `${back === 1 ? "takes" : "take"} back what was pending`;
  return back === lines.length ? `which ${what} and ${back === 1 ? "tracks" : "track"} nothing new` : `${how}, but for ${back} that ${what}`;
}
