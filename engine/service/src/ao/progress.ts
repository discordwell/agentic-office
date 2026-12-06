// What ao says while a long command runs, before its answer. main.ts prints it at once; the tests and the MCP server
// hear nothing.
let say: (line: string) => void = () => {};

export const progressTo = (to: (line: string) => void): void => {
  say = to;
};

export const progress = (line: string): void => {
  say(line);
};

/** A save of more changed lines than this says first that it is long. */
export const LONG_SAVE_LINES = 150;

const ANCHORED = /^\{([0-9a-z]{6})\}/u;
const isBody = (path: string): boolean => path === "body.md" || path.startsWith("body/");

/**
 * True when the folder's body files now hold under half of the anchored lines they were laid out with: the source's
 * files were emptied, not edited.
 */
export function mostTaken(
  base: ReadonlyMap<string, string>,
  now: ReadonlyMap<string, string>,
): boolean {
  const anchors = (files: ReadonlyMap<string, string>): Set<string> =>
    new Set(
      [...files]
        .filter(([path]) => isBody(path))
        .flatMap(([, text]) => text.split("\n").flatMap((l) => ANCHORED.exec(l)?.[1] ?? [])),
    );
  const had = anchors(base);
  const left = anchors(now);
  const kept = [...had].filter((a) => left.has(a)).length;
  return had.size >= 8 && kept * 2 < had.size;
}

/** The lines that differ between the folder's files as laid out and as they are now, edited files only. */
export function changedLines(
  base: ReadonlyMap<string, string>,
  now: ReadonlyMap<string, string>,
): number {
  let n = 0;
  for (const [path, text] of now) {
    const was = base.get(path);
    if (was === undefined || was === text) continue;
    const before = new Set(was.split("\n"));
    const after = new Set(text.split("\n"));
    for (const l of after) if (!before.has(l)) n++;
    for (const l of before) if (!after.has(l)) n++;
  }
  return n;
}
