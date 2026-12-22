// What a drawing shows, kept in the PNG itself as a text chunk: a mark of the content it was drawn from and how large.
// So a look that runs out of time can tell the pictures drawn before that show the file as it is from those of an
// earlier one, wherever they lie, with no record beside them.
import { createHash } from "node:crypto";
import { closeSync, existsSync, openSync, readdirSync, readSync, rmSync } from "node:fs";
import { join } from "node:path";
import { crc32 } from "node:zlib";

/** Of what a picture was drawn, and, where a look asked for more than the usual, its size or region. */
export interface Shows {
  readonly of: string;
  readonly how: string;
}

const KEY = "ao-shows";
/** A PNG's signature and its first chunk, IHDR, which every other follows. */
const HEAD = 33;

const digest = (data: string | Uint8Array): string =>
  createHash("sha256").update(data).digest("hex").slice(0, 32);

/** What a picture of this file, or of what these words stand for, shows. */
export const showsOf = (content: string | Uint8Array, how = ""): Shows => ({
  of: digest(content),
  how: how === "" ? "" : digest(how),
});

/** The PNG with what it shows in it. */
export function showing(png: Uint8Array, { of, how }: Shows): Uint8Array {
  const body = Buffer.from(`tEXt${KEY}\0${of} ${how}.`, "latin1");
  const chunk = Buffer.alloc(body.length + 8);
  chunk.writeUInt32BE(body.length - 4, 0);
  body.copy(chunk, 4);
  chunk.writeUInt32BE(crc32(body), body.length + 4);
  return Buffer.concat([png.subarray(0, HEAD), chunk, png.subarray(HEAD)]);
}

/** What the picture at `path` shows; null where it does not say. */
function shownIn(path: string): Shows | null {
  const at = openSync(path, "r");
  try {
    const head = Buffer.alloc(HEAD + 128);
    const text = head.toString("latin1", HEAD + 4, readSync(at, head, 0, head.length, 0));
    const [, of, how] = /^tEXtao-shows\0([0-9a-f]{32}) ([0-9a-f]*)\./u.exec(text) ?? [];
    return of === undefined ? null : { of, how: how ?? "" };
  } finally {
    closeSync(at);
  }
}

/** Whether ao drew the picture at `path`. */
export const drawnByAo = (path: string): boolean => shownIn(path) !== null;

const same = (was: Shows | null, now: Shows): boolean => was?.of === now.of && was.how === now.how;

/**
 * Whether the picture a look would draw at `path` is there from before and shows the same; one of an earlier slide, or
 * that does not say, is removed.
 */
export function rightStill(path: string, now: Shows): boolean {
  if (!existsSync(path)) return false;
  const was = shownIn(path);
  if (was?.of !== now.of) rmSync(path, { force: true });
  return same(was, now);
}

/** A picture drawn before this look, of the page or slide with this number, that shows it as it is. */
export interface Before {
  readonly n: number;
  readonly path: string;
}

/** The pictures drawn before that stand in for those a look had no time for. */
export const beforeLines = (unit: "page" | "slide", before: readonly Before[]): string[] =>
  before.length === 0
    ? []
    : [
        `Drawn before, and right still, as ${before.length === 1 ? `this ${unit} has` : `these ${unit}s have`} not changed since:`,
        ...before.map(({ n, path }) => `${path} · ${unit} ${n}`),
      ];

/**
 * The pages asked for that a look had no time to draw: those a look before drew, which show the file as it is, and
 * whether others of them are there from an earlier file, whose pages a change can have moved. Pictures of pages past
 * the last, `count` (null: not known), go.
 */
export interface PagesThere {
  readonly right: readonly Before[];
  readonly older: boolean;
}

export function pagesThere(
  dir: string,
  now: Shows,
  asked: (n: number) => boolean,
  count: number | null = null,
): PagesThere {
  const there = (existsSync(dir) ? readdirSync(dir) : []).sort().flatMap((name): Before[] => {
    const n = /^page-(\d+)\.png$/u.exec(name)?.[1];
    return n === undefined ? [] : [{ n: Number(n), path: join(dir, name) }];
  });
  const past = there.filter(({ n, path }) => count !== null && n > count && drawnByAo(path));
  for (const { path } of past) rmSync(path, { force: true });
  const late = there.filter((g) => asked(g.n) && !past.includes(g));
  const right = late.filter(({ path }) => same(shownIn(path), now));
  return { right, older: right.length < late.length };
}

/** What a look that ran out of time says of the pictures there from before. */
export const pagesThereLines = ({ right, older }: PagesThere, dir: string): string[] => [
  ...beforeLines("page", right),
  ...(older ? [`Other pages' pictures in ${dir} are of the file as it was before its last change.`] : []),
];
