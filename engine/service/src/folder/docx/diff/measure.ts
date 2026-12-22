// A measure past what the core takes, a size of 2000 pt or 9000 pt before a line: read off the operation a line's words
// make, by the limits the operation's own schema has, since an operation past them is one the save's record of its
// operations cannot hold.
import { DocOpSchema } from "@agentic-office/contracts";
import type { DocOp } from "@agentic-office/types";

/** What a field measures, in a refusal's words, and the unit its number has. */
const FIELDS: Readonly<Record<string, readonly [string, string]>> = {
  size: ["a font size", " pt"],
  font: ["a font's name", " characters"],
  spaceBefore: ["the space before a line", " pt"],
  spaceAfter: ["the space after a line", " pt"],
  lineSpacing: ["line spacing", ""],
  left: ["an indent", " pt"],
  right: ["a right indent", " pt"],
  first: ["a first line's indent", " pt"],
  pos: ["a tab stop", " pt"],
  tabs: ["a line's tab stops", ""],
  points: ["a width or height", " pt"],
  widths: ["a column's width", " pt"],
  gutter: ["the room between columns", " pt"],
};

interface Issue {
  readonly code?: string;
  readonly path?: readonly PropertyKey[];
  readonly errors?: readonly (readonly Issue[])[];
  readonly maximum?: number;
  readonly minimum?: number;
  readonly inclusive?: boolean;
}

/** Every issue of the schema of the operation's own kind, a union's among them, each with its whole path. */
function flat(issues: readonly Issue[], at: readonly PropertyKey[] = []): Issue[] {
  return issues.flatMap((i) => {
    const path = [...at, ...(i.path ?? [])];
    if (i.errors === undefined) return [{ ...i, path }];
    const own = i.errors.find((e) => !e.some((x) => x.path?.[0] === "op"));
    return own === undefined ? [] : flat(own, path);
  });
}

const valueAt = (op: unknown, path: readonly PropertyKey[]): unknown =>
  path.reduce<unknown>((v, k) => (v as Record<PropertyKey, unknown> | undefined)?.[k], op);

const round = (n: number): number => Math.round(n * 100) / 100;

/** The first measure of `op` past its limit, in words, and the most or least it takes; null where each is in it. */
export function pastLimit(op: DocOp): { readonly said: string; readonly takes: string } | null {
  const read = DocOpSchema["~standard"].validate(op);
  if (read instanceof Promise || read.issues === undefined) return null;
  for (const i of flat(read.issues as readonly Issue[])) {
    const limit = i.code === "too_big" ? i.maximum : i.code === "too_small" ? i.minimum : undefined;
    const field = FIELDS[String((i.path ?? []).findLast((k) => typeof k === "string"))];
    if (limit === undefined || field === undefined) continue;
    const value = valueAt(op, i.path ?? []);
    const n = typeof value === "number" ? round(value) : ((value as { length?: number })?.length ?? 0);
    const [what, unit] = field;
    const most = i.code === "too_big" ? "at most" : i.inclusive === false ? "more than" : "at least";
    return { said: `${what} of ${n}${unit} is not one a save writes`, takes: `${most} ${limit}${unit}` };
  }
  return null;
}
