// The path facts a host's check reads for a tool with a path constraint. A relative path is read against the root, and
// `..` is resolved by text, because the check sees no file system: a link inside the root that leads out of it
// is the sandbox's to stop, not this rule's.
import type { JsonPointer, PathConstraint } from "./contract.ts";

export interface PathFact {
  /** The pointer of the input field, with array indexes filled in: "/changes/2/path". */
  readonly pointer: JsonPointer;
  readonly given: string;
  /** The path as it resolves, with `.` and `..` gone. */
  readonly resolved: string;
  readonly inside: boolean;
}

export function pathFacts(constraint: PathConstraint, input: unknown): readonly PathFact[] {
  const facts: PathFact[] = [];
  for (const pointer of constraint.pointers) {
    for (const { at, value } of select(input, segments(pointer), "")) {
      const values: { at: JsonPointer; v: unknown }[] = Array.isArray(value)
        ? value.map((v, i) => ({ at: `${at}/${i}`, v }))
        : [{ at, v: value }];
      for (const { at: where, v } of values) {
        if (typeof v !== "string") continue;
        const resolved = resolve(constraint.within, v);
        facts.push({
          pointer: where,
          given: v,
          resolved,
          inside: within(constraint.within, resolved),
        });
      }
    }
  }
  return facts;
}

function segments(pointer: JsonPointer): string[] {
  if (pointer === "") return [];
  return pointer
    .slice(1)
    .split("/")
    .map((s) => s.replaceAll("~1", "/").replaceAll("~0", "~"));
}

function select(
  value: unknown,
  path: readonly string[],
  at: JsonPointer,
): { at: JsonPointer; value: unknown }[] {
  const [head, ...rest] = path;
  if (head === undefined) return value === undefined ? [] : [{ at, value }];
  if (head === "*") {
    if (!Array.isArray(value)) return [];
    return value.flatMap((item, i) => select(item, rest, `${at}/${i}`));
  }
  if (typeof value !== "object" || value === null || !(head in value)) return [];
  return select((value as Record<string, unknown>)[head], rest, `${at}/${head}`);
}

function resolve(root: string, path: string): string {
  const absolute = path.startsWith("/") ? path : `${root}/${path}`;
  const out: string[] = [];
  for (const part of absolute.split("/")) {
    if (part === "" || part === ".") continue;
    if (part === "..") out.pop();
    else out.push(part);
  }
  return `/${out.join("/")}`;
}

function within(root: string, resolved: string): boolean {
  return resolved === root || resolved.startsWith(`${root}/`);
}
