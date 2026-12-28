// A slide, a master or a sheet read once for as long as every part it is read from stays as it was. A write makes a new
// draft that shares each part it did not touch with the one before, so a file read again after it reads what changed alone.
import type { OpenDocument, PackageRefusal } from "@agentic-office/contracts";
import type { PartName } from "@agentic-office/types";
import { transitionalType } from "./kind.ts";
import { packagePart, relationshipsOf, type PackagePart } from "./package.ts";
import { partKey } from "./part-name.ts";
import type { Relationship } from "./relationships.ts";

type Read<T> =
  | { readonly ok: true; readonly value: T }
  | { readonly ok: false; readonly refusal: PackageRefusal };

/** A part as a document holds it: the same objects in another document hold the same bytes. */
interface Held {
  readonly name: PartName;
  /** Null for the part itself where something made of it stands for it. */
  readonly part: PackagePart | undefined | null;
  readonly rels: readonly Relationship[];
}

interface Kept {
  readonly from: readonly Held[];
  readonly beside: readonly unknown[];
  readonly value: unknown;
}

const KEPT = new WeakMap<object, Kept>();

const heldIn = (doc: OpenDocument, name: PartName): Held => ({
  name,
  part: packagePart(doc, name),
  rels: relationshipsOf(doc, name),
});

const typeOf = (r: Relationship): string => transitionalType(r.type).replace(/^.*\//u, "");

/** `part` and every part its relationships lead to, but by those of the types in `past`. */
function reached(doc: OpenDocument, part: PartName, past: ReadonlySet<string>): Held[] {
  const seen = new Set([partKey(part)]);
  const out = [heldIn(doc, part)];
  for (const h of out)
    for (const r of h.rels) {
      if (r.part === null || past.has(typeOf(r))) continue;
      if (seen.has(partKey(r.part))) continue;
      seen.add(partKey(r.part));
      out.push(heldIn(doc, r.part));
    }
  return out;
}

const stays = (doc: OpenDocument, h: Held): boolean => {
  const now = heldIn(doc, h.name);
  return (h.part === null || now.part === h.part) && now.rels === h.rels;
};

/**
 * What `read` makes of `part`, taken as read before where the part, all its relationships lead to and each of
 * `beside`, what else it is read from, are the same. `past`: the types of the relationships not followed, whose parts
 * `read` takes nothing from, or takes as one of `beside`. `by`: what `read` takes of the part itself, where that is not
 * all of it: the part may be another one while this is the same.
 */
export function readOnce<T>(
  doc: OpenDocument,
  part: PartName,
  past: ReadonlySet<string>,
  beside: readonly unknown[],
  read: () => Read<T>,
  by?: object,
): Read<T> {
  const own = by ?? packagePart(doc, part);
  const had = own === undefined ? undefined : KEPT.get(own);
  if (
    had !== undefined &&
    had.beside.length === beside.length &&
    had.beside.every((x, k) => x === beside[k]) &&
    had.from.every((h) => stays(doc, h))
  )
    return { ok: true, value: had.value as T };
  const r = read();
  if (r.ok && own !== undefined) {
    const [self, ...others] = reached(doc, part, past);
    const from = self === undefined || by === undefined ? [self ?? [], others].flat() : [{ ...self, part: null }, ...others];
    KEPT.set(own, { from, beside, value: r.value });
  }
  return r;
}
