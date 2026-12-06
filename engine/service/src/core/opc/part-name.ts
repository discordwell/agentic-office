// Part names (ECMA-376 Part 2): the safe-unzip rules for ZIP item names, the equivalence that makes two
// entries one part, and relationship targets.
import type { PackageRefusal } from "@agentic-office/contracts";
import type { PartName } from "@agentic-office/types";
import { decodeUtf8 } from "../xml/codec.ts";

/** The part name of a ZIP item: a slash, then the item name. */
export function partNameOf(item: string): PartName {
  return `/${item}` as PartName;
}

/** The ZIP item name of a part. */
export function itemNameOf(part: PartName): string {
  return part.slice(1);
}

function percentDecoded(name: string): string {
  if (!name.includes("%")) return name;
  const bytes: number[] = [];
  for (let i = 0; i < name.length; i++) {
    const c = name.charCodeAt(i);
    const hex = name.slice(i + 1, i + 3);
    if (c === 0x25 && /^[0-9A-Fa-f]{2}$/.test(hex)) {
      bytes.push(Number.parseInt(hex, 16));
      i += 2;
    } else if (c < 0x80) bytes.push(c);
    else return name;
  }
  return decodeUtf8(Uint8Array.from(bytes)) ?? name;
}

/**
 * Two names that give one key are one part. The standard compares case-insensitive ASCII after
 * percent-decoding; full lower-casing is stricter, so it also catches names a case-folding file system merges.
 */
export function partKey(name: string): string {
  const decoded = percentDecoded(name).toLowerCase();
  return decoded.startsWith("/") ? decoded : `/${decoded}`;
}

const refuse = (reason: PackageRefusal["reason"], detail: string): PackageRefusal => ({
  reason,
  detail,
});

/** Why a ZIP item name cannot be a part, or null. An unpacked package can never write outside its folder. */
export function itemNameProblem(item: string): PackageRefusal | null {
  const shown = JSON.stringify(item);
  if (item === "") return refuse("zip_malformed", "an entry has an empty name");
  if (item.endsWith("/")) return refuse("folder_entry", `entry ${shown} is a folder`);
  if (item.includes("\\")) return refuse("path_traversal", `entry ${shown} has a backslash`);
  if (item.startsWith("/")) return refuse("path_traversal", `entry ${shown} is an absolute path`);
  if (/^[A-Za-z]:/.test(item)) return refuse("path_traversal", `entry ${shown} names a drive`);
  for (let i = 0; i < item.length; i++) {
    const c = item.charCodeAt(i);
    if (c < 0x20 || c === 0x7f)
      return refuse("path_traversal", `entry ${shown} has a control character`);
  }
  for (const segment of item.split("/")) {
    const decoded = percentDecoded(segment);
    if (segment === "" || decoded === "." || decoded === "..")
      return refuse("path_traversal", `entry ${shown} has the segment ${JSON.stringify(segment)}`);
    if (decoded.includes("/") || decoded.includes("\\"))
      return refuse("path_traversal", `entry ${shown} encodes a path separator`);
  }
  return null;
}

/** The internal target of a relationship from source (null: the package itself), or null for an outside one. */
export function resolveTarget(source: PartName | null, target: string): PartName | null {
  const hash = target.indexOf("#");
  const path = hash === -1 ? target : target.slice(0, hash);
  if (path === "" || /^[A-Za-z][A-Za-z0-9+.-]*:/.test(path)) return null;
  const base = source === null ? "/" : source.slice(0, source.lastIndexOf("/") + 1);
  const segments: string[] = [];
  for (const segment of (path.startsWith("/") ? path : base + path).split("/")) {
    if (segment === "" || segment === ".") continue;
    if (segment === "..") {
      if (segments.pop() === undefined) return null;
    } else segments.push(segment);
  }
  return segments.length === 0 ? null : (`/${segments.join("/")}` as PartName);
}

/** The source of a relationships part: a part, null for the package, undefined when rels is not one. */
export function relationshipsSource(rels: PartName): PartName | null | undefined {
  const m = /^(.*)\/_rels\/([^/]*)\.rels$/i.exec(rels);
  if (m === null) return undefined;
  const folder = m[1] ?? "";
  const file = m[2] ?? "";
  if (file === "") return folder === "" ? null : undefined;
  return `${folder}/${file}` as PartName;
}

/** The relationships part of a source part, or of the package when source is null. */
export function relationshipsPartOf(source: PartName | null): PartName {
  if (source === null) return "/_rels/.rels" as PartName;
  const slash = source.lastIndexOf("/");
  return `${source.slice(0, slash)}/_rels/${source.slice(slash + 1)}.rels` as PartName;
}
