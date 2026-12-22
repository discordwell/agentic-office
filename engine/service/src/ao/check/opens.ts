// Whether a file opens as it should in its own program: a part named and not there, an id given twice, a marker opened
// and never closed, a cell or a table no program reads. What the old file had wrong is its own.
import type { OpenDocument } from "@agentic-office/contracts";
import { packageParts, relationshipsOf, scan } from "../../core/index.ts";
import type { Finding } from "./things.ts";

const SAID = 3;
const NAMES_NONE = /\.rels$|\[Content_Types\]\.xml$/iu;

/** What is wrong with the package itself, in words, whatever the format. */
export function packageFaults(doc: OpenDocument): string[] {
  const parts = packageParts(doc);
  const there = new Set(parts.map((p) => p.name.toLowerCase()));
  const s = scan(doc);
  const comments = [...(s.ids.get("comment") ?? [])].filter(([, n]) => n > 1);
  return [
    ...parts.flatMap((p) =>
      relationshipsOf(doc, p.name).flatMap((r) =>
        r.external || r.part === null || there.has(r.part.toLowerCase()) ? [] : [`${p.name} names ${r.part}, which is not in the file`],
      ),
    ),
    ...[...s.broken].map((k) => k.split("|")).map(([part, rel]) => `${part ?? ""} uses ${rel ?? ""}, which leads to no part`),
    ...[...s.unbound].map((part) => `${part} uses a name whose namespace it does not declare`),
    ...[...s.unclosed].map((k) => k.split("|")).map(([marker, id]) => `a ${(marker ?? "").replaceAll("_", " ")} (${id ?? ""}) is opened and never closed`),
    ...comments.map(([id]) => `two comments have the id ${id}`),
    ...parts.filter((p) => p.contentType === null && !NAMES_NONE.test(p.name)).map((p) => `[Content_Types].xml gives ${p.name} no type`),
  ];
}

/** What a person does about a file that no longer opens cleanly. */
export const AGAIN = "Write it again from the file as it was, keeping what each part names";

/** `was`: the faults of the old file, or null for none known. `fix`: what puts them right, given those that are new. */
export function openFindings(program: string, was: readonly string[] | null, now: readonly string[], fix: (faults: readonly string[]) => string = () => AGAIN): Finding[] {
  const had = new Set(was ?? []);
  const all = [...new Set(now)].filter((f) => !had.has(f));
  if (all.length === 0) return [];
  return [
    {
      key: "does not open cleanly",
      at: "the file",
      seen: `${program} may ask to repair it or drop a part: ${all.slice(0, SAID).join("; ")}${all.length > SAID ? `; and ${all.length - SAID} more` : ""}`,
      fix: fix(all),
      rank: 1,
    },
  ];
}
