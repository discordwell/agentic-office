// New tables parted by empty lines save in one save as written: in order, each with its own columns, one empty
// paragraph between two, directly and tracked, first in a new file or after an old file's last line.
import { readFileSync, rmSync } from "node:fs";
import { afterEach, describe, expect, it } from "vitest";
import type { OpenDocument } from "@agentic-office/contracts";
import {
  acceptRevisions,
  DEFAULT_LIMITS,
  mainDocumentPart,
  mintInitialAnchors,
  openPackage,
  partXml,
  rejectRevisions,
  revisionsOf,
} from "@agentic-office/service/core";
import { runAo } from "./cli.ts";
import { editBody, inserted, removeCopies, written } from "./testing/files.ts";
import { mainXml, wordFile } from "./testing/word.ts";

afterEach(removeCopies);

/** A new Word file whose body.md holds `lines` above its end line, saved; the save's answer. */
async function savedNew(lines: readonly string[], track: boolean) {
  const file = written("Fair.docx", new Uint8Array());
  rmSync(file);
  expect((await runAo(["new", file], {})).exit).toBe(0);
  editBody(file, (ls) => [...lines, ...ls.filter((l) => l.includes("⟦end of the document⟧"))]);
  const out = await runAo(["save", file, ...(track ? ["--track"] : [])], {});
  return { file, out };
}

/** The body in order: "P" and a paragraph's words, a table's column count and its first row's words. */
function shape(xml: string): string[] {
  const body = /<w:body>([\s\S]*)<\/w:body>/u.exec(xml)?.[1] ?? "";
  const words = (x: string): string =>
    [...x.matchAll(/<w:t(?: [^>]*)?>([^<]*)</gu)].map((m) => m[1]).join(" ");
  return [...body.matchAll(/<w:tbl>[\s\S]*?<\/w:tbl>|<w:p(?:\/>|[ >][\s\S]*?<\/w:p>)/gu)].map(
    ([x]) => {
      if (!x.startsWith("<w:tbl>")) return `P ${words(x)}`.trimEnd();
      const columns = (x.match(/<w:gridCol /gu) ?? []).length;
      return `${columns} columns: ${words(/<w:tr[ >][\s\S]*?<\/w:tr>/u.exec(x)?.[0] ?? "")}`;
    },
  );
}

/** The file's main part as accepting all or rejecting all leaves it. */
function decided(file: string, how: "accept" | "reject"): string {
  const r = openPackage(new Uint8Array(readFileSync(file)), DEFAULT_LIMITS);
  if (!r.ok) throw new Error(r.refusal.detail);
  let k = 0;
  const entropy = {
    bytes: (n: number) => new Uint8Array(n).map((_, i) => (i === n - 1 ? ++k : 0)),
  };
  const state = { doc: r.doc, anchors: mintInitialAnchors(r.doc, entropy) };
  const keys = revisionsOf(r.doc).entries.map((e) => e.key);
  const doc: OpenDocument = (
    how === "accept" ? acceptRevisions(state, keys) : rejectRevisions(state, keys)
  ).doc;
  const read = partXml(doc, mainDocumentPart(doc));
  return read?.ok === true ? read.xml.text : "";
}

const THREE = [
  "| Hours | Horas |",
  "| Bring a bag. | Lleve una bolsa. |",
  "",
  "| Day | Place | Time | Día | Sitio | Hora |",
  "| Monday | Quay | 9 | lunes | muelle | 9 |",
  "",
  "| After the fair | Después de la feria |",
  "| Go home. | Vaya a casa. |",
];
const SAVED = [
  "2 columns: Hours Horas",
  "P",
  "6 columns: Day Place Time Día Sitio Hora",
  "P",
  "2 columns: After the fair Después de la feria",
  "P",
];

describe("new tables parted by empty lines in one save", () => {
  for (const track of [false, true])
    for (const [name, lines, body] of [
      ["under a line", ["Top.", ...THREE], ["P Top.", ...SAVED]],
      ["first in a new file", THREE, SAVED],
    ] as const)
      it(`save in order, each with its own columns, ${name}${track ? ", tracked" : ""}`, async () => {
        const { file, out } = await savedNew(lines, track);
        expect(out.text).not.toMatch(/Not saved/u);
        expect(out.exit).toBe(0);
        if (!track) {
          expect(shape(mainXml(file))).toEqual(body);
          return;
        }
        expect(shape(decided(file, "accept"))).toEqual(body);
        expect(shape(decided(file, "reject"))).toEqual(["P"]);
      });

  it("save in order after an old file's last line", async () => {
    const p = (t: string): string => `<w:p><w:r><w:t>${t}</w:t></w:r></w:p>`;
    const file = wordFile("Fair.docx", `${p("One.")}${p("Two.")}`);
    expect((await runAo(["open", file], {})).exit).toBe(0);
    editBody(file, inserted("Two.", ...THREE.slice(0, 5)));
    const out = await runAo(["save", file], {});
    expect(out.text).not.toMatch(/Not saved/u);
    expect(shape(mainXml(file))).toEqual(["P One.", "P Two.", ...SAVED.slice(0, 4)]);
  });
});
