// Any page list of made-up files, through the page writer's entry: the written file has that many pages, each of its
// source's size, turned by its own turn plus the list's, drawing its source's words, in the list's order.
import * as fc from "fast-check";
import { describe, expect, test } from "vitest";
import type { FileId, ListedPage, PageTurn } from "@agentic-office/types";
import { arrayOf, dictOf, openObjects, type ObjectDoc } from "../objects/index.ts";
import { buildPdf, streamBody, type BuildObject } from "../objects/testing/build.ts";
import { pageTree, resolve } from "../read/index.ts";
import { writePages } from "./index.ts";

const TURNS: readonly PageTurn[] = [0, 90, 180, 270];

/** A page as a test lays it out: its size, its own turn, and the word it prints. */
interface Made {
  readonly size: readonly [number, number];
  readonly rotate: PageTurn;
  readonly word: string;
}

/** Pages with their own sizes and turns, or, with `inherit`, the first page's size set on the page tree for all. */
function filePdf(pages: readonly Made[], inherit: boolean): Uint8Array {
  const n = pages.length;
  const box = (p: Made): string => `/MediaBox [0 0 ${p.size.join(" ")}]`;
  const tree = inherit && pages[0] !== undefined ? ` ${box(pages[0])}` : "";
  const objects: BuildObject[] = [
    { num: 1, body: "<< /Type /Catalog /Pages 2 0 R >>" },
    {
      num: 2,
      body: `<< /Type /Pages /Kids [${pages.map((_, k) => `${3 + k} 0 R`).join(" ")}] /Count ${n}${tree} >>`,
    },
    ...pages.map((p, k) => ({
      num: 3 + k,
      body: `<< /Type /Page /Parent 2 0 R${inherit ? "" : ` ${box(p)}`} /Rotate ${p.rotate} /Contents ${3 + n + k} 0 R /Resources << /Font << /F1 ${3 + 2 * n} 0 R >> >> >>`,
    })),
    ...pages.map((p, k) => ({
      num: 3 + n + k,
      body: streamBody("", `BT /F1 12 Tf 72 72 Td (${p.word}) Tj ET`),
    })),
    { num: 3 + 2 * n, body: "<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica >>" },
  ];
  return buildPdf(objects, "/Root 1 0 R");
}

async function opened(bytes: Uint8Array): Promise<ObjectDoc> {
  const r = await openObjects(bytes);
  if (!r.ok) throw new Error(JSON.stringify(r.refusal));
  return r.doc;
}

/** The words a page's content draws, in order. */
function wordsOf(doc: ObjectDoc, page: ReturnType<typeof pageTree>[number]): string[] {
  const c = page.dict.get("Contents") ?? null;
  const parts = c?.t === "ref" ? [c] : [...(arrayOf(resolve(doc, c)) ?? [])];
  return parts.flatMap((part) => {
    const data = part.t === "ref" ? doc.decoded(part.v) : null;
    const text = data instanceof Uint8Array ? new TextDecoder("latin1").decode(data) : "";
    return [...text.matchAll(/\(([^)]*)\)\s*Tj/gu)].map((m) => m[1] ?? "");
  });
}

const made = (file: string, sizes: readonly number[], turns: readonly PageTurn[]): Made[] =>
  turns.map((rotate, k) => ({
    size: [200 + (sizes[k] ?? 0), 300 + 7 * k],
    rotate,
    word: `${file}p${String(k + 1)}`,
  }));

/** The files: the file itself, then up to two attached files whose pages take their size from the page tree. */
const files = fc.record({
  own: fc.array(fc.constantFrom(...TURNS), { minLength: 1, maxLength: 6 }),
  attached: fc.array(fc.integer({ min: 1, max: 4 }), { maxLength: 2 }),
  sizes: fc.array(fc.integer({ min: 0, max: 400 }), { minLength: 6, maxLength: 6 }),
});

/** Each page of the files once at most, in any order, at least one, each with a turn. */
const lists = files.chain((f) => {
  const pool = [
    ...f.own.map((_, k) => ({ file: -1, page: k })),
    ...f.attached.flatMap((count, i) => Array.from({ length: count }, (_, k) => ({ file: i, page: k }))),
  ];
  return fc.tuple(
    fc.constant(f),
    fc.shuffledSubarray(pool, { minLength: 1 }),
    fc.array(fc.constantFrom(...TURNS), { minLength: pool.length, maxLength: pool.length }),
  );
});

describe("a page list written whole", () => {
  test("has its count, and each page its source's size, turn plus the list's turn, and words, in order", async () => {
    await fc.assert(
      fc.asyncProperty(lists, async ([f, picked, turns]) => {
        const ownPages = made("own", f.sizes, f.own);
        const attachedPages = f.attached.map((count, i) =>
          made(`att${String(i)}`, [f.sizes[0] ?? 0], Array<PageTurn>(count).fill(0)),
        );
        const own = await opened(filePdf(ownPages, false));
        const attached = new Map(
          await Promise.all(
            attachedPages.map(async (pages, i) => {
              const name = `att${String(i)}.pdf`;
              const doc = await opened(filePdf(pages, true));
              return [`pdf:${name}` as FileId, { name, doc }] as const;
            }),
          ),
        );
        const keys = pageTree(own).map((n) => n.key);
        const list: ListedPage[] = picked.map((p, at) => {
          const turn = turns[at] ?? 0;
          const ownKey = keys[p.page];
          if (p.file === -1 && ownKey !== undefined) return { own: ownKey, turn };
          return { file: `pdf:att${String(p.file)}.pdf` as FileId, page: p.page + 1, turn };
        });
        const r = writePages({ own: { name: "own.pdf", doc: own }, attached, pages: list });
        if (!r.ok) throw new Error(JSON.stringify(r.refusal));
        const doc = await opened(r.bytes);
        const written = pageTree(doc);
        const source = (p: (typeof picked)[number]): Made | undefined =>
          p.file === -1 ? ownPages[p.page] : (attachedPages[p.file] ?? [])[p.page];
        const asked = picked.map((p, at) => {
          const s = source(p);
          const size = p.file === -1 ? s?.size : attachedPages[p.file]?.[0]?.size;
          return { size, rotate: ((s?.rotate ?? 0) + (turns[at] ?? 0)) % 360, words: [s?.word] };
        });
        expect(
          written.map((n) => ({
            size: [n.boxes.media[2] - n.boxes.media[0], n.boxes.media[3] - n.boxes.media[1]],
            rotate: n.rotate,
            words: wordsOf(doc, n),
          })),
        ).toEqual(asked);
        expect(dictOf(resolve(doc, dictOf(doc.trailer)?.get("Root")))?.get("Pages")?.t).toBe("ref");
      }),
      { numRuns: 60, seed: 4127 },
    );
  });
});
