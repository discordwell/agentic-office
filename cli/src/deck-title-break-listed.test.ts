// A title's written line break in the properties' list of slide titles: a space, as PowerPoint lists a title's break
// (a deck it saved whose title ends in a break lists that title ending in a space), never the folder's own mark for
// it. The slide keeps its break.
import { readFileSync } from "node:fs";
import { writePptx } from "@agentic-office/bench/generator/pptx";
import { DEFAULT_LIMITS, openPackage, partXml } from "@agentic-office/service/core";
import type { PartName } from "@agentic-office/types";
import { afterEach, expect, it } from "vitest";
import { ao, edit } from "./testing/deck-folder.ts";
import { removeCopies, written } from "./testing/files.ts";

afterEach(removeCopies);

const surgery = (): Uint8Array =>
  writePptx({
    title: "Surgery",
    theme: {
      name: "Office",
      colors: {
        dk1: "000000",
        lt1: "FFFFFF",
        dk2: "44546A",
        lt2: "E7E6E6",
        accent1: "4472C4",
        accent2: "ED7D31",
        accent3: "A5A5A5",
        accent4: "FFC000",
        accent5: "5B9BD5",
        accent6: "70AD47",
        hlink: "0563C1",
        folHlink: "954F72",
      },
      major: "Calibri Light",
      minor: "Calibri",
    },
    sectionTitleSize: 40,
    slides: [
      {
        layout: "Title Only",
        pieces: [
          {
            kind: "shape",
            name: "Title 1",
            ph: { type: "title", idx: 0 },
            body: { paras: [{ runs: [{ text: "Heron Lane surgery: spring review" }] }] },
          },
        ],
      },
    ],
    charts: [],
    media: [],
  });

function part(file: string, name: string): string {
  const o = openPackage(new Uint8Array(readFileSync(file)), DEFAULT_LIMITS, ["presentation"]);
  const x = o.ok ? partXml(o.doc, name as PartName) : null;
  if (x?.ok !== true) throw new Error(`${name} does not read`);
  return x.xml.text;
}

it("lists a title broken over two lines with a space at the break", async () => {
  const file = written("Surgery.pptx", surgery());
  await ao("open", file);
  edit(file, 1, /Heron Lane/u, (l) => l.replace("surgery: spring", "surgery:↵spring"));
  const save = await ao("save", file);
  const titles = [...part(file, "/docProps/app.xml").matchAll(/<vt:lpstr>([^<]*)<\/vt:lpstr>/gu)];
  expect({
    exit: save.exit,
    listed: titles.at(-1)?.[1],
    broken: /surgery:<\/a:t><\/a:r><a:br\b/u.test(part(file, "/ppt/slides/slide1.xml")),
  }).toEqual({ exit: 0, listed: "Heron Lane surgery: spring review", broken: true });
});
