// What a change of a PDF's printed words must hold to: words drawn twice change twice, a text the file says for them
// goes with them, a scan, a signed file and a locked one are refused with what to do, and an edit no save took is
// never dropped without a word.
import { readFileSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { inflateSync } from "node:zlib";
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { drawnPdf, words } from "./testing/drawn-pdf.ts";
import { removeCopies, written } from "./testing/files.ts";
import { textPdf } from "./testing/page-files.ts";
import { pdfBytes, stream } from "./testing/pdf-bytes.ts";
import { printedText, printedWords, wordsMade } from "./testing/printed-words.ts";
import { HELVETICA } from "./testing/stamp-pages.ts";

afterEach(removeCopies);

const at = (x: number, y: number, text: string): string => `BT /F1 24 Tf ${x} ${y} Td (${text}) Tj ET`;
const GATE = "BT /F1 12 Tf 72 600 Td (Pay at the gate.) Tj ET";
const sheet = (content: string, more = ""): string =>
  written(
    "Gate.pdf",
    pdfBytes([
      "<< /Type /Catalog /Pages 2 0 R >>",
      "<< /Type /Pages /Kids [3 0 R] /Count 1 >>",
      `<< /Type /Page /Parent 2 0 R /MediaBox [0 0 612 792] /Contents 4 0 R /Resources << /Font << /F1 5 0 R >> ${more} >> >>`,
      stream("", content),
      HELVETICA,
    ]),
  );

/** Every stream of a file as it reads once inflated, and the bytes between them. */
function plain(file: string): string {
  const bytes = readFileSync(file);
  const text = bytes.toString("latin1");
  const streams = [...text.matchAll(/stream\r?\n/gu)].flatMap((m) => {
    const from = m.index + m[0].length;
    try {
      return [inflateSync(bytes.subarray(from)).toString("latin1")];
    } catch {
      return [];
    }
  });
  return [text, ...streams].join("\n");
}

describe("words a page holds more than once", () => {
  const cases: readonly (readonly [string, string, string])[] = [
    ["a shadow drawn under them", `0.7 g ${at(73.5, 698.5, "Entry costs 12 pounds")} 0 g ${at(72, 700, "Entry costs 12 pounds")}`, ""],
    ["themselves drawn again for a bolder look", `${at(72, 700, "Entry costs 12 pounds")} ${at(72.4, 700, "Entry costs 12 pounds")}`, ""],
    ["hidden letters under them for a search", `${at(72, 700, "Entry costs 12 pounds")} 3 Tr ${at(72, 700, "Entry costs 12 pounds")} 0 Tr`, ""],
    [
      "a text the content says for them",
      "BT /F1 24 Tf 72 700 Td (Entry costs ) Tj /Span << /ActualText (12 pounds) >> BDC (12 pounds) Tj EMC ET",
      "",
    ],
    [
      "a text a property list says for them",
      "BT /F1 24 Tf 72 700 Td (Entry costs ) Tj /Span /P1 BDC (12 pounds) Tj EMC ET",
      "/Properties << /P1 << /ActualText (12 pounds) /MCID 0 >> >>",
    ],
  ];
  it.each(cases)("changes them with %s", async (_, content, more) => {
    const file = sheet(`${content}\n${GATE}`, more);
    const save = await wordsMade(file, [["12 pounds", "15 pounds"]]);
    expect(save.exit, save.text).toBe(0);
    const text = plain(file);
    expect({ printed: (await printedText(file)).includes("12"), old: /\(12 pounds\)|costs 12/u.test(text) }).toEqual({
      printed: false,
      old: false,
    });
    expect(new Set((await printedWords(file)).map((w) => w.text))).toEqual(
      new Set(["Entry", "costs", "15", "pounds", "Pay", "at", "the", "gate."]),
    );
  });
});

describe("a file whose printed words stay", () => {
  const stays = async (file: string, old: string, now: string): Promise<string> => {
    const before = readFileSync(file);
    const save = await wordsMade(file, [[old, now]]);
    expect({ exit: save.exit, same: readFileSync(file).equals(before) }).toEqual({ exit: 1, same: true });
    expect(readFileSync(join(`${file}.ao`, "pages", "01.md"), "utf8")).toContain(old);
    return save.text;
  };

  it("is a scan, whose picture a reader would still see", async () => {
    const bytes = readFileSync(new URL("./testing/from-pdf/ocr.pdf", import.meta.url));
    const file = written("Letter.pdf", new Uint8Array(bytes));
    await runAo(["open", file], {});
    const line = readFileSync(join(`${file}.ao`, "pages", "01.md"), "utf8").split("\n")[1] ?? "";
    const [word = ""] = /\p{L}{4,}/u.exec(line) ?? [];
    expect(await stays(file, word, [...word].reverse().join(""))).toContain("a reader would still see the old words");
  });

  it("is signed, with the line that makes a copy to change", async () => {
    const signed = textPdf([{ lines: ["Lease of the lower field, 40 acres"], keys: " /Annots [6 0 R]" }], " /AcroForm << /Fields [6 0 R] /SigFlags 3 >>", [
      "<< /FT /Sig /T (Sealer) /V 7 0 R /Type /Annot /Subtype /Widget /Rect [0 0 0 0] /P 3 0 R /F 132 >>",
      "<< /Type /Sig /Filter /Adobe.PPKLite /SubFilter /adbe.pkcs7.detached /Name (Ward Brennick) /ByteRange [0 10 20 10] /Contents <00> >>",
    ]);
    const text = await stays(written("lease.pdf", signed), "40 acres", "44 acres");
    expect(text).toContain("lease.pdf is signed by Ward Brennick, and a change to its pages would break the signature");
    expect(text).toContain('ao new "lease copy.pdf" --from "lease.pdf"');
  });

  it("is locked by its owner against a change of its text", async () => {
    const locked = readFileSync(
      new URL("../../engine/service/src/core/pdf/objects/crypt/testing/aes-pages.pdf", import.meta.url),
    );
    const text = await stays(written("keys.pdf", new Uint8Array(locked)), "sheet one", "sheet six");
    expect(text).toContain("keys.pdf is encrypted, and the permissions its owner set forbid a change to its pages");
    expect(text).not.toContain("signed");
  });
});

describe("a page's words changed in the folder and not saved", () => {
  const CARD = drawnPdf([[words(72, 60, "Half day: 18 pounds"), words(72, 90, "Full day: 31 pounds")]]);
  const edited = async (file: string): Promise<string> => {
    await runAo(["open", file], {});
    const page = join(`${file}.ao`, "pages", "01.md");
    writeFileSync(page, readFileSync(page, "utf8").replace("31 pounds", "33 pounds"));
    return page;
  };

  it("stay through an open, and the next save writes them", async () => {
    const file = written("Card.pdf", CARD);
    const page = await edited(file);
    const open = await runAo(["open", file], {});
    expect({ said: open.text.includes("holds edits no save took: pages/01.md"), kept: readFileSync(page, "utf8").includes("33 pounds") }).toEqual({
      said: true,
      kept: true,
    });
    expect((await runAo(["save", file], {})).exit).toBe(0);
    expect(await printedText(file)).toContain("33 pounds");
  });

  it("are named where another program changed the page meanwhile", async () => {
    const file = written("Card.pdf", CARD);
    await edited(file);
    writeFileSync(file, drawnPdf([[words(72, 60, "Half day: 20 pounds"), words(72, 90, "Full day: 31 pounds")]]));
    const open = await runAo(["open", file], {});
    expect(open.text).toMatch(/pages\/01\.md line \d+: you wrote ".*33 pounds"/u);
  });
});
