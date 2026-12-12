// A tracked redline reads like a person's: changed words close together in one phrase are one deletion and one
// insertion of that phrase (a kept stretch of fewer than three words between two changes goes with them), and a
// paragraph that is itself a tracked insertion carries no tracked formatting change of its own.
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { editBody, inserted, removeCopies } from "./testing/files.ts";
import { mainXml, wordFile } from "./testing/word.ts";

afterEach(removeCopies);

const para = (text: string, pPr = ""): string =>
  `<w:p>${pPr}<w:r><w:t xml:space="preserve">${text}</w:t></w:r></w:p>`;

/** The paragraph of the main part that holds `words`, inserted or deleted text included. */
function paragraphWith(file: string, words: string): string {
  const found = mainXml(file)
    .split(/(?=<w:p[ >])/u)
    .find((p) => p.replace(/<[^>]+>/gu, "").includes(words));
  if (found === undefined) throw new Error(`no paragraph holds ${words}`);
  return found.slice(0, found.indexOf("</w:p>") + 6);
}

/** Each deletion's and insertion's text in a paragraph, in order. */
const changes = (p: string): { del: string[]; ins: string[] } => ({
  del: [...p.matchAll(/<w:del [^>]*>(.*?)<\/w:del>/gu)].map((m) =>
    (m[1] ?? "").replace(/<[^>]+>/gu, ""),
  ),
  ins: [...p.matchAll(/<w:ins [^>]*>(.*?)<\/w:ins>/gu)].map((m) =>
    (m[1] ?? "").replace(/<[^>]+>/gu, ""),
  ),
});

async function trackedSave(text: string, from: string, to: string): Promise<string> {
  const file = wordFile("Notes.docx", para(text));
  await runAo(["open", file, "--track"], {});
  editBody(file, (lines) => lines.map((l) => l.replace(from, to)));
  const saved = await runAo(["save", file], {});
  if (saved.exit !== 0) throw new Error(saved.text);
  return file;
}

describe("a tracked replacement", () => {
  it("strikes and inserts changed words with one kept word between them as one phrase", async () => {
    const file = await trackedSave(
      "Store each kit below 8 degrees in the cold room.",
      "below 8 degrees in",
      "between 2 and 5 degrees, not frozen, in",
    );
    expect(changes(paragraphWith(file, "Store each kit"))).toEqual({
      del: ["below 8 degrees"],
      ins: ["between 2 and 5 degrees, not frozen,"],
    });
  });

  it("joins two changes two words apart, and keeps two changes three words apart apart", async () => {
    const near = await trackedSave(
      "Ship two boxes by road to the depot.",
      "two boxes by road",
      "four boxes by rail",
    );
    const far = await trackedSave(
      "Ship two large boxes by road to the depot.",
      "two large boxes by road",
      "four large boxes by rail",
    );
    expect({
      near: changes(paragraphWith(near, "Ship")),
      far: changes(paragraphWith(far, "Ship")),
    }).toEqual({
      near: { del: ["two boxes by road"], ins: ["four boxes by rail"] },
      far: { del: ["two", "road"], ins: ["four", "rail"] },
    });
  });
});

describe("a new paragraph in a tracked save", () => {
  it.each([
    ["in the save that adds it", 1],
    ["in a later save", 2],
  ])(
    "takes its own look %s with no tracked formatting change, its insertion alone tracked",
    async (_when, saves) => {
      const look = '<w:pPr><w:spacing w:after="100"/><w:ind w:left="720" w:hanging="720"/></w:pPr>';
      const file = wordFile(
        "Steps.docx",
        [para("4.1 Unpack the crate.", look), para("4.2 Check the seals.", look)].join(""),
      );
      await runAo(["open", file, "--track"], {});
      const LOOK = "[indent 36 pt · hanging 36 pt · 5 pt after] ";
      const line = "4.1a Count the parts.";
      editBody(file, inserted("4.1 Unpack the crate.", saves === 1 ? `${LOOK}${line}` : line));
      let saved = await runAo(["save", file], {});
      // The later save gives it a deeper indent than its neighbours': 54 pt, 1080 twentieths of a point.
      const left = saves === 1 ? 720 : 1080;
      if (saves === 2) {
        const deeper = "[indent 54 pt · hanging 36 pt · 5 pt after] ";
        editBody(file, (lines) =>
          lines.map((l) => l.replace(/\}\s*(?:\[[^\]]*\]\s*)?4\.1a /u, `} ${deeper}4.1a `)),
        );
        saved = await runAo(["save", file], {});
      }
      const p = paragraphWith(file, line);
      expect({
        exit: saved.exit,
        inserted: /<w:pPr>.*<w:rPr><w:ins [^>]*\/><\/w:rPr>.*<\/w:pPr>/u.test(p),
        indent: new RegExp(`<w:ind w:left="${left}" w:hanging="720"/>`, "u").test(p),
        formatChange: p.includes("PrChange"),
      }).toEqual({ exit: 0, inserted: true, indent: true, formatChange: false });
    },
  );
});
