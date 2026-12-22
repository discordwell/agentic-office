// A heading typed into a document whose headings are set by hand, larger than its text, is set as they are; one that
// stands out among them is not the one it follows.
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { editBody, removeCopies } from "./testing/files.ts";
import { mainXml, wordFile } from "./testing/word.ts";

afterEach(removeCopies);

const SPACE = '<w:spacing w:before="300" w:after="100"/>';
const face = (half: number): string =>
  `<w:rFonts w:ascii="Georgia" w:hAnsi="Georgia"/><w:color w:val="1F3864"/><w:sz w:val="${half}"/>`;
const heading = (t: string, level: number, half: number): string =>
  `<w:p><w:pPr><w:pStyle w:val="Heading${level}"/>${SPACE}</w:pPr><w:r><w:rPr>${face(half)}</w:rPr><w:t>${t}</w:t></w:r></w:p>`;
const text = (t: string): string => `<w:p><w:r><w:t>${t}</w:t></w:r></w:p>`;

/** The spacing and the words' own look of the heading "Mooring", typed at the end with its marker, once saved. */
async function made(body: string, marker: string, flags: string[]): Promise<string> {
  const file = wordFile("Boatyard.docx", body);
  await runAo(["open", file], {});
  editBody(file, (ls) =>
    ls.flatMap((l) => (l.includes("⟦end of the document⟧") ? [`${marker} Mooring`, "Moor bows out.", l] : [l])),
  );
  const out = await runAo(["save", file, ...flags], {});
  expect(out.exit, out.text).toBe(0);
  const [p = ""] = [...mainXml(file).matchAll(/<w:p[ >][\s\S]*?<\/w:p>/gu)].map(([x]) => x).filter((x) => x.includes("Mooring"));
  return (/<w:spacing [^>]*\/>/u.exec(p)?.[0] ?? "") + (/<w:r><w:rPr>([\s\S]*?)<\/w:rPr>/u.exec(p)?.[1] ?? "");
}

describe.each([
  ["direct", []],
  ["tracked", ["--track"]],
] as [string, string[]][])("a new heading, %s", (_, flags) => {
  it("is set as the headings of its level are", async () => {
    const body = heading("Slipway", 1, 36) + text("Greased monthly.") + heading("Winch", 1, 36) + text("Oiled too.");
    expect(await made(body, "#", flags)).toBe(SPACE + face(36));
  });

  it("goes by its own level where the document has two", async () => {
    const body = heading("Slipway", 1, 36) + heading("Rail", 2, 28) + text("Greased monthly.") + heading("Winch", 1, 36);
    expect(await made(body, "##", flags)).toBe(SPACE + face(28));
  });

  it("is not set as the one of them that is larger than the rest", async () => {
    const body = heading("Slipway", 1, 36) + text("Greased monthly.") + heading("Winch", 1, 36) + heading("All boats", 1, 56);
    expect(await made(body, "#", flags)).toBe(SPACE + face(36));
  });
});
