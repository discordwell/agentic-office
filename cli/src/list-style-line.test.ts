// A line that names a style which numbers its paragraphs, as a new file's List Bullet does, is saved as that style's
// item: two such lines in a new file are two bullets of one list, and the folder shows each as one. A line refused
// for joining the list of the item its [like] names is told a line that works with the items' indent in place of its
// own, once, and that line, written, saves.
import { rmSync } from "node:fs";
import { afterEach, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { bodyLines, editBody, removeCopies, written } from "./testing/files.ts";
import { mainXml } from "./testing/word.ts";

afterEach(removeCopies);

const JOBS = ["Wax the gate hinge.", "Rake the gravel."];

/** Each paragraph of the body holding one of `words`: its paragraph properties. */
const looks = (xml: string, words: readonly string[]): (string | undefined)[] => {
  const paras = [...xml.matchAll(/<w:p[ >][\s\S]*?<\/w:p>/gu)].map(([p]) => p);
  return words.map((w) => {
    const p = paras.find((x) => x.includes(w));
    return p === undefined ? undefined : (/<w:pPr>[\s\S]*?<\/w:pPr>/u.exec(p)?.[0] ?? "");
  });
};

it("a new file's lines tagged [List Bullet] are saved as two bullets of one list", async () => {
  const file = written("Porch jobs.docx", new Uint8Array());
  rmSync(file);
  expect((await runAo(["new", file], {})).exit).toBe(0);
  editBody(file, (ls) => [
    ...JOBS.map((j) => `[List Bullet] ${j}`),
    ...ls.filter((l) => l.includes("⟦end of the document⟧")),
  ]);
  const out = await runAo(["save", file], {});
  expect({ exit: out.exit, refused: out.text.includes("join the list") }, out.text).toEqual({
    exit: 0,
    refused: false,
  });
  const [first, second] = looks(mainXml(file), JOBS);
  expect(first).toContain('<w:pStyle w:val="ListBullet"/>');
  expect(second).toBe(first);
  expect(bodyLines(file).filter((l) => / - ⟨•⟩ /u.test(l))).toEqual(
    JOBS.map((j) => expect.stringMatching(new RegExp(` - ⟨•⟩ ${j.replace(".", "\\.")}$`, "u"))),
  );
});

it("a line refused for joining a list is told the items' indent once; written, it saves", async () => {
  const file = written("Tank steps.docx", new Uint8Array());
  rmSync(file);
  expect((await runAo(["new", file], {})).exit).toBe(0);
  const steps = ["Close the valve.", "Drain the tank.", "Refill the tank."];
  editBody(file, (ls) => [
    "Before the frost:",
    ...steps.map((s, i) => `${i + 1}. ${s}`),
    "Done by noon.",
    ...ls.filter((l) => l.includes("⟦end of the document⟧")),
  ]);
  expect((await runAo(["save", file], {})).exit).toBe(0);
  const second = bodyLines(file).find((l) => l.includes("Drain the tank.")) ?? "";
  const two = /^\{([0-9a-z]{6})\}/u.exec(second)?.[1];
  const added = "2A. Check the seal.";
  const line = `[indent 18 pt · hanging 18 pt · like {${two}}] ${added}`;
  editBody(file, (ls) => ls.flatMap((l) => (l === second ? [l, line] : [l])));
  const refused = await runAo(["save", file], {});
  const instead = refused.text
    .split("\n")
    .flatMap((l) => /^ {2}write instead: (.*)$/u.exec(l)?.[1] ?? []);
  expect({ exit: refused.exit, instead }, refused.text).toEqual({
    exit: 1,
    instead: [`[indent 18 pt · hanging 18 pt] ${added}`],
  });
  editBody(file, (ls) => ls.map((l) => (l.endsWith(added) ? (instead[0] ?? l) : l)));
  const saved = await runAo(["save", file], {});
  expect(saved.exit, saved.text).toBe(0);
  expect(bodyLines(file).filter((l) => l.includes("⟨"))).toEqual(
    steps.map((s, i) => expect.stringContaining(`⟨${i + 1}.⟩ ${s}`)),
  );
});
