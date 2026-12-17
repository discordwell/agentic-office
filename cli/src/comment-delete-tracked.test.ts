// A comment whose range sits inside a pending insertion splits it in two halves in the file, which the folder lists as
// one change. Deleting the comment leaves that change one: a save that accepts it and deletes the comment writes both,
// and a save that only deletes the comment still lists the insertion on one line.
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { bodyLines, editBody, removeCopies } from "./testing/files.ts";
import { mainXml, wordFile } from "./testing/word.ts";

afterEach(removeCopies);

const p = (t: string): string => `<w:p><w:r><w:t xml:space="preserve">${t}</w:t></w:r></w:p>`;
const OLD = "Members meet by 1 May to agree the next season. No member must stay.";
const NEW = "Each berth renews yearly until its holder resigns in April.";
const TERMS = [p("Boathouse terms"), p(OLD), p("Dues are paid each quarter.")].join("");
const isUnder = (l: string): boolean => /^\s*↳ /u.test(l);

/** The file after two tracked saves: the clause replaced whole, then a comment on its new words. */
async function commented(): Promise<string> {
  const file = wordFile("Boathouse terms.docx", TERMS);
  expect((await runAo(["open", file, "--track"], {})).exit).toBe(0);
  editBody(file, (ls) => ls.map((l) => (isUnder(l) ? l : l.replace(OLD, NEW))));
  expect((await runAo(["save", file, "--track"], {})).exit).toBe(0);
  editBody(file, (ls) =>
    ls.flatMap((l) =>
      !isUnder(l) && l.includes(NEW) ? [l, '  ↳ comment on "renews yearly": Ask first.'] : [l],
    ),
  );
  expect((await runAo(["save", file, "--track"], {})).exit).toBe(0);
  return file;
}

/** The ↳ lines under the clause's line. */
function under(file: string): string[] {
  const ls = bodyLines(file);
  const at = ls.findIndex((l) => !isUnder(l) && l.includes(NEW));
  const out: string[] = [];
  for (let k = at + 1; isUnder(ls[k] ?? ""); k++) out.push((ls[k] ?? "").trim());
  return out;
}

describe("a comment deleted from inside a pending insertion", () => {
  it("is deleted in the save that accepts the insertion and its deletion", async () => {
    const file = await commented();
    editBody(file, (ls) =>
      ls.flatMap((l) =>
        /^\s*↳ comment #/u.test(l) ? [] : [l.replace(/^(\s*↳ your )pending /u, "$1accept ")],
      ),
    );
    const out = await runAo(["save", file, "--track"], {});
    const xml = mainXml(file);
    expect({
      exit: out.exit,
      pending: /<w:(ins|del) /u.test(xml),
      comments: /<w:commentReference /u.test(xml),
      clause: bodyLines(file).some((l) => l.endsWith(` ${NEW}`)),
    }).toEqual({ exit: 0, pending: false, comments: false, clause: true });
  });

  it("leaves the insertion one change, listed on one line", async () => {
    const file = await commented();
    editBody(file, (ls) => ls.filter((l) => !/^\s*↳ comment #/u.test(l)));
    const out = await runAo(["save", file, "--track"], {});
    expect(out.exit, out.text).toBe(0);
    expect(under(file).filter((l) => l.includes("insertion"))).toEqual([
      expect.stringContaining(`"${NEW.slice(0, -1)}"`),
    ]);
  });
});
