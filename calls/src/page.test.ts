// The page on the calls, run as it stands: what it shows of an answer is what the call answers.
import { readFileSync } from "node:fs";
import { expect, test } from "vitest";
import * as calls from "./index.ts";
import { field, HEADING, ITEM, marked, para, run, word } from "./testing/word.ts";

const PAGE = readFileSync(new URL("../README.md", import.meta.url), "utf8");
/** A line that shows what it gives. */
const SHOWN = /^(?!const |await )(.+); \/\/ (.+)$/u;
/** The calls that the page is of; one that is refused ends the test with its words. */
const { change, check, compare, cut, join, make, origin, read } = calls;
const OWN = Object.fromEntries(
  Object.entries({ change, check, compare, cut, join, make, origin, read }).map(([name, call]) => [
    name,
    async (...given: readonly unknown[]) => {
      const r = await (call as (...x: readonly unknown[]) => Promise<{ readonly ok: boolean; readonly refused?: readonly { readonly said: string }[] }>)(...given);
      if (!r.ok) throw new Error(`${name}: ${r.refused?.[0]?.said}`);
      return r;
    },
  ]),
);

const RULES = word(
  [
    para(run("Moorings"), { props: HEADING }),
    para(run("A boat is moored fore and aft."), { props: ITEM }),
    para(run("The fee is due on 1 April."), { props: ITEM }),
    para(marked("_Ref1", 1, run("A key that is lost is paid for.")), { props: ITEM }),
    para(run("The price of a key, as clause ") + field("REF _Ref1 \\r \\h", "3") + run(" says, is on the board.")),
  ].join(""),
);
async function files(rules: Uint8Array): Promise<ReadonlyMap<string, Uint8Array>> {
  const tuesday = await change(rules, [{ find: "fore and aft", text: "bow and stern" }], { author: "Per Strand", tracked: false });
  if (!tuesday.ok) throw new Error(tuesday.refused[0]?.said);
  return new Map([["rules.docx", rules], ["rules-tuesday.docx", tuesday.file], ["letter.docx", word(para(run("Dear [Name],")) + para(run("the fee is [Fee] a year.")))]]);
}

test("every example of the page gives what the page says", async () => {
  const lines = [...PAGE.matchAll(/^```js\n(.*?)^```$/gmsu)].flatMap((m) => (m[1] ?? "").split("\n")).filter((l) => !l.startsWith("import "));
  const code = lines.map((l) => {
    const [, gives, shown] = SHOWN.exec(l) ?? [];
    return gives === undefined ? l : `shown(${JSON.stringify(gives)}, ${gives}, ${shown});`;
  });
  const held = await files(RULES);
  const seen: string[] = [];
  const beside = {
    ...OWN,
    readFile: async (name: string) => held.get(name),
    writeFile: async () => undefined,
    inAnEditor: async (file: Uint8Array) => {
      const r = await change(file, [{ find: "bow and stern", text: "bow and stern at all times" }], { author: "Per Strand", tracked: false });
      return r.ok ? r.file : null;
    },
    shown: (what: string, is: unknown, said: unknown) => {
      expect(is, what).toEqual(said);
      seen.push(what);
    },
  };
  const run = new Function(...Object.keys(beside), `return (async () => {\n${code.join("\n")}\n})();`) as (...given: readonly unknown[]) => Promise<void>;
  await run(...Object.values(beside));
  expect(seen).toHaveLength(code.filter((l) => l.startsWith("shown(")).length);
  // Each call has an example of its own.
  for (const name of Object.keys(OWN)) expect(PAGE).toContain(`## ${name}: `);
});
