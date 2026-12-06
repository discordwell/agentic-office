// The write half of the malformed-markup property, as a function of its run count: a write into a
// block whose revision markup is malformed gets the typed refusal the read half gives that block, never an exception
// and never a write; a write beside sound markup of another author applies or is refused with a reason, and never
// throws.
import type { DocOp } from "@agentic-office/types";
import type { ApplyOutcome } from "@agentic-office/contracts";
import { verifyEffect } from "../guard/index.ts";
import { unsafeShape } from "../revisions/read/index.ts";
import { p, r } from "../wml/docx.fixture.ts";
import { pick, random } from "../wml/seeded.fixture.ts";
import { anchorOf, apply, open, reopen } from "./ops.fixture.ts";

const KINDS = ["ins", "del", "moveTo"] as const;
const AUTHORS = ["present", "absent", "blank"] as const;
const IDS = ["numeric", "word", "missing"] as const;

/** A run inside 0 to 3 revision wrappers, each with its attributes well formed or not, holding w:t or w:delText. */
function shapeXml(rand: () => number, k: number): string {
  let n = 10 * k;
  const attrs = (): string => {
    n += 1;
    const id = pick(rand, IDS, [8, 1, 1]);
    const author = pick(rand, AUTHORS, [8, 1, 1]);
    const i = id === "missing" ? "" : ` w:id="${id === "numeric" ? n : `r${n}`}"`;
    const a = author === "absent" ? "" : ` w:author="${author === "blank" ? " " : "Priya Raman"}"`;
    return `${i}${a} w:date="2026-11-02T10:31:00Z"`;
  };
  const wrappers = Array.from({ length: Math.floor(rand() * 4) }, () => pick(rand, KINDS));
  const deleted = wrappers.includes("del") === rand() < 0.8;
  const text = deleted ? "w:delText" : "w:t";
  let xml = `<w:r><${text} xml:space="preserve">fee ${k}</${text}></w:r>`;
  for (const w of [...wrappers].reverse()) xml = `<w:${w}${attrs()}>${xml}</w:${w}>`;
  return xml;
}

function attempt(run: () => ApplyOutcome): ApplyOutcome | string {
  try {
    return run();
  } catch (error) {
    return `threw ${String(error)}`;
  }
}

/** `count` generated shapes, each written into twice: what went wrong, and how many shapes were malformed. */
export function writeProblems(count: number): {
  readonly wrong: string[];
  readonly malformed: number;
} {
  const rand = random(2408);
  const wrong: string[] = [];
  let malformed = 0;
  for (let k = 0; k < count; k++) {
    const xml = shapeXml(rand, k);
    const base = open({
      body: `${p(r("Before "), xml, r(" after."))}${p(r("A plain paragraph."))}`,
    });
    const anchor = anchorOf(base, "Before");
    const unsafe = unsafeShape(base, anchor);
    const ops: DocOp[][] = [
      [{ op: "replace_text", anchor, expect: "Before", replace: "Prior" }],
      [{ op: "delete_blocks", targets: [{ anchor, expect: "Before" }] }],
    ];
    if (unsafe !== null) malformed++;
    for (const batch of ops) {
      const out = attempt(() => apply(base, batch));
      if (typeof out === "string") wrong.push(`${xml}: ${out}`);
      else if (unsafe !== null && (out.ok || JSON.stringify(out.reason) !== JSON.stringify(unsafe)))
        wrong.push(
          `${xml}: ${batch[0]?.op} gave ${JSON.stringify(out.ok ? "applied" : out.reason)}, not ${JSON.stringify(unsafe)}`,
        );
      else if (out.ok && verifyEffect(base, reopen(out.next), out.effect).length > 0)
        wrong.push(`${xml}: the guard objects`);
    }
  }
  return { wrong, malformed };
}
