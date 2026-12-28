// The equations of a Word file that LibreOffice leaves blank. Its Math part draws them, and a Linux package may split
// that part off: the drawing then has a gap for each, with no word of it, and the lines under it stand higher than in
// Word. Whoever looks at such pages would mend an equation that is whole in the file. A deck's and a workbook's are
// drawn, from the picture Office keeps beside each. On a Mac and on Windows, LibreOffice comes with all its parts.
import { existsSync, realpathSync } from "node:fs";
import { dirname, join } from "node:path";
import { plural } from "@agentic-office/contracts/view";
import { sofficeOf } from "@agentic-office/host/soffice";
import { wordEquations } from "@agentic-office/service/print";
import { and } from "@agentic-office/service/ao";
import type { BodyLine, PageSpan } from "./page-lines.ts";

/** Whether the LibreOffice that draws here has its Writer and no Math; false where its parts are not beside it. */
export function noMath(env: NodeJS.ProcessEnv): boolean {
  const soffice = sofficeOf(env);
  if (soffice === null || !existsSync(soffice)) return false;
  const parts = dirname(realpathSync(soffice));
  return existsSync(join(parts, "libswlo.so")) && !existsSync(join(parts, "libsmlo.so"));
}

/** Whether these lines hold an equation that LibreOffice leaves blank here. */
export const leavesBlank = (lines: readonly BodyLine[], env: NodeJS.ProcessEnv): boolean =>
  lines.some((l) => l.equations !== undefined) && noMath(env);

/** Pages drawn: their numbers and the folder lines each holds. */
interface Drawn {
  readonly pages: readonly number[];
  readonly spans: readonly (PageSpan | null)[];
  readonly lines: readonly BodyLine[];
}

/** The pages of `count` equations, each on the last page that starts at or before its line; null where not all are known. */
function pagesOf({ pages, spans, lines }: Drawn, count: number): number[] | null {
  const held = lines.flatMap((l, i) => (l.equations === undefined ? [] : [{ i, n: l.equations }]));
  if (held.reduce((n, l) => n + l.n, 0) !== count) return null;
  const on = held.map(({ i }) => pages[spans.findLastIndex((s) => s !== null && s.first <= i)]);
  return on.some((n) => n === undefined) ? null : [...new Set(on.flatMap((n) => n ?? []))];
}

/** What a look says of the equations its pages leave blank; nothing where it leaves none. */
export function blankLines(bytes: Uint8Array, drawn: Drawn, env: NodeJS.ProcessEnv): string[] {
  const count = noMath(env) ? wordEquations(bytes) : 0;
  if (count === 0) return [];
  const on = pagesOf(drawn, count);
  const where = on === null ? "" : ` on ${on.length === 1 ? "page" : "pages"} ${and(on)}`;
  const [are, them] = count === 1 ? ["is", "it"] : ["are", "them"];
  return [
    `${plural(count, "equation")}${where} ${are} in the file and not drawn here, as this LibreOffice has no Math part; Word draws ${them}.`,
  ];
}

/** What the receipt of a PDF drawn of a Word file, `name`, says of its `count` equations where they are blank in it. */
export function notInPdf(name: string, count: number, env: NodeJS.ProcessEnv): string[] {
  if (count === 0 || !noMath(env)) return [];
  const [what, each, them] =
    count === 1 ? ["The equation", "it", "it"] : [`The ${count} equations`, "each", "them"];
  return [
    `${what} of "${name}" ${count === 1 ? "is" : "are"} not in this PDF: this LibreOffice has no Math part and leaves a gap for ${each}. Export the PDF from Word, which draws ${them}.`,
  ];
}
