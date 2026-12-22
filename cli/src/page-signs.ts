// A page's number typed in header-footer.md as other programs or people write one, `{page}`, `⟦PAGE⟧`, `&P`, `Page X of Y`
// or `Page 1 of 3`, put as the field that counts the pages before a save reads the file, since the words would stand the
// same on every page. Signs and words the file held before stay as they are.
import { existsSync } from "node:fs";
import { join } from "node:path";
import { folderText } from "@agentic-office/host/page-marks";
import { writeAtomic, type Paths } from "@agentic-office/host/state";

const FILE = "header-footer.md";
const PAGE = "⟦field PAGE⟧";
const PAGES = "⟦field NUMPAGES⟧";
const ONE = String.raw`page(?:[ _]?(?:number|num|no\.?|#))?`;
const ALL = String.raw`(?:num[ _]?pages?|pages|total(?:[ _]?pages)?|page[ _]?count)`;
const wrapped = (name: string): RegExp => new RegExp(String.raw`⟦\s*${name}\s*⟧|\{\{?\s*${name}\s*\}?\}|<<?\s*${name}\s*>>?`, "giu");
/** `Page X of Y` and `Page 1 of 3`, in the languages whose words for them are plain. */
const OF = /(?<=^|[\s·|–—-])((?:page|seite|página|pagina|strona|sida|side|p\.) )(?:X|N|#|PAGE|1)( (?:of|von|de|di|van|sur|z|av|af) | ?\/ ?)(?:Y|N|M|Z|##?|NUMPAGES|\d{1,4})(?![\p{L}\p{N}])/giu;
const SIGNS: readonly (readonly [RegExp, string])[] = [
  [wrapped(ALL), PAGES],
  [wrapped(ONE), PAGE],
  [/&N\b|&\[Pages\]/gu, PAGES],
  [/&P\b|&\[Page\]/gu, PAGE],
  [OF, `$1${PAGE}$2${PAGES}`],
];
/** A line's anchor and its [ ], whose words are the folder's. */
const LEAD = /^(?:\{[0-9a-z]{6}\} )?(?:\[[^\]]*\] )?/u;

/** Puts such numbers on the new lines of header-footer.md as fields, and says what a save says of them. */
export function pageSignsRead(p: Paths, base: ReadonlyMap<string, string>): string[] {
  const at = join(p.folder, FILE);
  const was = base.get(FILE);
  if (was === undefined || !existsSync(at)) return [];
  const text = folderText(at);
  const laid = new Set(was.split("\n"));
  const said: string[] = [];
  const lines = text.split("\n").map((l, k) => {
    if (laid.has(l)) return l;
    const lead = LEAD.exec(l)?.[0] ?? "";
    const words = SIGNS.reduce(
      (s, [sign, field]) => s.replace(sign, (all) => (was.includes(all) ? all : all.replace(sign, field))),
      l.slice(lead.length),
    );
    if (`${lead}${words}` !== l) said.push(`${FILE} line ${k + 1}: read as \`${words}\`, whose fields count the pages.`);
    return `${lead}${words}`;
  });
  if (said.length > 0) writeAtomic(at, lines.join("\n"));
  return said.slice(0, 4);
}
