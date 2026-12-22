// Where people put a file's name on a picture's line: first, `picture: quay.jpg · x … h … · crop to fill`, or before what
// else the line says, `picture · x … h …: quay.jpg · crop to fill`. The folder has it last, so what follows the name goes
// before it. Words after the name and its facts are the picture's alt text.
import { holdsBox } from "@agentic-office/service/ao/deck";

const ENDING = "(?:png|jpe?g|gif|bmp|tiff?|webp|heic|svg|emf|wmf)";
/** The words for a picture or a layout's place of one, and a name in quotes after them. */
const START = /^((?:(?:[a-z]+ )?picture(?: \d+)?|image|img|photo|photograph|logo)(?: "[^"]*")?)(?=\s|:|$)(.*)$/iu;
const OTHER_WORDS = /^(?:image|img|photo|photograph|logo)\b/iu;
const OF_PLACE = /^(?:[a-z]+ )?picture(?: \d+)?/iu;
/** A line's facts, a colon in quotes among them, and what follows its colon. */
const PARTED = /^((?:[^":]|"[^"]*"|:(?=\S))*):(?:\s+(.*))?$/u;
/** A file's name, in quotes or not, and what follows it. */
const FILE_THEN = new RegExp(String.raw`^(?:["“](.+?)["”]|(.+?\.${ENDING}))(?:\s*·\s*|\s+(?=x \S+ y )|\s*(?=:\s))(.+)$`, "iu");
const FILE = new RegExp(String.raw`^["“]?[^"“”]+\.${ENDING}["”]?$`, "iu");
/** What a picture's line may say beside its box. */
const FACT = /^(?:crop|no crop|alt|outline|no outline|link)\b/iu;

const clauses = (s: string): string[] => s.split(" · ").map((x) => x.replace(/^\s*·\s*/u, "").trim()).filter((x) => x !== "");
const bare = (file: string): string => file.trim().replace(/^["“](.*)["”]$/u, "$1");

/** What follows the name: facts, and the words that are the alt text; null where it is no facts of a picture. */
function after(tail: string): string[] | null {
  const [, said = tail, words = ""] = PARTED.exec(tail) ?? [];
  const facts = clauses(said);
  const named = /^alt$/iu.test(facts.at(-1) ?? "");
  const own = named ? facts.slice(0, -1) : facts;
  if (!own.every((f) => FACT.test(f) || holdsBox(f))) return null;
  const alt = words.trim();
  return alt === "" ? own : [...own, `alt "${alt.replaceAll('"', "'")}"`];
}

/**
 * A picture's line with its file at the end; any other line as it is. `there`: whether a file of a name is there, whose
 * name then may hold such words. `anew`: a new picture, whose name in quotes is its file's where the line gives no other.
 */
export function fileLast(s: string, there: (name: string) => boolean, anew: boolean): string {
  const [, typed = "", rest = ""] = START.exec(s) ?? [];
  if (typed === "") return s;
  const start = typed.replace(OTHER_WORDS, "picture");
  // A place's picture with a box of its own is a picture there, and the place is left out.
  const line = (facts: readonly string[], file: string): string =>
    `${[anew && facts.some(holdsBox) ? start.replace(OF_PLACE, "picture") : start, ...facts].join(" · ")}: ${bare(file)}`;
  const parted = PARTED.exec(rest);
  const file = parted?.[2]?.trim() ?? "";
  if (file !== "") {
    const m = there(bare(file)) ? null : FILE_THEN.exec(file);
    const facts = m === null ? null : after(m[3] ?? "");
    return m === null || facts === null ? s : line([...clauses(parted?.[1] ?? ""), ...facts], m[1] ?? m[2] ?? "");
  }
  if (!anew || !holdsBox(rest)) return s;
  const own = clauses(parted?.[1] ?? rest);
  const at = own.findIndex((x) => FILE.test(x));
  if (at >= 0) return line(own.toSpliced(at, 1), own[at] ?? "");
  // `picture quay.jpg x 1.00 y …`, with no sign between the two.
  const m = FILE_THEN.exec(rest.trim());
  const facts = m === null ? null : after(m[3] ?? "");
  if (m !== null && facts !== null) return line(facts, m[1] ?? m[2] ?? "");
  const name = /"([^"]+)"$/u.exec(start)?.[1] ?? "";
  return FILE.test(name) ? line(own, name) : s;
}
