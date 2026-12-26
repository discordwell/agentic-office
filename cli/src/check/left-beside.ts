// Working files a request's work left in the person's folder: a script and what running it leaves, a test picture, an
// unpacked document, or a new folder that holds any of them. They are named once, as the turn that made them ends; any
// other new file only in an answer that something else holds, for it may be what was asked for. Silent for one that the
// reply names, in another form too, for a kind of file that the request speaks of, for a name that stood there before,
// and for scripts where others stood already or the folder is a program's. A folder that the session made for itself
// outside the one it works in, and that no request names, is none of the person's: what lies there holds no turn, and is
// named along with the rest.
import { existsSync, readFileSync, statSync } from "node:fs";
import { basename, dirname, join } from "node:path";
import { z } from "zod";
import { aosOwn, entriesOf } from "../own-folder.ts";
import { LEFT_BY_RUNS, listed, SCRIPT } from "../scratch-files.ts";
import { linesIn } from "./copy-of.ts";
import { kindOf } from "./kinds.ts";

const NAMED = 5;
const PICTURE = /\.(?:png|jpe?g|gif|webp|bmp|tiff?|svg)$/iu;
/** The part that every unpacked Word file, workbook and deck has. */
const UNPACKED = /(?:^|\/)\[Content_Types\]\.xml$/u;
/** What a request says that asks for a script, or for a picture. */
const SCRIPTS_ASKED = /\b(?:scripts?|skripte?|code|programs?|programm\w*|macros?|makros?|python|bash|shell|javascript|typescript|automat\w*|guion|py|js|sh)\b/iu;
const PICTURES_ASKED = /\b(?:pictures?|images?|photos?|screenshots?|previews?|thumbnails?|logos?|icons?|illustrations?|png|jpe?g|svg|gif|bild\w*|foto\w*|im[aá]gen\w*|imagini?|afbeelding\w*)\b/iu;

const RequestSchema = z.object({ prompt: z.string() });
/** What the person wrote since the request came, from the hook's inputs that the folder of copies keeps, one a line. */
export function askedIn(dir: string): string {
  return linesIn(join(dir, "asked")).flatMap((l) => {
    try {
      return [RequestSchema.parse(JSON.parse(l)).prompt];
    } catch {
      return [];
    }
  }).join("\n");
}

const isNamed = (words: string, name: string, folder: boolean): boolean =>
  folder ? [`${name}/`, `\`${name}\``, `"${name}"`, `**${name}**`].some((n) => words.includes(n)) : words.includes(name);

const FORMS = ["png", "jpg", "jpeg", "gif", "webp", "bmp", "tif", "tiff", "svg"];
/** Whether the reply names the same picture in another form: the "Trend.png" of a "Trend.svg". */
const hasTwin = (reply: string, name: string): boolean => PICTURE.test(name) && FORMS.some((f) => reply.includes(name.replace(PICTURE, `.${f}`)));

/** Whether a program is kept there, whose scripts are no working files: under version control, or with a list of its parts. */
function isProgram(dir: string): boolean {
  for (let d = dir; ; d = dirname(d)) {
    if (existsSync(join(d, ".git"))) return true;
    if (dirname(d) === d) return false;
  }
}

interface Left {
  /** Surely left by the work: named alone too. */
  readonly working: readonly string[];
  readonly other: readonly string[];
}

/** What is new in one folder, by its path. */
function newIn(dir: string, documents: readonly string[], isNew: (path: string) => boolean, asked: string, reply: string): Left {
  const entries = entriesOf(dir).filter((e) => !/^[.~]/u.test(e.name));
  const program = isProgram(dir) || entries.some((e) => e.isFile() && SCRIPT.test(e.name) && !isNew(join(dir, e.name)));
  const isWorking = (path: string): boolean =>
    UNPACKED.test(path) || (PICTURE.test(path) ? !PICTURES_ASKED.test(asked) : !program && !SCRIPTS_ASKED.test(asked) && (SCRIPT.test(path) || LEFT_BY_RUNS.test(path)));
  const [working, other]: [string[], string[]] = [[], []];
  for (const e of entries) {
    const path = join(dir, e.name);
    if (!isNew(path) || isNamed(reply, e.name, e.isDirectory()) || isNamed(asked, e.name, e.isDirectory()) || hasTwin(reply, e.name)) continue;
    if (e.isFile() && kindOf(e.name) === null) (isWorking(e.name) ? working : other).push(path);
    if (!e.isDirectory() || /\.(?:ao|pages)$/u.test(e.name) || documents.some((d) => d.startsWith(`${path}/`))) continue;
    if (existsSync(join(path, ".git"))) continue;
    if (LEFT_BY_RUNS.test(`${e.name}/`)) {
      if (isWorking(`${e.name}/`)) working.push(`${path}/`);
      continue;
    }
    const files = listed(path);
    if (files.some(isWorking) && !files.some((f) => reply.includes(basename(f)))) working.push(`${path}/ (${files.length} file${files.length === 1 ? "" : "s"})`);
  }
  return { working, other };
}

/** The line that names them, null where none is. `copies`: the session's folder, whose `at` has the request's time;
 *  `nameOf`: a path as the session reads it; `held`: whether something else holds the turn. */
export function leftBeside(documents: readonly string[], copies: string, reply: string, nameOf: (path: string) => string, held: boolean): string | null {
  const from = statSync(join(copies, "at")).mtimeMs;
  const stood = new Set(linesIn(join(copies, "stood")));
  // Where a disk keeps no time of making, it reads as 0.
  const madeAt = (path: string): number => statSync(path, { throwIfNoEntry: false })?.birthtimeMs ?? 0;
  const isNew = (path: string): boolean => !stood.has(path) && madeAt(path) > from;
  const own = aosOwn();
  const given = linesIn(join(copies, "in"));
  const [here = ""] = given;
  const folders = [...documents.map((d) => dirname(d)), ...given.filter((d) => existsSync(d) && statSync(d).isDirectory())];
  const asked = askedIn(copies);
  const isItsOwn = (d: string): boolean => !`${d}/`.startsWith(`${here}/`) && !asked.includes(basename(d)) && madeAt(copies) > 0 && madeAt(d) > madeAt(copies);
  const found = [...new Set(folders)].filter((d) => !own(d)).map((d) => ({ ...newIn(d, documents, isNew, asked, reply), isHeldFor: !isItsOwn(d) }));
  const [working, other] = [found.flatMap((f) => f.working), held ? found.flatMap((f) => f.other) : []];
  const names = [...working, ...other];
  if (names.length === 0 || (!held && !found.some((f) => f.isHeldFor && f.working.length > 0))) return null;
  const more = names.length - NAMED;
  const said = `${names.slice(0, NAMED).map(nameOf).join(", ")}${more > 0 ? ` and ${more} more` : ""}`;
  const [is, them] = names.length === 1 ? ["is", "it"] : ["are", "them"];
  return other.length > 0
    ? `New in the folder, and not named in your reply: ${said}. What was not asked for, move out of the folder, or say in your answer what it is for.`
    : `Left in the folder by the work, and not what was asked for: ${said}. Move ${them} out of the folder, or say in your answer what ${them === "it" ? "it" : "they"} ${is} for.`;
}
