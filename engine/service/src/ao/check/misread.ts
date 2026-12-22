// Parts that Excel or PowerPoint stop at though each parses and LibreOffice opens them: elements where their schema takes
// none, a value no schema takes, and a part whose type in [Content_Types].xml is not what its root says it is.
import type { OpenDocument } from "@agentic-office/contracts";
import { packageParts } from "../../core/index.ts";
import { misplacedIn, pieceRound, rootOf, unfitIn, type Unfit } from "../../core/schema/index.ts";
import type { XmlTokens } from "../../core/xml/index.ts";
import { MENDED } from "./opens.ts";

/** How the type of a part ends whose root is the named one; the main part is left out, as a template or one with macros has others. */
const TYPES: Readonly<Record<string, string>> = {
  "p:sld": "presentationml.slide+xml",
  "p:sldLayout": "presentationml.slideLayout+xml",
  "p:sldMaster": "presentationml.slideMaster+xml",
  "p:notes": "presentationml.notesSlide+xml",
  "p:notesMaster": "presentationml.notesMaster+xml",
  "a:theme": "officedocument.theme+xml",
  "c:chartSpace": "drawingml.chart+xml",
  "xdr:wsDr": "officedocument.drawing+xml",
  "s:worksheet": "spreadsheetml.worksheet+xml",
  "s:chartsheet": "spreadsheetml.chartsheet+xml",
  "s:styleSheet": "spreadsheetml.styles+xml",
  "s:sst": "spreadsheetml.sharedStrings+xml",
  "s:table": "spreadsheetml.table+xml",
  "s:comments": "spreadsheetml.comments+xml",
};

interface Read {
  readonly name: string;
  readonly type: string | null;
  readonly t: XmlTokens;
}
const readOf = (doc: OpenDocument): Read[] => packageParts(doc).flatMap(({ name, contentType, xml }) => (xml === null ? [] : [{ name, type: contentType, t: xml.tokens }]));

/** The types of parts that are not those of what the parts hold. */
function mistyped({ name, type, t }: Read): string[] {
  const wanted = TYPES[rootOf(t) ?? ""];
  return type === null || wanted === undefined || type.endsWith(wanted) ? [] : [`[Content_Types].xml calls ${name} ${type}, and it is one of ${wanted}`];
}

/** The lists right under a workbook's roots, which core/opc's excel-stops.ts names. */
const listed = (t: XmlTokens, at: number): boolean => t.parent[at] === t.root && rootOf(t)?.startsWith("s:") === true;

/** One thing wrong, wherever it stands: the part and the piece of its first place, and how many there are. */
interface Fault {
  readonly part: string;
  readonly piece: string | null;
  n: number;
}

/** What the parts hold out of place, by what is wrong, as a script makes one mistake on every slide it writes. */
function misplaced(parts: readonly Read[]): Map<string, Fault> {
  const out = new Map<string, Fault>();
  for (const { name, t } of parts) {
    for (const { detail, inside, at } of misplacedIn(t)) {
      if (!inside && listed(t, at)) continue;
      const had = out.get(detail);
      if (had === undefined) out.set(detail, { part: name, piece: pieceRound(t, at), n: 1 });
      else had.n++;
    }
  }
  return out;
}

const placeOf = ({ part, piece }: Fault): string => (piece === null ? part : `"${piece}" of ${part}`);

/** What is wrong with each such value, and what a script does about all it writes. */
const UNFIT: Readonly<Record<Unfit, { readonly many: string; readonly has: string; readonly mend: string }>> = {
  fraction: { many: "numbers", has: "a fraction where only a whole number may stand", mend: "round each such number the script writes" },
  hash: { many: "colours", has: "a # where a colour is six digits alone", mend: "write each such colour without its #" },
  points: { many: "sizes", has: "points where the file counts hundredths of one", mend: 'write each such size times 100, 18 pt as sz="1800"' },
};

/** The values no schema takes that the old file has none like, each kind as one fault. */
function unfit(old: readonly Read[], now: readonly Read[]): string[] {
  const all = now.flatMap(({ name, t }) => unfitIn(t).map((v) => ({ ...v, part: name, t })));
  const had = new Set(all.length === 0 ? [] : old.flatMap(({ t }) => unfitIn(t).map((v) => v.written)));
  return [...Map.groupBy(all.filter((v) => !had.has(v.written)), (v) => v.is)].flatMap(([is, [first, ...more]]) => {
    if (first === undefined) return [];
    const where = `${first.written} in ${placeOf({ part: first.part, piece: pieceRound(first.t, first.at), n: 1 })}`;
    return [`${more.length === 0 ? `${where} has` : `${more.length + 1} ${UNFIT[is].many}, the first ${where}, have`} ${UNFIT[is].has}`];
  });
}

/** What puts the faults right. */
export function mendOf(faults: readonly string[]): string {
  const values = Object.values(UNFIT).filter((u) => faults.some((f) => f.endsWith(u.has)));
  const others = faults.some((f) => !values.some((u) => f.endsWith(u.has)));
  const all = [...(others ? [MENDED] : []), ...values.map((u) => u.mend)].join(", and ");
  return `${all.charAt(0).toUpperCase()}${all.slice(1)}`;
}

/** What of a file's parts its program does not read as it is, each cause once; what the old file had in any part is its own. */
export function misreadParts(was: OpenDocument | null, now: OpenDocument): string[] {
  const [old, parts] = [was === null ? [] : readOf(was), readOf(now)];
  const faults = misplaced(parts);
  const had = new Set([...(faults.size === 0 ? [] : misplaced(old).keys()), ...old.flatMap(mistyped)]);
  return [
    ...parts.flatMap(mistyped).filter((f) => !had.has(f)),
    ...[...faults].flatMap(([detail, f]) => (had.has(detail) ? [] : [`${detail}, ${f.n === 1 ? "" : `${f.n} times, first `}in ${placeOf(f)}`])),
    ...unfit(old, parts),
  ];
}
