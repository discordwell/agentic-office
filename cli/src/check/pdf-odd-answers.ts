// Answers of a PDF's form that nobody means: Yes and No both ticked for one question, a day in another order than the
// field asks for, and a program's word for no value, "nan". What the form held before is its owner's.
import { cut, daysTurned, fieldBefore, fieldName, markupOf, pageName, type Finding, type PdfRead } from "@agentic-office/service/ao/check";
import type { PdfLook } from "./parts.ts";

type Field = NonNullable<PdfRead["model"]["form"]>["fields"][number];
type Box = Field["widgets"][number];
interface Tick {
  readonly field: Field;
  readonly box: Box;
  readonly says: "yes" | "no";
}

const [YES, NO] = ["yes|ja|oui|sí|sì|sim|tak", "no|nein|non|nee|nej|nei|não|nie"].map((w) => new RegExp(`^(?:${w})(?![\\p{L}.])|(?<=[\\s:,(–-])(?:${w})\\)?$`, "iu"));
/** How far apart in points two boxes of a line may stand up or down, and in heights of a box two of a column. */
const LEVEL = 4;
const NEXT = 3;

const answerOf = ({ value }: Field): string => (value.v === "text" ? value.text.trim() : value.v === "state" ? `${value.on}` : "");
const isOn = ({ value }: Field): boolean => value.v === "state" && value.on;

function saysOf(f: Field): Tick["says"] | null {
  const words = [f.label.text, f.tooltip].flatMap((t) => (t === null ? [] : [t.trim()]));
  const [yes, no] = [YES, NO].map((w) => words.some((t) => w?.test(t) === true));
  return yes === no ? null : yes === true ? "yes" : "no";
}

/** The boxes of a page that say Yes and No for one question: side by side on a line, or one under the other. */
function pairsOn(page: string, fields: readonly Field[]): [Tick, Tick][] {
  const ticks = fields.flatMap((field): Tick[] => {
    const [box, more] = field.widgets.filter((w) => w.page === page && w.visible === "yes");
    const says = field.kind === "checkbox" && box !== undefined && more === undefined ? saysOf(field) : null;
    return says === null || box === undefined ? [] : [{ field, box, says }];
  });
  const paired = new Set<Tick>();
  const pairs = (all: readonly Tick[], isNext: (a: Box["rect"], b: Box["rect"]) => boolean): [Tick, Tick][] => {
    const out: [Tick, Tick][] = [];
    for (let i = 0; i + 1 < all.length; i += 2) {
      const [a, b] = [all[i], all[i + 1]];
      if (a === undefined || b === undefined || a.says === b.says || !isNext(a.box.rect, b.box.rect)) return [];
      out.push([a, b]);
    }
    if (all.length % 2 === 0) for (const t of all) paired.add(t);
    return all.length % 2 === 0 ? out : [];
  };
  const rows = [...Map.groupBy(ticks, (t) => ticks.find((o) => Math.abs(o.box.rect.top - t.box.rect.top) < LEVEL)).values()];
  const beside = rows.flatMap((row) => pairs(row.toSorted((a, b) => a.box.rect.x0 - b.box.rect.x0), () => true));
  const rest = ticks.filter((t) => !paired.has(t));
  const columns = [...Map.groupBy(rest, (t) => rest.find((o) => Math.abs(o.box.rect.x0 - t.box.rect.x0) < LEVEL)).values()];
  return [...beside, ...columns.flatMap((col) => pairs(col.toSorted((a, b) => a.box.rect.top - b.box.rect.top), (a, b) => b.top - a.top < NEXT * (a.bottom - a.top)))];
}

/** The words printed on a box's line, after those of the nearest line over it where they are the answers' alone. */
function lineAt({ model }: PdfRead, { box }: Tick): string {
  const lines = (model.pages.find((p) => p.key === box.page)?.lines ?? []).filter((l) => l.text.trim() !== "");
  const mid = (box.rect.top + box.rect.bottom) / 2;
  const own = lines.filter((l) => l.rect.top < mid && l.rect.bottom > mid).toSorted((a, b) => a.rect.x0 - b.rect.x0);
  const isBare = own.every((l) => l.text.trim().split(/\s+/u).every((w) => YES?.test(w) === true || NO?.test(w) === true || !/\p{L}/u.test(w)));
  const over = isBare ? lines.filter((l) => l.rect.bottom <= mid).toSorted((a, b) => b.rect.bottom - a.rect.bottom)[0] : undefined;
  return [over, ...own].map((l) => l?.text.trim() ?? "").join(" ").replace(/\s+/gu, " ").trim();
}

export function oddAnswers({ was, now }: PdfLook): Finding[] {
  const before = fieldBefore(was, now);
  const fields = now.model.form?.fields ?? [];
  const isNew = (f: Field): boolean => { const old = before(f); return old === undefined || answerOf(old) !== answerOf(f); };
  const both = now.model.pages.flatMap((page) => pairsOn(page.key, fields).filter((pair) => pair.every((t) => isOn(t.field)) && pair.some((t) => isNew(t.field))).map(([a]) => ({ a, page })));
  const texts = fields.filter((f) => f.kind === "text" && f.widgets.some((w) => w.visible === "yes") && isNew(f));
  return [
    ...both.map(({ a, page }): Finding => {
      const line = lineAt(now, a);
      return {
        key: `both ticked ${a.field.fullName}`,
        at: `${pageName(now.model, page)}${line === "" ? "" : ` ("${cut(line)}")`}`,
        seen: "Yes and No are both ticked",
        fix: "Leave the tick at the one that is meant; where nothing says which, take both off and ask in your reply",
        rank: 1,
      };
    }),
    ...texts.flatMap((f): Finding[] => {
      const asked = [f.label.text, f.tooltip, f.format?.f === "date" ? f.format.pattern : null].flatMap((t) => (t === null ? [] : [t]));
      const [turned] = asked.flatMap((t) => daysTurned(t, answerOf(f)));
      if (turned !== undefined)
        return [{ key: `answer turned ${f.fullName} ${turned.says}`, at: "the form", seen: `"${cut(fieldName(f), 40)}" holds "${turned.says}", where the field asks for ${turned.asks}`, fix: "Write the day in that order", rank: 1 }];
      return markupOf(answerOf(f), true).some((m) => m.kind === "empty" || m.kind === "places" || m.kind === "values" || m.kind === "midnights")
        ? [{ key: `answer of a program ${f.fullName} ${answerOf(f)}`, at: "the form", seen: `"${cut(fieldName(f), 40)}" holds "${cut(answerOf(f), 40)}", as a program writes it`, fix: "Write what the request or the file gives there, or leave it empty and name it in your reply", rank: 1 }]
        : [];
    }),
  ];
}
