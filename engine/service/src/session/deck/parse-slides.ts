// deck.style's and deck.slides' inputs as deck ops. A style op is exactly one of match, set with its targets, and
// theme with what each slot holds now; a slides op is exactly one verb. Every op but an add names its slide's title as
// expect. An add with no `after` takes the `after` of the add before it, so it lands after that one: models send the
// first add's `after` only (refused, then sent reversed).
import type { DeckSlidesInput, DeckStyleInput } from "@agentic-office/contracts";
import type {
  AnchorId,
  ClassId,
  DeckOp,
  LookProps,
  StyleOp,
  ThemeSlot,
} from "@agentic-office/types";
import { anchorOf, imageOf, issue, lengthAt, need, type ParseKit } from "./parse-kit.ts";
import { fillTableOf } from "./parse-table.ts";

type StyleItem = DeckStyleInput["ops"][number];
type SlideItem = DeckSlidesInput["ops"][number];
type SetTheme = Extract<StyleOp, { op: "set_theme" }>;

function lookOf(set: NonNullable<StyleItem["set"]>): LookProps {
  const out: Record<string, unknown> = {};
  for (const [k, v] of Object.entries(set))
    if (v !== undefined) out[k === "size" ? "sizePt" : k] = v;
  return out;
}

function themeOf(o: StyleItem, i: number): Pick<SetTheme, "colors" | "fonts"> {
  const to = o.theme ?? {};
  const now = o.expect ?? {};
  const colors: Partial<Record<ThemeSlot, { expect: string; to: string }>> = {};
  const fonts: { heading?: { expect: string; to: string }; body?: { expect: string; to: string } } =
    {};
  for (const [key, value] of Object.entries(to)) {
    if (value === undefined) continue;
    const was = now[key as keyof typeof now];
    if (was === undefined)
      throw issue(
        `ops[${i}].expect.${key}`,
        "missing",
        `what ${key} holds now, as the deck header prints it`,
      );
    if (key === "heading" || key === "body") fonts[key] = { expect: was, to: value };
    else colors[key as ThemeSlot] = { expect: was, to: value };
  }
  return { colors, fonts };
}

function styleOp(k: ParseKit, o: StyleItem, i: number): DeckOp {
  const verbs = [o.match, o.set, o.theme, o.file, o.footers].filter((v) => v !== undefined).length;
  if (verbs !== 1)
    throw issue(
      `ops[${i}]`,
      "an op is exactly one of match, set, theme, file and footers",
      '{"match":…}, {"set":…,"targets":[…]}, {"theme":…,"expect":…}, {"file":{"title":…}} or {"footers":{"footer":…,"numbers":"on"}}',
    );
  if (o.file !== undefined) return fileOp(k, o.file, i);
  if (o.footers !== undefined) return footersOp(o.footers, o.master, i);
  if (o.match !== undefined)
    return {
      op: "match",
      scope:
        o.match === "deck"
          ? "deck"
          : (typeof o.match === "string" ? [o.match] : o.match).map((a) => anchorOf(k, a)),
    };
  if (o.set !== undefined) {
    const { upTo } = o;
    const classed = o.targets?.some((t) => "class" in t) === true;
    if (upTo !== undefined && (o.set.size === undefined || classed))
      throw issue(
        `ops[${i}].upTo`,
        String(upTo),
        'with the "size" of its "set", on pieces by their anchor: "in proportion", or the largest size',
      );
    return {
      op: "set_look",
      set: lookOf(o.set),
      departure: o.departure ?? false,
      fontAsked: o.fontAsked ?? false,
      asSaid: o.asSaid ?? false,
      ...(upTo === undefined ? {} : { upTo }),
      targets: need(o.targets, `ops[${i}].targets`, 'classes or pieces: [{"class":"title"}]').map(
        (t) =>
          "class" in t
            ? { class: t.class as ClassId }
            : { anchor: anchorOf(k, t.anchor), expect: t.expect },
      ),
    };
  }
  return {
    op: "set_theme",
    ...themeOf(o, i),
    fontAsked: o.fontAsked ?? false,
    ...(o.master === undefined ? {} : { master: o.master }),
  };
}

/** A language tag as BCP 47 writes one: "fr-CA", "en-GB", "de". */
const LANGUAGE = /^[a-z]{2,3}(-[A-Za-z0-9]{2,8})*$/u;

/** ST_SlideSizeCoordinate (ECMA-376 Part 1): a slide's side is 1 to 56 inches. */
const SIDE = { min: 914_400, max: 51_206_400 };

function fileOp(k: ParseKit, f: NonNullable<StyleItem["file"]>, i: number): StyleOp {
  const { size, ...props } = f;
  if (Object.values(f).every((v) => v === undefined))
    throw issue(
      `ops[${i}].file`,
      "nothing to set",
      "`title`, `author`, `language`, `size` or `look`",
    );
  if (f.language !== undefined && !LANGUAGE.test(f.language))
    throw issue(`ops[${i}].file.language`, f.language, 'a language tag such as "fr-CA"');
  if (f.allWords !== undefined && f.language === undefined)
    throw issue(`ops[${i}].file.allWords`, "no `language` beside it", "`language`, the one the words take");
  if (size === undefined) return { op: "set_file", ...props };
  const side = (v: number | string, key: "w" | "h"): number => {
    const e = lengthAt(k, v, `ops[${i}].file.size.${key}`);
    if (e < SIDE.min || e > SIDE.max)
      throw issue(`ops[${i}].file.size.${key}`, String(v), "a side of 1 to 56 inches");
    return e;
  };
  return { op: "set_file", ...props, size: { cx: side(size.w, "w"), cy: side(size.h, "h") } };
}

function footersOp(f: NonNullable<StyleItem["footers"]>, master: string | undefined, i: number): DeckOp {
  if (f.footer === undefined && f.numbers === undefined)
    throw issue(`ops[${i}].footers`, "nothing to set", "`footer` or `numbers`");
  return { op: "set_footers", ...f, ...(master === undefined ? {} : { master }) };
}

export const styleOps = (k: ParseKit, input: DeckStyleInput): DeckOp[] =>
  input.ops.map((o, i) => styleOp(k, o, i));

const VERBS = [
  "add",
  "duplicate",
  "move",
  "delete",
  "hide",
  "unhide",
  "background",
  "layout",
  "placeholder",
] as const;

type Verb = (typeof VERBS)[number];

const afterOf = (k: ParseKit, o: SlideItem, i: number): AnchorId | "start" =>
  o.after === "start"
    ? "start"
    : anchorOf(k, need(o.after, `ops[${i}].after`, 'a slide anchor, or "start"'));

/** A section op: `section` with exactly one of from, rename and remove, and no slide verb. */
function sectionOp(k: ParseKit, o: SlideItem, i: number, name: string): DeckOp {
  const given = [o.from, o.rename, o.remove].filter((v) => v !== undefined).length;
  if (given !== 1)
    throw issue(
      `ops[${i}]`,
      "a section op is exactly one of from, rename and remove",
      '{"section":"Decision","from":"<slide>","expect":"<its title>"}, {"section":…,"rename":"<new name>"} or {"section":…,"remove":true}',
    );
  if (o.rename !== undefined) return { op: "section_rename", name, to: o.rename };
  if (o.remove !== undefined) return { op: "section_delete", name };
  return {
    op: "section_start",
    name,
    slide: anchorOf(k, o.from ?? ""),
    expect: need(
      o.expect,
      `ops[${i}].expect`,
      'the title of the slide it starts at, or "untitled"',
    ),
  };
}

function slideOp(k: ParseKit, o: SlideItem, i: number, prior: AnchorId | "start" | null): DeckOp {
  const verbs = VERBS.filter((v) => o[v] !== undefined);
  if (verbs.length === 0 && o.section !== undefined) return sectionOp(k, o, i, o.section);
  const verb = verbs[0];
  if (verb === undefined || verbs.length > 1)
    throw issue(`ops[${i}]`, "an op is exactly one verb", VERBS.join(", "));
  if (verb === "add")
    return {
      op: "add_slide",
      layout: o.add ?? "",
      after: o.after === undefined && prior !== null ? prior : afterOf(k, o, i),
      ...(o.master === undefined ? {} : { master: o.master }),
      fill: Object.fromEntries(
        Object.entries(o.fill ?? {}).map(([name, v]) => [
          name,
          typeof v === "object" && "table" in v
            ? { table: fillTableOf(k, v, `ops[${i}].fill.${name}`) }
            : v,
        ]),
      ),
      notes: o.notes ?? null,
      ...(o.section === undefined ? {} : { section: o.section }),
      ...(o.leave === undefined ? {} : { leave: o.leave }),
    };
  return namedSlideOp(k, o, i, verb);
}

/** An op on a slide the call names by anchor, with its title as expect. */
function namedSlideOp(k: ParseKit, o: SlideItem, i: number, verb: Exclude<Verb, "add">): DeckOp {
  const slide = anchorOf(k, o[verb] ?? "");
  const expect = need(o.expect, `ops[${i}].expect`, 'the slide\'s title, or "untitled"');
  switch (verb) {
    case "duplicate":
      return {
        op: "duplicate_slide",
        slide,
        expect,
        after: o.after === undefined ? null : anchorOf(k, o.after),
        replace: o.replace ?? [],
      };
    case "move":
      return {
        op: "move_slide",
        slide,
        expect,
        after: afterOf(k, o, i),
        ...(o.section === undefined ? {} : { section: o.section }),
      };
    case "delete":
      return {
        op: "delete_slide",
        slide,
        expect,
        links: o.links === "remove" ? "remove" : "refuse",
      };
    case "hide":
    case "unhide":
      return { op: verb === "hide" ? "hide_slide" : "unhide_slide", slide, expect };
    case "background": {
      if (o.ground === undefined)
        throw issue(`ops[${i}].ground`, "missing", '{"color":"accent1"}, {"image":"photo.png"}, or null for the layout\'s');
      const ground = o.ground !== null && "image" in o.ground ? { image: imageOf(k, o.ground.image) } : o.ground;
      return { op: "set_background", slide, expect, ground };
    }
    case "layout":
      return {
        op: "apply_layout",
        slide,
        expect,
        layout: need(o.to, `ops[${i}].to`, "the layout's name, as the deck header lists it"),
        put: Object.fromEntries(
          Object.entries(o.put ?? {}).map(([a, name]) => [anchorOf(k, a), name]),
        ),
      };
    case "placeholder":
      return placeholderOp(k, o, i, slide, expect);
  }
}

/** A placeholder op: one placeholder of `fill` with its words, as an add's fill writes them. */
function placeholderOp(
  k: ParseKit,
  o: SlideItem,
  i: number,
  slide: AnchorId,
  expect: string,
): DeckOp {
  const fills = Object.entries(o.fill ?? {});
  const [name, value] = fills[0] ?? ["", ""];
  const all = typeof value === "string" ? [value] : Array.isArray(value) ? value : [];
  const words = all.filter((w) => w !== "");
  const foot = /^(?:footer|slide number)$/iu.test(name.trim());
  if (fills.length !== 1 || (words.length === 0 && !foot))
    throw issue(
      `ops[${i}].fill`,
      "a placeholder op fills exactly one placeholder with words",
      '{"placeholder":"<slide>","expect":"<its title>","fill":{"title":"Words"}}',
    );
  return {
    op: "add_placeholder",
    slide,
    expect,
    name,
    paragraphs: words.map((w) => (typeof w === "string" ? { text: w } : w)),
    ...(o.before === undefined ? {} : { before: anchorOf(k, o.before) }),
    ...(o.replaces === undefined ? {} : { replaces: anchorOf(k, o.replaces) }),
  };
}

export function slideOps(k: ParseKit, input: DeckSlidesInput): DeckOp[] {
  let prior: AnchorId | "start" | null = null;
  return input.ops.map((o, i) => {
    const op = slideOp(k, o, i, prior);
    if (op.op === "add_slide") prior = op.after;
    return op;
  });
}
