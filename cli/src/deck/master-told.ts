// What a save that wrote on the slide masters says of it, from the file read back: the slides that draw each picture
// it put, moved or sized there, those that do not and why, and the slides that draw a piece of their own over it or
// hold the same picture themselves.
import type { Change } from "@agentic-office/deck/change";
import { q } from "@agentic-office/deck/change";
import { isMasterOp, isMasterRemove } from "@agentic-office/deck/diff-master";
import type { DeckBase, Layout } from "@agentic-office/deck/folder";
import { masterOwn, pictureMade } from "@agentic-office/deck/held-master";
import type { MasterBlock, MasterFacts, OwnPiece } from "@agentic-office/deck/master-facts";
import { metNote } from "@agentic-office/deck/master-met";
import type { Met } from "@agentic-office/deck/master-seen";
import { MASTER_MD, pieceSaid } from "@agentic-office/deck/master-text";
import { slidesSaid } from "@agentic-office/deck/say-inches";

const upper = (s: string): string => `${s.charAt(0).toUpperCase()}${s.slice(1)}`;
const names = (xs: readonly string[]): string => xs.map((x) => q(x)).join(", ");
const numbers = (ms: readonly Met[]): number[] => [...new Set(ms.map((m) => m.slide))].sort((a, b) => a - b);
const anchors = (ms: readonly Met[]): string =>
  ms.flatMap((m) => (m.anchor === null ? [] : [`{${m.anchor}}`])).join(", ");

/** `Depot logo {a1b2c3}`, a picture by its alt text, else its name. */
const named = (p: OwnPiece): string => `${p.alt === "" ? pieceSaid(p) : q(p.alt)} {${p.anchor}}`;

const holds = (p: OwnPiece, b: MasterBlock): boolean => p.masters.includes(b.label);

/** The slides that do not draw it, a sentence a reason. */
function without(f: MasterFacts, p: OwnPiece): string[] {
  return f.used.flatMap((b) => {
    if (!holds(p, b))
      return [
        `${upper(slidesSaid(b.slides))} ${b.slides.length === 1 ? "does" : "do"} not: ${b.slides.length === 1 ? "its" : "their"} master ${q(b.label)} does not hold it, and a line above the first \`##\` of ${MASTER_MD} goes on every master`,
      ];
    return b.hidden.flatMap(({ layout, slides }) => {
      if (slides.length === 0) return [];
      const one = slides.length === 1;
      const why =
        layout === null
          ? `${one ? "it hides" : "they hide"} the master's pieces`
          : `${one ? "its" : "their"} layout ${q(layout)} hides the master's pieces`;
      return [
        `${upper(slidesSaid(slides))} ${one ? "does" : "do"} not: ${why}; a picture line in ${one ? "its" : "a slide's"} own file puts one there`,
      ];
    });
  });
}

/** What a slide added after the save draws of it: nothing on a layout that hides the master's pieces. */
function later(f: MasterFacts, p: OwnPiece): string {
  const blocks = f.used.filter((b) => holds(p, b));
  const but = blocks.flatMap((b) => b.hidden.flatMap((h) => h.layout ?? []));
  const except = but.length === 0 ? "" : `, but on the layout${but.length === 1 ? "" : "s"} ${names(but)}`;
  return blocks.length < f.used.length ? "" : `, and a slide added later does too${except}`;
}

/** The slides whose own pieces, then whose layout's, `ms` are. */
const byWhose = (ms: readonly Met[]): [Met[], Met[]] => [
  ms.filter((m) => m.anchor !== null),
  ms.filter((m) => m.anchor === null),
];

/** `the layout "Title Only"`, or `the layouts` with each. */
const layoutsOf = (ms: readonly Met[]): string => {
  const of = [...new Set(ms.map((m) => m.layout))];
  return `the layout${of.length === 1 ? "" : "s"} ${names(of)}`;
};

const one = (ms: readonly Met[]): boolean => numbers(ms).length === 1;
const whats = (ms: readonly Met[]): string => [...new Set(ms.map((m) => m.what))].join(" and ");

function over(ms: readonly Met[]): string[] {
  const [slides, layouts] = byWhose(ms);
  return [
    ...(slides.length === 0
      ? []
      : [
          `On ${slidesSaid(numbers(slides))} ${one(slides) ? "the slide's own" : "a slide's own"} ${whats(slides)} ${slides.length === 1 ? "lies" : "lie"} over it (${anchors(slides)})`,
        ]),
    ...(layouts.length === 0
      ? []
      : [
          `On ${slidesSaid(numbers(layouts))} the ${whats(layouts)} of ${layoutsOf(layouts)} lies over it`,
        ]),
  ];
}

function copies(ms: readonly Met[]): string[] {
  const [slides, layouts] = byWhose(ms);
  return [
    ...(slides.length === 0
      ? []
      : [
          `${upper(slidesSaid(numbers(slides)))} ${one(slides) ? "holds" : "hold"} the same picture of ${one(slides) ? "its" : "their"} own (${anchors(slides)}): delete ${slides.length === 1 ? "that line" : "those lines"}, or two draw at once`,
        ]),
    ...(layouts.length === 0
      ? []
      : [
          `${upper(slidesSaid(numbers(layouts)))} ${one(layouts) ? "draws" : "draw"} the same picture from ${layoutsOf(layouts)} already: two draw at once there unless this line goes from ${MASTER_MD}`,
        ]),
  ];
}

function standing(f: MasterFacts, p: OwnPiece, added: boolean): string {
  const draws = f.used.filter((b) => holds(p, b)).flatMap((b) => b.draws).sort((a, b) => a - b);
  const all = f.used.flatMap((b) => b.slides).length;
  const who =
    draws.length === 0
      ? "no slide draws it"
      : draws.length === all && all > 1
        ? `all ${all} slides draw it`
        : `${slidesSaid(draws)} ${draws.length === 1 ? "draws" : "draw"} it`;
  const on =
    p.masters.length === 1 && f.labels.length === 1
      ? "the slide master"
      : p.masters.length === f.labels.length
        ? `all ${p.masters.length} slide masters`
        : `the slide master${p.masters.length === 1 ? "" : "s"} ${names(p.masters)}`;
  const note = metNote(p);
  return `- ${[
    `${named(p)} is on ${on}: ${who}${added ? later(f, p) : ""}`,
    ...without(f, p),
    ...over(p.seen.over),
    ...copies(p.seen.copies),
    ...(note === null ? [] : [upper(note)]),
  ].join(". ")}`;
}

/** A piece the save deleted: the slides that no longer draw it, of the masters it was on. */
function gone(f: MasterFacts, base: DeckBase, c: Change): string {
  const own = (c.op.masters as { readonly pieces: readonly string[] }).pieces;
  const every = own.length === f.labels.length;
  const of = base.files[MASTER_MD]?.split(/^## /mu).slice(1) ?? [];
  const at = of.find((s) => own.some((a) => s.includes(`{${a}}`)));
  const label = every ? null : (/^master "(.*?)"/u.exec(at ?? "")?.[1] ?? null);
  const draws = f.used.filter((b) => label === null || b.label === label).flatMap((b) => b.draws);
  return `- {${own[0] ?? ""}} is off the slide master${own.length === 1 ? "" : "s"}: ${draws.length === 0 ? "no slide drew it" : `${slidesSaid(draws)} ${draws.length === 1 ? "draws" : "draw"} it no more`}`;
}

/** The receipt's lines on what the save wrote on the slide masters. */
export function mastersTold(base: DeckBase, now: Layout, written: readonly Change[]): string[] {
  const f = now.masters;
  const before = new Set(base.masters.pieces.flatMap(([, own]) => own));
  const told = new Map<string, string>();
  for (const c of written.filter(isMasterOp)) {
    const op = c.op.masters as { readonly pieces?: readonly string[]; readonly at?: object };
    if (isMasterRemove(c)) told.set(op.pieces?.[0] ?? "", gone(f, base, c));
    if (isMasterRemove(c) || op.at === undefined) continue;
    const p =
      op.pieces === undefined
        ? pictureMade(c, before, now)
        : masterOwn(f).find((x) => x.targets.some((t) => op.pieces?.includes(t) === true));
    if (p != null) told.set(p.anchor, standing(f, p, op.pieces === undefined));
  }
  return [...told.values()];
}
