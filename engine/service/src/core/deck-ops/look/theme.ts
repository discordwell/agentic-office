// set_theme: a theme slot's colour or the heading or body face, written in the theme of each master whose slot
// holds `expect` now, or only in the theme of the master the op names. It reaches every slide of those masters, which
// the receipt counts; no other theme changes.
import type { RefusalReason } from "@agentic-office/contracts";
import { closestMiss } from "@agentic-office/contracts/fold";
import type { StyleOp, ThemeSlot } from "@agentic-office/types";
import type { MasterModel } from "../../pml/index.ts";
import { checkFace, deckFaces, invalid } from "./resolve.ts";
import type { LookWork } from "./work.ts";

type SetTheme = Extract<StyleOp, { op: "set_theme" }>;
const HEX = /^#?[0-9a-fA-F]{6}$/u;
const norm = (s: string): string => s.replace("#", "").trim().toUpperCase();

function mastersOf(w: LookWork, op: SetTheme, index: number): MasterModel[] | RefusalReason {
  const all = w.state.deck.masters;
  if (op.master === undefined) return [...all];
  const hit = all.find((m) => m.label.toLowerCase() === op.master?.toLowerCase());
  return hit === undefined
    ? invalid(
        `ops[${index}].master`,
        `"${op.master}" is no master's label`,
        `one of: ${all.map((m) => m.label).join(", ")}`,
      )
    : [hit];
}

function mismatchOf(
  w: LookWork,
  masters: readonly MasterModel[],
  what: string,
  expect: string,
  now: (m: MasterModel) => string,
): RefusalReason {
  const slide =
    w.state.deck.slides.find((s) => masters.some((m) => m.part === s.master)) ??
    w.state.deck.slides[0];
  const anchor = slide === undefined ? null : w.d.bound.anchorOf(slide.key, "slide", []);
  const text = masters.map((m) => `${what} is ${now(m)} in ${m.label}`).join("; ");
  if (anchor === null) return invalid("expect", text, "the value now");
  return {
    code: "expected_text_mismatch",
    anchor,
    expect,
    blockText: text,
    closest: closestMiss(text, expect),
    elsewhere: [],
  };
}

function reach(w: LookWork, reached: readonly MasterModel[]): number {
  let n = 0;
  w.state.deck.slides.forEach((s, i) => {
    if (!reached.some((m) => m.part === s.master)) return;
    w.themeReach.add(i);
    n++;
  });
  return n;
}

function colors(
  w: LookWork,
  op: SetTheme,
  masters: readonly MasterModel[],
  index: number,
): RefusalReason | number {
  let wrote = 0;
  for (const [slot, v] of Object.entries(op.colors) as [
    ThemeSlot,
    { expect: string; to: string },
  ][]) {
    if (!HEX.test(v.to))
      return invalid(
        `ops[${index}].colors.${slot}.to`,
        `"${v.to}"`,
        "six hex digits, such as 1F4E79",
      );
    const reached = masters.filter((m) => m.theme.colors[slot].toUpperCase() === norm(v.expect));
    if (reached.length === 0)
      return mismatchOf(w, masters, slot, v.expect, (m) => m.theme.colors[slot]);
    const to = norm(v.to);
    const moved = reached.filter(
      (m) => m.theme.part !== null && m.theme.colors[slot].toUpperCase() !== to,
    );
    for (const m of moved) if (m.theme.part !== null) w.theme(m.theme.part).colors.set(slot, to);
    if (moved.length === 0) continue;
    wrote++;
    const n = reach(w, moved);
    w.facts.deckWide.push(
      `theme ${slot} ${norm(v.expect)} to ${to} in ${moved.map((m) => m.label).join(", ")}: ${n} slides`,
    );
  }
  return wrote;
}

/** The deck's faces by name, a theme's as written, less the slot's face now: what a theme slot may take instead. */
function namedFaces(w: LookWork, now: string): string[] {
  const out = new Map<string, string>();
  for (const m of w.state.deck.masters)
    for (const f of [m.theme.fonts.major.latin, m.theme.fonts.minor.latin])
      if (f !== null) out.set(f.toLowerCase(), f);
  for (const f of deckFaces(w)) if (!out.has(f)) out.set(f, f);
  out.delete(now.trim().toLowerCase());
  return [...out.values()].slice(0, 5);
}

function faces(w: LookWork, op: SetTheme, masters: readonly MasterModel[]): RefusalReason | number {
  let wrote = 0;
  for (const which of ["heading", "body"] as const) {
    const v = op.fonts[which];
    if (v === undefined) continue;
    const now = (m: MasterModel): string =>
      (which === "heading" ? m.theme.fonts.major.latin : m.theme.fonts.minor.latin) ?? "";
    const reached = masters.filter((m) => now(m).toLowerCase() === v.expect.trim().toLowerCase());
    if (reached.length === 0) return mismatchOf(w, masters, `the ${which} face`, v.expect, now);
    const call = (f: string | null): ReturnType<Parameters<typeof checkFace>[3]> => ({
      tool: "deck.style",
      input: {
        base: w.ctx.base,
        ops: [
          {
            theme: { [which]: f ?? v.to },
            expect: { [which]: v.expect },
            ...(f === null ? { fontAsked: true } : {}),
          },
        ],
      },
    });
    const face = checkFace(w, v.to.trim(), op.fontAsked, call, namedFaces(w, v.expect));
    if (!face.ok) return face.reason;
    const to = face.value;
    const moved = reached.filter((m) => m.theme.part !== null && now(m) !== to);
    for (const m of moved)
      if (m.theme.part !== null) {
        const e = w.theme(m.theme.part);
        if (which === "heading") e.major = to;
        else e.minor = to;
      }
    if (moved.length === 0) continue;
    wrote++;
    const n = reach(w, moved);
    w.facts.deckWide.push(
      `theme ${which} face ${v.expect} to ${to} in ${moved.map((m) => m.label).join(", ")}: ${n} slides`,
    );
    w.state.deck.slides.forEach((s) => {
      if (moved.some((m) => m.part === s.master))
        s.pieces.forEach((_, i) => w.changed(s, w.d.bound.anchorOf(s.key, "piece", [i])));
    });
  }
  return wrote;
}

export function planTheme(w: LookWork, op: SetTheme, index: number): RefusalReason | null {
  const masters = mastersOf(w, op, index);
  if (!Array.isArray(masters)) return masters;
  if (masters.every((m) => m.theme.part === null))
    return invalid(
      `ops[${index}].theme`,
      "the deck's theme is not in the file, so there is none to write it in",
      "a deck that holds its theme (put it back from an older copy), or a colour on each piece's own line",
    );
  const c = colors(w, op, masters, index);
  if (typeof c !== "number") return c;
  const f = faces(w, op, masters);
  if (typeof f !== "number") return f;
  return c + f === 0 ? { code: "no_change", index, why: "already_formatted" } : null;
}
