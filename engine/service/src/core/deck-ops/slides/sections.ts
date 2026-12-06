// Section edits: a section started at a slide, made new or its first slide moved there; a section renamed; a section
// deleted, its slides joining the section before it (the next when it is the first). A section is a run of slides in
// order, so p14:sectionLst is written again whole from the deck's order, each kept section's id kept and a new one's
// derived from the proposal, the op and the name, so a replay writes the same bytes. A deck with no section list gets
// one in presentation.xml's p:extLst, the slides before the new section in a "Default Section" as PowerPoint names it.
// Each slide whose section changes is named for the effect guard.
import { digest } from "@agentic-office/crypto/keyless";
import type { RefusalReason } from "@agentic-office/contracts";
import type { OpId, SlideKey, SlideOp } from "@agentic-office/types";
import { descendants, kid, P, P14 } from "../../pml/xml.ts";
import { elementRange } from "../../xml/access.ts";
import { escapeAttribute } from "../../xml/escape.ts";
import { insertLast } from "../../deck-refs/xml-edits.ts";
import { fault, type SlideChain } from "./chain.ts";
import { slideAt } from "./resolve.ts";

type SectionOp = Extract<SlideOp, { op: "section_start" | "section_rename" | "section_delete" }>;
interface Section {
  readonly name: string;
  readonly id: string;
  slides: SlideKey[];
}

const EXT_URI = "{521415D9-36F7-43E2-AB2F-B90AF26B5E84}";
const invalid = (field: string, problem: string, expected: string): RefusalReason => ({
  code: "invalid_input",
  issues: [{ path: field, problem, expected, didYouMean: null }],
});

function newId(chain: SlideChain, op: OpId, name: string): string {
  const h = digest("sha256", new TextEncoder().encode(`${chain.ctx.proposal}|${op}|${name}`))
    .slice("sha256:".length)
    .toUpperCase();
  return `{${h.slice(0, 8)}-${h.slice(8, 12)}-4${h.slice(13, 16)}-8${h.slice(17, 20)}-${h.slice(20, 32)}}`;
}

/** The deck's sections now, each a copy to edit. */
const sectionsOf = (chain: SlideChain): Section[] =>
  chain.state.deck.sections.map((s) => ({ name: s.name, id: s.id, slides: [...s.slides] }));

const fold = (s: string): string => s.trim().toLowerCase();
const named = (list: readonly Section[], name: string): number =>
  list.findIndex((s) => fold(s.name) === fold(name));
const notFound = (list: readonly Section[], name: string, field: string): RefusalReason =>
  invalid(
    field,
    `the deck has no section "${name}"`,
    list.map((s) => `"${s.name}"`).join(", ") || "a section the deck holds",
  );

/** Section `name` from slide `key` on: made where none is so named, else its first slide moved there. */
function started(
  chain: SlideChain,
  list: Section[],
  name: string,
  key: SlideKey,
  op: OpId,
): Section[] | RefusalReason {
  const order = chain.state.deck.slides.map((s) => s.key);
  const at = order.indexOf(key);
  if (list.length === 0) {
    const before = order.slice(0, at);
    const from = { name, id: newId(chain, op, name), slides: order.slice(at) };
    return before.length === 0
      ? [from]
      : [
          { name: "Default Section", id: newId(chain, op, "Default Section"), slides: before },
          from,
        ];
  }
  const s = named(list, name);
  const holder = list.findIndex((x) => x.slides.includes(key));
  if (s < 0) {
    const h = list[holder];
    if (h === undefined) return fault(`slide ${key} is in no section`);
    const k = h.slides.indexOf(key);
    const made: Section = { name, id: newId(chain, op, name), slides: h.slides.slice(k) };
    h.slides = h.slides.slice(0, k);
    return [...list.slice(0, holder + 1), made, ...list.slice(holder + 1)];
  }
  const target = list[s];
  if (target === undefined) return fault(`section ${s}`);
  if (holder > s)
    return invalid(
      "from",
      `slide ${at + 1} is after section "${target.name}"`,
      "a slide of that section or before it; to put a slide in it, move it",
    );
  if (holder === s) {
    const k = target.slides.indexOf(key);
    const prev = list[s - 1];
    if (k > 0 && prev === undefined)
      return invalid(
        "from",
        `"${target.name}" is the first section`,
        "the first section starts at slide 1",
      );
    if (prev !== undefined) prev.slides.push(...target.slides.slice(0, k));
    target.slides = target.slides.slice(k);
    return list;
  }
  const moving = order.slice(at, order.indexOf(target.slides[0] ?? key));
  for (const x of list) x.slides = x.slides.filter((k) => !moving.includes(k));
  target.slides = [...moving, ...target.slides];
  return list;
}

function edited(chain: SlideChain, op: SectionOp, id: OpId): Section[] | RefusalReason {
  const list = sectionsOf(chain);
  if (op.op === "section_start") {
    const at = slideAt(chain.bound(), op.slide, null);
    if (!at.ok) return at.reason;
    return started(chain, list, op.name, at.value.slide.key, id);
  }
  const s = named(list, op.name);
  if (s < 0) return notFound(list, op.name, "section");
  if (op.op === "section_rename") {
    if (named(list, op.to) >= 0 && fold(op.to) !== fold(op.name))
      return invalid(
        "rename",
        `the deck already has a section "${op.to}"`,
        "a name no other section has",
      );
    return list.map((x, k) => (k === s ? { ...x, name: op.to } : x));
  }
  const gone = list[s];
  const into = list[s - 1] ?? list[s + 1];
  if (gone !== undefined && into !== undefined)
    into.slides = s > 0 ? [...into.slides, ...gone.slides] : [...gone.slides, ...into.slides];
  return list.filter((_, k) => k !== s);
}

function listXml(pfx: string, list: readonly Section[], ns: string): string {
  const p = pfx === "" ? "" : `${pfx}:`;
  const body = list
    .map(
      (s) =>
        `<${p}section name="${escapeAttribute(s.name)}" id="${s.id}"><${p}sldIdLst>${s.slides
          .map((k) => `<${p}sldId id="${k}"/>`)
          .join("")}</${p}sldIdLst></${p}section>`,
    )
    .join("");
  return `<${p}sectionLst${ns}>${body}</${p}sectionLst>`;
}

/** The splice that writes the list: over the old p14:sectionLst, or a new p:ext of presentation.xml's p:extLst. */
function written(chain: SlideChain, list: readonly Section[]): RefusalReason | null {
  const plan = chain.plan();
  const part = chain.state.deck.part;
  const t = plan.tokens(part);
  const old = descendants(t, t.root, "sectionLst", P14)[0];
  if (old !== undefined) {
    const tag =
      /^<([^\s/>]+)/u.exec(t.source.slice(elementRange(t, old).from))?.[1] ?? "p14:sectionLst";
    const pfx = tag.includes(":") ? tag.slice(0, tag.indexOf(":")) : "";
    const ns =
      /\sxmlns(:\w+)?="[^"]*"/u.exec(
        t.source.slice(elementRange(t, old).from, t.start[old + 1] ?? elementRange(t, old).to),
      )?.[0] ?? "";
    const xml = list.length === 0 ? "" : listXml(pfx, list, ns);
    const ext = t.parent[old] ?? -1;
    const range = list.length === 0 && ext >= 0 ? elementRange(t, ext) : elementRange(t, old);
    plan.splice(part, { ...range, text: xml });
  } else if (list.length > 0) {
    const ext = `<p:ext uri="${EXT_URI}">${listXml("p14", list, ` xmlns:p14="${P14}"`)}</p:ext>`;
    const extLst = kid(t, t.root, "extLst", P);
    plan.splice(
      part,
      extLst === undefined
        ? insertLast(t, t.root, `<p:extLst>${ext}</p:extLst>`)
        : insertLast(t, extLst, ext),
    );
  }
  const s = chain.step(plan);
  return s.ok ? null : s.reason;
}

const rangeOf = (chain: SlideChain, keys: readonly SlideKey[]): string => {
  const n = keys
    .map((k) => chain.state.deck.slides.findIndex((s) => s.key === k) + 1)
    .filter((x) => x > 0);
  if (n.length === 0) return "no slides";
  const lo = Math.min(...n);
  const hi = Math.max(...n);
  return lo === hi ? `slide ${lo}` : `slides ${lo} to ${hi}`;
};

/** The sections after the phase, each with the slides it holds: what a section op's receipt says. */
export function sectionLines(chain: SlideChain): string[] {
  return [
    `sections now: ${chain.state.deck.sections.map((s) => `"${s.name}" ${rangeOf(chain, s.slides)}`).join(" · ")}`,
  ];
}

export function editSection(
  chain: SlideChain,
  op: SectionOp,
  index: number,
  id: OpId,
): RefusalReason | null {
  const before = new Map(
    chain.state.deck.sections.flatMap((s) => s.slides.map((k) => [k, s.name] as const)),
  );
  const list = edited(chain, op, id);
  if ("code" in list) return list;
  const same =
    list.length === chain.state.deck.sections.length &&
    list.every((s, k) => {
      const o = chain.state.deck.sections[k];
      return o !== undefined && o.name === s.name && o.slides.join() === s.slides.join();
    });
  if (same) return { code: "no_change", index, why: "already_formatted" };
  const r = written(chain, list);
  if (r !== null) return r;
  for (const s of chain.state.deck.sections)
    for (const k of s.slides) {
      if (before.get(k) === s.name) continue;
      const anchor = chain.slideAnchor(k);
      if (anchor !== null) chain.name({ op: id, anchor, kind: "slide", box: null });
    }
  return null;
}
