// The deck's reads in the kernel's queue: deck.read and doc.search give the projection and its text, rendered here
// because the read sizes its window by it; deck.render draws up to four slides of the draft's copy for drawing
// (render.ts) through the host's SlideRenderer; doc.check runs the turn-end checks now and gives the card.
import {
  CheckInputSchema,
  DeckReadInputSchema,
  ICONS_LIMIT,
  renderDeckIcons,
  type DeckIconsOutput,
  DeckRenderInputSchema,
  DeckSearchInputSchema,
  type DeckCheckReport,
  type DeckProjection,
  type DeckRenderOutput,
  type DeckSearchOutput,
  type Refused,
} from "@agentic-office/contracts";
import { renderDeckSearch } from "@agentic-office/contracts/deck-view";
import type { CallId } from "@agentic-office/types";
import {
  pickSlides,
  readDeckView,
  searchDeck,
  type DeckViewContext,
} from "../../core/pieces/index.ts";
import { bindDeckAnchors } from "../../core/anchors/deck-bind.ts";
import { findIcons } from "../../core/icons/index.ts";
import { draftOf, resolveDoc } from "../kernel/docs.ts";
import { parseInput, type WireSchema } from "../kernel/input.ts";
import { refuse } from "../kernel/refuse.ts";
import { patternRefusal } from "../pattern.ts";
import { ledgerOf, type Draft, type KernelState } from "../kernel/state.ts";
import { DECK_COVERS } from "./checks.ts";
import { deckChecks, deckStatement } from "./checks.ts";
import { DECK_FIELDS } from "./fields.ts";
import { drawnBytes } from "./render.ts";
import type { DeckParts } from "./types.ts";

type K = KernelState<DeckParts>;
type Tool = Refused["turn"]["openRefusals"][number]["tool"];
export type CallRenderer = DeckViewContext["render"];

/** About the most one result holds. */
export const DECK_BUDGET = 16_000;
/** The renderer's deadline and the most slides one call draws. */
const RENDER_MS = 20_000;
const RENDER_MAX = 4;

export interface DeckRead {
  readonly projection: DeckProjection;
  readonly text: string;
}
/** deck.read with `icons`: the icon names it asked for, and nothing of the deck. */
export interface DeckIconsRead {
  readonly icons: DeckIconsOutput;
  readonly text: string;
}
export interface DeckFound {
  readonly output: DeckSearchOutput;
  readonly text: string;
}

const isRefused = (x: object): x is Refused => "outcome" in x && x.outcome === "refused";

async function opened<T extends { readonly doc?: string }>(
  s: K,
  tool: Tool,
  schema: WireSchema<T>,
  raw: unknown,
  call: CallId,
): Promise<{ readonly value: T; readonly doc: Draft<DeckParts> } | Refused> {
  const original =
    typeof raw === "object" && raw !== null ? (raw as Readonly<Record<string, unknown>>) : {};
  s.calls.set(call, { seq: ++s.seq, tool, file: null, key: null });
  const parsed = parseInput(tool, schema, raw, DECK_FIELDS);
  if (!parsed.ok)
    return refuse(s, null, call, tool, { code: "invalid_input", issues: parsed.issues }, original);
  const r = await resolveDoc(s, parsed.value.doc, "pptx");
  if (!r.ok) return refuse(s, null, call, tool, r.reason, original);
  // After the turn closed, its draft is what was saved: following the door's head would replay it onto its own save.
  const closed = s.closed === null ? undefined : s.docs.get(r.file);
  return { value: parsed.value, doc: closed ?? (await draftOf(s, r.file, r.name)) };
}

export function viewContext(s: K, doc: Draft<DeckParts>, render: CallRenderer): DeckViewContext {
  return {
    doc: doc.name,
    file: doc.file,
    draft: doc.draft,
    switches: s.deps.policy.deckView(doc.file),
    fonts: s.deps.fonts,
    everyLook: s.deps.policy.everyLook === true,
    changedSinceBase: doc.changedSinceBase,
    attachments: s.deps.attachments.list().map((a) => a.name),
    budgetChars: s.deps.policy.wholeRead === true ? Number.POSITIVE_INFINITY : DECK_BUDGET,
    render,
  };
}

export async function deckReadOf(
  s: K,
  raw: unknown,
  call: CallId,
  render: CallRenderer,
): Promise<DeckRead | DeckIconsRead | Refused> {
  const o = await opened(s, "deck.read", DeckReadInputSchema, raw, call);
  if (isRefused(o)) return o;
  if (o.value.icons !== undefined) {
    const out = {
      doc: o.doc.name,
      query: o.value.icons,
      names: findIcons(o.value.icons, ICONS_LIMIT),
    };
    return { icons: out, text: renderDeckIcons(out) };
  }
  const r = readDeckView(o.doc.state, o.value, viewContext(s, o.doc, render));
  if (!r.ok) return refuse(s, o.doc, call, "deck.read", r.reason, { ...o.value });
  return { projection: r.projection, text: r.text };
}

export async function deckSearchOf(
  s: K,
  raw: unknown,
  call: CallId,
  render: CallRenderer,
): Promise<DeckFound | Refused> {
  const o = await opened(s, "doc.search", DeckSearchInputSchema, raw, call);
  if (isRefused(o)) return o;
  const ctx = viewContext(s, o.doc, render);
  const { within, limit } = o.value;
  let r: ReturnType<typeof searchDeck>;
  try {
    r = searchDeck(
      o.doc.state,
      o.value.query,
      { ...(within === undefined ? {} : { within }), limit: limit ?? 20 },
      ctx,
    );
  } catch (error) {
    const bad = patternRefusal(o.value.query.regex, error);
    if (bad === null) throw error;
    return refuse(s, o.doc, call, "doc.search", bad, { ...o.value });
  }
  if (!r.ok) return refuse(s, o.doc, call, "doc.search", r.reason, { ...o.value });
  if (r.output.within === null && r.output.total === 0 && r.output.notSearched.length === 0)
    s.searchedAbsent = true;
  return { output: r.output, text: renderDeckSearch(r.output, ctx.switches, DECK_BUDGET, render) };
}

export async function deckRenderOf(
  s: K,
  raw: unknown,
  call: CallId,
): Promise<DeckRenderOutput | Refused> {
  const o = await opened(s, "deck.render", DeckRenderInputSchema, raw, call);
  if (isRefused(o)) return o;
  const state = o.doc.state;
  const picked = pickSlides(state.deck, bindDeckAnchors(state.deck, state.anchors), {
    slides: o.value.slides,
  });
  if (!picked.ok) return refuse(s, o.doc, call, "deck.render", picked.reason, { ...o.value });
  if (picked.slides.length > RENDER_MAX)
    return refuse(
      s,
      o.doc,
      call,
      "deck.render",
      {
        code: "invalid_input",
        issues: [
          {
            path: "slides",
            problem: `${picked.slides.length} slides`,
            expected: `at most ${RENDER_MAX} slides in one call`,
            didYouMean: null,
          },
        ],
      },
      { ...o.value },
    );
  const slides = picked.slides.map((i) => i + 1);
  const r = await s.deps.renderer.render(drawnBytes(state), slides, RENDER_MS);
  const base = { doc: o.doc.name, draft: o.doc.draft };
  return r.ok
    ? { ...base, images: r.images, substituted: r.substituted, failed: null }
    : { ...base, images: [], substituted: [], failed: { why: r.why, detail: r.detail } };
}

export async function deckCheckOf(
  s: K,
  raw: unknown,
  call: CallId,
): Promise<DeckCheckReport | Refused> {
  const o = await opened(s, "doc.check", CheckInputSchema, raw, call);
  if (isRefused(o)) return o;
  const results = await deckChecks(o.doc, s.deps);
  return {
    doc: o.doc.name,
    draft: o.doc.draft,
    verdict: results.some((r) => r.state === "fail") ? "fail" : "pass",
    ran: results.map((r) => r.check),
    notChecked: DECK_COVERS.notChecked,
    results,
    card: deckStatement(o.doc, ledgerOf(s, o.doc), s.deps).card,
  };
}
