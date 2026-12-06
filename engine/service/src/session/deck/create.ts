// doc.create in a deck session: the one create path with the deck's starter in the theme asked for, and its first
// read, the deck as deck.read shows it with every layout of the master listed with what it is for, since a new deck's
// slides come from them, and slide 1 whole. A deck's writes are kept at once, so the kernel's direct mode for a made
// file changes nothing here.
import {
  DECK_CREATES,
  DeckCreateInputSchema,
  type DeckCreateOutput,
  type Refused,
} from "@agentic-office/contracts";
import { renderDeckCreated } from "@agentic-office/contracts/results";
import type { CallId } from "@agentic-office/types";
import { readDeckView } from "../../core/pieces/index.ts";
import { pptxStarter } from "../../core/starters/pptx.ts";
import { makeFile } from "../create.ts";
import type { KernelState } from "../kernel/state.ts";
import { viewContext, type CallRenderer } from "./reads.ts";
import type { DeckParts } from "./types.ts";

export interface DeckCreated {
  readonly output: DeckCreateOutput;
  readonly text: string;
}

const footerOf = (sent: string | undefined): string | null => {
  const text = sent?.trim() ?? "";
  return text === "" ? null : text;
};

export async function createDeckOf(
  s: KernelState<DeckParts>,
  raw: unknown,
  call: CallId,
  render: CallRenderer,
): Promise<DeckCreated | Refused> {
  const doc = await makeFile(s, raw, call, DECK_CREATES, {
    schema: DeckCreateInputSchema,
    bytes: (input) => pptxStarter(input.theme, footerOf(input.footer)),
  });
  if ("outcome" in doc) return doc;
  const ctx = viewContext(s, doc, render);
  const layouts = readDeckView(doc.state, { layouts: true }, ctx);
  const slides = readDeckView(doc.state, {}, ctx);
  if (!layouts.ok || !slides.ok) throw new Error(`${doc.name}: the deck's starter does not read`);
  const output: DeckCreateOutput = {
    doc: doc.name,
    file: doc.file,
    format: "pptx",
    draft: doc.draft,
    read: { ...slides.projection, header: layouts.projection.header },
  };
  return { output, text: renderDeckCreated(output, ctx.switches, render) };
}
