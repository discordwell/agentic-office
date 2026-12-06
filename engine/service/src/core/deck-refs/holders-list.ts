// The registry of deck reference holders. slide_links, sections and custom_shows are registered here and answer a
// slide's delete through slide-holders.ts; a change whose needs a holder lacks is refused by holdersFor, never half
// applied.
import { BUILDS } from "./builds.ts";
import { COMMENTS } from "./comments.ts";
import { CONNECTORS } from "./connectors.ts";
import { CUSTOM_SHOWS } from "./custom-shows.ts";
import type { DeckReferenceHolder } from "./holders.ts";
import { RUN_RELS } from "./run-rels.ts";
import { SECTIONS } from "./sections.ts";
import { registered, type SlideHolder } from "./slide-holders.ts";
import { SLIDE_LINKS } from "./slide-links.ts";
import { TIMING_RANGES, TIMING_TARGETS } from "./timing.ts";
import { UNKNOWN_EXT } from "./unknown-ext.ts";

/** The holders that name a slide from outside its own part. */
export const SLIDE_HOLDERS: readonly SlideHolder[] = [SLIDE_LINKS, SECTIONS, CUSTOM_SHOWS];

export const DECK_HOLDERS: readonly DeckReferenceHolder[] = [
  TIMING_TARGETS,
  TIMING_RANGES,
  BUILDS,
  registered(SLIDE_LINKS),
  CONNECTORS,
  COMMENTS,
  registered(SECTIONS),
  registered(CUSTOM_SHOWS),
  UNKNOWN_EXT,
  RUN_RELS,
];
