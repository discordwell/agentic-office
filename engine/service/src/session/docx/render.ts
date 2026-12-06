// How doc.render reads a Word draft's pages: its anchors as doc.read checks them, and its blocks and text area read
// against the drawn pages (render/word.ts).
import { readWordPages } from "../../render/word.ts";
import type { FormatLook } from "../render.ts";
import { liveAnchor } from "./anchors.ts";
import { wordLayout } from "./layout.ts";
import type { WordParts } from "./types.ts";

export const WORD_LOOK: FormatLook<WordParts> = {
  unit: "page",
  anchor: (doc, text) => liveAnchor(doc.state.doc, text),
  read: (doc, pages) => readWordPages(pages, wordLayout(doc.state.doc)),
};
