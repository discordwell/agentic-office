// What stands in the .pptx made from an old deck: each slide's words and notes in the slides' order, and its tables,
// pictures, objects, comments and footers, read from its own parts.
import type { OpenDocument } from "@agentic-office/contracts";
import { packageParts, partXml } from "../../core/opc/index.ts";
import { readDeck } from "../../core/pml/index.ts";
import type { DeckStands, DeckThing } from "./deck-types.ts";
import { walkXml } from "./walk.ts";
import { wordsIn } from "./words.ts";

/** A placeholder's kinds whose words are no words of the slide: the footer's are the deck's, and the rest are fields. */
const APART = new Set(["ftr", "hdr", "dt", "sldNum"]);
const FIRST_FORM = new Set(["mc:AlternateContent", "mc:Choice"]);
/** A film's or a sound's place in a picture's frame. */
const FILM = new Set(["a:videoFile", "a:audioFile", "a:wavAudioFile"]);

interface Page {
  readonly words: string[];
  readonly footer: string[];
}

class PageReader {
  readonly things: Record<DeckThing, number> = { tables: 0, pictures: 0, objects: 0, comments: 0 };
  linked = 0;

  /** The words of a slide's or notes page's part, by the shapes they stand in. */
  page(xml: string): Page {
    const page: Page = { words: [], footer: [] };
    let [into, shown] = [page.words, false];
    walkXml(xml, {
      open: (name, attr) => {
        if ((name.startsWith("mc:") && !FIRST_FORM.has(name)) || name === "a:fld") return false;
        if (name === "p:sp") into = page.words;
        if (name === "p:ph") {
          const kind = attr("type") ?? "";
          into = kind === "ftr" ? page.footer : APART.has(kind) ? [] : page.words;
        }
        if (name === "a:t") shown = true;
        if (name === "a:p" || name === "a:br" || name === "a:tab") into.push(" ");
        return this.#thing(name, attr);
      },
      close: (name) => {
        if (name === "a:t") shown = false;
        if (name === "p:sp") into = page.words;
      },
      text: (s) => {
        if (shown) into.push(s);
      },
    });
    return page;
  }

  #thing(name: string, attr: (name: string) => string | undefined): boolean {
    if (name === "a:tbl") this.things.tables++;
    if (name === "p:pic") this.things.pictures++;
    if (name === "a:blip" && attr("r:link") !== undefined && attr("r:embed") === undefined) this.linked++;
    if (FILM.has(name)) {
      this.things.objects++;
      this.things.pictures--;
    }
    if (name !== "p:oleObj" && name !== "c:chart") return true;
    this.things.objects++;
    return false;
  }
}

/** The words of the comments of every slide, in either form a deck keeps them. */
function commentsOf(doc: OpenDocument): { readonly n: number; readonly words: string[] } {
  let [n, shown] = [0, false];
  const said: string[] = [];
  for (const part of packageParts(doc)) {
    const read = /comments\+xml$/u.test(part.contentType ?? "") ? partXml(doc, part.name) : undefined;
    if (read?.ok !== true) continue;
    walkXml(read.xml.text, {
      open(name) {
        if (name === "p:cm" || name === "p188:cm") n++;
        if (name === "p:text" || name === "a:t") shown = true;
      },
      close(name) {
        if (name === "p:text" || name === "a:t") shown = false;
        if (name === "p:text" || name === "a:p") said.push(" ");
      },
      text(s) {
        if (shown) said.push(s);
      },
    });
  }
  return { n, words: wordsIn(said.join("")) };
}

export function pptxStands(doc: OpenDocument): DeckStands | null {
  const deck = readDeck(doc);
  if (!deck.ok) return null;
  const [slides, notes] = [new PageReader(), new PageReader()];
  const footers = new Set<string>();
  const page = (reader: PageReader, part: string): Page => {
    const read = partXml(doc, part);
    return reader.page(read?.ok === true ? read.xml.text : "");
  };
  const read = deck.model.slides.map((s) => {
    const own = page(slides, s.part);
    for (const w of wordsIn(own.footer.join(""))) footers.add(w);
    return {
      words: wordsIn(own.words.join("")),
      notes: s.notes === null ? [] : wordsIn(page(notes, s.notes.part).words.join("")),
      hidden: s.hidden,
    };
  });
  const comments = commentsOf(doc);
  return {
    slides: read,
    things: { ...slides.things, comments: comments.n },
    footers: [...footers],
    comments: comments.words,
    linked: slides.linked,
    macros: false,
  };
}
