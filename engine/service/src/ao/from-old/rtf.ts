// What stands in a Rich Text file (.rtf): its words by story, and its tables, pictures, notes, comments and tracked
// words. Groups hold a story, or what no reader sees: a font list, a field's instruction, a drawing's older form.
import { DocTally } from "./doc-tally.ts";
import { drawnAnew } from "./fields.ts";
import { rtfTokens, type RtfToken } from "./rtf-tokens.ts";
import type { DocStands, OldRead, Story } from "./types.ts";

/** Groups that hold a story of their own. */
const STORIES: Readonly<Record<string, Story>> = {
  header: "headers",
  headerl: "headers",
  headerr: "headers",
  headerf: "headers",
  footer: "headers",
  footerl: "headers",
  footerr: "headers",
  footerf: "headers",
  footnote: "notes",
  annotation: "comments",
};
/** Groups that begin with \* and yet hold what a reader sees; any other such group is passed over. */
const SEEN = new Set(["shpinst", "shptxt", "shppict", "footnote", "annotation", "fldinst", "fldrslt"]);
const PASSED = new Set(
  "fonttbl colortbl stylesheet info listtable listoverridetable listpicture objdata objclass objname sp shprslt nonshppict listtext pntext pntxta pntxtb filetbl revtbl rsidtbl".split(
    " ",
  ),
);
const GAPS = new Set("par tab line cell nestcell row nestrow sect page column softline".split(" "));
const SIGNS: Readonly<Record<string, string>> = {
  emdash: "\u2014",
  endash: "\u2013",
  lquote: "\u2018",
  rquote: "\u2019",
  ldblquote: "\u201c",
  rdblquote: "\u201d",
  bullet: "\u2022",
  emspace: " ",
  enspace: " ",
};

/** What a group hands down to the groups in it. */
interface Group {
  readonly story: Story;
  readonly passed: boolean;
  /** The group began with \*, whose next word says whether a reader sees it. */
  readonly starred: boolean;
  readonly inserted: boolean;
  readonly deleted: boolean;
  readonly inTable: boolean;
  /** An embedded object's, whose picture is what it looks like. */
  readonly object: boolean;
  /** In a drawing's properties, which hold a picture and no words: the name of the one that the group is of. */
  readonly property: { name: string } | null;
  /** The field the group stands in. */
  readonly field: Field | null;
  /** The group is that field's instruction. */
  readonly asking: boolean;
}

interface Field {
  asks: string;
}

class RtfCount {
  readonly tally = new DocTally();
  #now: Group = { story: "text", passed: false, starred: false, inserted: false, deleted: false, inTable: false, object: false, property: null, field: null, asking: false };
  readonly #outer: Group[] = [];
  /** The place is in a table of the text: from a row's first cell to the first paragraph that is in none. */
  #table = false;

  see(t: RtfToken): void {
    if (t.kind === "open") {
      this.#outer.push(this.#now);
      this.#now = { ...this.#now, starred: false };
    } else if (t.kind === "close") this.#enter(this.#outer.pop() ?? this.#now);
    else if (t.kind === "star") this.#now = { ...this.#now, starred: true };
    else if (t.kind === "text") this.#word(t.text);
    else if (t.kind === "word") this.#control(t.word, t.value);
  }

  /** Into the state `to`, a tracked stretch ended or begun with it. */
  #enter(to: Group): void {
    const on = (b: boolean): number => (b ? 1 : 0);
    const [ins, del] = [on(to.inserted) - on(this.#now.inserted), on(to.deleted) - on(this.#now.deleted)];
    if (ins !== 0 || del !== 0) this.tally.change(ins, del);
    this.#now = to;
  }

  #word(s: string): void {
    const { passed, asking, field, property } = this.#now;
    if (property !== null) property.name += s.trim();
    if (asking && field !== null) field.asks += s;
    if (passed || asking || (field !== null && drawnAnew(field.asks))) return;
    if (this.#now.story === "text" && !this.#now.inTable) this.#leaveTable();
    this.tally.add(s, this.#now.story);
  }

  #leaveTable(): void {
    if (this.#table) this.tally.table(-1);
    this.#table = false;
  }

  #control(word: string, value: number | null): void {
    const { starred, passed } = this.#now;
    if (starred) this.#now = { ...this.#now, starred: false, passed: passed || !SEEN.has(word) };
    // A picture that text runs round is a property of its shape, {\\sp{\\sn pib}{\\sv {\\pict …}}}: "pib" is it, and not what fills or lines the shape.
    if (word === "pict" && this.#now.property?.name === "pib") {
      this.#now = { ...this.#now, property: null };
      if (this.#now.story !== "headers") this.tally.things.pictures++;
    }
    if (word === "moMath") this.#equation();
    if (this.#now.passed) return;
    if (word === "sp") this.#now = { ...this.#now, property: { name: "" } };
    const story = STORIES[word];
    if (word === "pict") this.#picture();
    else if (word === "object") this.#object();
    else if (word === "field") this.#now = { ...this.#now, field: { asks: "" } };
    else if (word === "fldinst") this.#now = { ...this.#now, asking: true };
    else if (PASSED.has(word)) this.#now = { ...this.#now, passed: true };
    else if (story !== undefined) this.#story(word, story);
    else if (word === "ftnalt") this.#endnote();
    else if (GAPS.has(word)) this.#gap(word);
    else if (word in SIGNS) this.#word(SIGNS[word] ?? "");
    else this.#property(word, value !== 0);
  }

  /** Its letters are drawn as signs, and stand in a form of their own in the new file. */
  #equation(): void {
    if (this.#now.story === "text" && !this.#outer.some((g) => g.object)) this.tally.things.objects++;
    this.#now = { ...this.#now, passed: true };
  }

  #object(): void {
    this.tally.things.objects++;
    this.#now = { ...this.#now, object: true };
  }

  #picture(): void {
    if (this.#now.story !== "headers" && !this.#now.object) this.tally.things.pictures++;
    this.#now = { ...this.#now, passed: true };
  }

  #story(word: string, story: Story): void {
    if (word === "footnote") this.tally.things.footnotes++;
    if (word === "annotation") this.tally.things.comments++;
    this.#now = { ...this.#now, story, inTable: false };
    this.tally.gap(story);
  }

  /** \ftnalt in a footnote's group: the note is an endnote. */
  #endnote(): void {
    if (this.#now.story !== "notes") return;
    this.tally.things.footnotes--;
    this.tally.things.endnotes++;
  }

  #gap(word: string): void {
    if (this.#now.asking) return;
    this.tally.gap(this.#now.story);
    if (this.#now.story !== "text") return;
    if (word === "cell" && !this.#table) {
      this.tally.table(1);
      this.#table = true;
    }
    if (word === "par" && !this.#now.inTable) this.#leaveTable();
  }

  #property(word: string, on: boolean): void {
    if (word === "revised") this.#enter({ ...this.#now, inserted: on });
    else if (word === "deleted") this.#enter({ ...this.#now, deleted: on });
    else if (word === "plain") this.#enter({ ...this.#now, inserted: false, deleted: false });
    else if (word === "intbl") this.#now = { ...this.#now, inTable: true };
    else if (word === "pard") this.#now = { ...this.#now, inTable: false };
  }
}

export function rtfStands(bytes: Uint8Array): OldRead<DocStands> {
  const count = new RtfCount();
  for (const t of rtfTokens(bytes)) count.see(t);
  return { kind: "read", stands: count.tally.stands(false) };
}
