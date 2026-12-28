// The shared text tools' deck inputs as deck ops: doc.edit's edits as replace_words, doc.insert's blocks as one
// insert_paragraphs with its new text box, doc.delete's targets as one delete_units, and doc.format's "run" formats as
// deck_format_runs. A format of another action names the deck tool that does it.
import type {
  DeckEditInput,
  DeckFormatInput,
  DeckInserted,
  DeckInsertInput,
  DeckDeleteInput,
} from "@agentic-office/contracts";
import type { DeckOp, NewParagraph } from "@agentic-office/types";
import { anchorOf, issue, lengthAt, type ParseKit } from "./parse-kit.ts";

export function editOps(k: ParseKit, input: DeckEditInput): DeckOp[] {
  return input.edits.map((e) => ({
    op: "replace_words",
    anchor: e.anchor === undefined ? null : anchorOf(k, e.anchor),
    ...(e.slide === undefined ? {} : { slide: e.slide }),
    expect: e.expect,
    replace: e.replace,
    ...(e.occurrence === undefined ? {} : { occurrence: e.occurrence }),
    ...(e.exact === undefined ? {} : { exact: e.exact }),
    ...(e.place === undefined ? {} : { place: e.place }),
  }));
}

export const insertOps = (k: ParseKit, { also, ...input }: DeckInsertInput): DeckOp[] =>
  [input, ...(also ?? [])].map((x) => insertOp(k, x));

function insertOp(k: ParseKit, input: DeckInserted): DeckOp {
  const paragraphs: NewParagraph[] = input.blocks.map((b, i) => {
    if (b.text === undefined)
      throw issue(
        `blocks[${i}].text`,
        "missing",
        "the new paragraph's text; a deck takes no cells or rows",
      );
    return {
      text: b.text,
      ...(b.level === undefined ? {} : { level: b.level }),
      ...(b.like === undefined ? {} : { like: anchorOf(k, b.like) }),
      ...(b.bullet === undefined ? {} : { bullet: b.bullet }),
      ...(b.keep === undefined ? {} : { keep: b.keep }),
    };
  });
  const box = input.box;
  return {
    op: "insert_paragraphs",
    anchor: anchorOf(k, input.anchor),
    where: input.where,
    paragraphs,
    ...(box === undefined
      ? {}
      : {
          box: {
            x: lengthAt(k, box.x, "box.x"),
            y: lengthAt(k, box.y, "box.y"),
            w: box.w === undefined ? null : lengthAt(k, box.w, "box.w"),
            h: box.h === undefined ? null : lengthAt(k, box.h, "box.h"),
            like: box.like === undefined ? null : anchorOf(k, box.like),
            wordsPt: box.wordsPt ?? null,
            ...(box.framed === undefined ? {} : { framed: box.framed }),
            ...(box.beside === true ? { beside: true } : {}),
          },
        }),
  };
}

export function deleteOps(k: ParseKit, input: DeckDeleteInput): DeckOp[] {
  return [
    {
      op: "delete_units",
      targets: input.targets.map((t) => ({
        anchor: anchorOf(k, t.anchor),
        expect: t.expect,
        ...(t.alone === true ? { alone: true } : {}),
      })),
    },
  ];
}

/** The deck tool another doc.format action belongs to on a deck. */
export const FORMAT_ELSEWHERE: Readonly<Record<string, string>> = {
  style: "deck.style",
  list: "deck.bullets",
};

export function formatOps(k: ParseKit, input: DeckFormatInput): DeckOp[] {
  return input.formats.map((f, i) => {
    if (f.action !== "run")
      throw issue(
        `formats[${i}].action`,
        `"${f.action}" is not taken on a deck`,
        `"run"; a whole paragraph's look changes through ${FORMAT_ELSEWHERE[f.action] ?? "deck.style"}, its level through deck.bullets`,
      );
    return {
      op: "deck_format_runs",
      anchor: anchorOf(k, f.anchor),
      ...(f.expect === undefined ? {} : { expect: f.expect }),
      ...(f.occurrence === undefined ? {} : { occurrence: f.occurrence }),
      ...(f.exact === undefined ? {} : { exact: f.exact }),
      ...(f.bold === undefined ? {} : { bold: f.bold }),
      ...(f.italic === undefined ? {} : { italic: f.italic }),
      ...(f.underline === undefined ? {} : { underline: f.underline }),
      ...(f.strike === undefined ? {} : { strike: f.strike }),
      ...(f.script === undefined ? {} : { script: f.script }),
      ...(f.color === undefined ? {} : { color: f.color }),
      departure: f.departure ?? false,
    };
  });
}
