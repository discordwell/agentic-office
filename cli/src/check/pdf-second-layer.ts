// Answers a program wrote into the fields of a form alone, where the form has a second layer (XFA), as many of a
// government's have: a browser shows them, and Acrobat and Adobe Reader, which go by that layer, show the form unfilled.
import type { FieldModel } from "@agentic-office/contracts";
import { answerOf, cut, fieldName, secondLayer, some, type Finding, type PdfRead } from "@agentic-office/service/ao/check";
import type { PdfLook } from "./parts.ts";

/** An answer as it is compared: a button's by the name of its state. */
const valueOf = (f: FieldModel): string => (f.value.v === "state" ? (f.value.on ? f.value.state : "") : answerOf(f));

/** The answers that the fields hold otherwise than they did while the second layer holds what it did. */
function changedAlone(was: PdfRead, now: PdfRead): FieldModel[] {
  const [layer, old] = [secondLayer(now), secondLayer(was)];
  if (layer === null || old === null) return [];
  const had = new Map((was.model.form?.fields ?? []).map((f) => [f.fullName, f] as const));
  return (now.model.form?.fields ?? []).filter((f) => {
    const before = had.get(f.fullName);
    if (before === undefined || valueOf(before) === valueOf(f)) return false;
    const held = layer.held(f);
    return held !== null && held === old.held(before);
  });
}

/** The answers in words that the second layer holds nothing for, in a file nobody knows the old one of. */
function heldAlone(now: PdfRead): FieldModel[] {
  const layer = secondLayer(now);
  if (layer === null) return [];
  return (now.model.form?.fields ?? []).filter(
    (f) => (f.kind === "text" || f.kind === "combo") && answerOf(f) !== "" && layer.held(f) === "" && layer.preset(f) === "" && !(f.defaultValue?.v === "text" && f.defaultValue.text.trim() === answerOf(f)),
  );
}

export function inOneLayer({ was, now }: PdfLook): Finding[] {
  const alone = was === null ? heldAlone(now) : changedAlone(was, now);
  if (alone.length === 0) return [];
  const names = some([...new Set(alone.map((f) => `"${cut(fieldName(f), 32)}"`))]);
  const [answers, it] = alone.length === 1 ? ["the answer", "it"] : [`the ${alone.length} answers`, "them"];
  return [
    {
      key: `answers in one layer ${alone.map((f) => f.fullName).join("|")}`,
      at: "the form",
      seen: `Acrobat and Adobe Reader do not show ${answers} to ${names}, though a browser does: they go by the form's XFA part, which does not hold ${it}`,
      fix: "Take the key /XFA out of the file's /AcroForm dictionary, so that every program goes by the fields",
      rank: 1,
    },
  ];
}
