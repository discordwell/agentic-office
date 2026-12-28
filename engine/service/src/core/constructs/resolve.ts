// The construct ops resolved against a draft: fills, notes, links, controls and custom XML entries, a check box's
// tick, a picture's alt text and the file's properties, and a bookmark around words.
import type {
  AddBookmark,
  FillPlace,
  FillSlot,
  InsertNote,
  OpId,
  SetAlt,
  SetPicture,
  MakeStyle,
  SetChart,
  SetCheck,
  SetControl,
  SetBox,
  SetEquation,
  SetField,
  SetRef,
  SetCustomXml,
  SetLink,
  SetProperties,
} from "@agentic-office/types";
import type { Context, Found } from "../ops/targets.ts";
import { resolveAlt, type AltPlan } from "./alt.ts";
import { resolveBookmark, type BookmarkPlan } from "./bookmarks.ts";
import { resolveChart, type ChartPlan } from "./chart.ts";
import { resolveCheck, type CheckPlan } from "./check.ts";
import { resolveEntry, type EntryPlan } from "./entry.ts";
import { resolveBox, type BoxPlan } from "./box.ts";
import { resolveEquation, type EquationPlan } from "./equation.ts";
import { resolveFill, type FillPlan } from "./fill.ts";
import { resolveFillPlace } from "./fill-place.ts";
import { resolveRef, type RefPlan } from "./reference.ts";
import { resolveRefWords } from "./reference-words.ts";
import { resolveField, type FieldPlan } from "../fields/resolve.ts";
import { resolveNote, type NotePlan } from "./note.ts";
import { resolveNewStyle, type StylePlan } from "./new-style.ts";
import { resolvePicture, type PicturePlan } from "./picture.ts";
import { resolveProperties, type PropertiesPlan } from "./properties.ts";
import { resolveWrap, type WrapPlan } from "./wrap.ts";

export type ConstructOp =
  | FillSlot
  | FillPlace
  | SetField
  | InsertNote
  | SetLink
  | SetControl
  | AddBookmark
  | SetCustomXml
  | SetCheck
  | SetAlt
  | SetPicture
  | MakeStyle
  | SetChart
  | SetEquation
  | SetRef
  | SetBox
  | SetProperties;
export type ConstructPlan =
  | FillPlan
  | FieldPlan
  | NotePlan
  | WrapPlan
  | BookmarkPlan
  | EntryPlan
  | CheckPlan
  | AltPlan
  | PicturePlan
  | StylePlan
  | ChartPlan
  | EquationPlan
  | RefPlan
  | BoxPlan
  | PropertiesPlan;

/** `tracked`: the save tracks its changes, which an equation's write reads (equation.ts). */
export function resolveConstruct(
  c: Context,
  op: ConstructOp,
  index: number,
  id: OpId,
  tracked: boolean,
): Found<ConstructPlan> {
  switch (op.op) {
    case "fill_slot":
      return resolveFill(c, op, index, id);
    case "fill_place":
      return resolveFillPlace(c, op, index, id);
    case "set_field":
      return resolveField(c, op, index, id);
    case "insert_note":
      return resolveNote(c, op, index, id);
    case "set_link":
    case "set_control":
      return resolveWrap(c, op, index, id);
    case "add_bookmark":
      return resolveBookmark(c, op, index, id);
    case "set_custom_xml":
      return resolveEntry(c, op, index, id);
    case "set_check":
      return resolveCheck(c, op, index, id);
    case "set_alt":
      return resolveAlt(c, op, index, id);
    case "make_style":
      return resolveNewStyle(c, op, index, id);
    case "set_picture":
      return resolvePicture(c, op, index, id);
    case "set_chart":
      return resolveChart(c, op, index, id);
    case "set_equation":
      return resolveEquation(c, op, index, id, tracked);
    case "set_ref":
      return op.occurrence === undefined
        ? resolveRef(c, op, index, id, tracked)
        : resolveRefWords(c, { ...op, occurrence: op.occurrence }, index, id);
    case "set_box":
      return resolveBox(c, op, index, id);
    case "set_properties":
      return resolveProperties(c, op, index, id, tracked);
  }
}
