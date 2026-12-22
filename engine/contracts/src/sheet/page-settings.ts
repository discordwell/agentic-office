// The schemas of a sheet's page settings (types/page-settings.ts): whole, as an effect declares them, and the ones an
// op changes.
import { z } from "zod";
import type { PageSettings } from "@agentic-office/types";
import type { Schema } from "@agentic-office/tools";
import { opt } from "../schemas.ts";

const count = z.nullable(z.number().int().min(1));
const inches = z.number().min(0);
const words = z.nullable(z.string());
const on = z.nullable(z.literal(true));

const S = {
  paper: count,
  wide: count,
  tall: count,
  scale: z.nullable(z.number().int().min(10).max(400)),
  margins: z.nullable(z.strictObject({ top: inches, right: inches, bottom: inches, left: inches })),
  edge: z.nullable(z.strictObject({ header: inches, footer: inches })),
  area: z.nullable(z.string().min(1)),
  header: words,
  footer: words,
  firstHeader: words,
  firstFooter: words,
  evenHeader: words,
  evenFooter: words,
  centred: z.nullable(z.enum(["across", "down", "both"])),
  gridlines: on,
  headings: on,
  acrossFirst: on,
  blackWhite: on,
  draft: on,
  notes: z.nullable(z.enum(["asDisplayed", "atEnd"])),
  errors: z.nullable(z.enum(["blank", "dash", "NA"])),
  numberFrom: z.nullable(z.number().int()),
};
export const PageSettingsSchema: Schema<PageSettings> = z.strictObject(S);
export const PageChangesSchema: Schema<Partial<PageSettings>> = z.strictObject({
  paper: opt(S.paper),
  wide: opt(S.wide),
  tall: opt(S.tall),
  scale: opt(S.scale),
  margins: opt(S.margins),
  edge: opt(S.edge),
  area: opt(S.area),
  header: opt(S.header),
  footer: opt(S.footer),
  firstHeader: opt(S.firstHeader),
  firstFooter: opt(S.firstFooter),
  evenHeader: opt(S.evenHeader),
  evenFooter: opt(S.evenFooter),
  centred: opt(S.centred),
  gridlines: opt(S.gridlines),
  headings: opt(S.headings),
  acrossFirst: opt(S.acrossFirst),
  blackWhite: opt(S.blackWhite),
  draft: opt(S.draft),
  notes: opt(S.notes),
  errors: opt(S.errors),
  numberFrom: opt(S.numberFrom),
});
