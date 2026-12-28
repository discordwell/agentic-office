// core/pdf/form: the form model. readForm is core/pdf/read's PdfFormReader: the field tree with kinds, flags, values,
// choices, widgets and their look, formats and calculations by their AF calls, printed labels, sections, FieldMDP
// locks and the XFA layer with each field's node. matchLabel is the one label matcher of pdf_find and of a fill by
// label; readXfa's one SOM walk gives the fill each template field and the datasets node it splices.
export { calcOf, formatOf, type CalcRead } from "./actions.ts";
export { matchLabel, shapeLabel, wordsOf } from "./label-text.ts";
export { findLabel } from "./labels.ts";
export { readForm } from "./read.ts";
export { blankOnStates, colorOf, onStatesOf, opsOf, PAINTS, parseDa } from "./widgets.ts";
export type { XfaBindingRead, XfaTemplateField } from "./xfa/bind.ts";
export { NO_TEMPLATE_FIELD, readXfa, type XfaField, type XfaRead } from "./xfa/layer.ts";
export { xfaSources, type XfaPacket, type XfaSources } from "./xfa/packets.ts";
