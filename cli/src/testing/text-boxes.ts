// Text boxes for ao's tests: a DrawingML shape in the mc:AlternateContent Word writes round it, a group of such
// shapes, and a VML shape, as Word 2003 and other tools write one.
const NS =
  'xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"';
const shape = (inner: string, top = 0): string =>
  `<wps:wsp ${NS}><wps:cNvSpPr txBox="1"/><wps:spPr><a:xfrm><a:off x="0" y="${top}"/><a:ext cx="4320000" cy="900000"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></wps:spPr><wps:txbx><w:txbxContent>${inner}</w:txbxContent></wps:txbx><wps:bodyPr><a:spAutoFit/></wps:bodyPr></wps:wsp>`;

const drawing = (id: number, uri: string, graphic: string): string =>
  `<w:drawing><wp:inline distT="0" distB="0" distL="0" distR="0"><wp:extent cx="4320000" cy="900000"/><wp:docPr id="${id}" name="Box ${id}"/><a:graphic ${NS}><a:graphicData uri="${uri}">${graphic}</a:graphicData></a:graphic></wp:inline></w:drawing>`;

/** A run holding a text box of these paragraphs. */
export const boxRun = (inner: string, id = 21): string =>
  `<w:r><mc:AlternateContent ${NS}><mc:Choice Requires="wps">${drawing(id, "http://schemas.microsoft.com/office/word/2010/wordprocessingShape", shape(inner))}</mc:Choice></mc:AlternateContent></w:r>`;

