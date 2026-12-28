export {
  attribute,
  attributeValues,
  attributesOf,
  childElements,
  elementsIn,
  elementRange,
  isElement,
  localName,
  namespaceOf,
  prefixBeside,
  prefixOf,
  resolvePrefix,
  tagName,
  textContent,
  tokenAt,
  tokenText,
  type XmlAttribute,
} from "./access.ts";
export { changedIn, earlier, others, stirred, type Copied } from "./again.ts";
export {
  decodeUtf8,
  decodeXmlBytes,
  encodeUtf8,
  encodeXmlText,
  UTF8,
  type DecodeResult,
  type XmlEncoding,
} from "./codec.ts";
export { decodeAttribute, decodeText, escapeAttribute, escapeText } from "./escape.ts";
export { TextPiece, topElements, type Pieced } from "./pieces.ts";
export { workMeter, type WorkMeter } from "./meter.ts";
export { OFFICE_PREFIXES } from "./office-prefixes.ts";
export { lastChild, replaceTokens, spliceXml, type XmlSplice } from "./patch.ts";
export {
  isRoom,
  TOKEN,
  tokenizeXml,
  XML_NAMESPACE,
  type TokenKind,
  type TokenizeResult,
  type XmlFault,
  type XmlTokens,
} from "./tokenize.ts";
