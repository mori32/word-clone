import { strToU8, zipSync } from "./vendor/fflate.js";
import { readDocx } from "./docx.js";

const types = "http://schemas.openxmlformats.org/package/2006/content-types";
const relationships = "http://schemas.openxmlformats.org/package/2006/relationships";
const officeDocument = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument";
const word = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
const mime = "application/vnd.openxmlformats-officedocument.wordprocessingml.document";

export function createDocument(title) {
  const name = /\.docx$/iu.test(title) ? title : `${title}.docx`;
  const bytes = zipSync({
    "[Content_Types].xml": strToU8(`<Types xmlns="${types}"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>` +
      `<Override PartName="/word/document.xml" ContentType="${mime}.main+xml"/></Types>`),
    "_rels/.rels": strToU8(`<Relationships xmlns="${relationships}"><Relationship Id="rId1" Type="${officeDocument}" Target="word/document.xml"/></Relationships>`),
    "word/document.xml": strToU8(`<w:document xmlns:w="${word}"><w:body><w:p/><w:sectPr><w:pgSz w:w="11906" w:h="16838"/>` +
      '<w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440"/></w:sectPr></w:body></w:document>'),
  });
  return readDocx(new File([bytes], name, { type: mime }));
}
