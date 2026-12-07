import { strToU8, zipSync } from "fflate";

const word = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
const rels = "http://schemas.openxmlformats.org/package/2006/relationships";
export const docType = "application/vnd.openxmlformats-officedocument.wordprocessingml.document";

export function fixture(body, { width = 6000, height = 8500, margin = 300 } = {}) {
  return zipSync({
    "[Content_Types].xml": strToU8('<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"/>'),
    "_rels/.rels": strToU8(`<Relationships xmlns="${rels}"><Relationship Id="main"
      Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument"
      Target="word/document.xml"/></Relationships>`),
    "word/document.xml": strToU8(`<w:document xmlns:w="${word}"><w:body>${body}
      <w:sectPr><w:pgSz w:w="${width}" w:h="${height}"/>
      <w:pgMar w:top="${margin}" w:right="${margin}" w:bottom="${margin}" w:left="${margin}"/></w:sectPr>
      </w:body></w:document>`),
  });
}

export function paragraph(text) {
  return `<w:p><w:r><w:t xml:space="preserve">${text}</w:t></w:r></w:p>`;
}
