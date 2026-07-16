// render_document — validate a raw spec against its format schema, then render
// real OOXML bytes. The single entry the MCP tool + callers use.
import { parseSpec, type Format } from "./spec.js";
import { renderXlsx } from "./render/xlsx.js";
import { renderPptx } from "./render/pptx.js";
import { renderDocx } from "./render/docx.js";
import type { XlsxSpec, PptxSpec, DocxSpec } from "./spec.js";

export async function renderDocument(format: Format, rawSpec: unknown): Promise<Buffer> {
  const spec = parseSpec(format, rawSpec);
  switch (format) {
    case "xlsx":
      return renderXlsx(spec as XlsxSpec);
    case "pptx":
      return renderPptx(spec as PptxSpec);
    case "docx":
      return renderDocx(spec as DocxSpec);
  }
}
