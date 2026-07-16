// pptx renderer — a spec's slides -> a real .pptx deck via pptxgenjs. Each slide
// gets a title band and either a bulleted list or a body text block, plus optional
// speaker notes.
//
// pptxgenjs is a CommonJS module (`module.exports = PptxGenJS`); under NodeNext/ESM
// its `export default` class isn't reliably constructable via a normal import, so
// we load it through createRequire and normalize the interop default. We type only
// the surface we use to stay decoupled from its (large) type surface.
import { createRequire } from "node:module";
import type { PptxSpec } from "../spec.js";

const require = createRequire(import.meta.url);

interface PptxSlide {
  addText(text: unknown, opts: Record<string, unknown>): void;
  addNotes(notes: string): void;
}
interface PptxDeck {
  author: string;
  title: string;
  layout: string;
  addSlide(): PptxSlide;
  write(opts: { outputType: string }): Promise<unknown>;
}

const pptxMod = require("pptxgenjs") as { default?: unknown } | unknown;
const PptxGenJS = ((pptxMod as { default?: unknown }).default ?? pptxMod) as { new (): PptxDeck };

export async function renderPptx(spec: PptxSpec): Promise<Buffer> {
  const pptx = new PptxGenJS();
  pptx.author = "animus-document-engine";
  pptx.layout = "LAYOUT_WIDE";
  if (spec.title) pptx.title = spec.title;

  for (const s of spec.slides) {
    const slide = pptx.addSlide();
    if (s.title) {
      slide.addText(s.title, {
        x: 0.5, y: 0.3, w: 12.3, h: 0.9,
        fontSize: 28, bold: true, color: "1A1A1A",
      });
    }
    if (s.bullets && s.bullets.length > 0) {
      slide.addText(
        s.bullets.map((text) => ({ text, options: { bullet: true } })),
        { x: 0.7, y: 1.5, w: 11.9, h: 5.3, fontSize: 18, color: "333333", valign: "top" },
      );
    } else if (s.body) {
      slide.addText(s.body, {
        x: 0.7, y: 1.5, w: 11.9, h: 5.3, fontSize: 18, color: "333333", valign: "top",
      });
    }
    if (s.notes) slide.addNotes(s.notes);
  }

  // pptxgenjs returns a Node Buffer when outputType is "nodebuffer".
  const out = (await pptx.write({ outputType: "nodebuffer" })) as Uint8Array;
  return Buffer.from(out);
}
