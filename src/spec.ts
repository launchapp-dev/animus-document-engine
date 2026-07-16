// The document spec — the structured JSON model an AI authors against, and the
// SOURCE OF TRUTH for a document. A deterministic renderer turns a spec into real
// OOXML bytes (xlsx/pptx/docx); editing = mutate the spec + re-render (no fidelity
// loss). One spec shape per format; `format` is the discriminator.
//
// v1 models the common 80%: spreadsheets as sheets of rows, decks as slides of
// title+bullets, docs as a stream of heading/paragraph/bullets/table blocks. It
// is intentionally small and stable — richer features (styles, images, charts)
// are additive and MUST stay backward-compatible so stored specs keep rendering.
import { z } from "zod";

export const FormatSchema = z.enum(["xlsx", "pptx", "docx"]);
export type Format = z.infer<typeof FormatSchema>;

// --- xlsx ---------------------------------------------------------------------
const CellValue = z.union([z.string(), z.number(), z.boolean(), z.null()]);

const XlsxColumn = z.object({
  header: z.string(),
  width: z.number().positive().max(255).optional(),
});

const XlsxSheet = z.object({
  name: z.string().min(1).max(31).default("Sheet1"),
  columns: z.array(XlsxColumn).optional(),
  rows: z.array(z.array(CellValue)).default([]),
});

export const XlsxSpecSchema = z.object({
  format: z.literal("xlsx").optional(),
  title: z.string().optional(),
  sheets: z.array(XlsxSheet).min(1),
});
export type XlsxSpec = z.infer<typeof XlsxSpecSchema>;

// --- pptx ---------------------------------------------------------------------
const Slide = z.object({
  title: z.string().optional(),
  bullets: z.array(z.string()).optional(),
  body: z.string().optional(),
  notes: z.string().optional(),
});

export const PptxSpecSchema = z.object({
  format: z.literal("pptx").optional(),
  title: z.string().optional(),
  slides: z.array(Slide).min(1),
});
export type PptxSpec = z.infer<typeof PptxSpecSchema>;

// --- docx ---------------------------------------------------------------------
const DocxBlock = z.discriminatedUnion("type", [
  z.object({ type: z.literal("heading"), level: z.number().int().min(1).max(4).default(1), text: z.string() }),
  z.object({ type: z.literal("paragraph"), text: z.string() }),
  z.object({ type: z.literal("bullets"), items: z.array(z.string()).min(1) }),
  z.object({ type: z.literal("table"), rows: z.array(z.array(z.string())).min(1) }),
]);
export type DocxBlock = z.infer<typeof DocxBlock>;

export const DocxSpecSchema = z.object({
  format: z.literal("docx").optional(),
  title: z.string().optional(),
  blocks: z.array(DocxBlock).min(1),
});
export type DocxSpec = z.infer<typeof DocxSpecSchema>;

// --- union --------------------------------------------------------------------
export type DocumentSpec = XlsxSpec | PptxSpec | DocxSpec;

// Validate a raw spec against the schema for `format`. Returns the parsed spec or
// throws a ZodError (the caller maps it to a tool error with the field path).
export function parseSpec(format: Format, raw: unknown): DocumentSpec {
  switch (format) {
    case "xlsx":
      return XlsxSpecSchema.parse(raw);
    case "pptx":
      return PptxSpecSchema.parse(raw);
    case "docx":
      return DocxSpecSchema.parse(raw);
  }
}

// The OOXML content type for a format (mirrors the portal's mapping).
export const CONTENT_TYPE: Record<Format, string> = {
  xlsx: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
  pptx: "application/vnd.openxmlformats-officedocument.presentationml.presentation",
  docx: "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
};
