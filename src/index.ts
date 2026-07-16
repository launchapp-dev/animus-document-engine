#!/usr/bin/env node
// animus-document-engine — an MCP (stdio) service that renders, parses, converts,
// and edits Office documents (xlsx/pptx/docx) from a structured spec. Identity-free
// and stateless: it never touches subjects, S3, or user identity — the portal
// orchestrates it. Binary payloads cross the MCP boundary as base64.
//
// Tools:
//   render_document(format, spec)            -> base64 OOXML bytes
//   parse_document(format, bytes_base64)     -> spec (xlsx only in v1)
//   apply_edits(format, spec, ops)           -> edited, re-validated spec
//   convert_document(bytes_base64, to)       -> base64 converted bytes (e.g. pdf)
//   preview_document(bytes_base64, kind,page)-> base64 pdf or png thumbnail
import { McpServer } from "@modelcontextprotocol/sdk/server/mcp.js";
import { StdioServerTransport } from "@modelcontextprotocol/sdk/server/stdio.js";
import { z } from "zod";
import { ZodError } from "zod";
import { FormatSchema, CONTENT_TYPE, type Format } from "./spec.js";
import { renderDocument } from "./render.js";
import { storeDocument } from "./store.js";
import { parseDocument, UnsupportedParse } from "./parse.js";
import { applyEdits, type EditOp } from "./edits.js";
import { convertTo, previewPng, previewPdf } from "./convert.js";

const VERSION = "0.1.0";

interface ToolResult {
  [k: string]: unknown;
  content: Array<{ type: "text"; text: string }>;
  isError?: boolean;
}

function ok(value: unknown): ToolResult {
  return { content: [{ type: "text", text: JSON.stringify(value) }] };
}

function fail(message: string): ToolResult {
  return { isError: true, content: [{ type: "text", text: JSON.stringify({ error: message }) }] };
}

// Map any thrown error to a clean tool error — ZodError surfaces the failing
// field path so an authoring agent can correct its spec.
function errText(e: unknown): string {
  if (e instanceof ZodError) {
    return "invalid spec: " + e.issues.map((i) => `${i.path.join(".") || "(root)"}: ${i.message}`).join("; ");
  }
  if (e instanceof UnsupportedParse) return e.message;
  return e instanceof Error ? e.message : String(e);
}

function decode(b64: string): Buffer {
  return Buffer.from(b64, "base64");
}

async function main(): Promise<void> {
  const server = new McpServer({ name: "animus-document-engine", version: VERSION });

  server.registerTool(
    "render_document",
    {
      title: "Render a document",
      description:
        "Render a structured spec into real Office bytes (xlsx/pptx/docx). Returns the file as base64. " +
        "This is the primary authoring path: an agent writes a spec, this produces the openable file.",
      inputSchema: {
        format: FormatSchema.describe("xlsx | pptx | docx"),
        spec: z.record(z.unknown()).describe("The document spec matching the format's schema."),
      },
    },
    async ({ format, spec }) => {
      try {
        const bytes = await renderDocument(format as Format, spec);
        return ok({
          format,
          content_type: CONTENT_TYPE[format as Format],
          size_bytes: bytes.length,
          bytes_base64: bytes.toString("base64"),
        });
      } catch (e) {
        return fail(errText(e));
      }
    },
  );

  server.registerTool(
    "store_document",
    {
      title: "Render + store a document to S3",
      description:
        "Render a spec to real Office bytes AND persist them to S3 in one call, returning { s3_key, size_bytes, " +
        "url, content_type, filename }. This is the in-container authoring path: a workflow agent calls this, then " +
        "create_subjects a `document` with the returned s3_key + its own owner/visibility. Requires S3_* env " +
        "(present in the portal container). Pass owner (the requester's user id) and visibility ('private'|'org') so " +
        "the S3 key is organized sensibly; the subject you create is what enforces access.",
      inputSchema: {
        format: FormatSchema.describe("xlsx | pptx | docx"),
        spec: z.record(z.unknown()).describe("The document spec matching the format's schema."),
        title: z.string().optional().describe("Document title (used to derive a filename)."),
        owner: z.string().optional().describe("The requesting user's id (organizes the key; set the same value as the subject's owner_id)."),
        visibility: z.enum(["private", "org"]).optional().describe("'private' or 'org' — organizes the key under the owner or a shared workspace path."),
        filename: z.string().optional().describe("Optional explicit filename; otherwise derived from the title + format."),
      },
    },
    async ({ format, spec, title, owner, visibility, filename }) => {
      try {
        const r = await storeDocument(format as Format, spec, { owner, visibility, title, filename });
        return ok(r);
      } catch (e) {
        return fail(errText(e));
      }
    },
  );

  server.registerTool(
    "parse_document",
    {
      title: "Parse a document into a spec",
      description:
        "Read an existing file (base64) back into a spec. v1 supports xlsx (data + headers). pptx/docx " +
        "high-fidelity parsing is deferred to a future Python worker and will error here.",
      inputSchema: {
        format: FormatSchema.describe("xlsx | pptx | docx"),
        bytes_base64: z.string().describe("The file bytes, base64-encoded."),
      },
    },
    async ({ format, bytes_base64 }) => {
      try {
        const spec = await parseDocument(format as Format, decode(bytes_base64));
        return ok({ format, spec });
      } catch (e) {
        return fail(errText(e));
      }
    },
  );

  server.registerTool(
    "apply_edits",
    {
      title: "Apply structured edits to a spec",
      description:
        "Apply a list of edit ops (replace | set | append | remove) to a spec and return the edited, " +
        "re-validated spec. The caller re-renders the result. Because the spec is the source of truth, " +
        "editing the spec (not the bytes) is lossless.",
      inputSchema: {
        format: FormatSchema.describe("xlsx | pptx | docx"),
        spec: z.record(z.unknown()).describe("The current spec."),
        ops: z.array(z.record(z.unknown())).describe("Edit ops: {op:'set',path,value} | {op:'append',target,value} | {op:'remove',target,index} | {op:'replace',value}."),
      },
    },
    async ({ format, spec, ops }) => {
      try {
        const edited = applyEdits(format as Format, spec, ops as unknown as EditOp[]);
        return ok({ format, spec: edited });
      } catch (e) {
        return fail(errText(e));
      }
    },
  );

  server.registerTool(
    "convert_document",
    {
      title: "Convert a document to another format",
      description:
        "Convert a document (base64) to another format via LibreOffice-WASM — e.g. to 'pdf', 'html', 'png'. " +
        "Returns the converted bytes as base64. Fidelity-critical, no native LibreOffice needed.",
      inputSchema: {
        bytes_base64: z.string().describe("The source file bytes, base64-encoded."),
        to: z.string().describe("Target format, e.g. 'pdf', 'html', 'xlsx'."),
      },
    },
    async ({ bytes_base64, to }) => {
      try {
        const out = await convertTo(decode(bytes_base64), to);
        return ok({ to, size_bytes: out.length, bytes_base64: out.toString("base64") });
      } catch (e) {
        return fail(errText(e));
      }
    },
  );

  server.registerTool(
    "preview_document",
    {
      title: "Render a preview (PDF or PNG)",
      description:
        "Produce a preview for the in-browser viewer: a full-fidelity PDF (kind='pdf', default) or a single-page " +
        "PNG thumbnail (kind='png'). Returns base64. Powers the board's document preview.",
      inputSchema: {
        bytes_base64: z.string().describe("The source file bytes, base64-encoded."),
        kind: z.enum(["pdf", "png"]).default("pdf").describe("pdf = full document; png = one-page thumbnail."),
        page: z.number().int().min(0).default(0).describe("0-indexed page for png thumbnails."),
      },
    },
    async ({ bytes_base64, kind, page }) => {
      try {
        const src = decode(bytes_base64);
        const out = kind === "png" ? await previewPng(src, page) : await previewPdf(src);
        return ok({
          kind,
          content_type: kind === "png" ? "image/png" : "application/pdf",
          size_bytes: out.length,
          bytes_base64: out.toString("base64"),
        });
      } catch (e) {
        return fail(errText(e));
      }
    },
  );

  const transport = new StdioServerTransport();
  await server.connect(transport);
  // eslint-disable-next-line no-console
  console.error(`animus-document-engine ${VERSION} — MCP stdio server ready`);
}

main().catch((err) => {
  // eslint-disable-next-line no-console
  console.error("animus-document-engine fatal:", err);
  process.exit(1);
});
