// convert_document / preview — fidelity-critical format conversion via LibreOffice
// compiled to WebAssembly (@matbee/libreoffice-converter). No native soffice needed.
// Used to render a PDF (or a PNG page thumbnail) of any document for the portal's
// in-browser viewer, and for arbitrary format conversion.
//
// The ~112 MB WASM binary lives HERE (this service), never in the portal image.
// It ships inside the package under `<pkg>/wasm/`; we resolve that absolute path
// (and the CJS wasm loader) so conversion works regardless of the process cwd —
// the library otherwise defaults to `./wasm` relative to cwd and fails.
import { createRequire } from "node:module";
import * as path from "node:path";
import { convertDocument, exportAsImage } from "@matbee/libreoffice-converter";
import type { OutputFormat, LibreOfficeWasmOptions } from "@matbee/libreoffice-converter";

const require = createRequire(import.meta.url);

let cachedOpts: LibreOfficeWasmOptions | null = null;
function converterOptions(): LibreOfficeWasmOptions {
  if (cachedOpts) return cachedOpts;
  const pkgJson = require.resolve("@matbee/libreoffice-converter/package.json");
  const wasmPath = path.join(path.dirname(pkgJson), "wasm");
  // eslint-disable-next-line @typescript-eslint/no-var-requires
  const wasmLoader = require("@matbee/libreoffice-converter/wasm/loader");
  cachedOpts = { wasmPath, wasmLoader } as LibreOfficeWasmOptions;
  return cachedOpts;
}

// Convert a document to another format (e.g. 'pdf', 'png', 'html', 'xlsx').
// Returns the converted bytes.
export async function convertTo(bytes: Buffer, to: string): Promise<Buffer> {
  const result = await convertDocument(bytes, { outputFormat: to as OutputFormat }, converterOptions());
  return Buffer.from(result.data);
}

// Render a single page to a PNG (default: the first page) — the board thumbnail.
export async function previewPng(bytes: Buffer, page = 0): Promise<Buffer> {
  const images = await exportAsImage(bytes, page, "png", undefined, converterOptions());
  const first = images[0];
  if (!first) throw new Error("preview produced no image");
  return Buffer.from(first.data);
}

// Render the whole document to a PDF — the high-fidelity viewer payload.
export async function previewPdf(bytes: Buffer): Promise<Buffer> {
  return convertTo(bytes, "pdf");
}
