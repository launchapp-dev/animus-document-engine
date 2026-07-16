// Smoke test — render one of each format from a spec and assert the bytes are a
// valid OOXML package (a ZIP: magic "PK\x03\x04"), plus an xlsx parse + edit
// round-trip. Run with `npm run smoke`. Does NOT exercise the WASM converter
// (that's covered separately; it's heavy to load).
import { renderDocument } from "../src/render.js";
import { parseDocument } from "../src/parse.js";
import { applyEdits } from "../src/edits.js";

function assert(cond: boolean, msg: string): void {
  if (!cond) throw new Error("FAIL: " + msg);
  // eslint-disable-next-line no-console
  console.log("  ok:", msg);
}

function isZip(buf: Buffer): boolean {
  return buf.length > 4 && buf[0] === 0x50 && buf[1] === 0x4b && buf[2] === 0x03 && buf[3] === 0x04;
}

async function main(): Promise<void> {
  // xlsx
  const xlsxSpec = {
    title: "Q3 Numbers",
    sheets: [{ name: "Revenue", columns: [{ header: "Month" }, { header: "USD" }], rows: [["Jul", 1200], ["Aug", 1500]] }],
  };
  const xlsx = await renderDocument("xlsx", xlsxSpec);
  assert(isZip(xlsx), `xlsx renders a valid OOXML zip (${xlsx.length} bytes)`);

  // xlsx parse round-trip
  const parsed = await parseDocument("xlsx", xlsx);
  assert(parsed.sheets.length === 1 && parsed.sheets[0].name === "Revenue", "xlsx parses back its sheet");
  assert(parsed.sheets[0].rows.length >= 2, "xlsx parse recovers the data rows");

  // pptx
  const pptx = await renderDocument("pptx", {
    title: "Kickoff",
    slides: [
      { title: "Agenda", bullets: ["Scope", "Timeline", "Owners"] },
      { title: "Next steps", body: "Ship P0, then the engine.", notes: "speaker note" },
    ],
  });
  assert(isZip(pptx), `pptx renders a valid OOXML zip (${pptx.length} bytes)`);

  // docx
  const docx = await renderDocument("docx", {
    title: "Spec",
    blocks: [
      { type: "heading", level: 1, text: "Overview" },
      { type: "paragraph", text: "A short paragraph." },
      { type: "bullets", items: ["one", "two"] },
      { type: "table", rows: [["a", "b"], ["c", "d"]] },
    ],
  });
  assert(isZip(docx), `docx renders a valid OOXML zip (${docx.length} bytes)`);

  // apply_edits: append a sheet, then it must re-render.
  const edited = applyEdits("xlsx", xlsxSpec, [
    { op: "append", target: "sheets", value: { name: "Costs", rows: [["Rent", 900]] } },
    { op: "set", path: "title", value: "Q3 Numbers (rev)" },
  ]);
  assert(Array.isArray((edited as { sheets: unknown[] }).sheets) && (edited as { sheets: unknown[] }).sheets.length === 2, "apply_edits appended a sheet");
  const rerendered = await renderDocument("xlsx", edited);
  assert(isZip(rerendered), "edited spec re-renders to a valid xlsx");

  // eslint-disable-next-line no-console
  console.log("\nALL SMOKE CHECKS PASSED");
}

main().catch((e) => {
  // eslint-disable-next-line no-console
  console.error(e);
  process.exit(1);
});
