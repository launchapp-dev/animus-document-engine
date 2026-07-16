// MCP integration smoke — spawn the built stdio server as a subprocess, list its
// tools, and actually call render_document + apply_edits over the MCP wire. Proves
// the server registers and responds correctly. Run with `tsx scripts/mcp-smoke.ts`
// after `npm run build`.
import { Client } from "@modelcontextprotocol/sdk/client/index.js";
import { StdioClientTransport } from "@modelcontextprotocol/sdk/client/stdio.js";

function textOf(res: { content?: Array<{ type: string; text?: string }> }): string {
  const first = res.content?.[0];
  return first && first.type === "text" && first.text ? first.text : "";
}

async function main(): Promise<void> {
  const transport = new StdioClientTransport({ command: "node", args: ["dist/index.js"] });
  const client = new Client({ name: "mcp-smoke", version: "0.0.0" });
  await client.connect(transport);

  const tools = await client.listTools();
  const names = tools.tools.map((t) => t.name).sort();
  console.log("TOOLS:", names.join(", "));
  const expected = ["apply_edits", "convert_document", "parse_document", "preview_document", "render_document"];
  for (const e of expected) {
    if (!names.includes(e)) throw new Error(`missing tool: ${e}`);
  }

  const render = await client.callTool({
    name: "render_document",
    arguments: { format: "pptx", spec: { title: "Smoke", slides: [{ title: "Hi", bullets: ["a", "b"] }] } },
  });
  const r = JSON.parse(textOf(render as { content?: Array<{ type: string; text?: string }> }));
  if (!r.bytes_base64 || r.format !== "pptx") throw new Error("render_document returned no pptx bytes");
  const head = Buffer.from(r.bytes_base64, "base64").subarray(0, 2).toString("latin1");
  if (head !== "PK") throw new Error("render_document bytes are not an OOXML zip");
  console.log(`render_document: pptx ${r.size_bytes} bytes, zip magic ok`);

  const edit = await client.callTool({
    name: "apply_edits",
    arguments: { format: "docx", spec: { blocks: [{ type: "paragraph", text: "one" }] }, ops: [{ op: "append", target: "blocks", value: { type: "heading", level: 2, text: "Added" } }] },
  });
  const e = JSON.parse(textOf(edit as { content?: Array<{ type: string; text?: string }> }));
  if (!Array.isArray(e.spec?.blocks) || e.spec.blocks.length !== 2) throw new Error("apply_edits did not append");
  console.log("apply_edits: docx block appended + revalidated ok");

  await client.close();
  console.log("\nMCP INTEGRATION SMOKE PASSED");
}

main().catch((err) => {
  console.error(err);
  process.exit(1);
});
