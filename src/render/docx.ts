// docx renderer — a spec's block stream -> a real .docx via the `docx` lib.
// Blocks: heading (levels 1-4), paragraph, bullets (a list), table (rows of cells).
import {
  Document,
  Packer,
  Paragraph,
  HeadingLevel,
  TextRun,
  Table,
  TableRow,
  TableCell,
  WidthType,
} from "docx";
import type { DocxSpec, DocxBlock } from "../spec.js";

const HEADING_BY_LEVEL: Record<number, (typeof HeadingLevel)[keyof typeof HeadingLevel]> = {
  1: HeadingLevel.HEADING_1,
  2: HeadingLevel.HEADING_2,
  3: HeadingLevel.HEADING_3,
  4: HeadingLevel.HEADING_4,
};

function blockToElements(block: DocxBlock): (Paragraph | Table)[] {
  switch (block.type) {
    case "heading":
      return [new Paragraph({ text: block.text, heading: HEADING_BY_LEVEL[block.level] ?? HeadingLevel.HEADING_1 })];
    case "paragraph":
      return [new Paragraph({ children: [new TextRun(block.text)] })];
    case "bullets":
      return block.items.map(
        (item) => new Paragraph({ text: item, bullet: { level: 0 } }),
      );
    case "table":
      return [
        new Table({
          width: { size: 100, type: WidthType.PERCENTAGE },
          rows: block.rows.map(
            (row) =>
              new TableRow({
                children: row.map(
                  (cell) =>
                    new TableCell({ children: [new Paragraph({ children: [new TextRun(cell)] })] }),
                ),
              }),
          ),
        }),
      ];
  }
}

export async function renderDocx(spec: DocxSpec): Promise<Buffer> {
  const children: (Paragraph | Table)[] = [];
  if (spec.title) {
    children.push(new Paragraph({ text: spec.title, heading: HeadingLevel.TITLE }));
  }
  for (const block of spec.blocks) {
    children.push(...blockToElements(block));
  }

  const doc = new Document({
    creator: "animus-document-engine",
    title: spec.title,
    sections: [{ children }],
  });
  return Packer.toBuffer(doc);
}
