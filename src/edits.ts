// apply_edits — structured, deterministic edits to a spec. Because the spec is the
// source of truth, an agent edits the spec (not the bytes) and the caller re-renders.
// v1 supports a small, safe op set; the result is validated by the caller's re-render.
import type { Format } from "./spec.js";
import { parseSpec } from "./spec.js";

export type EditOp =
  // Replace the whole spec.
  | { op: "replace"; value: Record<string, unknown> }
  // Set a value at a dot-path (e.g. "sheets.0.name", "title").
  | { op: "set"; path: string; value: unknown }
  // Append a value to a top-level array (sheets | slides | blocks).
  | { op: "append"; target: "sheets" | "slides" | "blocks"; value: unknown }
  // Remove the element at `index` from a top-level array.
  | { op: "remove"; target: "sheets" | "slides" | "blocks"; index: number };

function clone<T>(v: T): T {
  return JSON.parse(JSON.stringify(v)) as T;
}

function setPath(root: Record<string, unknown>, path: string, value: unknown): void {
  const parts = path.split(".").filter((p) => p.length > 0);
  if (parts.length === 0) throw new Error("set: empty path");
  let cur: unknown = root;
  for (let i = 0; i < parts.length - 1; i++) {
    const key = parts[i];
    if (Array.isArray(cur)) {
      cur = cur[Number(key)];
    } else if (cur && typeof cur === "object") {
      cur = (cur as Record<string, unknown>)[key];
    } else {
      throw new Error(`set: cannot descend into '${parts.slice(0, i + 1).join(".")}'`);
    }
    if (cur === undefined || cur === null) throw new Error(`set: path '${path}' does not exist`);
  }
  const last = parts[parts.length - 1];
  if (Array.isArray(cur)) cur[Number(last)] = value;
  else if (cur && typeof cur === "object") (cur as Record<string, unknown>)[last] = value;
  else throw new Error(`set: cannot set '${last}' on a non-object`);
}

function asArray(root: Record<string, unknown>, target: string): unknown[] {
  const arr = root[target];
  if (!Array.isArray(arr)) throw new Error(`'${target}' is not an array on this spec`);
  return arr;
}

// Apply ops to a spec, then re-validate against the format schema so a bad edit
// fails here rather than at render time. Returns the new, validated spec.
export function applyEdits(format: Format, rawSpec: unknown, ops: EditOp[]): Record<string, unknown> {
  let spec = clone(rawSpec) as Record<string, unknown>;
  for (const op of ops) {
    switch (op.op) {
      case "replace":
        spec = clone(op.value);
        break;
      case "set":
        setPath(spec, op.path, op.value);
        break;
      case "append":
        asArray(spec, op.target).push(op.value);
        break;
      case "remove": {
        const arr = asArray(spec, op.target);
        if (op.index < 0 || op.index >= arr.length) throw new Error(`remove: index ${op.index} out of range for '${op.target}'`);
        arr.splice(op.index, 1);
        break;
      }
      default:
        throw new Error(`unknown edit op: ${JSON.stringify(op)}`);
    }
  }
  // Validate the edited spec (throws ZodError on an invalid result).
  return parseSpec(format, spec) as unknown as Record<string, unknown>;
}
