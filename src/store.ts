// store_document — render a spec AND persist the bytes to S3, returning the object
// key + size. This is the in-container authoring path: a workflow agent (which has
// the kernel `create_subject` but NOT the portal's `author_document`) calls this to
// get an s3_key, then create_subjects a `document` with that key + its own metadata.
//
// The engine stays subject/identity-free — it only writes a BLOB to S3 (a storage
// concern). Ownership + visibility scoping live on the subject the agent creates.
// S3 config comes from the same S3_* env the portal uses (present in-container);
// when unset, the tool errors clearly rather than silently no-op'ing.
import { S3Client, PutObjectCommand } from "@aws-sdk/client-s3";
import { randomUUID } from "node:crypto";
import { renderDocument } from "./render.js";
import { CONTENT_TYPE, type Format } from "./spec.js";

let cached: S3Client | null = null;

function s3Bucket(): string | undefined {
  const b = process.env.S3_BUCKET;
  return b && b.length > 0 ? b : undefined;
}

function s3Client(): S3Client | null {
  if (cached) return cached;
  if (!s3Bucket()) return null;
  const accessKeyId = process.env.S3_ACCESS_KEY_ID;
  const secretAccessKey = process.env.S3_SECRET_ACCESS_KEY;
  cached = new S3Client({
    region: process.env.S3_REGION || "auto",
    ...(process.env.S3_ENDPOINT ? { endpoint: process.env.S3_ENDPOINT } : {}),
    forcePathStyle: process.env.S3_FORCE_PATH_STYLE === "true",
    ...(accessKeyId && secretAccessKey ? { credentials: { accessKeyId, secretAccessKey } } : {}),
  });
  return cached;
}

function slug(s: string): string {
  const out = (s || "document").toLowerCase().replace(/[^a-z0-9]+/g, "-").replace(/^-+|-+$/g, "").slice(0, 60);
  return out.length > 0 ? out : "document";
}

function safeSeg(s: string): string {
  return s.replace(/[^A-Za-z0-9._-]/g, "-").replace(/-+/g, "-").slice(0, 120) || "x";
}

export interface StoreOpts {
  owner?: string;
  visibility?: string;
  title?: string;
  filename?: string;
}

export interface StoreResult {
  s3_key: string;
  size_bytes: number;
  url: string | null;
  format: Format;
  filename: string;
  content_type: string;
}

// Render `spec` to `format` and PUT the bytes to S3. Returns the key + metadata the
// caller records on a `document` subject. Key: documents/<workspace|owner>/<uuid>/
// <filename> — organizational only; scoping is enforced by the subject, not the key.
export async function storeDocument(format: Format, rawSpec: unknown, opts: StoreOpts): Promise<StoreResult> {
  const client = s3Client();
  const bucket = s3Bucket();
  if (!client || !bucket) {
    throw new Error("S3 is not configured (S3_BUCKET + S3 credentials required for store_document)");
  }

  const bytes = await renderDocument(format, rawSpec);
  const filename = safeSeg(opts.filename && opts.filename.trim() ? opts.filename.trim() : `${slug(opts.title || "document")}.${format}`);
  const scope = opts.visibility === "org" ? "workspace" : opts.owner ? safeSeg(opts.owner) : "authored";
  const key = `documents/${scope}/${randomUUID()}/${filename}`;
  const contentType = CONTENT_TYPE[format];

  await client.send(new PutObjectCommand({ Bucket: bucket, Key: key, Body: bytes, ContentType: contentType }));

  const base = process.env.S3_PUBLIC_BASE_URL;
  const url = base ? `${base.replace(/\/$/, "")}/${key}` : null;
  return { s3_key: key, size_bytes: bytes.length, url, format, filename, content_type: contentType };
}
