import { randomBytes } from "crypto";

/** A fresh CSP nonce for each webview. */
export function nonce(): string {
  return randomBytes(24).toString("base64url");
}

/** Lower-case extension, treating ".tar.gz" as one extension. */
export function extensionOf(path: string): string {
  const name = (path.split("/").pop() || "").toLowerCase();
  if (name.endsWith(".tar.gz")) return "tar.gz";
  const m = name.match(/\.([^.]+)$/);
  return m ? m[1] : "";
}

export function isObject(v: unknown): v is Record<string, any> {
  return typeof v === "object" && v !== null;
}

/** A non-negative safe integer (validates indices sent by a webview). */
export function isIndex(v: unknown): v is number {
  return typeof v === "number" && Number.isSafeInteger(v) && v >= 0;
}
