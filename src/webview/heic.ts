// HEIC/HEIF preview. The libheif decoder is a global (dist/webview/libheif.js,
// loaded by a separate script tag). The page fetches libheif.wasm from the URL in
// that tag's data-wasm attribute, once per webview, instead of the host posting
// the 1.4 MB file with every load.
import { onLoad, type LoadMessage } from "./common";
import { showImageViewer, rgbaToCanvas, type ImagePage } from "./imageview";

declare const libheif: (module: any) => void;

let decoderPromise: Promise<any> | undefined;

async function wasmBytes(msg: LoadMessage): Promise<Uint8Array> {
  if (msg.wasm) return msg.wasm;
  const url = document.querySelector<HTMLScriptElement>("script[data-wasm]")?.dataset.wasm;
  if (!url) throw new Error("The HEIF decoder is missing from this install.");
  let body: ArrayBuffer;
  try {
    const response = await fetch(url);
    if (!response.ok) throw new Error(`HTTP ${response.status}`);
    body = await response.arrayBuffer();
  } catch (err) {
    // A network or CSP failure would otherwise show only "Failed to fetch".
    throw new Error(`The HEIF decoder could not be loaded (${err instanceof Error ? err.message : String(err)}).`);
  }
  return new Uint8Array(body);
}

function startDecoder(wasm: Uint8Array): Promise<any> {
  return new Promise((resolve, reject) => {
    const module: any = {
      wasmBinary: wasm,
      // Resolve on a microtask: the module object is "thenable"-like and must not be resolved from inside its own callback.
      onRuntimeInitialized: () => queueMicrotask(() => resolve(module)),
      onAbort: (reason: unknown) => reject(new Error(`HEIF decoder failed to start: ${reason}`)),
    };
    try {
      libheif(module);
    } catch (err) {
      reject(err);
    }
  });
}

/** Start libheif once; later loads reuse it. A failed start is forgotten, so the next load tries again. */
function getDecoder(msg: LoadMessage): Promise<any> {
  if (!decoderPromise) {
    const starting = wasmBytes(msg).then(startDecoder);
    decoderPromise = starting;
    starting.catch(() => {
      if (decoderPromise === starting) decoderPromise = undefined;
    });
  }
  return decoderPromise;
}

/**
 * The image handles of one load. They live in the decoder's wasm memory, which never
 * shrinks, so a reload releases the previous load's handles (and with them its copy of
 * the file). A handle that is being drawn is released when its draw ends.
 */
interface Batch {
  images: any[];
  drawing: number;
  released: boolean;
}

let heifDecoder: any;
let currentBatch: Batch | undefined;

function freeBatch(batch: Batch): void {
  for (const image of batch.images) {
    try {
      image.free();
    } catch {
      /* already gone */
    }
  }
  batch.images = [];
}

function releaseBatch(batch: Batch): void {
  batch.released = true;
  if (batch.drawing === 0) freeBatch(batch);
}

function toPage(image: any, label: string, batch: Batch): ImagePage {
  const width: number = image.get_width();
  const height: number = image.get_height();
  return {
    label,
    width,
    height,
    draw: () =>
      new Promise((resolve, reject) => {
        if (batch.released) {
          reject(new Error("This image was closed."));
          return;
        }
        const pixels = new Uint8ClampedArray(width * height * 4);
        batch.drawing++;
        image.display({ data: pixels, width, height }, (result: unknown) => {
          batch.drawing--;
          if (batch.released && batch.drawing === 0) freeBatch(batch);
          if (result) resolve(rgbaToCanvas(width, height, pixels));
          else reject(new Error("HEIF decoding failed."));
        });
      }),
  };
}

onLoad(async (msg) => {
  const lib = await getDecoder(msg);
  // One decoder for the page: each decode() frees the context of the one before.
  heifDecoder ??= new lib.HeifDecoder();
  const images: any[] = heifDecoder.decode(msg.bytes) ?? [];
  if (currentBatch) releaseBatch(currentBatch);
  const batch: Batch = { images, drawing: 0, released: false };
  currentBatch = batch;
  if (images.length === 0) {
    throw new Error("No images could be decoded. The file may be damaged or use an unsupported codec.");
  }
  const primary = Math.max(0, images.findIndex((img) => img.is_primary()));
  // Primary image first, the rest in file order.
  const order = [primary, ...images.map((_, i) => i).filter((i) => i !== primary)];
  const pages = order.map((index, position) =>
    toPage(images[index], index === primary ? "Primary image" : `Image ${position + 1}`, batch),
  );
  await showImageViewer(msg.name, pages, [
    ["Format", msg.ext.toUpperCase()],
    ["Images", String(images.length)],
  ]);
});
