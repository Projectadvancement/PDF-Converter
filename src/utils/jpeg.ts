const waiting = new Map<number, (blob: Blob | null) => void>();
let worker: Worker | null | undefined;
let lastId = 0;

/** Starts the helper once. Without it, or when it breaks, everything still works, only slower. */
function getWorker(): Worker | null {
  if (worker !== undefined) return worker;
  if (typeof OffscreenCanvas === 'undefined' || typeof createImageBitmap === 'undefined') return (worker = null);
  worker = new Worker(new URL('./jpegWorker.ts', import.meta.url), { type: 'module' });
  const finish = (id: number, blob: Blob | null) => {
    waiting.get(id)?.(blob);
    waiting.delete(id);
  };
  worker.onmessage = ({ data }: MessageEvent<{ id: number; blob: Blob | null }>) => finish(data.id, data.blob);
  worker.onerror = () => {
    worker = null;
    for (const id of [...waiting.keys()]) finish(id, null);
  };
  return worker;
}

/**
 * Saves a canvas as JPEG. The browser's own `toBlob` waits for a quiet moment of the page, and ten seconds after the
 * app went behind another window there are no such moments any more, which would stop a long job. A worker never waits.
 */
export async function toJpeg(canvas: HTMLCanvasElement, quality: number): Promise<Blob | null> {
  const helper = getWorker();
  if (helper) {
    const picture = await createImageBitmap(canvas).catch(() => null);
    const blob =
      picture &&
      (await new Promise<Blob | null>((resolve) => {
        waiting.set(++lastId, resolve);
        helper.postMessage({ id: lastId, picture, quality }, [picture]);
      }));
    if (blob) return blob;
  }
  return new Promise((resolve) => canvas.toBlob(resolve, 'image/jpeg', quality));
}
