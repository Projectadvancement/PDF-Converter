/** Saves pictures as JPEG away from the page. See jpeg.ts. */
self.onmessage = async ({ data: { id, picture, quality } }: MessageEvent<{ id: number; picture: ImageBitmap; quality: number }>) => {
  let blob: Blob | null = null;
  try {
    const canvas = new OffscreenCanvas(picture.width, picture.height);
    canvas.getContext('2d', { alpha: false })!.drawImage(picture, 0, 0);
    picture.close();
    blob = await canvas.convertToBlob({ type: 'image/jpeg', quality });
  } catch {
    // The page tries it in its own way then.
  }
  (self as unknown as Worker).postMessage({ id, blob });
};
