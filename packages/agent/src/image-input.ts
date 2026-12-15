const MAX_BYTES = 16 * 1024 * 1024;
const MAX_BASE64 = 4 * Math.ceil(MAX_BYTES / 3);

type ImageHeader = [contentType: string, widthPx: number, heightPx: number];

function readHeader(binary: string, view: DataView): ImageHeader | undefined {
  const size = binary.length;
  if (binary.startsWith("\x89PNG\r\n\x1a\n\0\0\0\rIHDR") && size >= 57) {
    const depth = view.getUint8(24);
    const color = view.getUint8(25);
    if (![0, 2, 3, 4, 6].includes(color) || ![1, 2, 4, 8, 16].includes(depth)) return;
    if ((depth < 8 && color !== 0 && color !== 3) || (color === 3 && depth === 16)) return;
    if (view.getUint16(26) !== 0 || view.getUint8(28) > 1) return;
    let pixels = false;
    for (let pos = 33; pos + 12 <= size; ) {
      const length = view.getUint32(pos);
      if (binary.startsWith("IDAT", pos + 4) && length) pixels = true;
      if (binary.startsWith("IEND", pos + 4)) {
        if (pixels && !length && pos + 12 === size) {
          return ["image/png", view.getUint32(16), view.getUint32(20)];
        }
        return;
      }
      pos += length + 12;
    }
  }
  if (binary.startsWith("\xff\xd8") && binary.endsWith("\xff\xd9")) {
    let frame: ImageHeader | undefined;
    let pos = 2;
    while (pos + 4 < size && binary.charCodeAt(pos) === 0xff) {
      while (binary.charCodeAt(pos) === 0xff) pos++;
      if (pos + 3 > size) return;
      const marker = view.getUint8(pos++);
      const length = view.getUint16(pos);
      if (length < 2 || pos + length >= size - 2) return;
      if (marker === 0xda)
        return length >= 8 && length === 6 + 2 * view.getUint8(pos + 2) ? frame : undefined;
      if (marker >= 0xc0 && marker <= 0xcf && ![0xc4, 0xc8, 0xcc].includes(marker)) {
        if (length < 11 || length !== 8 + 3 * view.getUint8(pos + 7)) return;
        frame = ["image/jpeg", view.getUint16(pos + 5), view.getUint16(pos + 3)];
      }
      pos += length;
    }
  }
  if (/^GIF8[79]a/.test(binary) && size >= 27 && binary.endsWith(";")) {
    const paletteBytes = (flags: number) => (flags & 128 ? 6 << (flags & 7) : 0);
    const width = view.getUint16(6, true);
    const height = view.getUint16(8, true);
    let pos = 13 + paletteBytes(view.getUint8(10));
    let pixels = false;
    while (pos < size - 1) {
      const block = binary.charCodeAt(pos++);
      if (block === 0x21) {
        pos++;
      } else if (block === 0x2c && pos + 10 < size) {
        const w = view.getUint16(pos + 4, true);
        const h = view.getUint16(pos + 6, true);
        if (
          !w ||
          !h ||
          view.getUint16(pos, true) + w > width ||
          view.getUint16(pos + 2, true) + h > height
        )
          return;
        pos += 10 + paletteBytes(view.getUint8(pos + 8));
        if (binary.charCodeAt(pos) > 0) pixels = true;
      } else return;
      while (pos < size && binary.charCodeAt(pos)) pos += 1 + binary.charCodeAt(pos);
      pos++;
    }
    if (pixels && pos === size - 1) return ["image/gif", width, height];
  }
  if (binary.startsWith("BM") && size > 26 && view.getUint32(2, true) === size) {
    const offset = view.getUint32(10, true);
    const header = view.getUint32(14, true);
    if (offset < header + 14 || offset >= size || (header !== 12 && header < 40)) return;
    const core = header === 12;
    const width = core ? view.getUint16(18, true) : view.getInt32(18, true);
    const height = core ? view.getUint16(20, true) : Math.abs(view.getInt32(22, true));
    const depth = view.getUint16(core ? 24 : 28, true);
    if (view.getUint16(core ? 22 : 26, true) !== 1 || ![1, 4, 8, 16, 24, 32].includes(depth))
      return;
    if (core || !view.getUint32(30, true)) {
      if (offset + 4 * Math.ceil((width * depth) / 32) * height > size) return;
    }
    return ["image/bmp", width, height];
  }
}

/** Inspect the encoded container without allocating a decoded pixel buffer. */
export function decodeImageInput(dataBase64: string, contentType?: string) {
  if (typeof dataBase64 !== "string" || !dataBase64.length)
    throw new Error("image.dataBase64 must contain a base64 image.");
  const prefix = /^data:(image\/[a-z0-9.+-]{1,64});base64,/i.exec(dataBase64);
  const payload = dataBase64.slice(prefix?.[0].length ?? 0);
  if (payload.length > MAX_BASE64) throw new Error("The image exceeds the 16 MiB limit.");
  let binary: string;
  try {
    binary = atob(payload);
  } catch {
    throw new Error("Invalid base64 image data.");
  }
  if (binary.length > MAX_BYTES) throw new Error("The image exceeds the 16 MiB limit.");
  if (btoa(binary) !== payload) throw new Error("Invalid base64 image data.");
  const data = new Uint8Array(binary.length);
  for (let i = 0; i < binary.length; i++) data[i] = binary.charCodeAt(i);
  const header = readHeader(binary, new DataView(data.buffer));
  if (!header) throw new Error("Provide a valid PNG, JPEG, GIF or BMP image.");
  const [mime, widthPx, heightPx] = header;
  for (const declared of [prefix?.[1], contentType]) {
    if (declared === undefined) continue;
    if (
      typeof declared !== "string" ||
      declared.toLowerCase().replace(/^image\/jpg$/, "image/jpeg") !== mime
    )
      throw new Error("The image content type does not match its data.");
  }
  if (
    widthPx <= 0 ||
    heightPx <= 0 ||
    widthPx > 65535 ||
    heightPx > 65535 ||
    widthPx * heightPx > 64_000_000
  )
    throw new Error(
      "Image dimensions must be positive and within 65,535 pixels per side and 64 megapixels."
    );
  return { src: `data:${mime};base64,${payload}`, contentType: mime, data, widthPx, heightPx };
}
