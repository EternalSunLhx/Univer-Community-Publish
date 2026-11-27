import { invalid, unsupported } from './errors.js';

export interface ImageBytes { bytes: Uint8Array; mimeType: string; extension: 'png' | 'jpeg' | 'gif'; width: number; height: number }

/** Inspect the bytes, never trust an asset URL or a file extension. */
export function inspectImage(bytes: Uint8Array): ImageBytes {
  const view = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength);
  let width = 0, height = 0;
  let extension: ImageBytes['extension'];
  if (bytes.length >= 24 && [137, 80, 78, 71, 13, 10, 26, 10].every((v, i) => bytes[i] === v)) {
    if (new TextDecoder().decode(bytes.subarray(12, 16)) !== 'IHDR') invalid('The PNG image has no IHDR header.');
    extension = 'png'; width = view.getUint32(16); height = view.getUint32(20);
  } else if (bytes.length >= 10 && /^GIF8[79]a$/.test(new TextDecoder().decode(bytes.subarray(0, 6)))) {
    extension = 'gif'; width = view.getUint16(6, true); height = view.getUint16(8, true);
  } else if (bytes.length >= 4 && bytes[0] === 255 && bytes[1] === 216) {
    extension = 'jpeg';
    for (let i = 2; i + 4 <= bytes.length;) {
      if (bytes[i++] !== 255) invalid('The JPEG header is malformed.');
      while (bytes[i] === 255) i++;
      const marker = bytes[i++];
      if (marker === 217 || marker === 218) break;
      if (marker === 1 || (marker !== undefined && marker >= 208 && marker <= 215)) continue;
      if (i + 2 > bytes.length) break;
      const length = view.getUint16(i);
      if (length < 2 || i + length > bytes.length) invalid('The JPEG segment is truncated.');
      if (marker !== undefined && [192, 193, 194, 195, 197, 198, 199, 201, 202, 203, 205, 206, 207].includes(marker)) {
        if (length < 8) invalid('The JPEG frame is malformed.');
        height = view.getUint16(i + 3); width = view.getUint16(i + 5); break;
      }
      i += length;
    }
  } else unsupported('Only PNG, JPEG and GIF pictures are supported in this prototype.');
  if (!width || !height || width > 4096 || height > 4096) unsupported('Pictures must have dimensions between 1 and 4096 pixels.');
  if (bytes.length > 10 * 1024 * 1024) unsupported('Pictures are limited to 10 MiB.');
  return { bytes, extension, mimeType: `image/${extension}`, width, height };
}
