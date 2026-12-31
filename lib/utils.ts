
/** Encode a Uint8Array as a base64 string. */
export function bytesToBase64(bytes: Uint8Array | undefined): string {
  if (!bytes) return '';
  let binary = '';
  for (let i = 0; i < bytes.length; i++) binary += String.fromCharCode(bytes[i]);
  return btoa(binary);
}

/** Decode a base64 string to a Uint8Array. */
export function base64ToBytes(b64: string): Uint8Array {
  if (!b64) return new Uint8Array(0);
  const binary = atob(b64);
  const bytes = new Uint8Array(binary.length);
  for (let i = 0; i < binary.length; i++) bytes[i] = binary.charCodeAt(i);
  return bytes;
}

/** Compute CRC-32 for a Uint8Array. */
export function crc32(data: Uint8Array): number {
  let crc = 0xFFFFFFFF;
  for (let i = 0; i < data.length; i++) {
    crc ^= data[i];
    for (let j = 0; j < 8; j++) {
      crc = (crc >>> 1) ^ (crc & 1 ? 0xEDB88320 : 0);
    }
  }
  return (crc ^ 0xFFFFFFFF) >>> 0;
}

/** Drop the `data-ooxml-*` attributes. Text can't match: its quotes are escaped. */
export function stripDataAttributes(svg: string): string {
  return svg.replace(/ data-ooxml-[\w-]+="[^"]*"/g, '');
}
