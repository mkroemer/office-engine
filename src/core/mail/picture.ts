/** Pictures of a mail body: their format and size in pixels, read from their first bytes. */
import { pictureInfo, seenSize } from '../picture'

/** the file extension a picture is written with ('png', 'jpeg', 'gif', 'bmp', 'webp'), or null for another format */
export function pictureExt(b: Uint8Array): string | null {
  if (b[0] === 0x89 && b[1] === 0x50 && b[2] === 0x4e && b[3] === 0x47) return 'png'
  if (b[0] === 0xff && b[1] === 0xd8) return 'jpeg'
  if (b[0] === 0x47 && b[1] === 0x49 && b[2] === 0x46) return 'gif'
  if (b[0] === 0x42 && b[1] === 0x4d) return 'bmp'
  if (b[0] === 0x52 && b[1] === 0x49 && b[2] === 0x46 && b[3] === 0x46 && b[8] === 0x57 && b[9] === 0x45 && b[10] === 0x42 && b[11] === 0x50) return 'webp'
  return null
}

/** width and height in pixels as the picture is seen (a browser does its EXIF turn), or null when they cannot be read */
export function pictureSize(b: Uint8Array): { w: number; h: number } | null {
  const info = pictureExt(b) ? pictureInfo(b) : null
  return info && info.w > 0 && info.h > 0 ? seenSize(info) : null
}
