import { collectCfbFatSectors } from '../errors/cfb-read.js';
import { enumerateRootChildNames, sniffCfb } from '../errors/cfb-sniff.js';

const CFB_SIGNATURE = [0xd0, 0xcf, 0x11, 0xe0, 0xa1, 0xb1, 0x1a, 0xe1];

/**
 * Format-neutral [MS-CFB] names of the streams directly under the root
 * storage (§2.6.4), for a model source that classifies compound files by
 * their top-level streams: a storage, or a stream inside an embedded
 * object's storage, is not among them. Each name is mapped through `key`
 * (identity by default; null drops it), so a caller can hold just the few
 * names it routes on, already normalised. Unmapped names keep their stored
 * case;
 * [MS-CFB] compares them case-insensitively, so callers fold case. It reuses
 * core's own CFB FAT walker (the one behind the encryption and container
 * sniffer) and names no stream; this separate entry leaves the ordinary OOXML
 * container sniffer and its allocation path unchanged. A malformed CFB,
 * including a root tree with a broken link, has no trustworthy names and
 * yields an empty set; non-CFB bytes return null.
 */
export function cfbDirectoryNames(
  bytes: Uint8Array,
  key?: (name: string) => string | null,
): ReadonlySet<string> | null {
  if (bytes.length < 512) return null;
  for (let i = 0; i < CFB_SIGNATURE.length; i++) {
    if (bytes[i] !== CFB_SIGNATURE[i]) return null;
  }
  const view = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength);
  const sectorShift = view.getUint16(0x1e, true);
  if (sectorShift !== 9 && sectorShift !== 12) return new Set();
  const sectorSize = 1 << sectorShift;
  const fatSectors = collectCfbFatSectors(view, bytes.length, {
    sectorSize,
    numFatSectors: view.getUint32(0x2c, true),
    firstDifatSector: view.getUint32(0x44, true),
    numDifatSectors: view.getUint32(0x48, true),
  });
  if (fatSectors === null) return new Set();
  return enumerateRootChildNames(
    view, bytes.length, sectorSize, view.getUint32(0x30, true), fatSectors, key,
  ) ?? new Set();
}

/**
 * Whether core's container sniffer reports these bytes as an encrypted
 * package ([MS-OFFCRYPTO] `EncryptionInfo`), so a model source can leave them
 * to the OOXML path, which reports them, before applying its own gates. A
 * second directory pass: call it only for bytes the caller would otherwise
 * claim.
 */
export function cfbIsEncrypted(bytes: Uint8Array): boolean {
  return sniffCfb(bytes) === 'encrypted';
}
