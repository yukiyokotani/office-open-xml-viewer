import { OoxmlError, OoxmlResourceLimitError } from '../errors/ooxml-error.js';
import { getOoxmlDecodedImageLimitDetails, isOoxmlDecodedImageLimitError } from './pixel-budget.js';
import { isTiffDecodeError } from './tiff-contract.js';
import { isOptionalImageCodecUnavailableError } from './optional-image-fallback.js';
import { isOoxmlIncompleteMetafileError } from './raster-or-metafile.js';
import { isArchiveUnavailableError } from '../worker/archive-unavailable.js';

/** A strict image chain that cannot be applied to its decoded picture must
 * reach every host/worker fallback as a terminal diagnostic. Preserve existing
 * resource/codec identities; dependency, Canvas and bitmap failures must never
 * become a skipped picture. A failure to acquire the picture's own source is
 * not a failure of the chain and is not passed here: it keeps its error, so a
 * broken picture is skipped with or without effects. */
export function imageEffectError(error: unknown): unknown {
  if (error instanceof OoxmlError || error instanceof OoxmlResourceLimitError
    || isOoxmlDecodedImageLimitError(error) || isTiffDecodeError(error)
    || isOptionalImageCodecUnavailableError(error) || isOoxmlIncompleteMetafileError(error)) return error;
  return new OoxmlError('unsupported-image-effect', 'Image effect preparation or evaluation failed');
}

/** Whether one picture needs a larger raster than a decode, or an effect that
 * enlarges it, may take. The memory budget that all pictures share and the
 * work of decoders and effect chains have metrics of their own. */
function isOversizedPictureError(error: unknown): boolean {
  const metric = getOoxmlDecodedImageLimitDetails(error)?.metric;
  return metric === 'image-pixels' || metric === 'image-dimension';
}

/**
 * Whether a failed picture acquisition must fail the render. Resource ceilings
 * (lazy archive extraction, the shared decoded-image budget and decoding work),
 * recognized TIFF decode failures
 * and effect chains that cannot be evaluated are typed diagnostics. An archive
 * that can no longer be read (lost or silent worker, WASM trap) says nothing
 * about the picture, which may be good. Any other failure, such as bytes no
 * codec accepts, an unreadable part or a raster over the pixel or axis limit
 * (which is still never decoded), concerns that one picture: the DOCX
 * (ECMA-376 §17), PPTX (§19) and XLSX (§18) renderers leave its box empty and
 * paint the rest, as Office lays the page out around a broken picture.
 */
export function isTerminalImageAcquisitionError(error: unknown): boolean {
  return error instanceof OoxmlResourceLimitError
    || (isOoxmlDecodedImageLimitError(error) && !isOversizedPictureError(error))
    || isTiffDecodeError(error) || isArchiveUnavailableError(error)
    || (error instanceof OoxmlError && error.code === 'unsupported-image-effect');
}
