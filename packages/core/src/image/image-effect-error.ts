import { OoxmlError, OoxmlResourceLimitError } from '../errors/ooxml-error.js';
import { isOoxmlDecodedImageLimitError } from './pixel-budget.js';
import { isTiffDecodeError } from './tiff-contract.js';
import { isOptionalImageCodecUnavailableError } from './optional-image-fallback.js';
import { isOoxmlIncompleteMetafileError } from './raster-or-metafile.js';

/** Strict image chains must reach every host/worker fallback as a terminal
 * diagnostic. Preserve existing resource/codec identities; native decode,
 * dependency, Canvas and bitmap failures must never become a skipped picture. */
export function imageEffectError(error: unknown): unknown {
  if (error instanceof OoxmlError || error instanceof OoxmlResourceLimitError
    || isOoxmlDecodedImageLimitError(error) || isTiffDecodeError(error)
    || isOptionalImageCodecUnavailableError(error) || isOoxmlIncompleteMetafileError(error)) return error;
  return new OoxmlError('unsupported-image-effect', 'Image effect preparation or evaluation failed');
}

/**
 * Whether a failed picture acquisition must fail the render. Resource ceilings
 * (lazy archive extraction and decoded pixels), recognized TIFF decode failures
 * and effect chains that cannot be evaluated are typed diagnostics. Any other
 * failure, such as bytes no codec accepts or an unreadable part, concerns that
 * one picture: the DOCX (ECMA-376 §17) and PPTX (§19) renderers leave its box
 * empty and paint the rest, as Office lays the page out around a broken picture.
 */
export function isTerminalImageAcquisitionError(error: unknown): boolean {
  return error instanceof OoxmlResourceLimitError || isOoxmlDecodedImageLimitError(error)
    || isTiffDecodeError(error)
    || (error instanceof OoxmlError && error.code === 'unsupported-image-effect');
}
