import type { TableRowHeightRule } from '@silurus/ooxml-pptx';
import { acquirePptxNodeSession } from '@silurus/ooxml-pptx/internal/session';
import type { PptxNodeArchive } from '@silurus/ooxml-pptx/internal/session';
import { resolveCjkFallback } from '@silurus/ooxml-core';
import type { acquirePptxSessionFromArchive } from '@silurus/ooxml-pptx/internal/model-source-session';
import type { OoxmlNodeSessionOptions } from './session-options.ts';
import { resolveNodeSessionInput } from './model-source.ts';
import { PptxPresentationSessionImpl, type OpenPptxPresentationOptions } from './pptx.ts';

export type PptxModelSourceAcquisition = ReturnType<typeof acquirePptxSessionFromArchive> & {
  /** True when the built-in parser opened the input (the source declined it). */
  readonly parsedTextChain: boolean;
  /** Row sizing of the option that claimed the input: fixedUnlessSlack for
   * the `odp` option (its slot, not the provider's identity: one provider may
   * fill both options). */
  readonly tableRowHeightRule: TableRowHeightRule | undefined;
};

export async function openPptxSource(
  buffer: ArrayBuffer | Uint8Array,
  options: OpenPptxPresentationOptions,
  wasmModule: () => WebAssembly.Module,
  regionalFormat: string,
): Promise<PptxPresentationSessionImpl> {
  const acquired = await acquirePptxInput(buffer, options, wasmModule);
  // The ordinary session's media method is required. Fill the selected
  // source's optional capability here, where its error mapping remains lazy.
  const archive = new Proxy(acquired.archive, {
    get(target, key) {
      if (key === 'extract_media' && !target.extract_media) {
        return () => { throw new Error('media extraction is unsupported for this source'); };
      }
      const value = Reflect.get(target, key);
      return typeof value === 'function' ? value.bind(target) : value;
    },
  }) as unknown as PptxNodeArchive;
  return new PptxPresentationSessionImpl(
    acquired.closeArchive, archive, acquired.bootstrap,
    acquired.metrics, options.signal, resolveCjkFallback(options.cjkFallback), regionalFormat,
    // A model source's slides have no proven parsed colour chain; input the
    // source declined went through the built-in parser and keeps it.
    acquired.parsedTextChain,
    acquired.tableRowHeightRule,
    acquired.internalLimitScale,
    options.math,
  );
}

/** Selected-source PPTX acquisition, absent from the ordinary Node entry. */
export async function acquirePptxInput(
  buffer: ArrayBuffer | Uint8Array,
  options: OoxmlNodeSessionOptions & Pick<OpenPptxPresentationOptions, 'legacyPpt' | 'odp'>,
  wasmModule: () => WebAssembly.Module,
): Promise<PptxModelSourceAcquisition> {
  const {
    acquirePptxSessionFromArchive,
    validatePptxModelSourceArchive,
    validatePptxModelSourceViewDefaults,
  } = await import('@silurus/ooxml-pptx/internal/model-source-session');
  const input = await resolveNodeSessionInput(
    buffer, 'pptx', { ...options, sources: [options.legacyPpt, options.odp] }, validatePptxModelSourceArchive,
  );
  if (input.kind === 'ooxml') {
    return { ...await acquirePptxNodeSession(input.bytes, wasmModule(), options), parsedTextChain: true, tableRowHeightRule: undefined };
  }
  try {
    validatePptxModelSourceViewDefaults(input.opened.viewDefaults);
  } catch (error) {
    try { input.opened.close(); } catch {}
    throw error;
  }
  return {
    ...acquirePptxSessionFromArchive({
      archive: input.opened.archive,
      sourceByteLength: input.sourceByteLength,
      closeArchive: input.opened.close,
    }, options),
    parsedTextChain: false,
    // Slot 1 of [legacyPpt, odp].
    tableRowHeightRule: input.slot === 1 ? 'fixedUnlessSlack' : undefined,
  };
}
