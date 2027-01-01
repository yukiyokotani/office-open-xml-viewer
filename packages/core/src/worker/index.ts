export {
  WorkerBridge,
  type WorkerLike,
  type WorkerBridgeOptions,
  type WorkerBridgeTransport,
  type WorkerRequestOptions,
} from './bridge.js';
export { archiveUnavailableError } from './archive-unavailable.js';
export { decodeDataUrl } from './decode-data-url.js';
// Parser adapters share the wire error class without loading the rendering barrel.
export { OoxmlError } from '../errors/ooxml-error.js';
export {
  WasmParserHost,
  WasmTrapError,
  detachWasmBindgenResource,
  isWasmTrap,
  type WasmTrapErrorCode,
  type WasmInit,
  type WasmInitOptions,
  type WasmReinit,
  type WasmInitInput,
  type WasmParserHostOptions,
} from './wasm-guard.js';
export {
  decodeOoxmlResourceUsage,
  deserializeWorkerError,
  parseResourceLimitError,
  withWasmResourceErrors,
  parseTypedParserError,
  resourceLimitMessage,
  serializeWorkerError,
  type WorkerErrorPayload,
} from './error-wire.js';
export {
  PULL_SESSION_INSUFFICIENT_CREDIT_CODE,
  PullSessionInsufficientCreditError,
  isPullSessionInsufficientCreditDetails,
  isPullSessionInsufficientCreditError,
  normalizePullSessionInsufficientCreditError,
  parsePullSessionInsufficientCreditError,
  pullWithCreditRetry,
  requiredPullCredit,
  type PullSessionInsufficientCreditDetails,
} from './pull-credit-error.js';
export { exactTransferableArrayBuffer } from './transfer.js';
export { postOwnedImageBitmap } from './owned-image-bitmap-transfer.js';
export {
  assertWorkerRendererDescriptor,
  workerRendererDescriptors,
  type WorkerRendererDescriptor,
  type WorkerBuiltinRendererName,
  type WorkerRendererSources,
  type WorkerRendererDescriptors,
} from './renderer-module-contract.js';
export {
  loadWorkerRenderer,
  loadWorkerRenderers,
  type LoadedWorkerRenderers,
} from './renderer-module.js';
export {
  DEFAULT_OOXML_RESOURCE_LIMITS,
  normalizeLoadResourceOptions,
  normalizeResourcePolicy,
  resourcePolicyForWasm,
  scaleInternalLimit,
  scaleWasmByteCredit,
  type NormalizedOoxmlResourceOptions,
  type NormalizedOoxmlResourcePolicy,
} from './resource-policy.js';
export {
  OOXML_RESOURCE_METRICS_PROBE_TIMEOUT_MS,
  OoxmlResourceMetricsSession,
  readLatestOoxmlResourceMetrics,
  type OoxmlResourceMetricsSessionOptions,
} from './resource-debug.js';
export type {
  OoxmlResourceMetrics,
  OoxmlResourceMetricsCheckpoint,
  OoxmlResourcePolicySnapshot,
} from '../types/resource-metrics.js';
export {
  emitOoxmlResourceDebugReport,
  formatOoxmlResourceDebugReport,
} from './resource-debug-view.js';
export {
  HARD_MAX_DOCX_BODY_BLOCK_XML_BYTES,
  HARD_MAX_DOCX_BODY_CHUNK_JSON_BYTES,
  HARD_MAX_DOCX_BOOTSTRAP_JSON_BYTES,
  HARD_MAX_DOCX_RETAINED_MODEL_JSON_BYTES,
  HARD_MAX_DOCX_MARKDOWN_BYTES,
  HARD_MAX_PPTX_CACHED_SLIDES,
  HARD_MAX_PPTX_CACHED_SLIDE_PROJECTION_BYTES,
  HARD_MAX_PPTX_MARKDOWN_BYTES,
  HARD_MAX_RAW_PART_CACHE_BYTES,
  HARD_MAX_RAW_PART_CACHE_ENTRIES,
  HARD_MAX_EMBEDDED_FONT_BYTES,
  HARD_MAX_PPTX_SLIDE_JSON_BYTES,
  HARD_MAX_PPTX_PREFLIGHT_PROJECTION_BYTES,
  HARD_MAX_XLSX_RENDERER_COORDINATE_INDEX_ENTRIES,
  HARD_MAX_XLSX_WORKBOOK_CACHED_CELLS,
  HARD_MAX_XLSX_WORKBOOK_CACHED_CELL_CONTENT_UTF8_BYTES,
  HARD_MAX_XLSX_WORKBOOK_CACHED_JSON_BYTES,
  HARD_MAX_XLSX_WORKBOOK_CACHED_ROWS,
  HARD_MAX_XLSX_WORKSHEET_CELLS,
  HARD_MAX_XLSX_WORKSHEET_CELL_CONTENT_UTF8_BYTES,
  HARD_MAX_XLSX_WORKSHEET_JSON_BYTES,
  HARD_MAX_XLSX_WORKSHEET_ROWS,
} from './resource-policy.generated.js';
export { disposeRejectedLoad } from './rejected-load.js';
export {
  WorkerSvgDecodeClient,
  boundedSvgRasterSize,
  decodeSvgBlobOnMainThread,
  isWorkerSvgDecodeResponse,
  respondToWorkerSvgDecodeRequest,
  type SvgBlobDecoder,
  type SvgDecodeTarget,
  type WorkerSvgDecodeRequest,
  type WorkerSvgDecodeResponse,
} from './svg-decode-bridge.js';
export {
  BoundedPullSession,
  PULL_SESSION_PROTOCOL,
  PullSessionHost,
  PullSessionHostCoordinator,
  type PullCancelReason,
  type PullChunk,
  type PullRequestOptions,
  type PullSessionClientOptions,
  type PullSessionCommand,
  type PullSessionHostChunk,
  type PullSessionHostDriver,
  type PullSessionHostOptions,
  type PullSessionIdentity,
  type PullSessionKey,
  type PullSessionPost,
  type PullSessionResponse,
} from './pull-session.js';
