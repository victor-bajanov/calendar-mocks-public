/** Recording scrubber: raw captures → placeholder-grammar recordings. */
export {
  FORMAT,
  parseExchange,
  type Body,
  type CapturedRequest,
  type CapturedResponse,
  type Exchange,
  type Headers,
} from "./capture.ts";
export {
  Scrubber,
  scrubCaptureSet,
  type Provider,
  type ScrubOptions,
  type ScrubbedExchange,
} from "./scrub.ts";
