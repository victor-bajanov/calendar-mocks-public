/**
 * Words that belong to a consumer of the fake, never to a provider fake: a
 * quirk or profile description must not use them. The consumer's own name is
 * deliberately not in this list; the release leak guard flags it in every
 * shipped file (this one included), so no file here may spell it.
 */
export const CONSUMER_WORDS = /\b(harness(es)?|chunks?|poll-?smoke|plans?|smoke)\b/i;
