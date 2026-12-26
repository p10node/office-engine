/** the characters that change the direction text is shown in: marks, embeddings, overrides and isolates */
const DIRECTION = /[\u061c\u200e\u200f\u202a-\u202e\u2066-\u2069]/g

/**
 * A name from a file, as it is shown and saved. Direction controls can show a name as another one (its extension moved
 * to the middle), so they are taken out rather than isolated: an isolate would not stop an override inside the name, and
 * a saved file must not carry them. Arabic and Hebrew letters keep their own direction without them.
 */
export const cleanName = (name: string) => name.replace(DIRECTION, '')
