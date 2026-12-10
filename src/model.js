function pushTokens(words, blocks, role, tokens, pic = null) {
  if (!tokens.length) return;
  const wordStart = words.length;
  tokens.forEach((token, i) => {
    words.push({
      text: token.text,
      rects: token.rects || [],
      vis: token.vis || null,
      pic: token.pic || null,
      spot: token.spot || null,
      breakAfter: i === tokens.length - 1,
    });
  });
  blocks.push({ role, wordStart, wordEnd: words.length, pic });
}

/**
 * Turn blocks of paragraph lines into a word list the reader and the views share.
 * A line keyed "shape#paragraph" gives each word a `vis` id, "shape#paragraph:word",
 * which the slide renderer puts on the same word. Word numbers count across line breaks.
 */
export function slideFromBlocks(textBlocks) {
  const words = [];
  const blocks = [];
  for (const block of textBlocks) {
    const lines = block.lines || [{ text: String(block.text || ''), key: null }];
    for (const line of lines) {
      let wordIndex = 0;
      for (const part of String(line.text || '').split(/\n+/)) {
        const tokens = part
          .split(/\s+/)
          .filter(Boolean)
          .map((text) => {
            const vis = line.key ? `${line.key}:${wordIndex}` : null;
            const spot = line.spots?.[wordIndex] || null;
            wordIndex += 1;
            return { text, vis, pic: block.pic || null, spot };
          });
        pushTokens(words, blocks, block.role || 'body', tokens, block.pic || null);
      }
    }
  }
  return { words, blocks, empty: words.length === 0 };
}

/** PDF lines already carry per-word positions. */
export function slideFromLines(lines) {
  const words = [];
  const blocks = [];
  for (const line of lines) {
    const tokens = (line.words || []).filter((word) => word && word.text);
    pushTokens(words, blocks, line.role || 'body', tokens, line.pic || null);
  }
  return { words, blocks, empty: words.length === 0 };
}
