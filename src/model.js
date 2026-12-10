function pushTokens(words, blocks, role, tokens) {
  if (!tokens.length) return;
  const wordStart = words.length;
  tokens.forEach((token, i) => {
    words.push({
      text: token.text,
      rects: token.rects || [],
      breakAfter: i === tokens.length - 1,
    });
  });
  blocks.push({ role, wordStart, wordEnd: words.length });
}

/** Turn titled blocks of plain text into a word list the reader and the view share. */
export function slideFromBlocks(textBlocks) {
  const words = [];
  const blocks = [];
  for (const block of textBlocks) {
    const lines = String(block.text || '').split(/\n+/);
    for (const line of lines) {
      const tokens = line
        .trim()
        .split(/\s+/)
        .filter(Boolean)
        .map((text) => ({ text }));
      pushTokens(words, blocks, block.role || 'body', tokens);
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
    pushTokens(words, blocks, line.role || 'body', tokens);
  }
  return { words, blocks, empty: words.length === 0 };
}
