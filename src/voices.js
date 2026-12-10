function scoreVoice(voice, lang) {
  const name = String(voice.name || '').toLowerCase();
  const voiceLang = String(voice.lang || '').toLowerCase();
  const want = String(lang || 'en-US').toLowerCase();
  const prefix = want.split('-')[0];
  const natural = /natural|neural|premium|enhanced/.test(name);
  let score = 0;
  if (voiceLang === want) score += 50;
  else if (prefix && voiceLang.startsWith(prefix)) score += 30;
  if (voice.localService) score += 20;
  if (natural) score += 10;
  if (voice.default) score += 3;
  return score;
}

/** Highest score first. Local voices in the reader's language beat remote "natural" voices. */
export function rankVoices(voices, lang = 'en-US') {
  return [...voices].sort((a, b) => {
    const delta = scoreVoice(b, lang) - scoreVoice(a, lang);
    if (delta) return delta;
    return String(a.name).localeCompare(String(b.name));
  });
}

export function preferredVoice(voices, lang = 'en-US') {
  return rankVoices(voices, lang)[0] || null;
}

export function voiceLabel(voice) {
  const where = voice.localService ? 'on this computer' : 'online';
  return `${voice.name} (${voice.lang || 'unknown'}) — ${where}`;
}
