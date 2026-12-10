export const VOICE_LIMIT = 5;

// Novelty and robotic voices that ship with macOS and some Linux builds.
const NOVELTY = new Set([
  'albert', 'bad news', 'bahh', 'bells', 'boing', 'bubbles', 'cellos', 'deranged', 'good news', 'hysterical',
  'jester', 'organ', 'pipe organ', 'superstar', 'trinoids', 'whisper', 'wobble', 'zarvox', 'fred', 'junior',
  'ralph', 'kathy', 'princess', 'agnes', 'bruce', 'vicki', 'victoria', 'eddy', 'flo', 'grandma', 'grandpa',
  'reed', 'rocko', 'sandy', 'shelley',
]);

// Voices that are widely considered the most lifelike of their platform.
const KNOWN_GOOD = [
  [/\b(ava|zoe|evan|nathan|joelle|noelle|allison|susan|tom|serena|jamie|matilda)\b/, 70],
  [/\bsamantha\b/, 68],
  [/\b(alex|daniel|karen|moira|tessa|fiona|rishi|lee|oliver|arthur|martha)\b/, 55],
  [/\bgoogle (us|uk) english\b/, 60],
  [/\bgoogle\b/, 45],
  [/\bmicrosoft (zira|david|mark|hazel|george|susan)\b/, 30],
];

export function baseName(voice) {
  return String(voice?.name || '')
    .replace(/^microsoft\s+/i, '')
    .replace(/\s+online\s*\(natural\)/i, '')
    .replace(/\s*\((natural|premium|enhanced)\)/i, '')
    .replace(/\s+-\s+.*$/, '')
    .trim();
}

export function isSamantha(voice) {
  return /\bsamantha\b/i.test(String(voice?.name || ''));
}

/** How lifelike a voice tends to sound. Higher is better. */
export function naturalness(voice) {
  const name = String(voice?.name || '').toLowerCase();
  if (NOVELTY.has(baseName(voice).toLowerCase())) return -1;
  let score = 20;
  if (/\(natural\)|neural/.test(name)) score = 100;
  else if (/premium|siri/.test(name)) score = 90;
  else if (/enhanced/.test(name)) score = 80;
  else {
    for (const [pattern, value] of KNOWN_GOOD) {
      if (pattern.test(name)) {
        score = value;
        break;
      }
    }
  }
  if (/premium|enhanced/.test(name) && score < 80) score = 80;
  return score;
}

function langScore(voice, lang) {
  const voiceLang = String(voice.lang || '').toLowerCase().replace('_', '-');
  const want = String(lang || 'en-US').toLowerCase();
  if (voiceLang === want) return 12;
  if (voiceLang.split('-')[0] === want.split('-')[0]) return 8;
  return 0;
}

function score(voice, lang) {
  return naturalness(voice) + langScore(voice, lang) + (voice.localService ? 3 : 0);
}

/**
 * The few most natural voices in the reader's language, best first.
 * Samantha is always in the list when the system has her.
 */
export function pickVoices(voices, lang = 'en-US', limit = VOICE_LIMIT) {
  const prefix = String(lang || 'en').toLowerCase().split('-')[0];
  const usable = voices.filter((voice) => naturalness(voice) >= 0);
  const inLang = usable.filter((voice) => String(voice.lang || '').toLowerCase().startsWith(prefix));
  const pool = inLang.length ? inLang : usable;
  const ranked = [...pool].sort((a, b) => score(b, lang) - score(a, lang) || String(a.name).localeCompare(String(b.name)));

  const seen = new Set();
  const unique = ranked.filter((voice) => {
    const key = `${baseName(voice).toLowerCase()}|${voice.localService ? 1 : 0}`;
    if (seen.has(key)) return false;
    seen.add(key);
    return true;
  });

  const picked = unique.slice(0, limit);
  const samantha = unique.find(isSamantha);
  if (samantha && !picked.includes(samantha)) picked.splice(Math.max(0, limit - 1), 1, samantha);
  return picked.sort((a, b) => score(b, lang) - score(a, lang));
}

/** Samantha when she's available, otherwise the most natural voice. */
export function defaultVoice(picked) {
  return picked.find(isSamantha) || picked[0] || null;
}

function languageName(lang) {
  if (!lang) return '';
  try {
    return new Intl.DisplayNames(['en'], { type: 'language', style: 'short' }).of(lang.replace('_', '-')) || lang;
  } catch {
    return lang;
  }
}

export function voiceLabel(voice) {
  const name = (baseName(voice) || voice.name).replace(/^Google (US|UK) English\b/, 'Google');
  const language = languageName(voice.lang);
  const details = [language, voice.localService ? '' : 'online'].filter(Boolean).join(', ');
  return details ? `${name} (${details})` : name;
}
