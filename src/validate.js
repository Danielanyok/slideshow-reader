export function sniffKind(bytes) {
  if (!bytes || bytes.length < 4) return 'unknown';
  if (bytes[0] === 0x25 && bytes[1] === 0x50 && bytes[2] === 0x44 && bytes[3] === 0x46) return 'pdf';
  if (bytes[0] === 0x50 && bytes[1] === 0x4b) return 'zip';
  if (bytes[0] === 0xd0 && bytes[1] === 0xcf && bytes[2] === 0x11 && bytes[3] === 0xe0) return 'ole';
  return 'unknown';
}

function extension(name) {
  const lower = String(name || '').toLowerCase();
  const dot = lower.lastIndexOf('.');
  return dot >= 0 ? lower.slice(dot) : '';
}

/**
 * Accept only .pptx and .pdf. Magic bytes have to agree with the extension.
 */
export function classifyFile(name, bytes) {
  const ext = extension(name);
  const kind = sniffKind(bytes);

  if (ext === '.ppt' || (ext !== '.pptx' && ext !== '.pdf' && kind === 'ole')) {
    return {
      ok: false,
      message: 'Old PowerPoint .ppt files aren’t supported. Save the deck as .pptx, or export a PDF.',
    };
  }

  if (ext === '.pdf') {
    if (kind !== 'pdf') {
      return { ok: false, message: 'This file is named like a PDF, but it isn’t one.' };
    }
    return { ok: true, kind: 'pdf' };
  }

  if (ext === '.pptx') {
    if (kind === 'ole') {
      return {
        ok: false,
        message: 'This looks like an old .ppt file renamed to .pptx. Save it as a real .pptx, or export a PDF.',
      };
    }
    if (kind !== 'zip') {
      return { ok: false, message: 'This file is named like a PowerPoint deck, but it isn’t a .pptx file.' };
    }
    return { ok: true, kind: 'pptx' };
  }

  return {
    ok: false,
    message: 'This file type isn’t supported. Choose a PowerPoint file (.pptx) or a PDF (.pdf).',
  };
}
