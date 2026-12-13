type TimedCue = {
  id: string;
  atMs: number;
  endMs: number;
  nativeAnimation?: unknown;
  effect: { type: string; effect?: unknown; elementId?: unknown };
};

// Keep a cue inside its verified audio interval. Never invent a new trigger for a collision.
export function sequenceSpeechFocus<T extends TimedCue>(cues: T[]): T[] {
  const rank = (cue: T) => {
    if (cue.effect.type === 'spotlight') return 3;
    if (cue.effect.type !== 'element_animation') return 4;
    if (cue.nativeAnimation) return 0;
    return ['pulse', 'gentleRotate'].includes(String(cue.effect.effect)) ? 2 : 1;
  };
  const kept = new Map<T, T>();
  for (const cue of [...cues].sort((a, b) => rank(a) - rank(b))) {
    const motion = cue.effect.type === 'element_animation';
    const occupied = [...kept.values()].filter((other) => other.atMs < cue.endMs && cue.atMs < other.endMs);
    if (motion) {
      // An intentional group reveal may animate several different targets together.
      if (
        occupied.every(
          (other) =>
            other.effect.elementId !== cue.effect.elementId &&
            other.effect.effect === cue.effect.effect &&
            other.atMs === cue.atMs &&
            other.endMs === cue.endMs,
        )
      )
        kept.set(cue, cue);
      continue;
    }
    let start = cue.atMs,
      bestStart = start,
      bestLength = 0;
    for (const other of occupied.sort((a, b) => a.atMs - b.atMs)) {
      if (other.atMs - start > bestLength) {
        bestStart = start;
        bestLength = other.atMs - start;
      }
      start = Math.max(start, other.endMs);
    }
    if (cue.endMs - start > bestLength) {
      bestStart = start;
      bestLength = cue.endMs - start;
    }
    if (bestLength > 0) kept.set(cue, { ...cue, atMs: bestStart, endMs: bestStart + bestLength });
  }
  return cues.flatMap((c) => kept.get(c) ?? []);
}

// A word mark belongs to one recording. Keep its target but require a new mark.
export function retimeSpeechCues(action: Record<string, unknown>, durationMs: number) {
  const previous = Number(action.cueDurationMs ?? action.durationMs);
  delete action.cueDurationMs;
  if (!Array.isArray(action.visualCues)) return;
  const scale = Number.isSafeInteger(previous) && previous > 0 ? durationMs / previous : 1;
  const intro = action.visualCues.filter((cue) => cue.trigger?.kind === 'start');
  for (const cue of action.visualCues) {
    if (cue.trigger?.kind === 'text') {
      if (cue.trigger.audioAssetId !== action.audioAssetId) cue.trigger.stale = true;
      continue;
    }
    if (cue.trigger?.kind === 'end') {
      cue.endMs = durationMs + (cue.endMs - cue.atMs);
      cue.atMs = durationMs;
    } else if (['spotlight', 'highlight'].includes(cue.effect?.type)) {
      const after = intro.reduce((end, motion) => (motion.endMs <= cue.atMs ? Math.max(end, motion.endMs) : end), 0);
      cue.atMs = Math.min(durationMs - 1, Math.max(after, Math.round(cue.atMs * scale)));
      cue.endMs = Math.max(cue.atMs + 1, Math.min(durationMs, Math.round(cue.endMs * scale)));
    }
  }
}
