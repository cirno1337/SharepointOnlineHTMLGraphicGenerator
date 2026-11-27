/** Short, non-reversible tags so identifiers never appear in logs, reports or the project. FNV-1a. */
export function maskId(value: string): string {
  let h = 0x811c9dc5;
  for (let i = 0; i < value.length; i++) {
    h ^= value.charCodeAt(i);
    h = Math.imul(h, 0x01000193) >>> 0;
  }
  return `ref-${('00000000' + h.toString(16)).slice(-8)}`;
}

/** "alice@example.com" -> "a***@example.com". Anything that is not an e-mail address becomes "***". */
export function maskIdentity(value: string | undefined | null): string {
  if (!value) return '***';
  const m = /^([^@\s]{1,128})@([^@\s]{1,255})$/.exec(value.trim());
  if (!m) return '***';
  return `${(m[1] as string).slice(0, 1)}***@${m[2]}`;
}
