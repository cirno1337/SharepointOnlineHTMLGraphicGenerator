/** Zod-free name rules shared by the editor and the List LiveData runtime bundle. */
/** Names that must never become object keys (prototype pollution) or internal names. */
export const FORBIDDEN_KEYS = new Set(['__proto__', 'constructor', 'prototype']);
export const INTERNAL_NAME_RE = /^[A-Za-z_][A-Za-z0-9_.$-]{0,127}$/;
