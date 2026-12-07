import { useState } from 'react';

export function numOrUndefined(v: string): number | undefined {
  if (v.trim() === '') return undefined;
  const n = Number(v);
  return Number.isFinite(n) ? n : undefined;
}

/** Whole-number field that keeps what the user types (so "-" can be typed) and commits only valid integers. */
export function IntField({ label, caption, value, onCommit }: { label: string; caption: string; value: number; onCommit: (n: number) => void }) {
  const [text, setText] = useState(String(value));
  return (
    <label className="field">
      {caption}
      <input
        aria-label={label}
        inputMode="numeric"
        value={text}
        onChange={(e) => {
          setText(e.target.value);
          if (/^-?\d+$/.test(e.target.value.trim())) onCommit(Number(e.target.value.trim()));
        }}
        onBlur={() => setText(String(value))}
      />
    </label>
  );
}
