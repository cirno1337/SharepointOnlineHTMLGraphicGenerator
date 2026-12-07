import type { Component } from '../../core/project';
import type { OnChange } from './types';

type Timeline = Extract<Component, { type: 'timeline' }>;

export function TimelineEditor({ c, onChange }: { c: Timeline; onChange: OnChange }) {
  return (
    <>
      <label className="field">
        Title
        <input value={c.caption} onChange={(e) => onChange({ ...c, caption: e.target.value })} />
      </label>
      <fieldset>
        <legend>Steps ({c.steps.length})</legend>
        {c.steps.map((s, idx) => (
          <div key={idx} className="timeline-step-editor" role="group" aria-label={`Step ${idx + 1}`}>
            <label className="field">
              Step {idx + 1} title
              <input value={s.title} onChange={(e) => onChange({ ...c, steps: c.steps.map((x, k) => (k === idx ? { ...x, title: e.target.value } : x)) })} />
            </label>
            <div className="row wrap">
              <label className="field">
                Status
                <select aria-label={`Step ${idx + 1} status`} value={s.status} onChange={(e) => onChange({ ...c, steps: c.steps.map((x, k) => (k === idx ? { ...x, status: e.target.value as typeof s.status } : x)) })}>
                  <option value="pending">Pending</option>
                  <option value="in-progress">In progress</option>
                  <option value="complete">Complete</option>
                  <option value="blocked">Blocked</option>
                </select>
              </label>
              <label className="field">
                Milestone / date (optional)
                <input value={s.date} onChange={(e) => onChange({ ...c, steps: c.steps.map((x, k) => (k === idx ? { ...x, date: e.target.value } : x)) })} />
              </label>
            </div>
            <label className="field">
              Description
              <textarea rows={2} value={s.description} onChange={(e) => onChange({ ...c, steps: c.steps.map((x, k) => (k === idx ? { ...x, description: e.target.value } : x)) })} />
            </label>
            {c.steps.length > 1 && (
              <button type="button" onClick={() => onChange({ ...c, steps: c.steps.filter((_, k) => k !== idx) })}>
                Remove step {idx + 1}
              </button>
            )}
          </div>
        ))}
        {c.steps.length < 20 && (
          <button
            type="button"
            onClick={() =>
              onChange({
                ...c,
                steps: [...c.steps, { title: `Step ${c.steps.length + 1}`, status: 'pending', date: '', description: '' }],
              })
            }
          >
            Add step
          </button>
        )}
      </fieldset>
    </>
  );
}
