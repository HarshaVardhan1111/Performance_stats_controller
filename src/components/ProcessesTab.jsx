import { Fragment, useMemo, useState } from 'react';
import Icon from './Icon.jsx';
import InsertEditor from './InsertEditor.jsx';
import { isProcessInsert, moveRelative, moveStep, processesEnd } from '../lib/order.js';

// Where new rows go, in words. Row numbers are left out once processes have
// been moved, because they would describe the old order.
function describe(at, layout, withRows = true) {
  const row = layout.rows.find((r) => r.row === at);
  if (!row) return withRows ? `At the end · after row ${layout.lastRow}` : 'At the end';
  return withRows ? `Above row ${at} · “${row.label}”` : `Above “${row.label}”`;
}

function OrderControls({ id, index, count, onStep, disabled }) {
  if (disabled) return null;
  return (
    <span className="order-ctrl">
      <button type="button" className="icon-btn icon-btn--sm" onClick={() => onStep(id, -1)} disabled={index === 0} aria-label="Move up">
        <Icon name="up" size={15} />
      </button>
      <button type="button" className="icon-btn icon-btn--sm" onClick={() => onStep(id, 1)} disabled={index === count - 1} aria-label="Move down">
        <Icon name="down" size={15} />
      </button>
    </span>
  );
}

function PendingCard({ insert, onEdit, onRemove, grip, controls }) {
  return (
    <div className="pending" style={{ '--block': insert.color }}>
      {grip}
      <span className="badge badge--new">New</span>
      <div className="pending__text">
        <strong>{insert.labels[0]}</strong>
        <span className="muted">
          {insert.labels.length} row{insert.labels.length === 1 ? '' : 's'}
        </span>
      </div>
      {controls}
      <button type="button" className="icon-btn icon-btn--sm" onClick={onEdit} aria-label="Edit">
        <Icon name="edit" size={15} />
      </button>
      <button type="button" className="icon-btn icon-btn--sm icon-btn--danger" onClick={onRemove} aria-label="Remove">
        <Icon name="trash" size={15} />
      </button>
    </div>
  );
}

function Slot({ at, layout, inserts, active, inner, label, onOpen, onEdit, onRemove }) {
  // New whole processes live in the process order; a slot only shows row inserts.
  const here = inserts.filter((i) => i.at === at && !isProcessInsert(i.at, layout));
  return (
    <div className={`slot ${inner ? 'slot--inner' : ''} ${active ? 'is-active' : ''} ${here.length ? 'has-pending' : ''}`}>
      {here.map((ins) => (
        <PendingCard key={ins.uid} insert={ins} onEdit={() => onEdit(ins)} onRemove={() => onRemove(ins.uid)} />
      ))}
      <button type="button" className="slot__btn" onClick={() => onOpen(at)} aria-label={`Insert rows ${describe(at, layout).toLowerCase()}`}>
        <span className="slot__line" />
        <span className="slot__label">
          <Icon name="plus" size={14} /> {label ?? 'Insert here'}
        </span>
        <span className="slot__line" />
      </button>
    </div>
  );
}

function Group({ g, expanded, onToggle, moved, custom, q, slotProps, draft, grip, controls }) {
  return (
    <div className={`group ${expanded ? 'is-open' : ''}`} style={{ '--block': g.fill ?? 'transparent' }}>
      <div className="group__bar">
        {grip}
        <button type="button" className="group__head" onClick={onToggle} aria-expanded={expanded}>
          <span className="group__swatch" />
          <span className="group__title">{g.title}</span>
          {moved && <span className="badge badge--info">Moved</span>}
          <span className="group__meta">
            {g.rows.length} row{g.rows.length === 1 ? '' : 's'}
            {!custom && ` · ${g.startRow}${g.endRow !== g.startRow ? `–${g.endRow}` : ''}`}
          </span>
          <Icon name="chevron" size={16} className="group__chev" />
        </button>
        {controls}
      </div>
      {expanded && (
        <div className="group__rows">
          {g.rows.map((r, i) => (
            <Fragment key={r.row}>
              {i > 0 && <Slot inner at={r.row} active={draft?.at === r.row && !draft?.uid} {...slotProps} />}
              <div className={`row-line ${q && r.label.toLowerCase().includes(q) ? 'is-hit' : ''}`}>
                <span className="row-line__num">{custom ? '' : r.row}</span>
                <span>{r.label || <em className="muted">(empty)</em>}</span>
              </div>
            </Fragment>
          ))}
        </div>
      )}
    </div>
  );
}

export default function ProcessesTab({ layout, inserts, order, moved, custom, targetCount, onSave, onRemove, onMove, onResetOrder }) {
  const [draft, setDraft] = useState(null);
  const [query, setQuery] = useState('');
  const [open, setOpen] = useState(() => new Set());
  const [dragId, setDragId] = useState(null);
  const [over, setOver] = useState(null);

  const q = query.trim().toLowerCase();
  const canMove = !q;
  const palette = layout.colorPalette.length ? layout.colorPalette : ['#D9E1F2'];
  const end = processesEnd(layout);
  const blocks = useMemo(() => new Map(layout.groups.filter((g) => g.kind === 'process').map((g) => [`b:${g.startRow}`, g])), [layout]);
  const newOnes = useMemo(() => new Map(inserts.map((i) => [`n:${i.uid}`, i])), [inserts]);
  const tail = layout.groups.filter((g) => g.kind === 'other');
  const hits = (g) => g.rows.some((r) => r.label.toLowerCase().includes(q));
  const visible = order.filter((id) => !q || (blocks.has(id) ? hits(blocks.get(id)) : newOnes.get(id)?.labels.some((l) => l.toLowerCase().includes(q))));
  const visibleTail = q ? tail.filter(hits) : tail;

  const openNew = (at) => setDraft({ at, labels: [''], color: palette[palette.length - 1] ?? '#D9E1F2' });
  const toggle = (key) =>
    setOpen((s) => {
      const next = new Set(s);
      if (next.has(key)) next.delete(key);
      else next.add(key);
      return next;
    });
  const step = (id, dir) => onMove(moveStep(order, id, dir));

  const dnd = (id) =>
    canMove
      ? {
          draggable: true,
          onDragStart: (e) => {
            e.dataTransfer.effectAllowed = 'move';
            e.dataTransfer.setData('text/plain', id);
            setDragId(id);
          },
          onDragOver: (e) => {
            if (!dragId) return;
            e.preventDefault();
            const r = e.currentTarget.getBoundingClientRect();
            const where = e.clientY < r.top + r.height / 2 ? 'before' : 'after';
            if (over?.id !== id || over.where !== where) setOver({ id, where });
          },
          onDrop: (e) => {
            e.preventDefault();
            if (dragId && over) onMove(moveRelative(order, dragId, over.id, over.where));
            setDragId(null);
            setOver(null);
          },
          onDragEnd: () => {
            setDragId(null);
            setOver(null);
          },
        }
      : {};

  const grip = canMove ? (
    <span className="grip" title="Drag to move" aria-hidden="true">
      <Icon name="grip" size={16} />
    </span>
  ) : null;

  const slotProps = { layout, inserts, onOpen: openNew, onEdit: (ins) => setDraft(ins), onRemove };
  const slot = (at, label) => <Slot at={at} label={label} active={draft?.at === at && !draft?.uid} {...slotProps} />;

  return (
    <div className={`processes ${draft ? 'has-editor' : ''}`}>
      <section className="card outline-card">
        <div className="outline-head">
          <div>
            <h2>Processes</h2>
            <p className="muted">Drag a process (or use ↑ ↓) to change its place. Insert new rows anywhere. Changes go into REF and every employee sheet.</p>
          </div>
          <div className="btn-row">
            {custom && (
              <button type="button" className="btn btn--ghost btn--sm" onClick={onResetOrder}>
                <Icon name="undo" size={15} /> Reset order
              </button>
            )}
            <label className="search">
              <Icon name="search" size={16} />
              <input value={query} onChange={(e) => setQuery(e.target.value)} placeholder="Search rows…" aria-label="Search rows" />
            </label>
          </div>
        </div>
        {q && <p className="hint hint--quiet">Clear the search to move processes.</p>}

        <div className="outline">
          {visible.length === 0 && visibleTail.length === 0 && <p className="empty-note">No rows match “{query}”.</p>}
          {visible.map((id) => {
            const g = blocks.get(id);
            const ins = newOnes.get(id);
            const index = order.indexOf(id);
            const controls = <OrderControls id={id} index={index} count={order.length} onStep={step} disabled={!canMove} />;
            const cls = `order-item ${dragId === id ? 'is-dragging' : ''} ${over?.id === id && dragId !== id ? `drop-${over.where}` : ''}`;
            return (
              <Fragment key={id}>
                {g && slot(g.startRow)}
                <div className={cls} {...dnd(id)}>
                  {g ? (
                    <Group
                      g={g}
                      expanded={open.has(g.key) || Boolean(q)}
                      onToggle={() => toggle(g.key)}
                      moved={moved.has(g.startRow)}
                      custom={custom}
                      q={q}
                      slotProps={slotProps}
                      draft={draft}
                      grip={grip}
                      controls={controls}
                    />
                  ) : (
                    <PendingCard insert={ins} grip={grip} controls={controls} onEdit={() => setDraft(ins)} onRemove={() => onRemove(ins.uid)} />
                  )}
                </div>
              </Fragment>
            );
          })}
          {!q && end !== null && slot(end, tail.length ? 'Insert a process here' : 'Add at the end')}
          {visibleTail.map((g, i) => (
            <Fragment key={g.key}>
              {i > 0 && !q && slot(g.startRow)}
              <Group g={g} expanded={open.has(g.key) || Boolean(q)} onToggle={() => toggle(g.key)} moved={false} custom={custom} q={q} slotProps={slotProps} draft={draft} />
            </Fragment>
          ))}
          {!q && tail.length > 0 && slot(layout.lastRow + 1, 'Add at the end')}
          {!q && end === null && slot(layout.lastRow + 1, 'Add at the end')}
        </div>
      </section>

      {draft && (
        <aside className="editor-panel">
          <div className="editor-backdrop" onClick={() => setDraft(null)} />
          <div className="card editor-card">
            <InsertEditor
              key={draft.uid ?? `new-${draft.at}`}
              draft={draft}
              position={describe(draft.at, layout, !custom)}
              palette={palette}
              targetCount={targetCount}
              onCancel={() => setDraft(null)}
              onSave={(ins) => {
                onSave(ins);
                setDraft(null);
              }}
            />
          </div>
        </aside>
      )}
    </div>
  );
}
