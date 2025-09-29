// src/components/Sidebar.tsx
import React, { useEffect, useState } from 'react';
import { WordFile } from '../types';
import ThumbCard from './ThumbCard';
import { docxFirstPageThumb } from '../lib/docxThumb';

export default function Sidebar({
  items, activeId, onSelect, onUpdate
}: {
  items: WordFile[]; activeId: string | null;
  onSelect: (id: string) => void;
  onUpdate: (v: WordFile[]) => void;
}) {
  const [busy, setBusy] = useState(false);

  useEffect(() => {
    let cancelled = false;
    (async () => {
      setBusy(true);
      const updated = await Promise.all(items.map(async f => {
        if (f.kind === 'docx' && !f.thumb) {
          try {
            const t = await docxFirstPageThumb(f.url);
            return { ...f, thumb: t };
          } catch { /* keep as is */ }
        }
        return f;
      }));
      if (!cancelled) onUpdate(updated);
      setBusy(false);
    })();
    return () => { cancelled = true; };
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [items.map(i=>i.id).join(',')]);

  return (
    <aside style={{ width:300, borderRight:'1px solid #e2e8f0', padding:12, overflow:'auto' }}>
      <div style={{ fontWeight:700, margin:'8px 0 12px' }}>
        Word Documents {busy ? '…' : ''}
      </div>
      <div style={{ display:'grid', gap:8 }}>
        {items.map(f =>
          <ThumbCard key={f.id} file={f} active={f.id===activeId} onClick={() => onSelect(f.id)} />
        )}
      </div>
    </aside>
  );
}
