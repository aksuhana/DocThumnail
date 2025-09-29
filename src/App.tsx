// src/App.tsx
import React, { useMemo, useState } from 'react';
import { WordFile } from './types';
import { files as seed } from './data/files';
import Sidebar from './components/Sidebar';
import DocxViewer from './components/DocxViewer';

export default function App() {
  const [items, setItems] = useState<WordFile[]>(seed);
  const [activeId, setActiveId] = useState<string | null>(seed[0]?.id ?? null);

  const active = useMemo(() => items.find(x => x.id === activeId) ?? null, [items, activeId]);

  return (
    <div style={{ height:'100vh', display:'grid', gridTemplateColumns:'300px 1fr' }}>
      <Sidebar items={items} activeId={activeId} onSelect={setActiveId} onUpdate={setItems} />
      <main>
        {!active ? (
          <div style={{ padding:24 }}>Select a document from the left.</div>
        ) : active.kind === 'docx' ? (
          <DocxViewer url={active.url} />
        ) : (
          <div style={{ padding:24 }}>
            <b>{active.name}</b>
            <p>This is a legacy <code>.doc</code> file. Client-side viewing isn’t supported.
               Convert to <code>.docx</code> on the server (LibreOffice/soffice) or re-upload as DOCX.</p>
          </div>
        )}
      </main>
    </div>
  );
}
