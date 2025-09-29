// src/components/DocxViewer.tsx
import React, { useEffect, useRef, useState } from 'react';
import { renderAsync } from 'docx-preview';

export default function DocxViewer({ url }: { url: string }) {
  const hostRef = useRef<HTMLDivElement>(null);
  const [error, setError] = useState<string | null>(null);

  useEffect(() => {
    let cancelled = false;
    (async () => {
      setError(null);
      const host = hostRef.current!;
      host.innerHTML = ''; // clear previous
      try {
        const res = await fetch(url);
        const buf = await res.arrayBuffer();
        await renderAsync(buf, host, undefined, {
          inWrapper: true,
          className: 'docx-view',
          breakPages: true,
          ignoreFonts: true,      // helps performance
          experimental: true
        });
      } catch (e:any) {
        if (!cancelled) setError(e?.message || 'Failed to render document');
      }
    })();
    return () => { cancelled = true; };
  }, [url]);

  if (error) return <div style={{ padding:16, color:'#b91c1c' }}>Error: {error}</div>;

  return (
    <div style={{ height:'100%', overflow:'auto', padding:16 }}>
      <div ref={hostRef} />
    </div>
  );
}
