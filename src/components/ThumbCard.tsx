// src/components/ThumbCard.tsx
import React from 'react';
import { WordFile } from '../types';

export default function ThumbCard({ file, active, onClick }: {
  file: WordFile; active: boolean; onClick: () => void;
}) {
  const src = file.kind === 'docx'
    ? (file.thumb || '/docx-placeholder.png')
    : '/doc-placeholder.png'; // for .doc

  return (
    <button onClick={onClick} style={{
      display:'flex', gap:12, width:'100%', padding:8, borderRadius:8,
      border: active ? '2px solid #7C6CFF' : '1px solid #e2e8f0', background:'#fff', cursor:'pointer'
    }}>
      <img src={src} alt={file.name} style={{ width:56, height:72, objectFit:'cover', borderRadius:4, background:'#f8fafc' }} />
      <div style={{ textAlign:'left' }}>
        <div style={{ fontSize:14, fontWeight:600 }}>{file.name}</div>
        <div style={{ fontSize:12, color:'#64748b' }}>{file.kind.toUpperCase()}</div>
      </div>
    </button>
  );
}
