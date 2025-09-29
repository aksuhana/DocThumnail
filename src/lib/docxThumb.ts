// src/lib/docxThumb.ts
import { renderAsync } from 'docx-preview';
import html2canvas from 'html2canvas';

export async function docxFirstPageThumb(url: string, maxWidth = 160): Promise<string> {
  const res = await fetch(url);
  const buf = await res.arrayBuffer();

  // Temporary hidden container
  const hidden = document.createElement('div');
  hidden.style.cssText = 'position:fixed;left:-99999px;top:-99999px;width:800px;height:auto;pointer-events:none;';
  document.body.appendChild(hidden);

  // Render docx (docx-preview renders all pages into child <section> elements)
  await renderAsync(buf, hidden, undefined, { inWrapper: false, className: 'docx', breakPages: true });

  // Pick the first page-ish block (docx-preview paginates when breakPages:true)
  const first = hidden.querySelector('.docx') as HTMLElement;
  if (!first) {
    document.body.removeChild(hidden);
    throw new Error('Failed to render DOCX');
  }

  // Snapshot
  const canvas = await html2canvas(first, { scale: 1 });
  const scale = maxWidth / canvas.width;
  const thumbCanvas = document.createElement('canvas');
  thumbCanvas.width = Math.round(canvas.width * scale);
  thumbCanvas.height = Math.round(canvas.height * scale);
  const ctx = thumbCanvas.getContext('2d')!;
  ctx.drawImage(canvas, 0, 0, thumbCanvas.width, thumbCanvas.height);

  const dataUrl = thumbCanvas.toDataURL('image/png');

  document.body.removeChild(hidden);
  return dataUrl;
}
