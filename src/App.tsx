import React, { useEffect, useMemo, useRef, useState } from "react";
import { renderAsync } from "docx-preview";
import html2canvas from "html2canvas";

/* ========================= Types ========================= */
type Kind = "docx" | "doc";
type WordFile = { id: string; name: string; kind: Kind; url: string; thumb?: string };

/** Mixed shapes your API might return */
type RawApiItem = {
  name?: string;
  url?: string;
  kind?: string;      // may be missing or any string
  thumbUrl?: string;

  fileName?: string;  // alternative keys
  fileUrl?: string;
};

/* ========================= Config ========================= */
const API_ENDPOINT = "/api/word-filess.json";


/* ========================= Utils ========================= */
const inferKind = (u: string): Kind =>
  u.toLowerCase().endsWith(".docx") ? "docx" : "doc";

const titleizeFromFilename = (str: string, index: number): string => {
  const last = (str.split("/").pop() || str).replace(/\.(docx|doc)$/i, "");
  const cleaned = last.replace(/[_\-]+/g, " ").replace(/\s+/g, " ").trim();
  const base = cleaned || `Word Document ${index + 1}`;
  return base.split(" ").map(s => (s ? s[0].toUpperCase() + s.slice(1) : s)).join(" ");
};

/** Run tasks sequentially (concurrency=1) to keep UI responsive */
async function runQueue<T>(items: T[], worker: (x: T) => Promise<void>) {
  for (const item of items) {
    await worker(item).catch(() => void 0);
    // yield to browser between tasks
    await new Promise(r => setTimeout(r, 0));
  }
}

/** Render first page of DOCX to a small PNG data URL */
async function docxFirstPageThumb(url: string, maxWidth = 120): Promise<string> {
  const res = await fetch(url);
  if (!res.ok) throw new Error(`Fetch failed: ${res.status}`);
  const buf = await res.arrayBuffer();

  const hidden = document.createElement("div");
  hidden.style.cssText =
    "position:fixed;left:-99999px;top:-99999px;width:800px;pointer-events:none;background:white;";
  document.body.appendChild(hidden);

  await renderAsync(buf, hidden, undefined, { inWrapper: false, className: "docx", breakPages: true });
  const first = hidden.querySelector(".docx") as HTMLElement;
  if (!first) {
    document.body.removeChild(hidden);
    throw new Error("DOCX render failed");
  }

  const canvas = await html2canvas(first, { scale: 1, backgroundColor: "#ffffff" });
  const scale = maxWidth / canvas.width;
  const out = document.createElement("canvas");
  out.width = Math.round(canvas.width * scale);
  out.height = Math.round(canvas.height * scale);
  out.getContext("2d")!.drawImage(canvas, 0, 0, out.width, out.height);
  const dataUrl = out.toDataURL("image/png");
  document.body.removeChild(hidden);
  return dataUrl;
}

/* ========================= Viewers ========================= */
function DocxViewer({ url }: { url: string }) {
  const hostRef = useRef<HTMLDivElement>(null);
  const [err, setErr] = useState<string | null>(null);

  useEffect(() => {
    let cancel = false;
    (async () => {
      setErr(null);
      const host = hostRef.current!;
      host.innerHTML = ""; // clear previous
      try {
        const res = await fetch(url);
        if (!res.ok) throw new Error(`Fetch failed: ${res.status}`);
        const buf = await res.arrayBuffer();
        await renderAsync(buf, host, undefined, {
          inWrapper: true,
          className: "docx-view",
          breakPages: true,
          ignoreFonts: true,
          experimental: true
        });
      } catch (e: any) {
        if (!cancel) setErr(e?.message || "Failed to render document");
      }
    })();
    return () => { cancel = true; };
  }, [url]);

  if (err) return <div style={{ color: "#b91c1c", padding: 8 }}>Error: {err}</div>;
  return <div ref={hostRef} />;
}

function DocLegacyNote({ name }: { name: string }) {
  return (
    <div style={{ padding: 16, background: "#fff8e1", border: "1px solid #fde68a", borderRadius: 8 }}>
      <b>{name}</b>
      <div style={{ marginTop: 6 }}>
        This is a legacy <code>.doc</code> file. Browser preview isn’t supported. Convert to DOCX to view inline.
      </div>
    </div>
  );
}

/* ========================= Data Loaders ========================= */
async function loadFromApi(): Promise<WordFile[] | null> {
  try {
    const res = await fetch(API_ENDPOINT, { credentials: "omit" });
    if (!res.ok) throw new Error(String(res.status));
    const raw = (await res.json()) as unknown;
    if (!Array.isArray(raw)) return null;

    const list: WordFile[] = (raw as RawApiItem[])
      .map((f, i) => {
        const url = f.url ?? f.fileUrl ?? "";
        if (!url) return null;

        const k = f.kind?.toLowerCase?.();
        const kind: Kind = k === "docx" || k === "doc" ? (k as Kind) : inferKind(url);
        const name = f.name ?? f.fileName ?? titleizeFromFilename(url, i);

        const out: WordFile = { id: String(i + 1), name, kind, url };
        if (typeof f.thumbUrl === "string" && f.thumbUrl) out.thumb = f.thumbUrl;
        return out;
      })
      .filter(Boolean) as WordFile[];

    return list.length ? list : null;
  } catch {
    return null;
  }
}

function loadFromLocal(): WordFile[] {
  // @ts-ignore CRA webpack
  const ctx = require.context("./assets/word", false, /\.(docx|doc)$/i);
  const keys: string[] = ctx.keys();
  return keys.map((key, i) => {
    const url: string = ctx(key);
    const kind: Kind = key.toLowerCase().endsWith(".docx") ? "docx" : "doc";
    const name = titleizeFromFilename(key, i);
    return { id: String(i + 1), name, kind, url };
  });
}

/* ========================= App ========================= */
export default function App() {
  // IMPORTANT: files is our normalized list, never the raw API union
  const [files, setFiles] = useState<WordFile[]>([]);
  const [activeId, setActiveId] = useState<string | null>(null);
  const [thumbBusy, setThumbBusy] = useState(false);

  // Load API first; fallback to local assets
  useEffect(() => {
    (async () => {
      const fromApi = await loadFromApi();         // WordFile[] | null
      const list: WordFile[] = fromApi ?? loadFromLocal();
      setFiles(list);
      setActiveId(list[0]?.id ?? null);
    })();
  }, []);

  // Generate DOCX thumbnails lazily (concurrency=1 avoids freezes)
  useEffect(() => {
    if (!files.length) return;
    let cancel = false;
    (async () => {
      const need = files.filter(f => f.kind === "docx" && !f.thumb);
      if (!need.length) return;
      setThumbBusy(true);
      await runQueue(need, async (f) => {
        if (cancel) return;
        try {
          const t = await docxFirstPageThumb(f.url);
          if (cancel) return;
          setFiles(prev => prev.map(x => (x.id === f.id ? { ...x, thumb: t } : x)));
        } catch {
          /* ignore individual failures */
        }
      });
      if (!cancel) setThumbBusy(false);
    })();
    return () => { cancel = true; };
  }, [files]);

  const active = useMemo(
    () => files.find(f => f.id === activeId) ?? null,
    [files, activeId]
  );

  return (
    <div style={{ height: "100vh", display: "grid", gridTemplateColumns: "260px 1fr" }}>
      {/* Sidebar */}
      <aside style={{ borderRight: "1px solid #e5e7eb", padding: 12, overflow: "auto" }}>
        <div style={{ display: "flex", alignItems: "center", justifyContent: "space-between" }}>
          <h3 style={{ margin: "6px 0 12px" }}>Word Documents</h3>
          {thumbBusy && <span style={{ fontSize: 12, color: "#64748b" }}>preparing…</span>}
        </div>

        <div style={{ display: "grid", gap: 8 }}>
          {files.map(f => (
            <button
              key={f.id}
              onClick={() => setActiveId(f.id)}
              style={{
                display: "flex", gap: 10, alignItems: "center",
                padding: 8, borderRadius: 8,
                border: f.id === activeId ? "2px solid #7C6CFF" : "1px solid #e5e7eb",
                background: "#fff", cursor: "pointer", textAlign: "left"
              }}
            >
              <div style={{
                width: 56, height: 72, borderRadius: 4, background: "#f8fafc",
                display: "grid", placeItems: "center", overflow: "hidden"
              }}>
                {f.kind === "docx" && f.thumb ? (
                  <img src={f.thumb} alt={f.name} style={{ width: "100%", height: "100%", objectFit: "cover" }} />
                ) : (
                  <span style={{ fontSize: 11, color: "#94a3b8" }}>
                    {f.kind === "docx" ? "thumb…" : "DOC"}
                  </span>
                )}
              </div>
              <div>
                <div style={{ fontSize: 14, fontWeight: 600 }}>{f.name}</div>
                <div style={{ fontSize: 12, color: "#64748b" }}>{f.kind.toUpperCase()}</div>
              </div>
            </button>
          ))}
          {!files.length && <div>No files found (API or local assets).</div>}
        </div>
      </aside>

      {/* Main viewer */}
      <main style={{ padding: 16, overflow: "auto" }}>
        {!active ? (
          <div>Select a document from the left.</div>
        ) : active.kind === "docx" ? (
          <DocxViewer url={active.url} />
        ) : (
          <DocLegacyNote name={active.name} />
        )}
      </main>
    </div>
  );
}
