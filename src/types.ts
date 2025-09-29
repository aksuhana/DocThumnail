// src/types.ts
export type WordKind = 'docx' | 'doc';

export interface WordFile {
  id: string;
  name: string;
  kind: WordKind;   // infer via extension
  url: string;      // public/blob URL
  thumb?: string;   // data URL
}
