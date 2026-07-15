/// <reference types="vite/client" />

declare module 'mammoth/mammoth.browser' {
  export interface ExtractResult {
    value: string;
    messages: Array<{ type: string; message: string }>;
  }

  export function extractRawText(input: { arrayBuffer: ArrayBuffer }): Promise<ExtractResult>;
  export function convertToHtml(input: { arrayBuffer: ArrayBuffer }): Promise<ExtractResult>;
}
