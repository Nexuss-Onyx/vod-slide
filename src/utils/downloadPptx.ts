import { loadLocalFileBlob, saveLocalFileBlob } from './localWorkspaceDb';

const PPTX_MIME =
  'application/vnd.openxmlformats-officedocument.presentationml.presentation';

export function isValidZipBytes(input: ArrayBuffer | Uint8Array | null | undefined): boolean {
  if (!input) return false;
  const bytes = input instanceof Uint8Array ? input : new Uint8Array(input);
  return bytes.byteLength >= 22 && bytes[0] === 0x50 && bytes[1] === 0x4b;
}

export function triggerBrowserBlobDownload(buffer: ArrayBuffer, filename: string): void {
  const blob = new Blob([buffer], { type: PPTX_MIME });
  const url = URL.createObjectURL(blob);
  const anchor = document.createElement('a');
  anchor.href = url;
  anchor.download = filename.endsWith('.pptx') || filename.endsWith('.potx') ? filename : `${filename}.pptx`;
  anchor.style.display = 'none';
  document.body.appendChild(anchor);
  anchor.click();
  document.body.removeChild(anchor);
  setTimeout(() => {
    URL.revokeObjectURL(url);
  }, 5000);
}

export async function resolveDownloadablePptxBuffer(fileId: string): Promise<ArrayBuffer> {
  try {
    const res = await fetch(`/api/files/${encodeURIComponent(fileId)}/download`, {
      cache: 'no-store',
    });
    if (res.ok) {
      const buffer = await res.arrayBuffer();
      if (isValidZipBytes(buffer)) {
        void saveLocalFileBlob(fileId, buffer);
        return buffer;
      }
    }
  } catch {
    // Fall back to local IndexedDB cache when network/server is unavailable
  }

  const cached = await loadLocalFileBlob(fileId);
  if (cached?.buffer && isValidZipBytes(cached.buffer)) {
    return cached.buffer;
  }

  throw new Error('Could not download a valid PowerPoint (.pptx) file. Please regenerate or re-open the deck.');
}

export async function downloadPptxFile(file: { id: string; filename: string }): Promise<void> {
  const buffer = await resolveDownloadablePptxBuffer(file.id);
  triggerBrowserBlobDownload(buffer, file.filename);
}
