export function formatBytes(bytes: number): string {
  if (bytes < 1024) return `${bytes} B`;
  const kb = bytes / 1024;
  if (kb < 1024) return `${kb.toFixed(1)} KB`;
  const mb = kb / 1024;
  return `${mb.toFixed(2)} MB`;
}

export function formatRelativeDate(timestamp: number): string {
  const diff = Date.now() - timestamp;
  const mins = Math.floor(diff / 60_000);
  if (mins < 1) return 'الآن';
  if (mins < 60) return `منذ ${mins} د`;
  const hours = Math.floor(mins / 60);
  if (hours < 24) return `منذ ${hours} س`;
  const days = Math.floor(hours / 24);
  if (days < 7) return `منذ ${days} ي`;
  return new Intl.DateTimeFormat('ar-EG', {
    month: 'short',
    day: 'numeric',
  }).format(new Date(timestamp));
}

export function getMimeTypeForFormat(format: string): string {
  switch (format) {
    case 'pdf':
      return 'application/pdf';
    case 'docx':
      return 'application/vnd.openxmlformats-officedocument.wordprocessingml.document';
    case 'doc':
      return 'application/msword';
    case 'rtf':
      return 'application/rtf';
    case 'html':
      return 'text/html;charset=utf-8';
    default:
      return 'text/plain;charset=utf-8';
  }
}

export function downloadArrayBuffer(buffer: ArrayBuffer, fileName: string, mimeType: string): void {
  const blob = new Blob([buffer], { type: mimeType });
  const url = URL.createObjectURL(blob);
  const a = document.createElement('a');
  a.href = url;
  a.download = fileName;
  document.body.appendChild(a);
  a.click();
  document.body.removeChild(a);
  setTimeout(() => URL.revokeObjectURL(url), 1500);
}

export function downloadDataUrl(dataUrl: string, fileName: string): void {
  const a = document.createElement('a');
  a.href = dataUrl;
  a.download = fileName;
  document.body.appendChild(a);
  a.click();
  document.body.removeChild(a);
}

export async function shareOrDownloadDocument(
  buffer: ArrayBuffer,
  fileName: string,
  mimeType: string
): Promise<'shared' | 'downloaded'> {
  try {
    const file = new File([buffer], fileName, { type: mimeType });
    if (
      typeof navigator !== 'undefined' &&
      'canShare' in navigator &&
      navigator.canShare({ files: [file] })
    ) {
      await navigator.share({
        title: fileName,
        files: [file],
      });
      return 'shared';
    }
  } catch {
    // Fallback to download if share canceled or unsupported in iframe
  }
  downloadArrayBuffer(buffer, fileName, mimeType);
  return 'downloaded';
}
