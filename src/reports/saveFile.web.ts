export const XLSX_MIME = 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet';

/** Web: download the file through the browser. */
export async function saveFile(fileName: string, bytes: Uint8Array, mimeType: string): Promise<void> {
  const blob = new Blob([bytes as BlobPart], { type: mimeType });
  const url = URL.createObjectURL(blob);
  const a = document.createElement('a');
  a.href = url;
  a.download = fileName;
  document.body.appendChild(a);
  a.click();
  a.remove();
  setTimeout(() => URL.revokeObjectURL(url), 10_000);
}

/**
 * Web: print the full report from a hidden frame (not the screen, which only holds the visible
 * rows). Choose "Save as PDF" as the printer to get a PDF.
 */
export async function printReport(html: string, fileName: string): Promise<void> {
  const frame = document.createElement('iframe');
  frame.setAttribute('aria-hidden', 'true');
  Object.assign(frame.style, { position: 'fixed', right: '0', bottom: '0', width: '0', height: '0', border: '0' });
  document.body.appendChild(frame);
  const doc = frame.contentDocument!;
  doc.open();
  // The title becomes the suggested PDF file name.
  doc.write(html.replace(/<title>[^<]*<\/title>/, `<title>${fileName.replace(/\.pdf$/i, '').replace(/</g, '')}</title>`));
  doc.close();
  await new Promise((r) => setTimeout(r, 250));
  const win = frame.contentWindow!;
  const cleanup = () => setTimeout(() => frame.remove(), 1000);
  win.addEventListener('afterprint', cleanup);
  win.focus();
  win.print();
  setTimeout(() => frame.isConnected && frame.remove(), 120_000);
}

/** Web: open an HTML page (email preview) in a new tab. */
export async function previewHtml(html: string, _title: string): Promise<void> {
  const url = URL.createObjectURL(new Blob([html], { type: 'text/html;charset=utf-8' }));
  const win = window.open(url, '_blank');
  if (!win) throw new Error('The browser blocked the preview window. Allow pop-ups for this site and try again.');
  setTimeout(() => URL.revokeObjectURL(url), 60_000);
}
