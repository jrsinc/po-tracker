import { File, Paths } from 'expo-file-system';
import * as Print from 'expo-print';
import * as Sharing from 'expo-sharing';

export const XLSX_MIME = 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet';

async function share(file: File, mimeType: string, UTI: string, title: string): Promise<void> {
  if (!(await Sharing.isAvailableAsync())) throw new Error('Sharing is not available on this device.');
  await Sharing.shareAsync(file.uri, { mimeType, UTI, dialogTitle: title });
}

/** iOS / Android: write the file to the cache and open the share sheet (Files, Mail, Teams, Excel …). */
export async function saveFile(fileName: string, bytes: Uint8Array, mimeType: string): Promise<void> {
  const file = new File(Paths.cache, fileName);
  if (file.exists) file.delete();
  file.create();
  await file.write(bytes);
  await share(file, mimeType, mimeType === XLSX_MIME ? 'org.openxmlformats.spreadsheetml.sheet' : 'public.data', fileName);
}

/** iOS / Android: render the HTML to a landscape A4 PDF and open the share sheet (print, save, send). */
export async function printReport(html: string, fileName: string): Promise<void> {
  const { uri } = await Print.printToFileAsync({ html, width: 842, height: 595 });
  const target = new File(Paths.cache, fileName);
  if (target.exists) target.delete();
  await new File(uri).move(target);
  await share(target, 'application/pdf', 'com.adobe.pdf', fileName);
}

/** iOS / Android: show an HTML page (email preview) as a PDF in the share sheet. */
export async function previewHtml(html: string, title: string): Promise<void> {
  await printReport(html, `${title.replace(/[^w -]+/g, '').trim() || 'preview'}.pdf`);
}
