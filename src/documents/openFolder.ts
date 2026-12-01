import { Linking } from 'react-native';
import { confirm, notify } from '../components/confirm';
import type { AppServices } from '../services/appServices';

/**
 * Opens a PO's document folder in SharePoint: the existing folder for that Folder #, or a new
 * one named "<Folder #> <Customer> <first line's Product>". Folders are created on the first
 * upload, so if it doesn't exist yet the user is asked whether to create it now.
 */
export async function openPoFolder(services: AppServices, folderValue: string): Promise<void> {
  const v = folderValue.trim();
  if (!v) {
    notify('No Folder #', 'This PO has no Folder #, so it has no document folder.');
    return;
  }
  try {
    const drive = await services.getDrive();
    const path = await services.uploads.resolveFolder(drive, v);
    let item = await drive.getByPath(path);
    if (!item) {
      const create = await confirm(
        `Folder ${v} doesn't exist yet`,
        `There is no folder for ${v} in SharePoint yet (it is created on the first upload). Create "${path}" now and open it?`,
        'Create folder',
      );
      if (!create) return;
      await services.uploads.ensureFolder(drive, path);
      item = await drive.getByPath(path);
    }
    if (!item?.webUrl) throw new Error('SharePoint did not return a link for this folder.');
    await Linking.openURL(item.webUrl);
  } catch (e) {
    notify('Could not open the folder', e instanceof Error ? e.message : String(e));
  }
}
