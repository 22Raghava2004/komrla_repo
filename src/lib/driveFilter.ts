export interface DriveParentNode {
  id: string;
  parents?: string[] | null;
}

export interface DriveSheetParentRef {
  parents?: string[] | null;
}

/**
 * Returns the set of folder IDs that contain at least one spreadsheet/Excel/CSV
 * file directly or within any nested descendant subfolder.
 */
export function computeFoldersWithSheets(
  allFolders: DriveParentNode[],
  allSheets: DriveSheetParentRef[]
): Set<string> {
  const parentsByFolder = new Map<string, string[]>();
  for (const folder of allFolders) {
    if (!folder.id) continue;
    parentsByFolder.set(folder.id, Array.isArray(folder.parents) ? folder.parents : []);
  }

  const validFolders = new Set<string>();
  const queue: string[] = [];

  for (const sheet of allSheets) {
    if (!Array.isArray(sheet.parents)) continue;
    for (const parentId of sheet.parents) {
      if (parentId && !validFolders.has(parentId)) {
        validFolders.add(parentId);
        queue.push(parentId);
      }
    }
  }

  while (queue.length > 0) {
    const folderId = queue.shift()!;
    const grandParents = parentsByFolder.get(folderId);
    if (!grandParents) continue;
    for (const gpId of grandParents) {
      if (gpId && !validFolders.has(gpId)) {
        validFolders.add(gpId);
        queue.push(gpId);
      }
    }
  }

  return validFolders;
}
