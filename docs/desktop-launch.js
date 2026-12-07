// This Source Code Form is subject to the terms of the Mozilla Public
// License, v. 2.0. If a copy of the MPL was not distributed with this
// file, You can obtain one at https://mozilla.org/MPL/2.0/.

/** The file the desktop app was started with, for the editor that opens it.
 *
 * A double-click in the file manager, "Open with", or a file dropped on the
 * app's icon starts the app with a path; the app picks the editor from the
 * extension and holds the file for that window. The editor asks once, as it
 * starts, and gets a `File` it opens like one the person picked; everywhere
 * else (the site, VS Code, a window opened from the menu) the answer is null
 * and the editor starts as it always has.
 *
 * @param {'docs' | 'sheets' | 'slides'} editor
 * @returns {Promise<File | null>}
 */
export async function launchFile(editor) {
  const tauri = window.__TAURI__;
  if (!tauri || document.documentElement.dataset.host !== 'desktop') return null;
  try {
    const name = await tauri.core.invoke('launch_file', { editor });
    if (!name) return null;
    const bytes = await tauri.core.invoke('launch_file_bytes');
    return new File([bytes], name);
  } catch (err) {
    console.warn('launch file', err);
    return null;
  }
}
