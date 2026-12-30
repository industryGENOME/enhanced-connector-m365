import type { HarnessOptions } from './helpers.js';
import { callCard, cardOf, cardPage, openCard, type Answer } from './sample-card.js';
import { connectedFinding, folder, WORK_DRIVE, item, LIBRARY, LIBRARY_2, opener, owner, PERSONAL_DRIVE, type Item } from './sample-finding.js';

const inside = (drive: string, id: string, name: string, parent: string, fields: Item = {}) => {
  const each = item(drive, id, name);
  return { ...each, parentReference: { ...(each.parentReference as Item), id: parent, path: `/drives/${drive}/root:/${parent}` }, ...fields };
};

/**
 * For the card for files. Both accounts may be changed. In the own OneDrive of each are the private folders `from`, with
 * `a.pdf` and `b.pdf`, and `to`, and the folder `shared`, with `s.pdf`. For work there are also two libraries.
 */
export async function connectedSharing(options: HarnessOptions = {}) {
  const finding = await connectedFinding(options);
  const { h, token, stub, setReadOnly } = finding;
  await setReadOnly('personal', 'off');
  /** Everything as it was at first, for one of the accounts. */
  const reset = (alias: 'work' | 'personal' = 'work') => {
    const isIg = alias === 'work';
    const drive = isIg ? WORK_DRIVE : PERSONAL_DRIVE;
    stub.instead = () => undefined;
    stub.copies.length = 0;
    stub.contents.clear();
    stub.access = new Map([['shared', [owner(drive), opener('somebody', 'read')]]]);
    const own = [folder(drive, 'from', 'From'), folder(drive, 'to', 'To'), folder(drive, 'shared', 'Shared')];
    const libraries = [folder(LIBRARY, 'lib-from', 'Lib from'), folder(LIBRARY, 'lib-to', 'Lib to'), folder(LIBRARY_2, 'lib2-to', 'Other lib')];
    stub.known = isIg ? [...own, ...libraries] : own;
    stub.children = new Map([
      ['from', [inside(drive, 'a', 'a.pdf', 'from'), inside(drive, 'b', 'b.pdf', 'from', { size: 5 })]],
      ['shared', [inside(drive, 's', 's.pdf', 'shared')]],
    ]);
    if (isIg) stub.children.set('lib-from', [inside(LIBRARY, 'lib-a', 'lib a.pdf', 'lib-from'), inside(LIBRARY, 'lib-b', 'lib b.pdf', 'lib-from')]);
  };
  reset();
  const html = await cardPage(h, token);
  h.calls.length = 0;
  h.vaultCalls.length = 0;
  const share = (args: Record<string, unknown>, capabilities?: object) => callCard(h, token, 'cec_share_files', { alias: 'work', ...args }, capabilities);
  const open = (prepared: Answer) => openCard(html, prepared, (name, args) => callCard(h, token, name, args));
  /** The item of this ID, to be changed as if somebody else did it. */
  const itemOf = (id: string) => [...stub.known, ...[...stub.children.values()].flat()].find((each) => each.id === id) as Item;
  const names = (id: string) => (stub.children.get(id) ?? []).map(({ name }) => name);
  return { ...finding, ...cardOf(h, token), share, open, reset, itemOf, names };
}
