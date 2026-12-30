import { afterEach, expect, test, vi } from 'vitest';
import { changesAt } from '../sample-box.js';
import { keyOf, textOf } from '../sample-card.js';
import { changeContact, connectedContacts, fullContact, mailOf } from '../sample-contacts.js';
import { auditRows, callTool } from '../sample-tools.js';

afterEach(() => {
  vi.restoreAllMocks();
});

const WISH = {
  company: 'new company',
  job_title: '',
  emails: [{ old: 'ANNA@sample.test', new: 'new@sample.test' }],
  business_phones: [{ old: '+1 212 555 0100' }],
  home_phones: [{ new: '+1 212 555 0199' }],
  mobile_phone: '+1 212 555 0198',
  business_address: { street: '2 New Street', state: '' },
  notes: 'new note',
};

test('T-Q10: the card shows old and new for each field, and only the press changes them, with whole lists', async () => {
  const contact = fullContact({ emailAddresses: [{ name: 'anna@sample.test', address: 'anna@sample.test' }, mailOf('anna.home')] });
  const { h, change, open, changes } = await connectedContacts([contact]);
  const version = contact['@odata.etag'];
  const prepared = await change(WISH);
  expect(textOf(prepared)).toMatch(/A card is waiting.*Nothing was done yet/s);
  expect(textOf(prepared)).not.toMatch(/old|new |555/);
  const card = await open(prepared);
  expect(card.text()).toMatch(/^Change this contact\?/);
  for (const line of [
    /From\s*owner@sample\.test \(work\)/,
    /Contact\s*"Sample anna"/,
    /Company before\s*"old company"\s*Company after\s*"new company"/,
    /Job title before\s*"old title"\s*Job title after\s*none/,
    /Email addresses before\s*"anna@sample\.test", "Sample anna\.home <anna\.home@sample\.test>"\s*Email addresses after\s*"new@sample\.test", "Sample anna\.home <anna\.home@sample\.test>"/,
    /Business phones before\s*"\+1 212 555 0100"\s*Business phones after\s*none/,
    /Home phones before\s*"\+1 212 555 0101"\s*Home phones after\s*"\+1 212 555 0101", "\+1 212 555 0199"/,
    /Mobile phone before\s*"\+1 212 555 0102"\s*Mobile phone after\s*"\+1 212 555 0198"/,
    /Business address before\s*street "1 Old Street", city "Old Town", state "NY".*Business address after\s*street "2 New Street", city "Old Town", postal code "10001"/s,
    /Notes before\s*old note\nsecond line/,
    /Notes after\s*new note/,
  ]) {
    expect(card.text()).toMatch(line);
  }
  expect(card.live()).toEqual(['Change', "Don't"]);
  expect(changes()).toEqual([]);
  await card.press('Change');
  expect(changes()).toEqual([
    {
      what: 'PATCH /me/contacts/anna',
      body: {
        displayName: 'Sample anna',
        companyName: 'new company',
        jobTitle: null,
        mobilePhone: '+1 212 555 0198',
        emailAddresses: [{ name: 'new@sample.test', address: 'new@sample.test' }, mailOf('anna.home')],
        businessPhones: [],
        homePhones: ['+1 212 555 0101', '+1 212 555 0199'],
        businessAddress: { street: '2 New Street', city: 'Old Town', state: null, postalCode: '10001', countryOrRegion: 'USA' },
        personalNotes: 'new note',
      },
    },
  ]);
  expect(h.calls.find(({ method }) => method === 'PATCH')?.headers.get('if-match')).toBe(version);
  expect(card.text()).toMatch(/^Contact changed, /);
  expect(card.text()).not.toContain('does not show it');
  expect(card.told).toEqual([expect.stringMatching(/^The person pressed Change on the card\. /)]);
  expect(card.told[0]).not.toMatch(/old |new |anna|555/i);
  expect(auditRows(h).at(-1)).toMatchObject({ tool: 'cec_card_press', outcome: 'done', approval: 'card', itemIds: ['anna'] });
  expect(JSON.stringify(auditRows(h))).not.toMatch(/company|Sample anna|new note|555/);
});

test('T-Q10: another name is shown as old and new, and one that is not given stays as it is', async () => {
  const { change, open, changes } = await connectedContacts([fullContact()]);
  const first = await open(await change({ last_name: 'Other' }));
  expect(first.text()).toMatch(/Last name before\s*"anna"\s*Last name after\s*"Other"/);
  expect(first.text()).toMatch(/Contact\s*"Sample anna"/);
  await first.press('Change');
  expect(changes().at(-1)?.body).toEqual({ displayName: 'Sample anna', surname: 'Other' });
  const second = await open(await change({ display_name: 'Anna Other' }));
  expect(second.text()).toMatch(/Name before\s*"Sample anna"\s*Name after\s*"Anna Other"/);
  await second.press('Change');
  expect(changes().at(-1)?.body).toEqual({ displayName: 'Anna Other' });
});

test("T-Q10: Don't, a card left alone, and a contact that changed since the card change nothing", async () => {
  vi.spyOn(console, 'error').mockImplementation(() => undefined);
  const { contacts, h, change, open, changes } = await connectedContacts([fullContact()]);
  const kept = await open(await change(WISH));
  await kept.press("Don't");
  expect(kept.text()).toMatch(/^Nothing was changed, /);
  expect(kept.live()).toEqual([]);
  // Also a field that the card did not name.
  for (const fields of [{ companyName: 'their company' }, { mobilePhone: null }, { personalNotes: 'their note' }, { nickName: 'theirs' }]) {
    const late = await open(await change(WISH));
    changeContact(contacts[0] ?? {}, fields);
    await late.press('Change');
    expect(late.text(), JSON.stringify(fields)).toMatch(/^Nothing was changed, /);
    expect(auditRows(h).at(-1)).toMatchObject({ outcome: 'refused-code' });
  }
  await open(await change({ company: 'left alone' }));
  expect(changes()).toEqual([]);
});

test('T-Q10: a contact that changes between the look at the press and the change is left as it is', async () => {
  vi.spyOn(console, 'error').mockImplementation(() => undefined);
  const contact = fullContact();
  const { change, open } = await connectedContacts([contact], {
    graph: ({ method }) => {
      if (method === 'PATCH') changeContact(contact, { companyName: 'their company' });
      return undefined;
    },
  });
  const card = await open(await change(WISH));
  await card.press('Change');
  expect(card.text()).toMatch(/^Nothing was changed, .*changed in the meantime/s);
  expect(contact.companyName).toBe('their company');
});

test('T-Q10: what cannot be shown or changed is refused, and nothing is named to Claude', async () => {
  for (const [fields, args, why] of [
    [{}, { company: 'old company' }, /like that already/],
    [{}, { emails: [{ old: 'zz@sample.test', new: 'b@sample.test' }] }, /Entry 1 of "emails" .*not on the contact/],
    [{}, { emails: [{ new: 'zz1@sample.test' }, { old: 'zz@sample.test' }] }, /Entry 2 of "emails"/],
    [{}, { emails: [{ old: 'anna@sample.test', new: 'anna.home@sample.test' }] }, /Entry 1 of "emails" .*there already/],
    [{}, { emails: [{ new: 'b@sample.test' }, { new: 'c@sample.test' }] }, /at most 3 in "emails"/],
    [{ companyName: undefined }, { company: 'zz' }, /does not say what is in "company"/],
    [{ emailAddresses: undefined }, { emails: [{ new: 'zz@sample.test' }] }, /does not say what is in "emails"/],
    [{ personalNotes: undefined, homeAddress: 7 }, { notes: 'zz', home_address: { city: 'zz' } }, /"home_address", "notes"/],
  ] as const) {
    const { change, changes } = await connectedContacts([fullContact(fields)]);
    const given = await change(args);
    expect(given.isError, String(why)).toBe(true);
    expect(textOf(given)).toMatch(why);
    expect(textOf(given)).toMatch(/Nothing was done\.$/);
    expect(textOf(given)).not.toMatch(/zz|old company|sample\.test/);
    expect(keyOf(given)).toBe('no-key');
    expect(changes()).toEqual([]);
  }
});

test('T-Q10: arguments that are not right, and an app without cards, are refused before Microsoft is asked', async () => {
  const { h, token, change } = await connectedContacts([fullContact()]);
  for (const args of [
    {},
    { contact_id: '../zz', company: 'x' },
    { contact_id: undefined, company: 'x' },
    { company: 'zz\nzz' },
    { company: 7 },
    { emails: 'zz' },
    { emails: [] },
    { emails: [{}] },
    { emails: ['zz@sample.test'] },
    { emails: [{ new: 'zz' }] },
    { emails: [{ old: 'a@sample.test', zz: 1 }] },
    { mobile_phone: 'zz' },
    { business_phones: [{ new: 'zz' }] },
    { home_address: {} },
    { home_address: 'zz' },
    { home_address: { zz: 'x' } },
    { notes: 'z'.repeat(20_001) },
    { birthday: 'zz' },
  ]) {
    const given = await change(args);
    expect(given.isError, JSON.stringify(args)).toBe(true);
    expect(textOf(given)).toMatch(/Nothing was done\.$/);
    expect(textOf(given)).not.toContain('zz');
  }
  expect(h.calls).toEqual([]);
  // An app without the card gets the page.
  expect((await callTool(h, token, 'cec_change_contact', { alias: 'work', contact_id: 'anna', ...WISH })).text).toContain('/approvals/');
  expect(changesAt(h)).toEqual([]);
});

test('T-Q10: hostile words in a contact are text on the card, and what Microsoft does not take or show is told', async () => {
  const errors = vi.spyOn(console, 'error').mockImplementation(() => undefined);
  const code = '<img src=x onerror=alert(1)>"\u202e';
  const hostile = await connectedContacts([fullContact({ displayName: code, companyName: code, personalNotes: code })]);
  const shown = await hostile.open(await hostile.change({ company: 'x', notes: '' }));
  expect(shown.text()).toContain('<img src=x onerror=alert(1)>\\"[U+202E]');
  expect(shown.main.all('img')).toEqual([]);
  for (const [status, title, told] of [
    [400, /^Nothing was changed, /, /did not take.*Nothing was done/],
    [503, /^Not finished, .*Outlook/s, /may or may not/],
    [200, /^Contact changed, .*does not show it as asked/s, /does not show it as asked/],
  ] as const) {
    const { h, change, open, changes } = await connectedContacts([fullContact()], {
      graph: ({ method }) => (method === 'PATCH' ? Response.json(status === 200 ? fullContact() : { error: { message: 'zz' } }, { status }) : undefined),
    });
    const card = await open(await change(WISH));
    await card.press('Change');
    expect(card.text()).toMatch(title);
    expect(card.told[0]).toMatch(told);
    expect(changes()).toHaveLength(1);
    expect(JSON.stringify([errors.mock.calls, auditRows(h)])).not.toMatch(/zz|company|sample\.test/i);
  }
});

test('T-Q10: an address that is written in another form than usual is found, whatever its letters, and can be changed or taken out', async () => {
  const odd = { name: 'Sample josé', address: 'José1985@sample.test' };
  for (const [swap, after] of [
    [{ old: 'josé1985@sample.test' }, [mailOf('anna')]],
    [{ old: 'JOSÉ1985@sample.test', new: 'new@sample.test' }, [mailOf('anna'), { ...odd, address: 'new@sample.test' }]],
  ] as const) {
    const { change, open, changes } = await connectedContacts([fullContact({ emailAddresses: [mailOf('anna'), odd] })]);
    const card = await open(await change({ emails: [swap] }));
    await card.press('Change');
    expect(changes().map(({ body }) => body.emailAddresses)).toEqual([after]);
    expect(card.text()).not.toContain('does not show it');
  }
});

test('T-Q10: an address that comes back without the name it had is told, and one that is given a name is not', async () => {
  for (const [name, isTold] of [[null, true], ['Sample anna', false]] as const) {
    const emailAddresses = [{ ...mailOf('anna'), name }, mailOf('anna.home'), { name: 'made by Microsoft', address: 'new@sample.test' }];
    const { change, open } = await connectedContacts([fullContact()], {
      graph: ({ method }) => (method === 'PATCH' ? Response.json(fullContact({ emailAddresses })) : undefined),
    });
    const card = await open(await change({ emails: [{ new: 'new@sample.test' }] }));
    await card.press('Change');
    expect(card.text().includes('does not show it as asked'), String(name)).toBe(isTold);
  }
});
