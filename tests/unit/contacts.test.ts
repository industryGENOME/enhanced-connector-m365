import { afterEach, expect, test, vi } from 'vitest';
import type { OutboundCall } from '../helpers.js';
import { callCard } from '../sample-card.js';
import { changeContact, connectedContacts, fullContact, mailOf, sampleContact } from '../sample-contacts.js';
import { ownPart, wrapped } from '../sample-reading.js';
import { auditRows } from '../sample-tools.js';

afterEach(() => {
  vi.restoreAllMocks();
});

const isLook = ({ method, url }: OutboundCall) => method === 'GET' && url.includes('/me/contacts/anna');
const scopesOf = (calls: OutboundCall[]) =>
  new Set(calls.filter(({ url }) => url.includes('/oauth2/v2.0/token')).map(({ body }) => new URLSearchParams(body).get('scope')));

test('P4-1: contacts are found by name, company or address, whatever the letters, and given wrapped', async () => {
  const { h, find, asked } = await connectedContacts([
    fullContact(),
    sampleContact('ben', { displayName: 'Bén Müller', companyName: 'Other Works', emailAddresses: [mailOf('ben')] }),
    sampleContact('carl', { personalNotes: 'anna, Other Works' }),
  ]);
  const { text, isError } = await find({ words: 'OLD anna' });
  expect(isError).toBe(false);
  expect(ownPart(text)).toMatch(/^1 contact found in "work"/);
  expect(wrapped(text).split('\n')).toEqual([
    '1. Sample anna',
    'Company: old company',
    'Job title: old title',
    'Email addresses: Sample anna <anna@sample.test>, Sample anna.home <anna.home@sample.test>',
    'Business phones: +1 212 555 0100',
    'Home phones: +1 212 555 0101',
    'Mobile phone: +1 212 555 0102',
    'Business address: street "1 Old Street", city "Old Town", state "NY", postal code "10001", country "USA"',
    'Notes: old note',
    '  second line',
    'Contact ID: anna',
  ]);
  for (const words of ['ben muller', 'other works', 'BEN@sample.test']) expect(wrapped((await find({ words })).text), words).toMatch(/^1\. Bén Müller\n/);
  expect((await find({ words: 'zznobody' })).text).toMatch(/^No contact found/);
  expect(asked().every(({ method }) => method === 'GET')).toBe(true);
  expect([...scopesOf(h.calls)]).toEqual(['https://graph.microsoft.com/Contacts.ReadWrite offline_access']);
  const row = auditRows(h).find(({ tool }) => tool === 'cec_find_contacts');
  expect(row).toMatchObject({ outcome: 'done', itemIds: ['anna'] });
  expect(JSON.stringify(auditRows(h))).not.toMatch(/old company|Sample anna|zznobody|Müller/);
});

test('P4-1: it goes through 2,000 contacts, whatever the size of a page, and says when there are more or not all are given', async () => {
  const many = Array.from({ length: 2001 }, (_, index) => sampleContact(`c${index}`));
  for (const [count, perPage, says] of [
    [2000, 1000, false],
    [2001, 1000, true],
    [2000, 100, false],
    [2001, 100, true],
  ] as const) {
    const { find, h } = await connectedContacts(many.slice(0, count), { perPage });
    const { text, isError } = await find({ words: 'c1999', count: 50 });
    expect(isError).toBe(false);
    expect(wrapped(text)).toContain('Contact ID: c1999');
    expect(ownPart(text)?.includes('There are more contacts'), `${count} in pages of ${perPage}`).toBe(says);
    expect(h.limit.refused).toBe(0);
  }
  const { find } = await connectedContacts(many.slice(0, 60));
  const all = await find({ count: 50 });
  expect(wrapped(all.text).match(/Contact ID: /g)).toHaveLength(50);
  expect(ownPart(all.text)).toContain('60 were found');
  // Pages so small that 2,000 would take far too many requests: it stops, and says so.
  const small = await connectedContacts(many, { perPage: 10 });
  expect(ownPart((await small.find({ words: 'c1' })).text)).toContain('There are more contacts');
  expect(small.asked().length).toBeLessThanOrEqual(40);
});

test('P4-1: long notes are cut and say so, and one answer stays within its size', async () => {
  const long = { personalNotes: 'n'.repeat(30_000), companyName: 'x'.repeat(900) };
  const { find } = await connectedContacts(Array.from({ length: 50 }, (_, index) => sampleContact(`c${index}`, long)));
  const { text } = await find({ count: 50 });
  expect(text.length).toBeLessThan(22_000);
  expect(wrapped(text)).toContain('(cut)');
  expect(ownPart(text)).toContain('50 were found');
});

test('T-Q9: a new contact is made at once, with what was given alone', async () => {
  const { h, token, save, changes } = await connectedContacts();
  const { text, isError } = await save({
    first_name: 'Anna',
    last_name: 'Sample',
    company: 'new company',
    job_title: 'new title',
    emails: ['anna@sample.test'],
    business_phones: ['+1 212 555 0100'],
    mobile_phone: '+1 212 555 0102',
    home_address: { street: '1 New Street', city: 'New Town' },
    note: 'new note',
  });
  expect(isError, text).toBe(false);
  expect(ownPart(text)).toBe('From: owner@sample.test (work)\nThe contact is in the contacts of "work".');
  expect(wrapped(text)).toBe('Contact ID: new-1');
  expect(changes()).toEqual([
    {
      what: 'POST /me/contacts',
      body: {
        displayName: 'Anna Sample',
        givenName: 'Anna',
        surname: 'Sample',
        companyName: 'new company',
        jobTitle: 'new title',
        mobilePhone: '+1 212 555 0102',
        emailAddresses: [{ address: 'anna@sample.test' }],
        businessPhones: ['+1 212 555 0100'],
        homeAddress: { street: '1 New Street', city: 'New Town' },
        personalNotes: 'new note',
      },
    },
  ]);
  expect(auditRows(h).at(-1)).toMatchObject({ tool: 'cec_save_contact', outcome: 'done', approval: 'none', itemIds: ['new-1'] });
  expect(JSON.stringify(auditRows(h))).not.toMatch(/Anna|new company|new note|555/);
  // A client that shows the card gets none for it either.
  const answer = await callCard(h, token, 'cec_save_contact', { alias: 'work', company: 'other company' });
  expect(answer._meta?.['cec/key']).toBeUndefined();
  expect(changes().at(-1)?.body).toEqual({ displayName: 'other company', companyName: 'other company' });
});

test('T-Q9: one that is there already is named, and a second one is made only when Claude says that it is wanted', async () => {
  const { save, changes } = await connectedContacts([fullContact()]);
  const wish = { first_name: 'Other', emails: ['new@sample.test', 'ANNA.home@sample.test'] };
  const { text, isError } = await save(wish);
  expect(isError).toBe(true);
  expect(ownPart(text)).toMatch(/"make_second".*Nothing was done\.$/);
  expect(ownPart(text)).not.toMatch(/Sample anna|sample\.test/);
  expect(wrapped(text)).toMatch(/^1\. Sample anna\n[\s\S]*Contact ID: anna$/);
  expect(changes()).toEqual([]);
  expect((await save({ ...wish, make_second: true })).isError).toBe(false);
  expect(changes()).toHaveLength(1);
});

test('T-Q9: with more contacts than are gone through, Microsoft is asked for the address itself', async () => {
  const many = Array.from({ length: 2001 }, (_, index) => sampleContact(`c${index}`));
  many[2000] = sampleContact('last', { emailAddresses: [{ name: 'x', address: "o'last@sample.test" }] });
  const { save, changes, asked } = await connectedContacts(many);
  const { text } = await save({ company: 'x', emails: ["o'last@sample.test"] });
  expect(new URL(asked().at(-1)?.url ?? '').searchParams.get('$filter')).toBe("emailAddresses/any(a:a/address eq 'o''last@sample.test')");
  expect(text).toContain('"make_second"');
  expect(wrapped(text)).toContain('Contact ID: last');
  expect(changes()).toEqual([]);
});

test('T-Q9: something added to a contact keeps every other address and number, and goes with the whole list', async () => {
  const contact = fullContact({ companyName: null, jobTitle: '' });
  const { save, changes, h } = await connectedContacts([contact]);
  const version = contact['@odata.etag'];
  const { text, isError } = await save({
    contact_id: 'anna',
    company: 'new company',
    emails: ['anna@sample.test', 'third@sample.test'],
    business_phones: ['+1 212 555 0199'],
    home_address: { city: 'New Town' },
    note: 'new note',
  });
  expect(isError, text).toBe(false);
  expect(text).toBe('From: owner@sample.test (work)\nIt is added to the contact in "work". Nothing that was there was replaced.');
  expect(changes()).toEqual([
    {
      what: 'PATCH /me/contacts/anna',
      body: {
        // So that Microsoft makes no other name of the new fields.
        displayName: 'Sample anna',
        companyName: 'new company',
        emailAddresses: [mailOf('anna'), mailOf('anna.home'), { address: 'third@sample.test' }],
        businessPhones: ['+1 212 555 0100', '+1 212 555 0199'],
        homeAddress: { city: 'New Town' },
        personalNotes: 'old note\r\nsecond line\nnew note',
      },
    },
  ]);
  expect(h.calls.find(({ method }) => method === 'PATCH')?.headers.get('if-match')).toBe(version);
  // The same again adds nothing.
  const again = await save({
    contact_id: 'anna',
    company: 'new company',
    emails: ['THIRD@sample.test'],
    business_phones: ['+1 (212) 555-0199'],
    home_address: { city: 'New Town' },
    note: 'new note',
  });
  expect(again.text).toBe('It is like that already, so there is nothing to change. Nothing was done.');
  expect(changes()).toHaveLength(1);
});

test('T-Q9: a field that holds something, or of which Microsoft does not say that it is empty, is left alone, with all of the call', async () => {
  const full = { emailAddresses: [mailOf('a'), mailOf('b'), mailOf('c')], businessPhones: ['1', '2'] };
  for (const [fields, args, why] of [
    [{}, { company: 'zz' }, /"company"/],
    [{}, { job_title: 'zz' }, /"job_title"/],
    [{}, { mobile_phone: '+1 999' }, /"mobile_phone"/],
    [{}, { business_address: { city: 'zz' } }, /"business_address"/],
    [{}, { company: 'zz', mobile_phone: '+1 999', note: 'zz' }, /"company", "mobile_phone"/],
    [{ companyName: ' ' }, { company: 'zz' }, /"company"/],
    [{ companyName: undefined }, { company: 'zz' }, /"company"/],
    [{ mobilePhone: 7 }, { mobile_phone: '+1 999' }, /"mobile_phone"/],
    [{ emailAddresses: undefined }, { emails: ['zz@sample.test'] }, /"emails"/],
    [{ homePhones: 'x' }, { home_phones: ['999'] }, /"home_phones"/],
    [{ homeAddress: undefined }, { home_address: { city: 'zz' } }, /"home_address"/],
    [{ personalNotes: undefined }, { note: 'zz' }, /"note"/],
    [full, { emails: ['zz@sample.test'] }, /at most 3 in "emails"/],
    [full, { business_phones: ['999'] }, /at most 2 in "business_phones"/],
  ] as const) {
    const { h, save, changes } = await connectedContacts([fullContact(fields)]);
    const { text, isError } = await save({ contact_id: 'anna', ...args });
    expect(isError, String(why)).toBe(true);
    expect(text).toMatch(why);
    expect(text).toMatch(/cec_change_contact.*Nothing was done\.$/s);
    expect(text).not.toMatch(/zz|\bold\b|999/);
    expect(changes()).toEqual([]);
    expect(auditRows(h).at(-1)).toMatchObject({ tool: 'cec_save_contact', outcome: 'refused-input' });
  }
});

test('T-Q9: a field that is filled between the two looks, or between the last one and the change, is not replaced', async () => {
  const errors = vi.spyOn(console, 'error').mockImplementation(() => undefined);
  for (const [when, sent] of [['second look', 0], ['change', 1]] as const) {
    const contact = fullContact({ companyName: null, jobTitle: null });
    let looks = 0;
    const own = await connectedContacts([contact], {
      graph: (call) => {
        if (isLook(call)) looks += 1;
        const isNow = when === 'change' ? call.method === 'PATCH' : isLook(call) && looks === 2;
        if (isNow) changeContact(contact, { companyName: 'their company', jobTitle: 'their title' });
        return undefined;
      },
    });
    const { text, isError } = await own.save({ contact_id: 'anna', company: 'x', job_title: 'x' });
    expect(isError).toBe(true);
    expect(text).toMatch(when === 'change' ? /changed in the meantime.*Nothing was done\.$/ : /cec_change_contact.*Nothing was done\.$/);
    expect(own.changes()).toHaveLength(sent);
    expect(contact.companyName).toBe('their company');
  }
  expect(JSON.stringify(errors.mock.calls)).toMatch(/holds something/);
  expect(JSON.stringify(errors.mock.calls)).not.toMatch(/their|anna|sample/i);
});

test('T-Q9: a change that Microsoft does not show as asked is told, and one that may be made is not tried again', async () => {
  const errors = vi.spyOn(console, 'error').mockImplementation(() => undefined);
  const lost = await connectedContacts([fullContact()], {
    graph: ({ method }) => (method === 'PATCH' ? Response.json(fullContact({ emailAddresses: [mailOf('third')] })) : undefined),
  });
  const { text, isError } = await lost.save({ contact_id: 'anna', emails: ['third@sample.test'] });
  expect(isError).toBe(false);
  expect(text).toContain('does not show it as asked');
  expect(text).not.toContain('Nothing that was there was replaced');
  for (const [status, why] of [
    [503, /may or may not/],
    [400, /Nothing was done\.$/],
    [429, /Microsoft was busy.*Nothing was done/],
  ] as const) {
    const failing = await connectedContacts([fullContact()], {
      graph: ({ method }) => (method === 'GET' ? undefined : Response.json({ error: { message: 'zz words' } }, { status })),
    });
    for (const args of [{ contact_id: 'anna', note: 'zz' }, { company: 'zz' }]) {
      const answer = await failing.save(args);
      expect(answer.isError).toBe(true);
      expect(answer.text).toMatch(why);
    }
    expect(failing.changes()).toHaveLength(2);
    expect(JSON.stringify([errors.mock.calls, auditRows(failing.h)])).not.toMatch(/zz|sample/i);
  }
});

test('P4-1: arguments that are not right are refused before Microsoft is asked, and so are a read-only and a personal account', async () => {
  const { h, find, save, setReadOnly } = await connectedContacts([fullContact()]);
  const id = { contact_id: 'anna' };
  for (const args of [
    {},
    { note: 'zz' },
    { emails: ['zz@sample.test'] },
    id,
    { ...id, first_name: 'zz' },
    { ...id, display_name: 'zz' },
    { ...id, make_second: true, note: 'zz' },
    { contact_id: '../zz', note: 'zz' },
    { ...id, company: '' },
    { ...id, company: 'zz\nzz' },
    { ...id, company: 'z'.repeat(256) },
    { ...id, note: ' ' },
    { ...id, note: 'z'.repeat(20_001) },
    { ...id, emails: ['zz'] },
    { ...id, emails: [] },
    { ...id, emails: ['zz@sample.test', 'ZZ@sample.test'] },
    { ...id, emails: ['a@sample.test', 'b@sample.test', 'c@sample.test', 'd@sample.test'] },
    { ...id, business_phones: ['zz'] },
    { ...id, business_phones: ['1', '2', '3'] },
    { ...id, mobile_phone: 7 },
    { ...id, home_address: {} },
    { ...id, home_address: { zz: 'x' } },
    { ...id, home_address: { city: '' } },
    { ...id, zzmarker: 1 },
    { company: 'x', make_second: 'zz' },
  ]) {
    const { text, isError } = await save(args);
    expect(isError, JSON.stringify(args)).toBe(true);
    expect(text).toMatch(/Nothing was done\.$/);
    expect(text).not.toContain('zz');
  }
  for (const args of [{ words: undefined }, { words: ' ' }, { words: '!' }, { words: 'z'.repeat(501) }, { count: 51 }, { count: 0 }, { zzmarker: 1 }]) {
    expect((await find(args)).text, JSON.stringify(args)).toMatch(/Nothing was done\.$/);
  }
  await setReadOnly('personal', 'off');
  for (const answer of [await find({ alias: 'personal' }), await save({ alias: 'personal', company: 'x' })]) {
    expect(answer).toEqual({ text: 'The contact tools are for work accounts only. Nothing was done.', isError: true });
  }
  await setReadOnly('work', 'on');
  expect((await save({ company: 'x' })).text).toContain('"work" is read-only.');
  expect(h.calls).toEqual([]);
  expect((await find({ words: 'anna' })).isError).toBe(false);
});

test('P4-1: an ID that is not there is told', async () => {
  const { save, changes } = await connectedContacts();
  expect((await save({ contact_id: 'anna', note: 'x' })).text).toBe('There is no contact with this ID in "work". Nothing was done.');
  expect(changes()).toEqual([]);
});
