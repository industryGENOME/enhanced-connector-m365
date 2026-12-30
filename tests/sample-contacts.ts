import { GRAPH, type HarnessOptions, type OutboundCall } from './helpers.js';
import { callCard, cardOf, cardPage, openCard, type Answer, type CallTool } from './sample-card.js';
import { connectedMail } from './sample-mail.js';
import { callTool } from './sample-tools.js';

type Fields = Record<string, unknown>;

/** A contact as Microsoft gives it. */
export const sampleContact = (id: string, fields: Fields = {}): Fields => ({
  '@odata.etag': `W/"${id}-1"`,
  id,
  displayName: `Sample ${id}`,
  givenName: 'Sample',
  middleName: null,
  surname: id,
  nickName: null,
  companyName: null,
  department: null,
  jobTitle: null,
  officeLocation: null,
  profession: null,
  manager: null,
  assistantName: null,
  spouseName: null,
  businessHomePage: null,
  emailAddresses: [],
  businessPhones: [],
  homePhones: [],
  mobilePhone: null,
  businessAddress: {},
  homeAddress: {},
  otherAddress: {},
  personalNotes: '',
  ...fields,
});

export const mailOf = (name: string) => ({ name: `Sample ${name}`, address: `${name}@sample.test` });

/** One with something in every kind of field that a tool can add to. */
export const fullContact = (fields: Fields = {}) =>
  sampleContact('anna', {
    companyName: 'old company',
    jobTitle: 'old title',
    emailAddresses: [mailOf('anna'), mailOf('anna.home')],
    businessPhones: ['+1 212 555 0100'],
    homePhones: ['+1 212 555 0101'],
    mobilePhone: '+1 212 555 0102',
    businessAddress: { street: '1 Old Street', city: 'Old Town', state: 'NY', postalCode: '10001', countryOrRegion: 'USA' },
    personalNotes: 'old note\r\nsecond line',
    ...fields,
  });

/** Changes one as somebody else would, so that Microsoft gives it another version. */
export function changeContact(contact: Fields, fields: Fields) {
  const version = Number(/-(\d+)"$/.exec(String(contact['@odata.etag']))?.[1] ?? 0) + 1;
  Object.assign(contact, fields, { '@odata.etag': `W/"${String(contact.id)}-${version}"` });
}

const PAGE = 'sample-page';

/** Microsoft's contacts, in pages of at most `perPage`. A change is made only at the version it names. */
function sampleContacts(contacts: Fields[], perPage: number) {
  return ({ method, url, body, headers }: OutboundCall): Response | undefined => {
    const { pathname, searchParams } = new URL(url);
    const path = /\/me\/contacts(?:\/([^/]+))?$/.exec(pathname);
    if (!path) return undefined;
    const id = path[1];
    if (id !== undefined) {
      const found = contacts.find((contact) => contact.id === decodeURIComponent(id));
      if (!found) return Response.json({ error: { code: 'ErrorItemNotFound' } }, { status: 404 });
      if (method === 'GET') return Response.json(found);
      if (method !== 'PATCH') return undefined;
      const version = headers.get('if-match');
      if (version !== null && version !== found['@odata.etag']) return Response.json({ error: { code: 'ErrorIrresolvableConflict' } }, { status: 412 });
      changeContact(found, JSON.parse(body) as Fields);
      return Response.json(found);
    }
    if (method === 'POST') {
      const made = sampleContact(`new-${contacts.length + 1}`, JSON.parse(body) as Fields);
      contacts.push(made);
      return Response.json(made, { status: 201 });
    }
    const address = /address eq '(.*)'\)$/.exec(searchParams.get('$filter') ?? '')?.[1]?.replaceAll("''", "'");
    const has = ({ emailAddresses }: Fields) => (emailAddresses as { address: string }[]).some((each) => each.address === address);
    const all = address === undefined ? contacts : contacts.filter(has);
    const from = Number(searchParams.get(PAGE) ?? 0);
    const to = from + Math.min(perPage, Number(searchParams.get('$top') ?? 10));
    const next = new URL(url);
    next.searchParams.set(PAGE, String(to));
    return Response.json({ value: all.slice(from, to), ...(to < all.length ? { '@odata.nextLink': next.href } : {}) });
  };
}

/** Claude connected with the contact tools on, for a client that shows the card. */
export async function connectedContacts(contacts: Fields[] = [], { perPage = 1000, graph, ...options }: HarnessOptions & { perPage?: number } = {}) {
  const stub = sampleContacts(contacts, perPage);
  const mail = await connectedMail({
    sendEnabled: false,
    approvalBoxEnabled: true,
    approvalCardEnabled: true,
    contactsEnabled: true,
    workName: 'owner@sample.test',
    graph: (call) => graph?.(call) ?? stub(call),
    ...options,
  });
  const { h, token } = mail;
  const call: CallTool = (name, args) => callCard(h, token, name, args);
  const html = await cardPage(h, token);
  const asked = () => h.calls.filter(({ url }) => url.startsWith(GRAPH));
  return {
    ...mail,
    ...cardOf(h, token),
    contacts,
    asked,
    find: (args: Fields = {}) => callTool(h, token, 'cec_find_contacts', { alias: 'work', words: 'sample', ...args }),
    save: (args: Fields = {}) => callTool(h, token, 'cec_save_contact', { alias: 'work', ...args }),
    change: (args: Fields = {}) => callCard(h, token, 'cec_change_contact', { alias: 'work', contact_id: 'anna', ...args }),
    open: (prepared: Answer) => openCard(html, prepared, call),
    /** Everything that was asked of Microsoft besides looking. */
    changes: () =>
      asked()
        .filter(({ method }) => method !== 'GET')
        .map(({ method, url, body }) => ({ what: `${method} ${url.slice(GRAPH.length)}`, body: JSON.parse(body) as Fields })),
  };
}
