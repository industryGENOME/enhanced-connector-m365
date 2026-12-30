import type { LinkedAccount } from '../accounts/store.js';
import { ToolFailure } from '../tools.js';
import { GraphError, reasonOf, type GraphClient } from './graph.js';

/** GP-09 for a work account; GP-31 for a personal one. The list has none that only reads the settings. */
const SETTINGS_PERMISSIONS = ['MailboxSettings.ReadWrite'];

/** Letters, digits, spaces and the marks in names such as "W. Europe Standard Time" and "Etc/GMT+5": nothing that could end the wish. */
const ZONE = /^[A-Za-z0-9][A-Za-z0-9 ._/()+-]{0,98}$/;

/**
 * The name of the mailbox's own time zone, or undefined where there is no usable one. It never stops what it is for:
 * the times are in UTC then. A pass of its own, so that a refusal of this permission stops nothing either.
 */
export async function timeZoneOf(graph: GraphClient, personId: string, account: LinkedAccount): Promise<string | undefined> {
  try {
    const pass = await graph.passFor(personId, account, SETTINGS_PERMISSIONS, 'Nothing was done.');
    const { value } = (await (await graph.request(pass, 'GET', '/me/mailboxSettings/timeZone')).json()) as { value?: unknown };
    if (typeof value !== 'string' || !ZONE.test(value)) throw new GraphError('Microsoft Graph gave no usable name of a time zone');
    return value;
  } catch (error) {
    console.error(`The time zone of the mailbox was not used: ${error instanceof ToolFailure ? error.reason : reasonOf(error)}`);
    return undefined;
  }
}

/**
 * Microsoft's own names of time zones, without " Standard Time" at the end, and the place that Unicode's list
 * (windowsZones) gives for each. Outlook mostly gives these, and Node knows only places. It is not the whole list: a
 * name that is not here is told in UTC. Not settled.
 */
const PLACES = new Map(
  Object.entries({
    Hawaiian: 'Pacific/Honolulu', Aleutian: 'America/Adak', Alaskan: 'America/Anchorage', Pacific: 'America/Los_Angeles',
    'Pacific Standard Time (Mexico)': 'America/Tijuana', 'US Mountain': 'America/Phoenix', Mountain: 'America/Denver',
    Central: 'America/Chicago', 'Central America': 'America/Guatemala', 'Canada Central': 'America/Regina',
    'Central Standard Time (Mexico)': 'America/Mexico_City', Eastern: 'America/New_York', 'US Eastern': 'America/Indiana/Indianapolis',
    'Eastern Standard Time (Mexico)': 'America/Cancun', Cuba: 'America/Havana', Haiti: 'America/Port-au-Prince',
    'SA Pacific': 'America/Bogota', 'SA Western': 'America/La_Paz', 'SA Eastern': 'America/Cayenne', Atlantic: 'America/Halifax',
    Venezuela: 'America/Caracas', 'Central Brazilian': 'America/Cuiaba', 'Pacific SA': 'America/Santiago', Paraguay: 'America/Asuncion',
    Newfoundland: 'America/St_Johns', 'E. South America': 'America/Sao_Paulo', Argentina: 'America/Buenos_Aires',
    Montevideo: 'America/Montevideo', Bahia: 'America/Bahia', Greenland: 'America/Godthab', Azores: 'Atlantic/Azores',
    'Cape Verde': 'Atlantic/Cape_Verde', GMT: 'Europe/London', Greenwich: 'Atlantic/Reykjavik', Morocco: 'Africa/Casablanca',
    'W. Europe': 'Europe/Berlin', Romance: 'Europe/Paris', 'Central Europe': 'Europe/Budapest', 'Central European': 'Europe/Warsaw',
    'W. Central Africa': 'Africa/Lagos', GTB: 'Europe/Bucharest', 'E. Europe': 'Europe/Chisinau', FLE: 'Europe/Kiev',
    'Middle East': 'Asia/Beirut', Egypt: 'Africa/Cairo', Israel: 'Asia/Jerusalem', Jordan: 'Asia/Amman', Syria: 'Asia/Damascus',
    'South Africa': 'Africa/Johannesburg', Namibia: 'Africa/Windhoek', Libya: 'Africa/Tripoli', Kaliningrad: 'Europe/Kaliningrad',
    Turkey: 'Europe/Istanbul', Russian: 'Europe/Moscow', Belarus: 'Europe/Minsk', Arabic: 'Asia/Baghdad', Arab: 'Asia/Riyadh',
    'E. Africa': 'Africa/Nairobi', Iran: 'Asia/Tehran', Arabian: 'Asia/Dubai', Azerbaijan: 'Asia/Baku', Georgian: 'Asia/Tbilisi',
    Caucasus: 'Asia/Yerevan', Mauritius: 'Indian/Mauritius', Afghanistan: 'Asia/Kabul', 'West Asia': 'Asia/Tashkent',
    Pakistan: 'Asia/Karachi', Ekaterinburg: 'Asia/Yekaterinburg', India: 'Asia/Kolkata', 'Sri Lanka': 'Asia/Colombo', Nepal: 'Asia/Kathmandu',
    Bangladesh: 'Asia/Dhaka', Myanmar: 'Asia/Rangoon', 'SE Asia': 'Asia/Bangkok', China: 'Asia/Shanghai', Singapore: 'Asia/Singapore',
    Taipei: 'Asia/Taipei', 'W. Australia': 'Australia/Perth', Tokyo: 'Asia/Tokyo', Korea: 'Asia/Seoul',
    'Cen. Australia': 'Australia/Adelaide', 'AUS Central': 'Australia/Darwin', 'E. Australia': 'Australia/Brisbane',
    'AUS Eastern': 'Australia/Sydney', Tasmania: 'Australia/Hobart', 'West Pacific': 'Pacific/Port_Moresby', Vladivostok: 'Asia/Vladivostok',
    'Central Pacific': 'Pacific/Guadalcanal', 'New Zealand': 'Pacific/Auckland', Fiji: 'Pacific/Fiji', Tonga: 'Pacific/Tongatapu', Samoa: 'Pacific/Apia',
  }),
);

/** The IANA name for a name that Outlook gives, or undefined where there is none that Node can tell the time in. */
export function ianaOf(name: string): string | undefined {
  const zone = PLACES.get(name) ?? (name.endsWith(' Standard Time') ? PLACES.get(name.slice(0, -' Standard Time'.length)) : undefined) ?? name;
  // Only UTC or a place: Node also takes offsets and short names, which often mean another time in summer.
  if (!/^(?:UTC|[A-Z][A-Za-z_]+(?:\/[A-Z][A-Za-z0-9_+-]*)+)$/.test(zone)) return undefined;
  try {
    new Intl.DateTimeFormat('en-US', { timeZone: zone });
    return zone;
  } catch {
    return undefined;
  }
}

/** The wish that Microsoft gives times in this zone. */
export const inZone = (zone: string) => `outlook.timezone="${zone}"`;

/** The same for the mailbox's own zone, for the time above the earlier message. Undefined where there is none. */
export async function timeZoneWish(graph: GraphClient, personId: string, account: LinkedAccount): Promise<string | undefined> {
  const zone = await timeZoneOf(graph, personId, account);
  return zone === undefined ? undefined : inZone(zone);
}
