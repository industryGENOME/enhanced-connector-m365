import type { Signature, TextSignature } from './signature.js';

/** One of the signatures of an account, as it is stored. */
export interface SavedSignature {
  name: string;
  /** Of exactly one, where there is any. */
  isDefault: boolean;
  /** Text and links for one that was typed on the page of the mail build. */
  content: Signature | TextSignature;
  /** Of a promotional one, never of the default: on these days it goes out by itself. */
  days?: Days;
}

/** A first and a last day, both included, such as 2026-12-24, in the time zone of the browser they were saved from. */
export interface Days {
  first: string;
  last: string;
  zone: string;
}

/** What the one signature of the mail build is called from now on. */
export const DEFAULT_NAME = 'Default';
/** What Claude and the card call an email without a signature. */
export const NONE = 'none';
const MAX_SIGNATURES = 10;
export const MAX_NAME = 60;

const GONE = 'There is no longer a signature with this name.';
const DEFAULT_ALWAYS = 'The default signature cannot have days, because it goes out whenever no other does.';
export const trimmed = (name: string) => name.replace(/\p{Zs}+/gu, ' ').trim();
export const isAlike = (one: string, other: string) => one.normalize('NFKC').toLowerCase() === other.normalize('NFKC').toLowerCase();

const HOUR = 60 * 60 * 1000;
/** Gives the day it is in this time zone. Swedish writes a date as 2026-12-24. */
function clockOf(zone: string): (moment: number) => string {
  const format = new Intl.DateTimeFormat('sv-SE', { timeZone: zone, year: 'numeric', month: '2-digit', day: '2-digit' });
  return (moment) => format.format(moment);
}

export function isOnItsDays({ first, last, zone }: Days): boolean {
  const today = clockOf(zone)(Date.now());
  return first <= today && today <= last;
}

/** The moments at which the first day begins and the last one has ended. */
function momentsOf({ first, last, zone }: Days): [start: number, end: number] {
  const dayAt = clockOf(zone);
  // A day begins somewhere between 14 hours before it does in UTC and 12 hours after that.
  const startOf = (midnight: number) => {
    const day = new Date(midnight).toISOString().slice(0, 10);
    let [before, from] = [midnight - 15 * HOUR, midnight + 13 * HOUR];
    while (from - before > 1) {
      const middle = Math.floor((before + from) / 2);
      if (dayAt(middle) >= day) from = middle;
      else before = middle;
    }
    return from;
  };
  return [startOf(Date.parse(first)), startOf(Date.parse(last) + 24 * HOUR)];
}

/** Compared as moments, because two signatures can be saved from different time zones. */
function overlap(one: Days, other: Days): boolean {
  const [start, end] = momentsOf(one);
  const [otherStart, otherEnd] = momentsOf(other);
  return start < otherEnd && otherStart < end;
}

function problemWithDays({ first, last, zone }: Days): string | undefined {
  const isDay = (day: string) => {
    const time = /^20\d\d-\d\d-\d\d$/.test(day) ? Date.parse(day) : NaN;
    // JavaScript turns a February 30 into a day in March.
    return !Number.isNaN(time) && new Date(time).toISOString().startsWith(day);
  };
  if (!isDay(first) || !isDay(last)) return 'Give both a first and a last day, or leave both empty.';
  if (last < first) return 'The last day is before the first one.';
  try {
    clockOf(zone);
    return undefined;
  } catch {
    return 'The browser did not say which time zone the days are in.';
  }
}

/** The list with one more, or with the one called `replaces` changed. Otherwise why not, in words for the person. */
export function withSignature(
  list: readonly SavedSignature[],
  { name: given, replaces, content, days }: { name: string; replaces?: string; content: SavedSignature['content']; days?: Days },
): SavedSignature[] | string {
  const name = trimmed(given);
  if (!name || [...name].length > MAX_NAME || /[\p{C}\p{Zl}\p{Zp}]/u.test(name)) return `The name must be one line of at most ${MAX_NAME} characters.`;
  // Claude and the card use the word for an email without a signature.
  if (isAlike(name, NONE)) return 'A signature cannot be called "None", because that stands for no signature.';
  const old = list.find((each) => each.name === replaces);
  if (replaces !== undefined && !old) return GONE;
  if (list.some((each) => each !== old && isAlike(each.name, name))) return 'There is already a signature with this name.';
  const isDefault = old ? old.isDefault : list.length === 0;
  const own = days && (days.first || days.last) ? days : undefined;
  if (own) {
    const wrong = isDefault ? `${DEFAULT_ALWAYS} Leave both days empty, or make another signature the default first.` : problemWithDays(own);
    if (wrong !== undefined) return wrong;
    const other = list.find((each) => each !== old && each.days && overlap(each.days, own));
    if (other) return `These days overlap those of "${other.name}". Only one signature can go out by itself on a day.`;
  }
  const saved: SavedSignature = { name, isDefault, content, ...(own ? { days: own } : {}) };
  if (old) return list.map((each) => (each === old ? saved : each));
  if (list.length >= MAX_SIGNATURES) return `An account can have at most ${MAX_SIGNATURES} signatures.`;
  return [...list, saved];
}

export function withDefault(list: readonly SavedSignature[], name: string): SavedSignature[] | string {
  const found = list.find((each) => each.name === name);
  if (!found) return GONE;
  if (found.days) return `${DEFAULT_ALWAYS} Take the days out of this one first.`;
  return list.map((each) => ({ ...each, isDefault: each === found }));
}

/** The default can only go last: which of the others takes its place is for the person to say. */
export function withoutSignature(list: readonly SavedSignature[], name: string): SavedSignature[] | string {
  const old = list.find((each) => each.name === name);
  if (!old) return GONE;
  if (old.isDefault && list.length > 1) return 'This is the default signature. Make another one the default first.';
  return list.filter((each) => each !== old);
}
