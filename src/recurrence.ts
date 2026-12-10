import { PatternedRecurrence, RecurrencePattern, RecurrenceRange } from './schema/types';
import { AppError, ErrorCodes } from './errors';

export type RecurrenceKind = 'daily' | 'weekly' | 'monthly' | 'yearly';

const KINDS: RecurrenceKind[] = ['daily', 'weekly', 'monthly', 'yearly'];

const WEEKDAYS = ['sunday', 'monday', 'tuesday', 'wednesday', 'thursday', 'friday', 'saturday'];
const WEEKDAY_SHORT: Record<string, string> = {
  sun: 'sunday',
  mon: 'monday',
  tue: 'tuesday',
  wed: 'wednesday',
  thu: 'thursday',
  fri: 'friday',
  sat: 'saturday',
};

export interface RecurrenceOptions {
  kind: RecurrenceKind;
  interval?: number;
  days?: string[];
  dayOfMonth?: number;
  startDate?: string;
  endDate?: string;
  count?: number;
}

function isDateString(value: string): boolean {
  return /^\d{4}-\d{2}-\d{2}$/.test(value) && !isNaN(new Date(value).getTime());
}

function weekdayFromDate(dateString: string): string {
  const d = new Date(`${dateString}T00:00:00`);
  return WEEKDAYS[d.getDay()];
}

function parseDays(days: string[]): string[] {
  const result: string[] = [];
  for (const raw of days) {
    const key = raw.trim().toLowerCase();
    const full = WEEKDAY_SHORT[key] || WEEKDAYS.find((d) => d === key);
    if (!full) {
      throw new AppError(ErrorCodes.VALIDATION_ERROR, `invalid weekday: ${raw}`);
    }
    if (!result.includes(full)) result.push(full);
  }
  return result;
}

/**
 * Build a Microsoft Graph patternedRecurrence object from friendly options.
 */
export function buildRecurrence(opts: RecurrenceOptions): PatternedRecurrence {
  if (!KINDS.includes(opts.kind)) {
    throw new AppError(ErrorCodes.VALIDATION_ERROR, `recurrence kind must be one of: ${KINDS.join(', ')}`);
  }

  const interval = opts.interval ?? 1;
  if (!Number.isInteger(interval) || interval < 1) {
    throw new AppError(ErrorCodes.VALIDATION_ERROR, 'recurrence interval must be a positive integer');
  }

  const startDate = opts.startDate || new Date().toISOString().slice(0, 10);
  if (!isDateString(startDate)) {
    throw new AppError(ErrorCodes.VALIDATION_ERROR, 'recurrence start date must be YYYY-MM-DD');
  }

  const pattern: RecurrencePattern = { type: opts.kind, interval };

  switch (opts.kind) {
    case 'daily':
      break;
    case 'weekly': {
      const days = opts.days && opts.days.length > 0 ? parseDays(opts.days) : [weekdayFromDate(startDate)];
      pattern.daysOfWeek = days;
      pattern.firstDayOfWeek = 'sunday';
      break;
    }
    case 'monthly': {
      const dayOfMonth = opts.dayOfMonth ?? Number(startDate.slice(8, 10));
      if (!Number.isInteger(dayOfMonth) || dayOfMonth < 1 || dayOfMonth > 31) {
        throw new AppError(ErrorCodes.VALIDATION_ERROR, 'day-of-month must be between 1 and 31');
      }
      pattern.type = 'absoluteMonthly';
      pattern.dayOfMonth = dayOfMonth;
      break;
    }
    case 'yearly': {
      const dayOfMonth = opts.dayOfMonth ?? Number(startDate.slice(8, 10));
      const month = Number(startDate.slice(5, 7));
      pattern.type = 'absoluteYearly';
      pattern.dayOfMonth = dayOfMonth;
      pattern.month = month;
      break;
    }
  }

  const range: RecurrenceRange = {
    type: 'noEnd',
    startDate,
    recurrenceTimeZone: 'UTC',
  };

  if (opts.endDate) {
    if (!isDateString(opts.endDate)) {
      throw new AppError(ErrorCodes.VALIDATION_ERROR, 'recurrence end date must be YYYY-MM-DD');
    }
    range.type = 'endDate';
    range.endDate = opts.endDate;
  } else if (opts.count) {
    if (!Number.isInteger(opts.count) || opts.count < 1) {
      throw new AppError(ErrorCodes.VALIDATION_ERROR, 'recurrence count must be a positive integer');
    }
    range.type = 'numbered';
    range.numberOfOccurrences = opts.count;
  }

  return { pattern, range };
}