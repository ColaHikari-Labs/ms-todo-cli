import { buildRecurrence } from '../src/recurrence';
import { ErrorCodes } from '../src/errors';

describe('buildRecurrence', () => {
  test('builds weekly recurrence defaulting to start-date weekday', () => {
    const r = buildRecurrence({ kind: 'weekly', startDate: '2026-01-05' });
    expect(r.pattern.type).toBe('weekly');
    expect(r.pattern.interval).toBe(1);
    expect(r.pattern.daysOfWeek).toEqual(['monday']);
    expect(r.pattern.firstDayOfWeek).toBe('sunday');
    expect(r.range).toEqual({ type: 'noEnd', startDate: '2026-01-05', recurrenceTimeZone: 'UTC' });
  });

  test('weekly with explicit days and interval', () => {
    const r = buildRecurrence({ kind: 'weekly', interval: 2, days: ['mon', 'fri'], startDate: '2026-01-05' });
    expect(r.pattern.interval).toBe(2);
    expect(r.pattern.daysOfWeek).toEqual(['monday', 'friday']);
  });

  test('monthly uses absoluteMonthly with day-of-month', () => {
    const r = buildRecurrence({ kind: 'monthly', dayOfMonth: 15, startDate: '2026-01-05' });
    expect(r.pattern.type).toBe('absoluteMonthly');
    expect(r.pattern.dayOfMonth).toBe(15);
  });

  test('yearly uses absoluteYearly with month from start date', () => {
    const r = buildRecurrence({ kind: 'yearly', startDate: '2026-03-05' });
    expect(r.pattern.type).toBe('absoluteYearly');
    expect(r.pattern.dayOfMonth).toBe(5);
    expect(r.pattern.month).toBe(3);
  });

  test('supports endDate range', () => {
    const r = buildRecurrence({ kind: 'daily', startDate: '2026-01-01', endDate: '2026-01-31' });
    expect(r.range).toEqual({ type: 'endDate', startDate: '2026-01-01', endDate: '2026-01-31', recurrenceTimeZone: 'UTC' });
  });

  test('supports numbered range', () => {
    const r = buildRecurrence({ kind: 'daily', startDate: '2026-01-01', count: 10 });
    expect(r.range).toEqual({ type: 'numbered', startDate: '2026-01-01', numberOfOccurrences: 10, recurrenceTimeZone: 'UTC' });
  });

  test('rejects invalid kind', () => {
    expect(() => buildRecurrence({ kind: 'hourly' as never })).toThrow(
      expect.objectContaining({ code: ErrorCodes.VALIDATION_ERROR }),
    );
  });

  test('rejects invalid weekday', () => {
    expect(() => buildRecurrence({ kind: 'weekly', days: ['funday'] })).toThrow(
      expect.objectContaining({ code: ErrorCodes.VALIDATION_ERROR }),
    );
  });
});