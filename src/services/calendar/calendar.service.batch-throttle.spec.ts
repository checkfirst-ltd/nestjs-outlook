import { Logger } from '@nestjs/common';
import { Client } from '@microsoft/microsoft-graph-client';
import axios from 'axios';
import { CalendarService } from './calendar.service';
import { FakeGraphMailbox } from '../../mock/fake-graph-mailbox';
import type { Event } from '../../types';

jest.mock('@microsoft/microsoft-graph-client', () => ({ Client: { init: jest.fn() } }));
jest.mock('axios');

/**
 * Repair runs over about 2,700 mailboxes lost 58 to 87 changes each. Graph runs the 20 items of
 * a `$batch` in parallel, which goes past one mailbox's concurrency limit, so some items came
 * back as
 *
 *   429 ApplicationThrottled "Application is over its MailboxConcurrency limit."
 *
 * while the rest succeeded. Those items were reported as failed and never sent again. These
 * tests drive the real CalendarService against a simulated mailbox that throttles chosen items.
 */
describe('CalendarService: batch items that Graph throttles', () => {
  const user = '1708';
  const calendarId = 'calendar-1';
  const start = { dateTime: '2027-01-07T01:00:00', timeZone: 'UTC' };
  const end = { dateTime: '2027-01-07T09:00:00', timeZone: 'UTC' };

  let mailbox: FakeGraphMailbox;
  let rateLimiter: Record<'acquirePermit' | 'releasePermit' | 'recordSuccess' | 'record503Failure' | 'handleRateLimitResponse', jest.Mock>;
  let service: CalendarService;

  const seedEvents = (count: number) =>
    Array.from({ length: count }, (_, n) => mailbox.seed({ subject: `Audit ${n}`, start, end }));

  const updatesFor = (events: Array<Event & { id: string }>) =>
    events.map((e) => ({ eventId: e.id, updates: { subject: `${e.subject} (moved)` } }));

  /** Run a call to completion, letting retry waits elapse in fake time. */
  async function settle<T>(call: Promise<T>): Promise<T> {
    let outcome: { ok: true; value: T } | { ok: false; error: unknown } | undefined;
    void call.then(
      (value) => { outcome = { ok: true, value }; },
      (error: unknown) => { outcome = { ok: false, error }; },
    );
    for (let i = 0; !outcome && i < 600; i++) {
      await jest.advanceTimersByTimeAsync(1_000);
    }
    if (!outcome) throw new Error('call did not settle within 10 minutes of fake time');
    if (!outcome.ok) throw outcome.error;
    return outcome.value;
  }

  beforeEach(() => {
    jest.clearAllMocks();
    jest.useFakeTimers();
    jest.spyOn(Logger.prototype, 'log').mockImplementation(() => undefined);
    jest.spyOn(Logger.prototype, 'warn').mockImplementation(() => undefined);
    jest.spyOn(Logger.prototype, 'error').mockImplementation(() => undefined);
    jest.spyOn(Logger.prototype, 'debug').mockImplementation(() => undefined);

    mailbox = new FakeGraphMailbox();
    (Client.init as jest.Mock).mockImplementation(() => mailbox.sdkClient());
    (axios.post as jest.Mock).mockImplementation((url: string, body: never) => mailbox.axiosPost(url, body));

    rateLimiter = {
      acquirePermit: jest.fn().mockResolvedValue(undefined),
      releasePermit: jest.fn(),
      recordSuccess: jest.fn().mockResolvedValue(undefined),
      record503Failure: jest.fn().mockResolvedValue(undefined),
      handleRateLimitResponse: jest.fn().mockResolvedValue(undefined),
    };

    service = new CalendarService(
      { getUserAccessToken: jest.fn().mockResolvedValue('token') } as never, // microsoftAuthService
      {} as never, // eventEmitter
      {} as never, // microsoftConfig
      {} as never, // deltaLinkRepository
      { findOne: jest.fn().mockResolvedValue(null) } as never, // microsoftUserRepository → delegated /me
      {} as never, // deltaSyncService
      {} as never, // userIdConverter
      {} as never, // subscriptionService
      rateLimiter as never,
      null,
    );
  });

  afterEach(() => {
    jest.useRealTimers();
    jest.restoreAllMocks();
  });

  it('resends only the throttled item and reports its success at its own index', async () => {
    mailbox.answerBatchesInReverse = true;
    const events = seedEvents(4);
    mailbox.throttle('PATCH', events[2].id, 1);

    const results = await settle(service.updateBatchEvents(updatesFor(events), user, calendarId));

    expect(results.map((r) => [r.index, r.success])).toEqual([[0, true], [1, true], [2, true], [3, true]]);
    expect(results[2].event).toMatchObject({ id: events[2].id, subject: 'Audit 2 (moved)' });
    // The resend carries only that item, under the id it had in the first batch.
    expect(axios.post).toHaveBeenCalledTimes(2);
    expect((axios.post as jest.Mock).mock.calls[1][1]).toEqual({
      requests: [expect.objectContaining({ id: '2', method: 'PATCH' })],
    });
    expect(mailbox.count('PATCH', events[2].id)).toBe(2);
  });

  it('gives up on an item still throttled after 3 retries and reports its 429', async () => {
    const events = seedEvents(2);
    mailbox.throttle('PATCH', events[1].id, Number.POSITIVE_INFINITY);

    const results = await settle(service.updateBatchEvents(updatesFor(events), user, calendarId));

    expect(results[0]).toMatchObject({ index: 0, success: true });
    expect(results[1]).toMatchObject({ index: 1, success: false });
    expect(results[1].error).toMatch(/^HTTP 429: .*ApplicationThrottled/);
    // The first attempt and 3 retries.
    expect(mailbox.count('PATCH', events[1].id)).toBe(4);
    expect(mailbox.events.get(events[1].id)?.subject).toBe('Audit 1');
  });

  it.each([
    { wait: 'for the longest Retry-After of the throttled items', retryAfter: ['7', '12'], seconds: 12 },
    { wait: 'at most 30 s, whatever Retry-After asks', retryAfter: ['120'], seconds: 30 },
    { wait: '5 s when no item has a Retry-After', retryAfter: [undefined], seconds: 5 },
  ])('before resending, waits $wait', async ({ retryAfter, seconds }) => {
    const events = seedEvents(retryAfter.length + 1);
    retryAfter.forEach((value, n) => {
      mailbox.throttle('PATCH', events[n].id, 1, { retryAfter: value });
    });

    const call = service.updateBatchEvents(updatesFor(events), user, calendarId);

    await jest.advanceTimersByTimeAsync(seconds * 1000 - 1);
    expect(axios.post).toHaveBeenCalledTimes(1);
    await jest.advanceTimersByTimeAsync(1);
    expect(axios.post).toHaveBeenCalledTimes(2);
    expect((await call).every((r) => r.success)).toBe(true);
  });

  it('waits for a rate-limit permit, and so for an open circuit breaker, before resending', async () => {
    const events = seedEvents(2);
    mailbox.throttle('PATCH', events[0].id, 1);
    let closeBreaker: () => void = () => undefined;
    rateLimiter.acquirePermit.mockImplementationOnce(
      () => new Promise<void>((resolve) => { closeBreaker = resolve; }),
    );

    const call = service.updateBatchEvents(updatesFor(events), user, calendarId);

    await jest.advanceTimersByTimeAsync(60_000);
    expect(axios.post).toHaveBeenCalledTimes(1);
    closeBreaker();
    const results = await settle(call);
    expect(axios.post).toHaveBeenCalledTimes(2);
    expect(results.every((r) => r.success)).toBe(true);
  });

  it('keeps the answers it has when a resend fails as a whole', async () => {
    const events = seedEvents(2);
    mailbox.throttle('PATCH', events[1].id, 1);
    (axios.post as jest.Mock)
      .mockImplementationOnce((url: string, body: never) => mailbox.axiosPost(url, body))
      .mockRejectedValueOnce(
        Object.assign(new Error('Request failed with status code 401'), { response: { status: 401 } }),
      );

    const results = await settle(service.updateBatchEvents(updatesFor(events), user, calendarId));

    expect(results[0]).toMatchObject({ index: 0, success: true });
    expect(results[1]).toMatchObject({ index: 1, success: false });
    expect(results[1].error).toMatch(/^HTTP 429: /);
  });

  it('resends a throttled delete and reports it by its event id', async () => {
    const events = seedEvents(2);
    mailbox.throttle('DELETE', events[0].id, 1);

    const results = await settle(service.deleteBatchEvents(events.map((e) => e.id), user, calendarId));

    expect(results).toEqual([
      { id: events[0].id, success: true },
      { id: events[1].id, success: true },
    ]);
    expect(mailbox.events.size).toBe(0);
  });

  it('creates a throttled item on resend, and adopts one whose throttled create was made', async () => {
    const txn = (n: number) => `calendar-hub-with-app-id:app-1-scheduleai-activity-${n}`;
    // Graph made the first create but throttled its answer, and refused the second outright.
    mailbox.throttle('POST', '/events', 1, { afterWrite: true });
    mailbox.throttle('POST', '/events', 1);
    const events = [1, 2, 3].map((n) => ({ subject: `Appointment ${n}`, start, end, transactionId: txn(n) }));

    const results = await settle(service.createBatchEvents(events, user, calendarId));

    expect(results.map((r) => [r.index, r.success])).toEqual([[0, true], [1, true], [2, true]]);
    expect(results.map((r) => r.event?.transactionId)).toEqual([txn(1), txn(2), txn(3)]);
    expect(results[0]).toMatchObject({ adoptedExisting: true, event: { subject: 'Appointment 1' } });
    expect(results[1].adoptedExisting).toBeUndefined();
    for (const n of [1, 2, 3]) {
      expect(mailbox.eventsWithTransactionId(txn(n))).toHaveLength(1);
    }
    // Three creates, the two throttled ones again, and one PATCH to adopt the first.
    expect(mailbox.count('POST')).toBe(5);
    expect(mailbox.count('PATCH')).toBe(1);
  });
});
