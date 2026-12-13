import {
  extractErrorInfo,
  extractExistingEventId,
  isDuplicateTransactionIdError,
  extractRetryAfterSeconds,
  isNonRetryableError,
  retryAfterSecondsFromHeaders,
  retryWithBackoff,
} from './retry.util';
import { duplicateTransactionIdBody } from '../mock/fake-graph-mailbox';

/** Graph SDK shaped error — detail lives on statusCode/code/body, not on .message. */
const graphError = (statusCode: number, code = 'unknownError') =>
  Object.assign(new Error(''), { statusCode, code, body: 'throttled' });

describe('extractErrorInfo', () => {
  it('reads a Graph SDK error from statusCode/code/body rather than .message', () => {
    expect(extractErrorInfo(graphError(429, 'ApplicationThrottled'))).toEqual({
      statusCode: 429,
      code: 'ApplicationThrottled',
      message: 'throttled',
      type: 'graph_api_error',
    });
  });

  it('classifies statusCode -1 as a network error', () => {
    expect(extractErrorInfo(graphError(-1)).type).toBe('network_error');
  });

  it('reads an axios-shaped error', () => {
    const err = {
      response: { status: 503, data: { error: { code: 'ServiceUnavailable', message: 'try later' } } },
    };

    expect(extractErrorInfo(err)).toEqual({
      statusCode: 503,
      code: 'ServiceUnavailable',
      message: 'try later',
      type: 'axios_api_error',
    });
  });
});

describe('duplicate transactionId errors', () => {
  const holder = 'AAkALgAAAAAAHYQDEapmEc2byACqAC-EWg0AJJkdosW_s0W4i4lznQ-ntQAEbw5cqAAA';

  /** What the Graph SDK throws: `body` is the JSON of Graph's error object. */
  const sdkDuplicate = (existingEventId: string | null = holder) =>
    Object.assign(new Error('already used'), {
      statusCode: 400,
      code: 'ErrorDuplicateTransactionId',
      body: JSON.stringify(duplicateTransactionIdBody(existingEventId)),
    });

  it('recognises the Graph SDK error and reads the holder from its body', () => {
    expect(isDuplicateTransactionIdError(sdkDuplicate())).toBe(true);
    expect(extractExistingEventId(sdkDuplicate())).toBe(holder);
  });

  it('recognises the body of a $batch item, { error: {...} }', () => {
    const body = { error: duplicateTransactionIdBody(holder) };

    expect(isDuplicateTransactionIdError(body)).toBe(true);
    expect(extractExistingEventId(body)).toBe(holder);
  });

  it('recognises an axios error', () => {
    const axiosError = { response: { status: 400, data: { error: duplicateTransactionIdBody(holder) } } };

    expect(isDuplicateTransactionIdError(axiosError)).toBe(true);
    expect(extractExistingEventId(axiosError)).toBe(holder);
  });

  it('returns no holder when Graph names none, and ignores other errors', () => {
    expect(extractExistingEventId(sdkDuplicate(null))).toBeNull();
    expect(isDuplicateTransactionIdError(graphError(400, 'ErrorInvalidRequest'))).toBe(false);
    expect(extractExistingEventId(graphError(400, 'ErrorInvalidRequest'))).toBeNull();
    expect(isDuplicateTransactionIdError(new Error('boom'))).toBe(false);
  });

  it('is non-retryable, while other 400s stay retryable as before', () => {
    expect(isNonRetryableError(sdkDuplicate())).toBe(true);
    expect(isNonRetryableError(graphError(400, 'ErrorInvalidRequest'))).toBe(false);
  });
});

describe('Retry-After', () => {
  it('reads the header in any case: axios lowercases it, $batch items keep Retry-After', () => {
    expect(retryAfterSecondsFromHeaders({ 'Retry-After': '12' })).toBe(12);
    expect(retryAfterSecondsFromHeaders({ 'retry-after': '12' })).toBe(12);
    expect(extractRetryAfterSeconds({ response: { status: 429, headers: { 'retry-after': 12 } } })).toBe(12);
  });

  it('waits at least 5 s, and ignores a missing header or an HTTP date', () => {
    expect(retryAfterSecondsFromHeaders({ 'Retry-After': '0' })).toBe(5);
    expect(retryAfterSecondsFromHeaders({ 'Content-Type': 'application/json' })).toBeNull();
    expect(retryAfterSecondsFromHeaders({ 'Retry-After': 'Wed, 21 Oct 2026 07:28:00 GMT' })).toBeNull();
    expect(retryAfterSecondsFromHeaders(undefined)).toBeNull();
  });
});

describe('retryWithBackoff', () => {
  const warn = jest.fn();
  const logger = { warn };

  beforeEach(() => {
    jest.useFakeTimers();
    warn.mockClear();
  });

  afterEach(() => {
    jest.useRealTimers();
  });

  /** Drive an in-flight retryWithBackoff past all of its pending sleeps. */
  const settle = async (promise: Promise<unknown>) => {
    const caught = promise.catch((e: unknown) => e);
    for (let i = 0; i < 20; i++) {
      await Promise.resolve();
      jest.runAllTimers();
    }
    return caught;
  };

  it('makes exactly maxRetries+1 attempts before giving up', async () => {
    const operation = jest.fn().mockRejectedValue(graphError(429));

    await settle(retryWithBackoff(operation, { maxRetries: 2, logger }));

    expect(operation).toHaveBeenCalledTimes(3);
  });

  it('stops immediately on a non-retryable status', async () => {
    const operation = jest.fn().mockRejectedValue(graphError(403));

    await settle(retryWithBackoff(operation, { maxRetries: 10, logger }));

    expect(operation).toHaveBeenCalledTimes(1);
    expect(warn.mock.calls[0][0]).toContain('status=403');
  });

  it('puts the status and code in the message, not only the context object', async () => {
    const operation = jest.fn().mockRejectedValue(graphError(429, 'ApplicationThrottled'));

    await settle(retryWithBackoff(operation, { maxRetries: 1, logger, operationName: 'series fetch' }));

    const messages = warn.mock.calls.map((c: unknown[]) => String(c[0]));

    // A Nest Logger takes a string context as its second argument and drops an
    // object, so anything only present there never reaches the log line.
    expect(messages.some((m) => m.includes('status=429') && m.includes('ApplicationThrottled'))).toBe(true);
    expect(messages.some((m) => m.includes('Max retries (1) exceeded for series fetch'))).toBe(true);
  });

  it('does not retry a duplicate transactionId: the create already happened', async () => {
    const duplicate = Object.assign(new Error('already used'), {
      statusCode: 400,
      code: 'ErrorDuplicateTransactionId',
      body: JSON.stringify(duplicateTransactionIdBody('evt-1')),
    });
    const operation = jest.fn().mockRejectedValue(duplicate);

    await expect(settle(retryWithBackoff(operation, { maxRetries: 7, logger }))).resolves.toBe(duplicate);
    expect(operation).toHaveBeenCalledTimes(1);
    expect(warn.mock.calls[0][0]).toContain('Non-retryable');
  });

  it('returns the value as soon as an attempt succeeds', async () => {
    const operation = jest
      .fn()
      .mockRejectedValueOnce(graphError(503))
      .mockResolvedValue('ok');

    await expect(settle(retryWithBackoff(operation, { maxRetries: 5, logger }))).resolves.toBe('ok');
    expect(operation).toHaveBeenCalledTimes(2);
  });
});
