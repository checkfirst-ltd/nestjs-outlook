import { SubscriptionFailureReason } from '../errors/subscription-setup.error';

/**
 * Delay execution for a specified number of milliseconds
 * @param ms - Milliseconds to delay
 * @returns Promise that resolves after the delay
 */
export async function delay(ms: number): Promise<void> {
  return new Promise((resolve) => setTimeout(resolve, ms));
}

/**
 * Check if an error is a Microsoft Graph API error with a specific status code
 * @param error - The error to check
 * @param statusCode - The HTTP status code to match
 * @returns True if the error matches the status code
 */
function isGraphErrorWithStatus(error: unknown, statusCode: number): boolean {
  if (!error || typeof error !== 'object') {
    return false;
  }

  // Check for Microsoft Graph SDK error format
  if ('statusCode' in error && typeof error.statusCode === 'number') {
    return error.statusCode === statusCode;
  }

  // Check for axios error format (error.response.status)
  if ('response' in error && error.response && typeof error.response === 'object') {
    const response = error.response as { status?: number };
    if (typeof response.status === 'number') {
      return response.status === statusCode;
    }
  }

  // Check for nested error in stack array (Microsoft Graph SDK format)
  if ('stack' in error && Array.isArray(error.stack) && error.stack.length > 0) {
    const firstError: unknown = error.stack[0];
    if (firstError && typeof firstError === 'object' && 'statusCode' in firstError) {
      return (firstError.statusCode as number) === statusCode;
    }
  }

  return false;
}

/** Graph's error code when a create reuses a transactionId that already belongs to an event. */
export const DUPLICATE_TRANSACTION_ID_CODE = 'ErrorDuplicateTransactionId';

/** Graph's field, on the duplicate-transactionId error, that names the event already holding it. */
const EXISTING_EVENT_ID_FIELD = '@event.existingEventId';

function asRecord(value: unknown): Record<string, unknown> | null {
  return value && typeof value === 'object' ? (value as Record<string, unknown>) : null;
}

function parseJsonRecord(value: unknown): Record<string, unknown> | null {
  if (typeof value !== 'string') {
    return asRecord(value);
  }
  try {
    return asRecord(JSON.parse(value));
  } catch {
    return null;
  }
}

/**
 * Find Graph's error object (`{ code, message, innererror, ... }`) wherever it travels:
 * - a Graph SDK `GraphError`, which carries `code` and a JSON string of the object in `body`
 * - an axios error, at `response.data.error`
 * - the body of one `$batch` item, `{ error: {...} }`
 */
function readGraphErrorObject(source: unknown): Record<string, unknown> | null {
  const record = asRecord(source);
  if (!record) {
    return null;
  }

  const sdkBody = parseJsonRecord(record.body);
  if (sdkBody) {
    return asRecord(sdkBody.error) ?? sdkBody;
  }

  const axiosError = asRecord(asRecord(asRecord(record.response)?.data)?.error);
  if (axiosError) {
    return axiosError;
  }

  return asRecord(record.error) ?? (typeof record.code === 'string' ? record : null);
}

/**
 * True when Graph refused a create because the transactionId is already used by another event.
 * Accepts a thrown error or the body of a single `$batch` response.
 */
export function isDuplicateTransactionIdError(source: unknown): boolean {
  const record = asRecord(source);
  if (record?.code === DUPLICATE_TRANSACTION_ID_CODE) {
    return true;
  }
  return readGraphErrorObject(source)?.code === DUPLICATE_TRANSACTION_ID_CODE;
}

/**
 * The id of the event that already holds the transactionId, read from a duplicate-transactionId
 * error. Null when the source is not that error or Graph did not name the event.
 */
export function extractExistingEventId(source: unknown): string | null {
  if (!isDuplicateTransactionIdError(source)) {
    return null;
  }
  const existingEventId = readGraphErrorObject(source)?.[EXISTING_EVENT_ID_FIELD];
  return typeof existingEventId === 'string' && existingEventId.length > 0 ? existingEventId : null;
}

/**
 * Check if an error is non-retryable (permanent failure)
 * Non-retryable errors include:
 * - 401 Unauthorized (invalid/expired access token)
 * - 403 Forbidden (insufficient permissions)
 * - 404 Not Found (resource doesn't exist)
 * - 410 Gone (sync state/delta token expired)
 * - 400 ErrorDuplicateTransactionId (the event already exists; resending the same create
 *   can only get the same answer)
 * @param error - The error to check
 * @returns True if the error should not be retried
 */
export function isNonRetryableError(error: unknown): boolean {
  return (
    isGraphErrorWithStatus(error, 401) ||
    isGraphErrorWithStatus(error, 403) ||
    isGraphErrorWithStatus(error, 404) ||
    isGraphErrorWithStatus(error, 410) ||
    isDuplicateTransactionIdError(error)
  );
}

/**
 * Classify a subscription error into a user-facing failure reason.
 * Used to show appropriate error messages in the OAuth callback page.
 */
export function classifySubscriptionError(error: unknown): SubscriptionFailureReason {
  if (isGraphErrorWithStatus(error, 403)) return SubscriptionFailureReason.PERMISSION_DENIED;
  if (isGraphErrorWithStatus(error, 401)) return SubscriptionFailureReason.AUTH_EXPIRED;
  if (isGraphErrorWithStatus(error, 429)) return SubscriptionFailureReason.RATE_LIMITED;
  if (isGraphErrorWithStatus(error, 404)) return SubscriptionFailureReason.NOT_FOUND;
  if (isGraphErrorWithStatus(error, 503) || isServerError(error)) return SubscriptionFailureReason.SERVICE_UNAVAILABLE;
  return SubscriptionFailureReason.UNKNOWN;
}

/**
 * Check if an error is a 410 Gone error (sync state/delta token expired)
 * @param error - The error to check
 * @returns True if the error is a 410 Gone error
 */
export function is410Error(error: unknown): boolean {
  return isGraphErrorWithStatus(error, 410);
}

/**
 * Check if an error is a 429 Rate Limit error
 * @param error - The error to check
 * @returns True if the error is a 429 Rate Limit error
 */
export function is429Error(error: unknown): boolean {
  return isGraphErrorWithStatus(error, 429);
}

/**
 * Check if a 429 is Outlook's per-(app, mailbox) concurrency throttle — "Application is over its
 * MailboxConcurrency limit." This is the app-wide-saturation signal (as opposed to an ordinary
 * per-user rate 429), so the circuit breaker keys off it to shed load fleet-wide.
 */
export function isMailboxConcurrencyError(error: unknown): boolean {
  if (!is429Error(error) || !error || typeof error !== 'object') {
    return false;
  }
  const haystacks: string[] = [];
  const err = error as {
    message?: unknown;
    response?: { data?: { error?: { code?: unknown; message?: unknown } } };
  };
  if (typeof err.message === 'string') haystacks.push(err.message);
  const graphError = err.response?.data?.error;
  if (graphError) {
    if (typeof graphError.code === 'string') haystacks.push(graphError.code);
    if (typeof graphError.message === 'string') haystacks.push(graphError.message);
  }
  return haystacks.some((text) => text.toLowerCase().includes('mailboxconcurrency'));
}

/**
 * Check if an error is a 503 Service Unavailable error
 * @param error - The error to check
 * @returns True if the error is a 503 Service Unavailable error
 */
export function is503Error(error: unknown): boolean {
  return isGraphErrorWithStatus(error, 503);
}

/**
 * Check if an error is a 404 Not Found error
 * @param error - The error to check
 * @returns True if the error is a 404 Not Found error
 */
export function is404Error(error: unknown): boolean {
  return isGraphErrorWithStatus(error, 404);
}

/**
 * Check if an error is a network error (connection timeout, etc.)
 * @param error - The error to check
 * @returns True if the error is a network error
 */
export function isNetworkError(error: unknown): boolean {
  if (!error || typeof error !== 'object') {
    return false;
  }

  // Check for axios error with network error codes
  if ('code' in error) {
    const code = String(error.code);
    return code === 'ECONNABORTED' || code === 'ETIMEDOUT' || code === 'ENOTFOUND' || code === 'ECONNRESET';
  }

  return false;
}

/**
 * Check if an error is a server error (5xx status codes)
 * These are typically retryable as they indicate temporary server issues
 * @param error - The error to check
 * @returns True if the error is a server error (5xx)
 */
export function isServerError(error: unknown): boolean {
  if (!error || typeof error !== 'object') {
    return false;
  }

  // Check for Microsoft Graph SDK error format
  if ('statusCode' in error && typeof error.statusCode === 'number') {
    return error.statusCode >= 500 && error.statusCode < 600;
  }

  // Check for axios error format (error.response.status)
  if ('response' in error && error.response && typeof error.response === 'object') {
    const response = error.response as { status?: number };
    if (typeof response.status === 'number') {
      return response.status >= 500 && response.status < 600;
    }
  }

  // Check for nested error in stack array (Microsoft Graph SDK format)
  if ('stack' in error && Array.isArray(error.stack) && error.stack.length > 0) {
    const firstError: unknown = error.stack[0];
    if (firstError && typeof firstError === 'object' && 'statusCode' in firstError) {
      const statusCode = firstError.statusCode as number;
      return statusCode >= 500 && statusCode < 600;
    }
  }

  return false;
}

/** Microsoft recommends treating `Retry-After: 0` as a real wait, so no Retry-After is shorter. */
const MIN_RETRY_AFTER_SECONDS = 5;

/**
 * Read the Retry-After header, in seconds, from a set of headers. The name is matched in any
 * case: axios lowercases it, while the items of a `$batch` answer keep Graph's `Retry-After`.
 * @param headers - The headers of an axios response or of one `$batch` item
 * @returns Seconds to wait (at least 5), or null when there is no Retry-After in seconds
 */
export function retryAfterSecondsFromHeaders(headers: unknown): number | null {
  const record = asRecord(headers);
  if (!record) {
    return null;
  }

  const name =
    'retry-after' in record
      ? 'retry-after'
      : Object.keys(record).find((key) => key.toLowerCase() === 'retry-after');
  if (name === undefined) {
    return null;
  }

  // Retry-After can be a number of seconds or an HTTP date; only seconds are read.
  const value = record[name];
  const seconds =
    typeof value === 'number' ? value : typeof value === 'string' ? parseInt(value, 10) : NaN;
  return Number.isNaN(seconds) ? null : Math.max(seconds, MIN_RETRY_AFTER_SECONDS);
}

/**
 * Extract Retry-After header value from axios error
 * Microsoft Graph API returns this header on 429 rate limit errors
 * @param error - The error to extract from (must be axios error)
 * @returns Number of seconds to wait, or null if not found
 */
export function extractRetryAfterSeconds(error: unknown): number | null {
  if (!error || typeof error !== 'object') {
    return null;
  }

  // Check if this is an axios error with response headers
  if ('response' in error && error.response && typeof error.response === 'object') {
    return retryAfterSecondsFromHeaders((error.response as { headers?: unknown }).headers);
  }

  return null;
}

/**
 * Retry an operation with exponential backoff
 * @param operation - The async operation to retry
 * @param options - Retry configuration options
 * @param options.maxRetries - Maximum number of retries (default: 3)
 * @param options.retryDelayMs - Base delay in milliseconds (default: 1000)
 * @param options.logger - Optional logger for retry attempts
 * @param options.operationName - Optional name for logging context
 * @returns The result of the operation
 * @throws The last error if all retries are exhausted or if error is non-retryable
 */
export async function retryWithBackoff<T>(
  operation: () => Promise<T>,
  options?: {
    maxRetries?: number;
    retryDelayMs?: number;
    logger?: { warn: (message: string, context?: Record<string, unknown>) => void };
    operationName?: string;
  }
): Promise<T> {
  const maxRetries = options?.maxRetries ?? 3;
  const retryDelayMs = options?.retryDelayMs ?? 1000;
  const logger = options?.logger;
  const operationName = options?.operationName ?? 'operation';

  let lastError: unknown;

  for (let attempt = 0; attempt <= maxRetries; attempt++) {
    try {
      return await operation();
    } catch (error) {
      lastError = error;

      // Extract error details for logging
      const errorDetails = extractErrorInfo(error);

      // The status code and Graph error code go in the MESSAGE, not only in the
      // context object. Nest's Logger.warn(message, context?: string) treats the
      // second argument as a logger context, so a structured object passed there
      // never reaches the log line — which is why these failures showed up in
      // production as a bare operation name with nothing to diagnose.
      const errorSummary =
        `status=${errorDetails.statusCode} code=${errorDetails.code} type=${errorDetails.type}`;

      // Don't retry non-retryable errors (401, 403, 404, 410, duplicate transactionId)
      if (isNonRetryableError(error)) {
        if (logger) {
          logger.warn(
            `[retryWithBackoff] Non-retryable error for ${operationName}, not retrying (${errorSummary})`,
            {
              statusCode: errorDetails.statusCode,
              errorCode: errorDetails.code,
            },
          );
        }
        throw error;
      }

      // If we've exhausted all retries, throw the error
      if (attempt >= maxRetries) {
        if (logger) {
          logger.warn(
            `[retryWithBackoff] Max retries (${maxRetries}) exceeded for ${operationName} (${errorSummary}): ${errorDetails.message}`,
            {
              statusCode: errorDetails.statusCode,
              errorCode: errorDetails.code,
              errorMessage: errorDetails.message,
            },
          );
        }
        throw error;
      }

      // Exponential backoff, but honour Retry-After when Microsoft sent one — it is the
      // authoritative wait on 429/503, and waiting less just earns another throttle. Take the
      // larger of the two so a short Retry-After never shortens our own backoff. This wait is the
      // single source of truth: callers must NOT pre-sleep on Retry-After before re-throwing,
      // or the delay would be applied twice.
      const backoffMs = retryDelayMs * Math.pow(2, attempt);
      const retryAfterSeconds = extractRetryAfterSeconds(error);
      const delayMs =
        retryAfterSeconds !== null ? Math.max(backoffMs, retryAfterSeconds * 1000) : backoffMs;

      if (logger) {
        logger.warn(
          `[retryWithBackoff] Retry ${attempt + 1}/${maxRetries} for ${operationName} after ${delayMs}ms (${errorSummary})`,
          {
            statusCode: errorDetails.statusCode,
            errorCode: errorDetails.code,
            errorType: errorDetails.type,
            delayMs,
            retryAfterSeconds,
          },
        );
      }

      await delay(delayMs);
    }
  }

  // This should never be reached, but TypeScript requires it
  throw lastError;
}

/**
 * Extract error information for logging
 * @param error - The error object
 * @returns Error details
 */
export function extractErrorInfo(error: unknown): {
  statusCode: number | string;
  code: string;
  message: string;
  type: string;
} {
  if (!error || typeof error !== 'object') {
    return {
      statusCode: 'N/A',
      code: 'N/A',
      message: String(error),
      type: 'unknown',
    };
  }

  // Check for Microsoft Graph SDK error format
  if ('statusCode' in error) {
    const statusCode = error.statusCode as number;
    const code = 'code' in error ? String(error.code) : 'N/A';
    const body = 'body' in error ? String(error.body) : 'N/A';

    return {
      statusCode,
      code,
      message: body,
      type: statusCode === -1 ? 'network_error' : 'graph_api_error',
    };
  }

  // Check for axios error format (error.response.status)
  if ('response' in error && error.response && typeof error.response === 'object') {
    const response = error.response as { status?: number; data?: { error?: { code?: string; message?: string } } };
    if (typeof response.status === 'number') {
      const errorData = response.data?.error;
      return {
        statusCode: response.status,
        code: errorData?.code ?? 'N/A',
        message: errorData?.message ?? 'N/A',
        type: 'axios_api_error',
      };
    }
  }

  // Check for nested error in stack array
  if ('stack' in error && Array.isArray(error.stack) && error.stack.length > 0) {
    const firstError: unknown = error.stack[0];
    if (firstError && typeof firstError === 'object') {
      const statusCode: number | string = 'statusCode' in firstError ? (firstError.statusCode as number) : 'N/A';
      const code: string = 'code' in firstError ? String(firstError.code) : 'N/A';
      const body: string = 'body' in firstError ? String(firstError.body) : 'N/A';

      return {
        statusCode,
        code,
        message: body,
        type: typeof statusCode === 'number' && statusCode === -1 ? 'network_error' : 'graph_api_error',
      };
    }
  }

  const errorMessage = error instanceof Error ? error.message : JSON.stringify(error);
  return {
    statusCode: 'N/A',
    code: 'N/A',
    message: errorMessage,
    type: 'generic_error',
  };
}
