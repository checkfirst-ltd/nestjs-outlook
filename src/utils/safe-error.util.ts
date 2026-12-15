import axios from 'axios';

const MAX_RESPONSE_LENGTH = 500;

/**
 * One line describing an error, safe to log.
 *
 * Never pass a raw error object to the logger. An AxiosError carries its request
 * config (the Authorization header, and form bodies holding client_secret or
 * refresh_token), and a TypeORM QueryFailedError carries the SQL parameters
 * (tokens, webhook clientState). Host loggers that serialize objects write all
 * of that to their log sink.
 *
 * Keeps the error name and message, plus the HTTP status and the remote error
 * body for an AxiosError: Microsoft's error responses hold codes and trace ids,
 * not credentials.
 */
export function describeError(error: unknown): string {
  if (axios.isAxiosError(error)) {
    const parts = [`${error.name}: ${error.message}`];
    if (error.response) {
      parts.push(`status=${String(error.response.status)}`);
      // undefined at runtime when the response has no body; the lib type says string.
      const body = JSON.stringify(error.response.data) as string | undefined;
      if (body !== undefined) {
        parts.push(`response=${body.slice(0, MAX_RESPONSE_LENGTH)}`);
      }
    }
    return parts.join(', ');
  }
  if (error instanceof Error) {
    return `${error.name}: ${error.message}`;
  }
  return String(error);
}

/**
 * The error's stack trace, for the logger's stack argument. A stack holds the
 * error's name, message and call frames, never the request or query behind it.
 */
export function errorStack(error: unknown): string | undefined {
  return error instanceof Error ? error.stack : undefined;
}
