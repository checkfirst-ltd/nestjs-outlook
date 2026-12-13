/**
 * Re-exports of Microsoft Graph types used throughout the application
 * This provides a single import point for all Microsoft Graph types,
 * which makes it easier to maintain and allows for future extensions
 */

// Re-export types from Microsoft Graph
export type {
  // Calendar related types
  Event,
  Calendar,
  ItemBody,
  DateTimeTimeZone,
  Attendee,
  EmailAddress,
  Location,

  // Email related types
  Message,

  // Webhook related types
  Subscription,
  ChangeNotification,
  ChangeType
} from '@microsoft/microsoft-graph-types';

/**
 * Extended Event type that includes transactionId property
 * The transactionId maps to the iCalUId property in Microsoft Graph
 */
export interface EventWithTransactionId extends Event {
  transactionId?: string;
}

/**
 * Represents a single request in a Microsoft Graph batch operation
 */
export interface BatchRequest {
  id: string;
  method: string;
  url: string;
  body?: unknown;
  headers?: Record<string, string>;
}

/**
 * Represents a single response in a Microsoft Graph batch operation
 */
export interface BatchResponse<T = unknown> {
  id: string;
  status: number;
  /** The item's own headers, e.g. `Retry-After` on a throttled (429) item. */
  headers?: Record<string, string>;
  body: T;
}

/**
 * Represents the payload for a Microsoft Graph batch request
 */
export interface BatchRequestPayload {
  requests: BatchRequest[];
}

/**
 * Represents the response from a Microsoft Graph batch request
 */
export interface BatchResponsePayload<T = unknown> {
  responses: BatchResponse<T>[];
}

/**
 * Microsoft Graph API error structure
 * @see https://learn.microsoft.com/en-us/graph/errors
 */
export interface GraphApiError {
  error: {
    code: string;
    message: string;
    innerError?: {
      date?: string;
      'request-id'?: string;
      'client-request-id'?: string;
    };
  };
} 