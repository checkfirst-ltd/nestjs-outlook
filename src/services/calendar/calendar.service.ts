import { Injectable, Logger, Inject, forwardRef, Optional } from "@nestjs/common";
import { EventEmitter2 } from "@nestjs/event-emitter";
import { Client } from "@microsoft/microsoft-graph-client";
import axios from "axios";
import {
  Event,
  Calendar,
  ChangeNotification,
  BatchRequest,
  BatchRequestPayload,
  BatchResponse,
  BatchResponsePayload,
} from "../../types";
import { MicrosoftAuthService } from "../auth/microsoft-auth.service";
import { AppOnlyAuthService } from "../auth/app-only-auth.service";
import { OutlookDeltaLinkRepository } from "../../repositories/outlook-delta-link.repository";
import { OutlookResourceData } from "../../dto/outlook-webhook-notification.dto";
import { MICROSOFT_CONFIG } from "../../constants";
import { MicrosoftOutlookConfig } from "../../interfaces/config/outlook-config.interface";
import { OutlookEventTypes } from "../../enums/event-types.enum";
import { InjectRepository } from "@nestjs/typeorm";
import { MicrosoftUser } from "../../entities/microsoft-user.entity";
import { Repository } from "typeorm";
import { DeltaSyncService } from "../shared/delta-sync.service";
import { UserIdConverterService } from "../shared/user-id-converter.service";
import { ResourceType } from "../../enums/resource-type.enum";
import { MicrosoftSubscriptionService } from "../subscription/microsoft-subscription.service";
import { executeGraphApiCall } from "../../utils/outlook-api-executor.util";
import { GraphRateLimiterService } from "../shared/graph-rate-limiter.service";
import {
  delay,
  extractErrorInfo,
  extractExistingEventId,
  extractRetryAfterSeconds,
  isDuplicateTransactionIdError,
  retryAfterSecondsFromHeaders,
} from "../../utils/retry.util";
import { DuplicateTransactionIdError } from "../../errors/duplicate-transaction-id.error";
import { TtlCache } from "../../utils/ttl-cache.util";
import { describeError, errorStack } from "../../utils/safe-error.util";
import { normalizeAllDayEventTimes } from "../../utils/all-day-event.util";

// Event type constants
const OUTLOOK_EVENT_CREATED = OutlookEventTypes.EVENT_CREATED;
const OUTLOOK_EVENT_UPDATED = OutlookEventTypes.EVENT_UPDATED;
const OUTLOOK_EVENT_DELETED = OutlookEventTypes.EVENT_DELETED;

/**
 * Retry budget for one page of a recurring series' instance expansion.
 *
 * Bounded well below the Graph executor's default because the caller
 * (calendar-hub's drift fix) already retries the whole operation on its next
 * scheduled reconcile. See the call site in getRecurringEventInstances.
 */
const RECURRING_INSTANCE_MAX_RETRIES = 2;

/** Fields read when scanning a calendar view for an event by its transactionId. */
const CALENDAR_VIEW_LOOKUP_FIELDS =
  'id,subject,start,end,isAllDay,showAs,type,changeKey,transactionId';
const CALENDAR_VIEW_PAGE_SIZE = 100;
/** Bounds a transactionId scan; 20 pages is 2,000 events in a window of a few days. */
const CALENDAR_VIEW_MAX_PAGES = 20;
const ONE_DAY_MS = 24 * 60 * 60 * 1000;

/**
 * Rounds of resending the items of a `$batch` that Graph answered 429. Graph runs the items of a
 * batch in parallel, so 20 requests for one mailbox can go past its concurrency limit
 * ("Application is over its MailboxConcurrency limit"): some items are throttled, the rest
 * succeed.
 */
const BATCH_THROTTLE_MAX_RETRIES = 3;
/** Wait before resending throttled items when none of them carries a Retry-After. */
const BATCH_THROTTLE_DEFAULT_WAIT_SECONDS = 5;
/** Longest wait before resending throttled items, whatever their Retry-After asks. */
const BATCH_THROTTLE_MAX_WAIT_SECONDS = 30;

/** Read a time as UTC when it carries no offset, as the payloads this library builds do. */
function parseAsUtc(value: string | Date): Date {
  if (value instanceof Date) {
    return value;
  }
  const hasOffset = /(?:Z|[+-]\d{2}:?\d{2})$/i.test(value.trim());
  return new Date(hasOffset ? value : `${value}Z`);
}

/** A calendar-view window around an event's time, padded a day each side. */
function toPaddedCalendarViewWindow(window: { start: string | Date; end: string | Date }): {
  startDateTime: string;
  endDateTime: string;
} {
  const start = parseAsUtc(window.start).getTime();
  const end = parseAsUtc(window.end).getTime();
  if (Number.isNaN(start) || Number.isNaN(end)) {
    throw new Error(
      `Invalid window for a transactionId lookup: ${String(window.start)}..${String(window.end)}`,
    );
  }
  return {
    startDateTime: new Date(Math.min(start, end) - ONE_DAY_MS).toISOString(),
    endDateTime: new Date(Math.max(start, end) + ONE_DAY_MS).toISOString(),
  };
}

/**
 * The request a `$batch` answer belongs to. Graph may answer the items of a batch in any order,
 * so the answer's id (the request's position, as sent) is the only reliable link.
 */
function batchRequestIndex(response: { id: string }, position: number): number {
  const index = Number.parseInt(response.id, 10);
  return Number.isNaN(index) ? position : index;
}

// Change type mapping
const EVENT_TYPE_TO_CHANGE_TYPE: Record<string, "created" | "updated" | "deleted"> = {
  [OUTLOOK_EVENT_CREATED]: "created",
  [OUTLOOK_EVENT_UPDATED]: "updated",
  [OUTLOOK_EVENT_DELETED]: "deleted",
};

/**
 * Check if an event is newly created based on timestamps
 * An event is considered new if lastModifiedDateTime - createdDateTime <= 1 second
 */
function isNewEvent(change: Event): boolean {
  if (!change.createdDateTime) {
    return true;
  }

  const lastModified = new Date(
    change.lastModifiedDateTime ?? change.createdDateTime
  ).getTime();
  const created = new Date(change.createdDateTime).getTime();

  return lastModified - created <= 1000;
}

/**
 * Detect the event type based on change properties
 */
function detectEventType(change: Event): OutlookEventTypes {
  // Check if the change represents a deletion
  if ((change as { ["@removed"]?: unknown })["@removed"]) {
    return OUTLOOK_EVENT_DELETED;
  }

  // Determine if it's a creation or update based on timestamps
  return isNewEvent(change) ? OUTLOOK_EVENT_CREATED : OUTLOOK_EVENT_UPDATED;
}

@Injectable()
export class CalendarService {
  private readonly logger = new Logger(CalendarService.name);
  // Calendar IDs are immutable per user — cache for an hour.
  private readonly defaultCalendarIdCache = new TtlCache<string, string>(60 * 60 * 1000);

  constructor(
    @Inject(forwardRef(() => MicrosoftAuthService))
    private readonly microsoftAuthService: MicrosoftAuthService,
    private readonly eventEmitter: EventEmitter2,
    @Inject(MICROSOFT_CONFIG)
    private readonly microsoftConfig: MicrosoftOutlookConfig,
    private readonly deltaLinkRepository: OutlookDeltaLinkRepository,
    @InjectRepository(MicrosoftUser)
    private readonly microsoftUserRepository: Repository<MicrosoftUser>,
    private readonly deltaSyncService: DeltaSyncService,
    private readonly userIdConverter: UserIdConverterService,
    private readonly subscriptionService: MicrosoftSubscriptionService,
    private readonly rateLimiter: GraphRateLimiterService,
    @Optional()
    @Inject(forwardRef(() => AppOnlyAuthService))
    private readonly appOnlyAuthService: AppOnlyAuthService | null = null
  ) {}

  /**
   * Resolve the Graph access token + resource base for a user, transparently supporting both
   * delegated (per-user OAuth, `/me`) and app-only (tenant-wide, `/users/{microsoftUserId}`) auth.
   * App-only is used when the user has been mapped into a Microsoft tenant
   * (microsoft_users.tenant_id set); otherwise the delegated path is used unchanged.
   */
  private async resolveGraphAuth(
    externalUserId: string,
  ): Promise<{ accessToken: string; resourceBase: string }> {
    const user = await this.microsoftUserRepository.findOne({
      where: { externalUserId, isActive: true },
      relations: ['tenant'],
    });
    if (user?.tenant && user.microsoftUserId) {
      if (!this.appOnlyAuthService) {
        throw new Error(
          `App-only authentication is not configured but user ${externalUserId} is tenant-mapped`,
        );
      }
      const accessToken = await this.appOnlyAuthService.getAccessToken(user.tenant);
      return { accessToken, resourceBase: `/users/${user.microsoftUserId}` };
    }
    const accessToken = await this.microsoftAuthService.getUserAccessToken({ externalUserId });
    return { accessToken, resourceBase: '/me' };
  }

  /**
   * Build a Microsoft Graph client whose auth provider re-resolves the access
   * token on every request, instead of freezing a single token at construction.
   *
   * Long-running or heavily-retried Graph calls — recurring-series expansion and
   * delta streaming during a large reconcile — can outlive a token captured once
   * up front. The SDK would then keep replaying the stale token and fail with
   * "Lifetime validation failed, the token is expired", even though a fresh token
   * is readily available. Re-resolving per request keeps the token valid at send
   * time; the underlying app-only/delegated token caches make this cheap.
   */
  private createAuthRefreshingClient(externalUserId: string): Client {
    return Client.init({
      authProvider: (done) => {
        this.resolveGraphAuth(externalUserId)
          .then(({ accessToken }) => {
            done(null, accessToken);
          })
          .catch((error: unknown) => {
            done(error as Error, null);
          });
      },
    });
  }

  /**
   * Get the user's default calendar ID
   * Caches the calendar ID in the database after first fetch to avoid redundant API calls
   * @param externalUserId - External user ID
   * @returns The default calendar ID
   */
  async getDefaultCalendarId(externalUserId: string): Promise<string> {
    try {
      // In-memory hit wins — calendar IDs are immutable per user.
      const memHit = this.defaultCalendarIdCache.get(externalUserId);
      if (memHit) {
        this.logger.debug(`Using in-memory cached calendar ID for user ${externalUserId}`);
        return memHit;
      }

      const user = await this.microsoftUserRepository.findOne({
        where: { externalUserId, isActive: true },
      });

      if (!user) {
        throw new Error(`No Microsoft user found for external user ID ${externalUserId}`);
      }

      // Fall back to the persisted value so restarts stay fast.
      if (user.defaultCalendarId) {
        this.logger.debug(`Using persisted calendar ID for user ${externalUserId}`);
        this.defaultCalendarIdCache.set(externalUserId, user.defaultCalendarId);
        return user.defaultCalendarId;
      }

      this.logger.debug(`Fetching calendar ID from Microsoft for user ${externalUserId}`);

      // Get a valid access token + resource base (delegated `/me` or app-only `/users/{id}`)
      const { accessToken, resourceBase } = await this.resolveGraphAuth(externalUserId);

      // Acquire rate limit permit before making API call
      await this.rateLimiter.acquirePermit(externalUserId);

      // Fetch calendar ID from Microsoft Graph API with retry logic
      const response = await executeGraphApiCall(
        () => axios.get<Calendar>(
          `https://graph.microsoft.com/v1.0${resourceBase}/calendar`,
          {
            headers: {
              Authorization: `Bearer ${accessToken}`,
              "Content-Type": "application/json",
              "Prefer": 'IdType="ImmutableId"',
            },
          }
        ),
        {
          logger: this.logger,
          resourceName: `${resourceBase}/calendar for user ${externalUserId}`,
          maxRetries: 7,
        }
      );

      if (!response?.data.id) {
        throw new Error("Failed to retrieve calendar ID");
      }

      const calendarId = response.data.id;

      // Persist so subsequent processes / restarts don't need to re-fetch.
      // Persist via a targeted column update. save(user) would rewrite the whole
      // row, and since this query does not load the `tenant` relation it would null
      // out tenant_id for app-only users, breaking tenant token resolution.
      await this.microsoftUserRepository.update(
        { externalUserId },
        { defaultCalendarId: calendarId },
      );
      this.defaultCalendarIdCache.set(externalUserId, calendarId);

      this.logger.log(`Cached calendar ID for user ${externalUserId}`);

      return calendarId;
    } catch (error) {
      this.logger.error(`Error getting default calendar ID for user ${externalUserId}:`, error);
      throw new Error("Failed to get calendar ID from Microsoft");
    }
  }

  /**
   * Creates an event in the user's Outlook calendar
   * @param event - Microsoft Graph Event object with event details
   * @param externalUserId - External user ID associated with the calendar
   * @param calendarId - Calendar ID where the event will be created
   * @returns The created event data
   */
  async createEvent(
    event: Partial<Event>,
    externalUserId: string,
    calendarId: string
  ): Promise<{ event: Event; adoptedExisting?: boolean }> {
    try {
      // Get a valid access token + resource base (delegated `/me` or app-only `/users/{id}`)
      const { accessToken, resourceBase } = await this.resolveGraphAuth(externalUserId);

      // Initialize Microsoft Graph client
      const client = Client.init({
        authProvider: (done) => {
          done(null, accessToken);
        },
      });

      const payload = event.isAllDay
        ? normalizeAllDayEventTimes(event)
        : event;

      // Create the event with retry and rate limiting
      try {
        const createdEvent = (await executeGraphApiCall(
          () => client.api(`${resourceBase}/calendars/${calendarId}/events`)
            .header('Prefer', 'IdType="ImmutableId"')
            .post(payload),
          {
            logger: this.logger,
            resourceName: `create event in calendar ${calendarId} for user ${externalUserId}`,
            maxRetries: 7,
            rateLimiter: this.rateLimiter,
            userId: externalUserId,
          }
        )) as Event;

        return { event: createdEvent };
      } catch (error: unknown) {
        if (!isDuplicateTransactionIdError(error)) {
          throw error;
        }
        // The event already exists: an earlier attempt landed but its answer was lost (a 5xx or
        // timeout after Graph wrote it), or its id was never stored. Adopt it, so the caller
        // links the one event the mailbox already has instead of failing and trying again later.
        const adopted = await this.adoptEventHoldingTransactionId(
          client,
          resourceBase,
          payload,
          error,
          externalUserId,
        );
        return { event: adopted, adoptedExisting: true };
      }
    } catch (error: unknown) {
      if (error instanceof DuplicateTransactionIdError) {
        this.logger.error(`Failed to create Outlook calendar event: ${error.message}`);
        throw error;
      }
      const errorMessage =
        error instanceof Error ? error.message : "Unknown error";
      this.logger.error(
        `Failed to create Outlook calendar event: ${errorMessage}`
      );
      throw new Error(
        `Failed to create Outlook calendar event: ${errorMessage}`
      );
    }
  }

  /**
   * Updates an existing event in the user's Outlook calendar
   * @param eventId - The ID of the event to update
   * @param updates - Partial Event object with fields to update
   * @param externalUserId - External user ID associated with the calendar
   * @param calendarId - Calendar ID where the event exists
   * @returns The updated event data
   */
  async updateEvent(
    eventId: string,
    updates: Partial<Event>,
    externalUserId: string,
    calendarId: string
  ): Promise<{ event: Event }> {
    try {
      // Get a valid access token + resource base (delegated `/me` or app-only `/users/{id}`)
      const { accessToken, resourceBase } = await this.resolveGraphAuth(externalUserId);

      // Initialize Microsoft Graph client
      const client = Client.init({
        authProvider: (done) => {
          done(null, accessToken);
        },
      });

      this.logger.log(`Updating event ${eventId} in calendar ${calendarId} for user ${externalUserId}`);

      const payload =
        updates.isAllDay === true
          ? normalizeAllDayEventTimes(updates)
          : updates;

      // PATCH the existing event with retry and rate limiting
      const updatedEvent = (await executeGraphApiCall(
        () => client.api(`${resourceBase}/calendars/${calendarId}/events/${eventId}`)
          .header('Prefer', 'IdType="ImmutableId"')
          .patch(payload),
        {
          logger: this.logger,
          resourceName: `update event ${eventId} in calendar ${calendarId} for user ${externalUserId}`,
          maxRetries: 7,
          rateLimiter: this.rateLimiter,
          userId: externalUserId,
        }
      )) as Event;

      return {
        event: updatedEvent,
      };
    } catch (error: unknown) {
      const errorMessage =
        error instanceof Error ? error.message : "Unknown error";
      this.logger.error(
        `Failed to update Outlook calendar event: ${errorMessage}`
      );
      throw new Error(
        `Failed to update Outlook calendar event: ${errorMessage}`
      );
    }
  }

  /**
   * Get a single event by its ID from the user's default calendar
   * Used for post-import validation and recovery
   *
   * @param externalUserId - External user ID
   * @param eventId - Event ID to fetch
   * @returns Event object or null if not found (404)
   */
  async getEventById(
    externalUserId: string,
    eventId: string
  ): Promise<Event | null> {
    try {
      // Get a valid access token + resource base (delegated `/me` or app-only `/users/{id}`)
      const { accessToken, resourceBase } = await this.resolveGraphAuth(externalUserId);

      // Initialize Microsoft Graph client
      const client = Client.init({
        authProvider: (done) => {
          done(null, accessToken);
        },
      });

      this.logger.debug(`Fetching event ${eventId} for user ${externalUserId}`);

      // GET the event with retry and rate limiting
      const event = (await executeGraphApiCall(
        () => client.api(`${resourceBase}/events/${eventId}`)
          .header('Prefer', 'IdType="ImmutableId"')
          .get(),
        {
          logger: this.logger,
          resourceName: `get event ${eventId} for user ${externalUserId}`,
          maxRetries: 7,
          rateLimiter: this.rateLimiter,
          userId: externalUserId,
          return404AsNull: true, // Return null if event not found (deleted)
        }
      )) as Event | null;

      return event;
    } catch (error: unknown) {
      const errorMessage =
        error instanceof Error ? error.message : "Unknown error";
      this.logger.error(
        `Failed to get Outlook calendar event: ${errorMessage}`
      );
      throw new Error(
        `Failed to get Outlook calendar event: ${errorMessage}`
      );
    }
  }

  async deleteEvent(
    event: Partial<Event>,
    externalUserId: string,
    calendarId: string
  ): Promise<void> {
    try {
      // Get a valid access token + resource base (delegated `/me` or app-only `/users/{id}`)
      const { accessToken, resourceBase } = await this.resolveGraphAuth(externalUserId);

      // Initialize Microsoft Graph client
      const client = Client.init({
        authProvider: (done) => {
          done(null, accessToken);
        },
      });
      this.logger.log(`Deleting event ${event.id} from calendar ${calendarId} for user ${externalUserId}`);

      // Delete the event with retry and rate limiting
      await executeGraphApiCall(
        () => client.api(`${resourceBase}/calendars/${calendarId}/events/${event.id}`)
          .header('Prefer', 'IdType="ImmutableId"')
          .delete(),
        {
          logger: this.logger,
          resourceName: `delete event ${event.id} from calendar ${calendarId} for user ${externalUserId}`,
          maxRetries: 7,
          rateLimiter: this.rateLimiter,
          userId: externalUserId,
          return404AsNull: true,
        }
      );
    } catch (error: unknown) {
      const errorMessage =
        error instanceof Error ? error.message : "Unknown error";
      this.logger.error(
        `Failed to delete Outlook calendar event after retries: ${errorMessage}`
      );
      throw new Error(
        `Failed to delete Outlook calendar event: ${errorMessage}`
      );
    }
  }

  /**
   * Take over the event that already holds a create's transactionId.
   *
   * Graph answers a create whose transactionId is taken with `ErrorDuplicateTransactionId` and
   * names the holder in `@event.existingEventId`. That holder is this create's own earlier
   * attempt, so the event is brought up to date with the payload and returned as if this
   * create had made it. The transactionId stays as it is: Graph does not let it change.
   *
   * @throws DuplicateTransactionIdError when Graph named no holder, or the holder is gone
   */
  private async adoptEventHoldingTransactionId(
    client: Client,
    resourceBase: string,
    payload: Partial<Event>,
    duplicateError: unknown,
    externalUserId: string,
  ): Promise<Event> {
    const transactionId = payload.transactionId ?? undefined;
    const existingEventId = extractExistingEventId(duplicateError);
    if (!existingEventId) {
      throw new DuplicateTransactionIdError(transactionId, null, 'Graph did not say which event holds it');
    }

    this.logger.warn(
      `TransactionId ${transactionId} for user ${externalUserId} already belongs to event ` +
        `${existingEventId}; adopting that event instead of creating a copy`,
    );

    const updates: Partial<Event> = { ...payload };
    delete updates.transactionId;

    const adopted = (await executeGraphApiCall(
      () => client.api(`${resourceBase}/events/${existingEventId}`)
        .header('Prefer', 'IdType="ImmutableId"')
        .patch(updates),
      {
        logger: this.logger,
        resourceName: `adopt event ${existingEventId} for user ${externalUserId}`,
        maxRetries: 7,
        rateLimiter: this.rateLimiter,
        userId: externalUserId,
        return404AsNull: true,
      },
    )) as Event | null;

    if (!adopted) {
      throw new DuplicateTransactionIdError(
        transactionId,
        existingEventId,
        'that event no longer exists in the mailbox',
      );
    }

    // Callers recognise their own events by transactionId, so keep it on the result even when
    // Graph leaves it out of the PATCH response.
    return { ...adopted, transactionId: adopted.transactionId ?? transactionId };
  }

  /**
   * Find the events in a time window that carry a transactionId.
   *
   * Graph cannot filter events by transactionId, so this reads the calendar view of the window
   * and compares each event's transactionId. Use it when an event's id is unknown but its
   * transactionId and rough time are, e.g. to delete an event whose id was never stored.
   *
   * @param externalUserId - External user ID
   * @param transactionId - The full transactionId the event was created with
   * @param window - Where the event should be. Times without an offset are read as UTC, and
   *   the window is widened by a day on each side to absorb time-zone and all-day shifts.
   * @returns Every event in the window with that transactionId (normally zero or one)
   */
  async findEventsByTransactionId(
    externalUserId: string,
    transactionId: string,
    window: { start: string | Date; end: string | Date },
  ): Promise<Event[]> {
    const { startDateTime, endDateTime } = toPaddedCalendarViewWindow(window);
    const { accessToken, resourceBase } = await this.resolveGraphAuth(externalUserId);
    const client = Client.init({
      authProvider: (done) => {
        done(null, accessToken);
      },
    });

    const matches: Event[] = [];
    let nextLink: string | undefined =
      `${resourceBase}/calendarView?startDateTime=${encodeURIComponent(startDateTime)}` +
      `&endDateTime=${encodeURIComponent(endDateTime)}` +
      `&$select=${CALENDAR_VIEW_LOOKUP_FIELDS}&$top=${CALENDAR_VIEW_PAGE_SIZE}`;

    for (let page = 0; nextLink && page < CALENDAR_VIEW_MAX_PAGES; page++) {
      const link: string = nextLink;
      const response = (await executeGraphApiCall(
        () => client.api(link)
          .header('Prefer', 'IdType="ImmutableId"')
          .get(),
        {
          logger: this.logger,
          resourceName: `find events by transactionId for user ${externalUserId}`,
          maxRetries: 7,
          rateLimiter: this.rateLimiter,
          userId: externalUserId,
        },
      )) as { value?: Event[]; '@odata.nextLink'?: string } | null;

      matches.push(...(response?.value ?? []).filter((e) => e.transactionId === transactionId));
      nextLink = response?.['@odata.nextLink'];
    }

    if (nextLink) {
      this.logger.warn(
        `Stopped looking for transactionId ${transactionId} for user ${externalUserId} after ` +
          `${CALENDAR_VIEW_MAX_PAGES} pages; the window ${startDateTime}..${endDateTime} is too busy`,
      );
    }

    return matches;
  }

  /**
   * Send one mailbox's requests as a `$batch` and return the final answer to each request, with
   * its position in `requests`.
   *
   * Graph runs the items of a batch in parallel, which can go past the mailbox's concurrency
   * limit: those items answer 429 while the others succeed. Only the throttled items are sent
   * again, up to {@link BATCH_THROTTLE_MAX_RETRIES} times, each time after the longest
   * Retry-After among them (5 s when none has one, at most 30 s). An item still throttled after
   * the last round keeps its 429 answer.
   *
   * Every round uses the request's position as its batch `id`, so each answer maps back to its
   * request whichever round it came from and in whatever order Graph answers.
   *
   * Throttled items do not feed the circuit breaker: one busy mailbox would trip it for every
   * mailbox. A resend still acquires a rate-limit permit first, so it waits while the breaker is
   * open or the mailbox is cooling down.
   *
   * @throws When the first `$batch` call fails as a whole. When a resend fails as a whole, or its
   *   permit cannot be acquired, the retries stop and the items in it keep their 429 answers.
   */
  private async sendBatchRetryingThrottled<T>(
    requests: Array<Omit<BatchRequest, 'id'>>,
    accessToken: string,
    externalUserId: string,
    resourceName: string,
  ): Promise<Array<{ position: number; response: BatchResponse<T> }>> {
    const answers = new Map<number, BatchResponse<T>>();
    let pending = requests.map((_, position) => position);
    let waitSeconds = 0;

    for (let round = 0; ; round++) {
      const sent = pending;
      try {
        if (round > 0) {
          await delay(waitSeconds * 1000);
          await this.rateLimiter.acquirePermit(externalUserId);
        }

        const response = await executeGraphApiCall(
          () => axios.post<BatchResponsePayload<T>>(
            'https://graph.microsoft.com/v1.0/$batch',
            { requests: sent.map((position) => ({ ...requests[position], id: `${position}` })) },
            {
              headers: {
                Authorization: `Bearer ${accessToken}`,
                'Content-Type': 'application/json',
                'Prefer': 'IdType="ImmutableId"',
              },
            }
          ),
          {
            logger: this.logger,
            resourceName:
              round === 0 ? resourceName : `${resourceName} (throttle retry ${round}/${BATCH_THROTTLE_MAX_RETRIES})`,
            maxRetries: 7,
          }
        );

        const batchResponse = response?.data;
        if (!batchResponse) {
          throw new Error('Batch request returned null response');
        }

        batchResponse.responses.forEach((answer, k) => {
          answers.set(batchRequestIndex(answer, sent[k]), answer);
        });
      } catch (error) {
        if (round === 0) {
          throw error;
        }
        const errorMessage = error instanceof Error ? error.message : 'Unknown error';
        this.logger.warn(
          `Resending ${sent.length} throttled items of ${resourceName} failed, so they stay throttled: ${errorMessage}`
        );
        break;
      } finally {
        if (round > 0) {
          this.rateLimiter.releasePermit(externalUserId);
        }
      }

      pending = sent.filter((position) => answers.get(position)?.status === 429);
      if (pending.length === 0) {
        break;
      }
      if (round === BATCH_THROTTLE_MAX_RETRIES) {
        this.logger.warn(
          `${pending.length} items of ${resourceName} were still throttled (429) after ` +
            `${BATCH_THROTTLE_MAX_RETRIES} retries`
        );
        break;
      }

      const longestRetryAfter = Math.max(
        0,
        ...pending.map((position) => retryAfterSecondsFromHeaders(answers.get(position)?.headers) ?? 0),
      );
      waitSeconds = Math.min(
        longestRetryAfter || BATCH_THROTTLE_DEFAULT_WAIT_SECONDS,
        BATCH_THROTTLE_MAX_WAIT_SECONDS,
      );
      this.logger.warn(
        `${pending.length} of ${requests.length} items of ${resourceName} were throttled (429); ` +
          `resending them in ${waitSeconds}s (retry ${round + 1}/${BATCH_THROTTLE_MAX_RETRIES})`
      );
    }

    return [...answers.entries()]
      .sort(([a], [b]) => a - b)
      .map(([position, response]) => ({ position, response }));
  }

  /**
   * Create multiple events in a single batch request
   * Uses Microsoft Graph $batch API for efficient batch creation
   *
   * @param events - Array of event objects to create
   * @param externalUserId - External user ID
   * @param calendarId - Calendar ID
   * @returns Results array with success/failure for each event
   *
   * @remarks
   * - Processes up to 20 events per batch (Microsoft Graph limit)
   * - Returns created event data for successful creations
   * - Continues processing even if some creations fail
   * - An item refused because its transactionId is taken adopts the event holding it, as
   *   {@link createEvent} does, and is reported as a success with `adoptedExisting: true`
   * - Items Graph throttles (429) are sent again, see {@link sendBatchRetryingThrottled}. A
   *   resent create carries the same transactionId, so one that a retry finds already made is
   *   adopted like any other duplicate
   */
  async createBatchEvents(
    events: Partial<Event>[],
    externalUserId: string,
    calendarId: string
  ): Promise<{ index: number; success: boolean; event?: Event; error?: string; adoptedExisting?: boolean }[]> {
    if (events.length === 0) {
      return [];
    }

    try {
      // Get a valid access token + resource base (delegated `/me` or app-only `/users/{id}`)
      const { accessToken, resourceBase } = await this.resolveGraphAuth(externalUserId);

      const results: { index: number; success: boolean; event?: Event; error?: string; adoptedExisting?: boolean }[] = [];
      // Items whose transactionId is already taken, adopted once every chunk has been sent.
      const duplicates: Array<{ index: number; body: unknown }> = [];

      // Microsoft Graph batch API has a limit of 20 requests per batch
      const BATCH_SIZE = 20;

      for (let i = 0; i < events.length; i += BATCH_SIZE) {
        const batchEvents = events.slice(i, i + BATCH_SIZE);

        // Rate limit before making batch request
        await this.rateLimiter.acquirePermit(externalUserId);

        try {
          this.logger.log(
            `Creating batch of ${batchEvents.length} events in calendar ${calendarId} for user ${externalUserId}`
          );

          const answers = await this.sendBatchRetryingThrottled<Event>(
            batchEvents.map((event) => ({
              method: 'POST',
              url: `${resourceBase}/calendars/${calendarId}/events`,
              body: event,
              headers: {
                'Content-Type': 'application/json',
                'Prefer': 'IdType="ImmutableId"',
              },
            })),
            accessToken,
            externalUserId,
            `batch create ${batchEvents.length} events for user ${externalUserId}`,
          );

          // Process batch results: the final answer to each item, whichever round it came from
          answers.forEach(({ position, response }) => {
            const globalIndex = i + position;

            // Success: 201 (Created)
            if (response.status === 201) {
              results.push({
                index: globalIndex,
                success: true,
                event: response.body,
              });

              this.logger.debug(`Successfully created event at index ${globalIndex}`);
            } else if (isDuplicateTransactionIdError(response.body)) {
              duplicates.push({ index: globalIndex, body: response.body });
            } else {
              // Failure: any other status code
              const errorMessage = JSON.stringify(response.body);
              results.push({
                index: globalIndex,
                success: false,
                error: `HTTP ${response.status}: ${errorMessage}`,
              });

              this.logger.error(`Failed to create event at index ${globalIndex}: ${errorMessage}`);
            }
          });

        } catch (error) {
          // Batch request failed entirely - mark all events in this batch as failed
          const errorMessage = error instanceof Error ? error.message : 'Unknown error';

          batchEvents.forEach((_, batchIndex) => {
            const globalIndex = i + batchIndex;
            results.push({
              index: globalIndex,
              success: false,
              error: `Batch request failed: ${errorMessage}`,
            });
          });

          this.logger.error(
            `Batch creation failed for ${batchEvents.length} events: ${errorMessage}`
          );
        } finally {
          this.rateLimiter.releasePermit(externalUserId);
        }
      }

      if (duplicates.length > 0) {
        const client = Client.init({
          authProvider: (done) => {
            done(null, accessToken);
          },
        });
        for (const duplicate of duplicates) {
          try {
            const adopted = await this.adoptEventHoldingTransactionId(
              client,
              resourceBase,
              events[duplicate.index],
              duplicate.body,
              externalUserId,
            );
            results.push({ index: duplicate.index, success: true, event: adopted, adoptedExisting: true });
          } catch (error) {
            const errorMessage = error instanceof Error ? error.message : 'Unknown error';
            results.push({ index: duplicate.index, success: false, error: `HTTP 400: ${errorMessage}` });
            this.logger.error(`Failed to create event at index ${duplicate.index}: ${errorMessage}`);
          }
        }
      }
      results.sort((a, b) => a.index - b.index);

      const successCount = results.filter(r => r.success).length;
      const failCount = results.filter(r => !r.success).length;

      this.logger.log(
        `Batch creation complete: ${successCount} succeeded, ${failCount} failed out of ${events.length} total`
      );

      return results;

    } catch (error) {
      const errorMessage = error instanceof Error ? error.message : 'Unknown error';
      this.logger.error(`Failed to execute batch creation: ${errorMessage}`);

      // Return failure for all events
      return events.map((_, index) => ({
        index,
        success: false,
        error: `Batch creation failed: ${errorMessage}`,
      }));
    }
  }

  /**
   * Update multiple events in a single batch request
   * Uses Microsoft Graph $batch API for efficient batch updates
   *
   * @param updates - Array of update objects with eventId and fields to update
   * @param externalUserId - External user ID
   * @param calendarId - Calendar ID
   * @returns Results array with success/failure for each update
   *
   * @remarks
   * - Processes up to 20 events per batch (Microsoft Graph limit)
   * - Returns updated event data for successful updates
   * - Continues processing even if some updates fail
   * - Items Graph throttles (429) are sent again, see {@link sendBatchRetryingThrottled}
   */
  async updateBatchEvents(
    updates: Array<{ eventId: string; updates: Partial<Event> }>,
    externalUserId: string,
    calendarId: string
  ): Promise<{ index: number; success: boolean; event?: Event; error?: string }[]> {
    if (updates.length === 0) {
      return [];
    }

    try {
      // Get a valid access token + resource base (delegated `/me` or app-only `/users/{id}`)
      const { accessToken, resourceBase } = await this.resolveGraphAuth(externalUserId);

      const results: { index: number; success: boolean; event?: Event; error?: string }[] = [];

      // Microsoft Graph batch API has a limit of 20 requests per batch
      const BATCH_SIZE = 20;

      for (let i = 0; i < updates.length; i += BATCH_SIZE) {
        const batchUpdates = updates.slice(i, i + BATCH_SIZE);

        this.logger.log(
          `Updating batch of ${batchUpdates.length} events in calendar ${calendarId} for user ${externalUserId}`
        );

        try {
          const answers = await this.sendBatchRetryingThrottled<Event>(
            batchUpdates.map((update) => ({
              method: 'PATCH',
              url: `${resourceBase}/calendars/${calendarId}/events/${update.eventId}`,
              body: update.updates,
              headers: {
                'Content-Type': 'application/json',
                'Prefer': 'IdType="ImmutableId"',
              },
            })),
            accessToken,
            externalUserId,
            `batch update ${batchUpdates.length} events for user ${externalUserId}`,
          );

          // Process batch results: the final answer to each item, whichever round it came from
          answers.forEach(({ position, response }) => {
            const globalIndex = i + position;

            // Success: 200 (OK)
            if (response.status === 200) {
              results.push({
                index: globalIndex,
                success: true,
                event: response.body,
              });

              this.logger.debug(`Successfully updated event at index ${globalIndex}`);
            } else {
              // Failure: any other status code
              const errorMessage = JSON.stringify(response.body);
              results.push({
                index: globalIndex,
                success: false,
                error: `HTTP ${response.status}: ${errorMessage}`,
              });

              this.logger.error(`Failed to update event at index ${globalIndex}: ${errorMessage}`);
            }
          });

        } catch (error) {
          // Batch request failed entirely - mark all events in this batch as failed
          const errorMessage = error instanceof Error ? error.message : 'Unknown error';

          batchUpdates.forEach((_, batchIndex) => {
            const globalIndex = i + batchIndex;
            results.push({
              index: globalIndex,
              success: false,
              error: `Batch request failed: ${errorMessage}`,
            });
          });

          this.logger.error(
            `Batch update failed for ${batchUpdates.length} events: ${errorMessage}`
          );
        }
      }

      const successCount = results.filter(r => r.success).length;
      const failCount = results.filter(r => !r.success).length;

      this.logger.log(
        `Batch update complete: ${successCount} succeeded, ${failCount} failed out of ${updates.length} total`
      );

      return results;

    } catch (error) {
      const errorMessage = error instanceof Error ? error.message : 'Unknown error';
      this.logger.error(`Failed to execute batch update: ${errorMessage}`);

      // Return failure for all events
      return updates.map((_, index) => ({
        index,
        success: false,
        error: `Batch update failed: ${errorMessage}`,
      }));
    }
  }

  /**
   * Delete multiple events in a single batch request
   * Uses Microsoft Graph $batch API for efficient batch deletion
   *
   * @param eventIds - Array of event IDs to delete
   * @param externalUserId - External user ID
   * @param calendarId - Calendar ID
   * @returns Results array with success/failure for each event
   *
   * @remarks
   * - Processes up to 20 events per batch (Microsoft Graph limit)
   * - Returns success for 404 errors (already deleted events)
   * - Continues processing even if some deletions fail
   * - Items Graph throttles (429) are sent again, see {@link sendBatchRetryingThrottled}
   */
  async deleteBatchEvents(
    eventIds: string[],
    externalUserId: string,
    calendarId: string
  ): Promise<{ id: string; success: boolean; error?: string }[]> {
    if (eventIds.length === 0) {
      return [];
    }

    try {
      // Get a valid access token + resource base (delegated `/me` or app-only `/users/{id}`)
      const { accessToken, resourceBase } = await this.resolveGraphAuth(externalUserId);

      const results: { id: string; success: boolean; error?: string }[] = [];

      // Microsoft Graph batch API has a limit of 20 requests per batch
      const BATCH_SIZE = 20;

      for (let i = 0; i < eventIds.length; i += BATCH_SIZE) {
        const batchEventIds = eventIds.slice(i, i + BATCH_SIZE);

        this.logger.log(
          `Deleting batch of ${batchEventIds.length} events from calendar ${calendarId} for user ${externalUserId}`
        );

        try {
          const answers = await this.sendBatchRetryingThrottled(
            batchEventIds.map((eventId) => ({
              method: 'DELETE',
              url: `${resourceBase}/calendars/${calendarId}/events/${eventId}`,
              headers: {
                'Prefer': 'IdType="ImmutableId"',
              },
            })),
            accessToken,
            externalUserId,
            `batch delete ${batchEventIds.length} events for user ${externalUserId}`,
          );

          // Process batch results: the final answer to each item, whichever round it came from
          answers.forEach(({ position, response }) => {
            const eventId = batchEventIds[position];

            // Success: 204 (No Content) or 404 (already deleted)
            if (response.status === 204 || response.status === 404) {
              results.push({ id: eventId, success: true });

              if (response.status === 404) {
                this.logger.warn(
                  `Event ${eventId} not found (already deleted), treating as successful deletion`
                );
              }
            } else {
              // Failure: any other status code
              const errorMessage = response.body ? JSON.stringify(response.body) : 'Unknown error';
              results.push({
                id: eventId,
                success: false,
                error: `HTTP ${response.status}: ${errorMessage}`,
              });

              this.logger.error(`Failed to delete event ${eventId}: ${errorMessage}`);
            }
          });

        } catch (error) {
          // Batch request failed entirely - mark all events in this batch as failed
          const errorMessage = error instanceof Error ? error.message : 'Unknown error';

          batchEventIds.forEach(eventId => {
            results.push({
              id: eventId,
              success: false,
              error: `Batch request failed: ${errorMessage}`,
            });
          });

          this.logger.error(
            `Batch deletion failed for ${batchEventIds.length} events: ${errorMessage}`
          );
        }
      }

      const successCount = results.filter(r => r.success).length;
      const failCount = results.filter(r => !r.success).length;

      this.logger.log(
        `Batch deletion complete: ${successCount} succeeded, ${failCount} failed out of ${eventIds.length} total`
      );

      return results;

    } catch (error) {
      const errorMessage = error instanceof Error ? error.message : 'Unknown error';
      this.logger.error(`Failed to execute batch deletion: ${errorMessage}`);

      // Return failure for all events
      return eventIds.map(id => ({
        id,
        success: false,
        error: `Batch deletion failed: ${errorMessage}`,
      }));
    }
  }

  /**
   * Handle a webhook notification from Microsoft
   * @param notificationItem - The notification data from Microsoft
   * @param useStreaming - Whether to use streaming mode (default: false for buffering)
   * @returns Success status and message
   */
  async handleOutlookWebhook(
    notificationItem: ChangeNotification,
    useStreaming: boolean = false,
    webhookTraceId?: string,
  ): Promise<{ success: boolean; message: string }> {
    // Hoisted so the catch can trigger recovery for a notification we identified but then failed
    // to process (e.g. the delta read was throttled out after retries).
    let identifiedInternalUserId: number | undefined;
    try {
      // Extract necessary information from the notification
      const { subscriptionId, clientState, resource, changeType } =
        notificationItem;

      this.logger.debug(
        `Received webhook notification for subscription: ${subscriptionId || "unknown"}${webhookTraceId ? `, webhookTraceId=${webhookTraceId}` : ''}`
      );
      this.logger.debug(
        `Resource: ${resource || "unknown"}, ChangeType: ${String(changeType || "unknown")}`
      );

      // Validate subscription and extract user ID
      const {success, internalUserId, message} = await this.validateWebhookSubscription(
        subscriptionId,
        clientState
      );

      if (!success || !internalUserId) {
        this.logger.error('validateWebhookSubscription failed', message || 'Unknown error');
        return { success: false, message: message || 'Unknown error' };
      }
      identifiedInternalUserId = internalUserId;

      this.logger.log(
        `[WEBHOOK_IDENTIFIED] webhookTraceId=${webhookTraceId || 'none'}, internalUserId=${internalUserId}, subscriptionId=${subscriptionId || 'unknown'}`
      );

      // Process changes using appropriate strategy (passed as parameter)
      const totalProcessed = useStreaming
        ? await this.processChangesStreaming(
            internalUserId,
            String(subscriptionId || ''),
            resource || '',
            webhookTraceId
          )
        : await this.processChangesBuffering(
            internalUserId,
            String(subscriptionId || ''),
            resource || '',
            webhookTraceId
          );

      // Track when this subscription last received a notification (for staleness detection)
      if (subscriptionId) {
        this.subscriptionService.trackNotificationReceived(String(subscriptionId));
      }

      return { success: true, message: `Processed ${totalProcessed} events` };
    } catch (error: unknown) {
      const errorMessage =
        error instanceof Error ? error.message : "Unknown error";
      this.logger.error(
        `Error processing webhook notification: ${errorMessage}`
      );

      // Durability: a notification we identified but couldn't process (e.g. the delta read was
      // throttled out under a MailboxConcurrency storm) would otherwise be lost — Microsoft won't
      // redeliver once the endpoint has ACKed. Emit LIFECYCLE_MISSED to signal the drop. Recovery
      // is the consumer's responsibility: a subscriber that re-runs reconciliation for the user
      // (nestjs-calendar-hub wires LIFECYCLE_MISSED → reconcileUserLocked, debounced) closes the
      // gap promptly; absent such a consumer this is an observability signal only and the daily
      // reconcile cron remains the ultimate backstop.
      if (identifiedInternalUserId !== undefined) {
        this.logger.warn(
          `[handleOutlookWebhook] Emitting LIFECYCLE_MISSED for user ${identifiedInternalUserId} to reconcile a dropped notification`
        );
        this.eventEmitter.emit(OutlookEventTypes.LIFECYCLE_MISSED, {
          userId: identifiedInternalUserId,
        });
      }

      return { success: false, message: errorMessage };
    }
  }

  /**
   * Fetches and sorts calendar changes using delta API
   * @param externalUserId External user ID
   * @param forceReset Force reset delta link (used on reconnection)
   * @param dateRange Optional date range for calendar delta queries (only used on initialization)
   * @returns Array of events sorted by lastModifiedDateTime
   */
  async fetchAndSortChanges(
    externalUserId: string,
    forceReset: boolean = false,
    dateRange?: {
      startDate: Date;
      endDate: Date;
    },
    // Defaults to true (persist the cursor). The webhook notification path passes false
    // so it can peek at changes without advancing the cursor the reconciliation owns.
    saveDeltaLink: boolean = true,
  ): Promise<Event[]> {
    const { resourceBase } = await this.resolveGraphAuth(externalUserId);
    const client = this.createAuthRefreshingClient(externalUserId);
    const requestUrl = `${resourceBase}/events/delta`;

    try {
      this.logger.log(`[fetchAndSortChanges] Starting delta fetch for user ${externalUserId} (forceReset: ${forceReset}, saveDeltaLink: ${saveDeltaLink})`);

      const items = await this.deltaSyncService.fetchAndSortChanges(
        client,
        requestUrl,
        externalUserId,
        forceReset,
        dateRange,
        saveDeltaLink
      );

      this.logger.log(`[fetchAndSortChanges] ✅ Successfully fetched ${items.length} calendar changes for user ${externalUserId}`);
      return items as Event[];
    } catch (error) {
      // Enhanced error logging with context
      const errorDetails = this.extractErrorDetails(error);

      this.logger.error(
        `[fetchAndSortChanges] ❌ Failed to fetch delta changes for user ${externalUserId}`,
        {
          userId: externalUserId,
          forceReset,
          errorType: errorDetails.type,
          statusCode: errorDetails.statusCode,
          errorCode: errorDetails.code,
          errorMessage: errorDetails.message,
          timestamp: new Date().toISOString(),
        }
      );

      // Log full error stack for debugging
      this.logger.error("Error fetching delta changes:", error);
      throw error;
    }
  }

  /**
   * Extract detailed error information from Microsoft Graph errors
   * @param error - The error object
   * @returns Structured error details
   */
  private extractErrorDetails(error: unknown): {
    type: string;
    statusCode: number | string;
    code: string;
    message: string;
  } {
    if (!error || typeof error !== 'object') {
      return {
        type: 'unknown',
        statusCode: 'N/A',
        code: 'N/A',
        message: String(error),
      };
    }

    // Check for Microsoft Graph SDK error format
    if ('statusCode' in error) {
      const statusCode = error.statusCode as number;
      const code = 'code' in error ? String(error.code) : 'N/A';
      const body = 'body' in error ? String(error.body) : 'N/A';

      // Detect network errors
      if (statusCode === -1) {
        return {
          type: 'network_error',
          statusCode: -1,
          code: code,
          message: 'Network connectivity failure - unable to reach Microsoft Graph API. Check internet connection, firewall, or proxy settings.',
        };
      }

      return {
        type: 'graph_api_error',
        statusCode: statusCode,
        code: code,
        message: body,
      };
    }

    // Check for nested error in stack array
    if ('stack' in error && Array.isArray(error.stack) && error.stack.length > 0) {
      const firstError: unknown = error.stack[0];
      if (firstError && typeof firstError === 'object') {
        const statusCode: number | string = 'statusCode' in firstError ? (firstError.statusCode as number) : 'N/A';
        const code: string = 'code' in firstError ? String(firstError.code) : 'N/A';
        const body: string = 'body' in firstError ? String(firstError.body) : 'N/A';

        if (typeof statusCode === 'number' && statusCode === -1) {
          return {
            type: 'network_error',
            statusCode: -1,
            code: code,
            message: 'Network connectivity failure - unable to reach Microsoft Graph API',
          };
        }

        return {
          type: 'graph_api_error',
          statusCode: statusCode,
          code: code,
          message: body,
        };
      }
    }

    // Generic error
    return {
      type: 'generic_error',
      statusCode: 'N/A',
      code: 'N/A',
      message: error instanceof Error ? error.message : JSON.stringify(error),
    };
  }

  /**
   * Streams calendar changes using async generator (memory-efficient alternative)
   * Yields sorted batches of events as each page is fetched from Microsoft Graph
   *
   * Benefits:
   * - Memory efficient: Process one page at a time instead of loading all changes
   * - Faster time-to-first-event: Start processing immediately after first page
   * - Better for large syncs: Handle 1000s of changes without memory issues
   *
   * @param externalUserId External user ID
   * @param forceReset Force reset delta link (used on reconnection)
   * @param dateRange Optional date range for calendar delta queries (only used on initialization)
   * @param saveDeltaLink Whether to save the delta link to database (default: true). Set to false for one-time windowed imports.
   * @param skipCursorAdvanceOnEmpty When true, do not overwrite the existing saved delta link if the delta call returned 0 items against an existing cursor. Protects against Graph delta replication lag where a webhook fires before the change is visible. Default: false (today's behavior). Set true for webhook-triggered reconciliation.
   * @param throwOnResyncRequired When true, a `410 Gone` (expired delta token) is surfaced as a {@link DeltaResyncRequiredError} instead of the library auto-recovering with a full delta resync. Lets the caller pick its own recovery (e.g. a windowed calendarView import). The expired token is left untouched. Default: false (auto-recover, today's behavior).
   * @yields Sorted batches of events (one batch per Microsoft Graph page)
   * @returns Final delta link (null if not available)
   */
  async *streamCalendarChanges(
    externalUserId: string,
    forceReset: boolean = false,
    dateRange?: {
      startDate: Date;
      endDate: Date;
    },
    saveDeltaLink: boolean = true,
    skipCursorAdvanceOnEmpty: boolean = false,
    throwOnResyncRequired: boolean = false
  ): AsyncGenerator<Event[], string | null, unknown> {
    const { resourceBase } = await this.resolveGraphAuth(externalUserId);
    const client = this.createAuthRefreshingClient(externalUserId);
    const requestUrl = `${resourceBase}/events/delta`;

    try {
      this.logger.log(`[streamCalendarChanges] Starting stream for user ${externalUserId} (saveDeltaLink: ${saveDeltaLink}, skipCursorAdvanceOnEmpty: ${skipCursorAdvanceOnEmpty}, throwOnResyncRequired: ${throwOnResyncRequired})`);

      const deltaLink = yield* this.deltaSyncService.streamDeltaChanges(
        client,
        requestUrl,
        externalUserId,
        forceReset,
        dateRange,
        saveDeltaLink,
        skipCursorAdvanceOnEmpty,
        throwOnResyncRequired
      );

      this.logger.log(`[streamCalendarChanges] Completed streaming for user ${externalUserId}, deltaLink: ${deltaLink ? 'received' : 'none'}`);

      return deltaLink;
    } catch (error) {
      this.logger.error(`[streamCalendarChanges] Error streaming delta changes:`, error instanceof Error ? error.message : String(error));
      throw error;
    }
  }

  getAuthenticatedClient(externalUserId: string): Promise<Client> {
    return Promise.resolve(this.createAuthRefreshingClient(externalUserId));
  }

  /**
   * Save delta link for calendar resource
   * @param externalUserId External user ID
   * @param deltaLink Delta link to save
   */
  async saveDeltaLink(externalUserId: string, deltaLink: string): Promise<void> {
    const internalUserId = await this.userIdConverter.externalToInternal(externalUserId, {cache: false});
    await this.deltaLinkRepository.saveDeltaLink(internalUserId, ResourceType.CALENDAR, deltaLink);
    this.logger.log(`[saveDeltaLink] Saved delta link for user ${externalUserId} (internal: ${internalUserId})`);
  }

  /**
   * Whether a calendar delta cursor is currently stored for the user.
   *
   * Callers that defer the cursor commit (saveDeltaLink=false) use this to tell an
   * incremental run from one that started from scratch — a first sync, or a 410
   * recovery, which deletes the expired cursor before re-streaming.
   * @param externalUserId External user ID
   */
  async hasDeltaLink(externalUserId: string): Promise<boolean> {
    const internalUserId = await this.userIdConverter.externalToInternal(externalUserId, {cache: false});
    const deltaLink = await this.deltaLinkRepository.getDeltaLink(internalUserId, ResourceType.CALENDAR);
    return !!deltaLink;
  }

  async getEventDetails(
    resource: string,
    externalUserId: string
  ): Promise<Event | null> {
    try {
      // Get a valid access token (delegated or app-only). The `resource` path is caller-supplied
      // and already absolute (e.g. `users/{id}/events/{id}` from a webhook), so only the token
      // source is auth-aware here.
      const { accessToken } = await this.resolveGraphAuth(externalUserId);

      const response = await executeGraphApiCall(
        () => axios.get(
          `https://graph.microsoft.com/v1.0/${resource}`,
          {
            headers: {
              Authorization: `Bearer ${accessToken}`,
              "Prefer": 'IdType="ImmutableId"',
            },
          }
        ),
        {
          logger: this.logger,
          resourceName: `event details for ${resource}`,
          maxRetries: 7,
          return404AsNull: true,
        }
      );

      return response?.data as Event;
    } catch (error) {
      // For other errors, throw
      this.logger.error(`Error fetching event details: ${describeError(error)}`, errorStack(error));
      throw error;
    }
  }

  /**
   * Fetch multiple events in a single batch request using Microsoft Graph JSON Batch API
   *
   * This method uses the Microsoft Graph /$batch endpoint to fetch up to 20 events
   * in a single HTTP request, significantly improving performance over individual calls.
   *
   * Enhanced with:
   * - Per-user rate limiting to prevent 429 errors
   * - Automatic retry of individual 429s within batch responses
   * - Retry-After header support for cooldown periods
   *
   * @param eventIds - Array of event IDs to fetch (max 20 per Microsoft Graph limit)
   * @param externalUserId - External user ID
   * @returns Array of successfully fetched events
   * @throws Error if batch request fails or access token cannot be obtained
   *
   * @example
   * const events = await calendarService.getEventsBatch(
   *   ['event-id-1', 'event-id-2', 'event-id-3'],
   *   'user-123'
   * );
   *
   * @remarks
   * - Maximum 20 events per batch (Microsoft Graph limit)
   * - Handles partial failures gracefully (404s are logged, not thrown)
   * - Retries individual 429s up to 2 times per event
   * - Uses per-user rate limiting (4 req/sec, 10k req/10min)
   */
  async getEventsBatch(
    eventIds: string[],
    externalUserId: string
  ): Promise<Event[]> {
    return this.getEventsBatchInternal(eventIds, externalUserId, new Map());
  }

  /**
   * Internal implementation of getEventsBatch with retry tracking
   *
   * @param eventIds - Event IDs to fetch
   * @param externalUserId - External user ID
   * @param retryCount - Map tracking retry attempts per event ID
   * @param maxRetries - Maximum retries per event (default: 2)
   * @returns Successfully fetched events
   * @private
   */
  private async getEventsBatchInternal(
    eventIds: string[],
    externalUserId: string,
    retryCount: Map<string, number>,
    maxRetries = 2
  ): Promise<Event[]> {
    if (eventIds.length === 0) {
      return [];
    }

    if (eventIds.length > 20) {
      this.logger.warn(
        `[getEventsBatch] Called with ${eventIds.length} events, exceeding limit. Only first 20 will be fetched.`
      );
    }

    // Rate limit BEFORE making batch request
    await this.rateLimiter.acquirePermit(externalUserId);

    try {
      // Get a valid access token + resource base (delegated `/me` or app-only `/users/{id}`)
      const { accessToken, resourceBase } = await this.resolveGraphAuth(externalUserId);

      // Build batch request payload (max 20 requests)
      const batchPayload: BatchRequestPayload = {
        requests: eventIds.slice(0, 20).map((eventId, index) => ({
          id: `${index}`,
          method: 'GET',
          url: `${resourceBase}/events/${eventId}`,
        })),
      };

      this.logger.debug(
        `[getEventsBatch] Fetching ${batchPayload.requests.length} events in batch for user ${externalUserId}`
      );

      // Execute batch request with automatic retry and rate limit handling
      const response = await executeGraphApiCall(
        () => axios.post<BatchResponsePayload<Event>>(
          'https://graph.microsoft.com/v1.0/$batch',
          batchPayload,
          {
            headers: {
              Authorization: `Bearer ${accessToken}`,
              'Content-Type': 'application/json',
              'Prefer': 'IdType="ImmutableId"',
            },
          }
        ),
        {
          maxRetries: 7,
          retryDelayMs: 1000,
          logger: this.logger,
          resourceName: `batch events (user: ${externalUserId})`,
        }
      );

      // Handle null response (shouldn't happen for batch requests, but type safety)
      if (!response) {
        this.logger.error(`[getEventsBatch] Batch request returned null for user ${externalUserId}`);
        return [];
      }

      // Process responses
      const events: Event[] = [];
      const rateLimitedEventIds: string[] = [];
      let successCount = 0;
      let notFoundCount = 0;
      let errorCount = 0;

      for (const batchResponse of response.data.responses) {
        const eventId = eventIds[parseInt(batchResponse.id, 10)];

        if (batchResponse.status === 200) {
          events.push(batchResponse.body);
          successCount++;
        } else if (batchResponse.status === 404) {
          // Event was deleted between drift detection and fetching
          this.logger.warn(
            `[getEventsBatch] Event ${eventId} not found (404), likely deleted`
          );
          notFoundCount++;
        } else if (batchResponse.status === 429) {
          // Individual event rate limited - queue for retry
          rateLimitedEventIds.push(eventId);
          this.logger.warn(
            `[getEventsBatch] Event ${eventId} rate limited (429) within batch response`
          );
          errorCount++;
        } else {
          // Other errors - log and continue
          this.logger.error(
            `[getEventsBatch] Event ${eventId} failed: status ${batchResponse.status}, ` +
            `body: ${JSON.stringify(batchResponse.body)}`
          );
          errorCount++;
        }
      }

      this.logger.log(
        `[getEventsBatch] Batch complete for user ${externalUserId}: ` +
        `success=${successCount}, notFound=${notFoundCount}, errors=${errorCount}`
      );

      // Retry rate-limited events using exponential backoff
      if (rateLimitedEventIds.length > 0) {
        const retryableEvents = rateLimitedEventIds.filter(id => {
          const count = retryCount.get(id) || 0;
          return count < maxRetries;
        });

        if (retryableEvents.length > 0) {
          // Extract Retry-After from response headers if present
          const retryAfterSeconds = extractRetryAfterSeconds(response);
          if (retryAfterSeconds) {
            await this.rateLimiter.handleRateLimitResponse(externalUserId, retryAfterSeconds);
          }

          this.logger.log(
            `[getEventsBatch] Retrying ${retryableEvents.length} rate-limited events after ${retryAfterSeconds}s`
          );

          // Wait for the retry-after duration before retrying
          if (retryAfterSeconds) {
            await new Promise(resolve => setTimeout(resolve, retryAfterSeconds * 1000));
          }

          // Retry the batch (executeGraphApiCall will handle its own retry logic)
          const retriedEvents = await this.getEventsBatchInternal(
            retryableEvents,
            externalUserId,
            retryCount,
            maxRetries
          );

          events.push(...retriedEvents);
        } else {
          this.logger.error(
            `[getEventsBatch] ${rateLimitedEventIds.length} events exceeded max retries - DATA LOSS WARNING`
          );
        }
      }

      return events;
    } catch (error) {
      const errorMessage =
        error instanceof Error ? error.message : 'Unknown error';
      this.logger.error(
        `[getEventsBatch] Batch request failed for user ${externalUserId}: ${errorMessage}`
      );
      throw error;
    } finally {
      // Always release permit
      this.rateLimiter.releasePermit(externalUserId);
    }
  }

  /**
   * Stream calendar events in chunks for memory efficiency
   *
   * This method uses an async generator pattern to stream events in configurable batch sizes,
   * minimizing memory usage for large calendars. Events are fetched from Microsoft Graph API
   * using the calendarView endpoint with pagination and automatic retry logic.
   *
   * @param externalUserId - External user ID
   * @param options - Optional configuration
   * @param options.startDate - Optional start date filter (defaults to today)
   * @param options.endDate - Optional end date filter (defaults to 5 years from now)
   * @param options.batchSize - Number of events to yield per chunk (default 100)
   * @yields Chunks of events (Event[])
   * @throws Error if authentication fails or API requests fail after retries
   *
   * @example
   * // Basic usage - stream all events with default settings
   * for await (const events of calendarService.importEventsStream('user-123')) {
   *   console.log(`Processing ${events.length} events`);
   *   // Process events in batches of 100
   * }
   *
   * @example
   * // Stream events with custom date range
   * const startDate = new Date('2024-01-01');
   * const endDate = new Date('2024-12-31');
   *
   * for await (const events of calendarService.importEventsStream('user-123', {
   *   startDate,
   *   endDate,
   *   batchSize: 50
   * })) {
   *   // Process 2024 events in batches of 50
   *   await saveEventsToDatabase(events);
   * }
   *
   * @example
   * // Collect all events (memory-intensive for large calendars)
   * const allEvents: Event[] = [];
   * for await (const chunk of calendarService.importEventsStream('user-123')) {
   *   allEvents.push(...chunk);
   * }
   * console.log(`Total events: ${allEvents.length}`);
   *
   * @example
   * // Stream with progress tracking
   * let totalProcessed = 0;
   * const stream = calendarService.importEventsStream('user-123', { batchSize: 200 });
   *
   * for await (const events of stream) {
   *   totalProcessed += events.length;
   *   console.log(`Progress: ${totalProcessed} events processed`);
   *
   *   // Process events with custom logic
   *   for (const event of events) {
   *     await processEvent(event);
   *   }
   * }
   *
   * @remarks
   * - Memory footprint: ~1MB constant vs 10-30MB for loading all events
   * - Automatic exponential backoff retry (3 attempts) on API failures
   * - 200ms delay between API pages to respect rate limits
   * - Emits IMPORT_COMPLETED event when streaming finishes
   * - Uses calendarView endpoint which automatically expands recurring events
   */
  async *importEventsStream(
    externalUserId: string,
    options?: {
      startDate?: Date;
      endDate?: Date;
      batchSize?: number;
    }
  ): AsyncGenerator<Event[], void, unknown> {
    const batchSize = options?.batchSize ?? 100;

    try {
      this.logger.log(
        `Starting event stream for user ${externalUserId} (batchSize: ${batchSize})`
      );

      const { resourceBase } = await this.resolveGraphAuth(externalUserId);
      const client = this.createAuthRefreshingClient(externalUserId);

      // Build request URL
      const requestUrl = this.buildRequestUrl(options, batchSize, resourceBase);

      let nextLink: string | undefined = requestUrl;
      const buffer: Event[] = [];
      let totalFetched = 0;

      // Fetch pages and yield chunks
      while (nextLink) {
        this.logger.debug(`Fetching page: ${nextLink}`);

        // Fetch with retry logic and rate limiting
        const response = (await executeGraphApiCall(
          () => client.api(nextLink as string)
            .header('Prefer', 'IdType="ImmutableId"')
            .get(),
          {
            logger: this.logger,
            resourceName: `calendarView for user ${externalUserId}`,
            rateLimiter: this.rateLimiter,
            userId: externalUserId,
          }
        )) as { value: Event[]; "@odata.nextLink"?: string };

        const items: Event[] = response.value;
        buffer.push(...items);
        totalFetched += items.length;

        // Log the buffer ids
        this.logger.log(`Buffer length: [${buffer.map(e => e.id).join(', ')}]`);

        // Yield when buffer reaches batch size
        while (buffer.length >= batchSize) {
          const chunk = buffer.splice(0, batchSize);
          this.logger.debug(
            `Yielding chunk of ${chunk.length} items (total fetched: ${totalFetched})`
          );
          yield chunk;
        }

        nextLink = response["@odata.nextLink"];
      }

      // Yield remaining items in buffer
      if (buffer.length > 0) {
        this.logger.debug(`Yielding final chunk of ${buffer.length} items`);
        yield buffer;
      }

      this.logger.log(
        `Completed streaming ${totalFetched} events for user ${externalUserId}`
      );

      // Emit completion event with metadata
      this.eventEmitter.emit(OutlookEventTypes.IMPORT_COMPLETED, {
        userId: externalUserId,
        totalEvents: totalFetched,
      });
    } catch (error) {
      const errorMessage =
        error instanceof Error ? error.message : "Unknown error";
      this.logger.error(
        `Error streaming events for user ${externalUserId}: ${errorMessage}`
      );
      throw error;
    }
  }

  async handleOutlookWebhookV2(
    notificationItem: ChangeNotification,
    webhookTraceId?: string,
  ) {
    if (!notificationItem.subscriptionId) {
      this.logger.error(`Subscription ID is required`);
      return { success: false, message: `Subscription ID is required` };
    }

    try {
      const subscription = await this.subscriptionService.getSubscription(notificationItem.subscriptionId);

      if (!subscription) {
        this.logger.error(`Subscription not found for subscriptionId: ${notificationItem.subscriptionId}`);
        return { success: false, message: `Subscription not found for subscriptionId: ${notificationItem.subscriptionId}` };
      }

      this.logger.log(
        `[WEBHOOK_IDENTIFIED] webhookTraceId=${webhookTraceId || 'none'}, userId=${subscription.userId}, subscriptionId=${subscription.subscriptionId}`
      );

      // Track notification arrival so verifySubscriptionHealth can detect stale subscriptions.
      this.subscriptionService.trackNotificationReceived(subscription.subscriptionId);

      this.eventEmitter.emit(OutlookEventTypes.EVENT_NOTIFICATION, {
        userId: subscription.userId,
        subscriptionId: subscription.subscriptionId,
        clientState: subscription.clientState,
        resource: notificationItem,
        changeType: notificationItem.changeType,
        webhookTraceId,
      });

      return { success: true, message: 'Notification processed' };
    } catch (error) {
      const errorMessage = error instanceof Error ? error.message : 'Unknown error';
      this.logger.error(`Error handling Outlook webhook v2: ${errorMessage}`);
      return { success: false, message: errorMessage };
    }
  }

  /**
   * Stream instances of a specific recurring event series
   *
   * Uses the Microsoft Graph /me/events/{seriesMasterId}/instances endpoint to fetch
   * only the expanded occurrences of a specific recurring event within a date range.
   * This is more targeted than calendarView which returns ALL events.
   *
   * @param seriesMasterId - The ID of the recurring event series master
   * @param externalUserId - External user ID
   * @param options - Optional date range and batch size
   * @yields Batches of Event instances for the recurring series
   */
  async *getRecurringEventInstances(
    seriesMasterId: string,
    externalUserId: string,
    options?: { startDate?: Date; endDate?: Date; batchSize?: number }
  ): AsyncGenerator<Event[], void, unknown> {
    const batchSize = options?.batchSize ?? 100;

    try {
      const { resourceBase } = await this.resolveGraphAuth(externalUserId);
      // Re-resolve the token per request: a series expansion can be queued/retried
      // for many minutes inside a large reconcile, outliving a token captured once.
      const client = this.createAuthRefreshingClient(externalUserId);

      const now = new Date();
      const startDate = options?.startDate ?? new Date(now.getFullYear(), now.getMonth() - 1, now.getDate());
      const endDate = options?.endDate ?? new Date(now.getFullYear(), now.getMonth() + 6, now.getDate());

      // Microsoft Graph API's endDateTime parameter is EXCLUSIVE (only returns occurrences starting BEFORE this time).
      // To include occurrences that happen ON the end date, we add 1 day to make it inclusive.
      // Example: For a weekly Tuesday series ending Jan 28, without this adjustment, the Jan 28 occurrence
      // (starting at 10:00 AM) would be excluded because it doesn't start before midnight Jan 28.
      const inclusiveEndDate = new Date(endDate);
      inclusiveEndDate.setDate(inclusiveEndDate.getDate() + 1);

      this.logger.log(
        `[getRecurringEventInstances] Fetching instances for series ${seriesMasterId} from ${startDate.toISOString()} to ${endDate.toISOString()} (API endDateTime: ${inclusiveEndDate.toISOString()})`
      );

      let nextLink: string | undefined =
        `${resourceBase}/events/${seriesMasterId}/instances?startDateTime=${startDate.toISOString()}&endDateTime=${inclusiveEndDate.toISOString()}&$top=${batchSize}`;

      const buffer: Event[] = [];
      let totalFetched = 0;

      while (nextLink) {
        const response = (await executeGraphApiCall(
          () => client.api(nextLink as string)
            .header('Prefer', 'IdType="ImmutableId"')
            .get(),
          {
            logger: this.logger,
            resourceName: `recurring event instances for series ${seriesMasterId}`,
            rateLimiter: this.rateLimiter,
            userId: externalUserId,
            // Deliberately far below the executor's default of 10.
            //
            // This call runs inside calendar-hub's drift fix, which holds the delta
            // cursor when it fails and re-runs the whole mailbox on the next pass —
            // so the reconcile schedule is ALREADY the retry loop for this operation.
            // A second, nested ladder only decides how long we sleep before handing
            // control back to it.
            //
            // Production over 7 days: 422 ladders started, 344 exhausted all ten
            // attempts anyway (82%), and 49 of the 78 recoveries happened on the
            // first retry. Attempts 3-10 rescued ~15 calls while sleeping
            // 1+2+…+512s ≈ 17 minutes each — ~98 hours of wall clock in a week, all
            // of it inside a reconciliation holding a cursor.
            //
            // Two retries keep the cheap wins (~2/3 of them) and cap the ladder at
            // 3s, so a throttled series fails the reconcile in seconds instead of
            // stalling it for 42 minutes.
            maxRetries: RECURRING_INSTANCE_MAX_RETRIES,
          }
        )) as { value: Event[]; '@odata.nextLink'?: string };

        const items: Event[] = response.value;
        buffer.push(...items);
        totalFetched += items.length;

        while (buffer.length >= batchSize) {
          const chunk = buffer.splice(0, batchSize);
          yield chunk;
        }

        nextLink = response['@odata.nextLink'];
      }

      if (buffer.length > 0) {
        yield buffer;
      }

      this.logger.log(
        `[getRecurringEventInstances] Completed: ${totalFetched} instances for series ${seriesMasterId}`
      );
    } catch (error) {
      // A Graph SDK error carries its detail on statusCode/code/body, not on
      // .message — which is often empty. Reading .message alone logged a bare
      // trailing colon in production and made this path undiagnosable.
      const details = extractErrorInfo(error);
      this.logger.error(
        `[getRecurringEventInstances] Error fetching instances for series ${seriesMasterId}: ` +
        `status=${details.statusCode} code=${details.code} type=${details.type} ${details.message}`
      );
      throw error;
    }
  }

  /**
   * Initialize delta sync tracking without importing events
   *
   * Call this AFTER manual import to establish baseline for incremental sync.
   * This method initializes the delta link, allowing you to track ALL future
   * calendar changes regardless of date range.
   *
   * Use case:
   * 1. Import events in a specific date range (e.g., next 3 months) using importEventsStream
   * 2. Call this method to enable tracking of ALL future changes (not limited to that range)
   *
   * Note: This method fetches all current events from Microsoft Graph to establish
   * the delta baseline, but the events are intentionally not returned. Use
   * importEventsStream for initial import, then call this to enable webhooks.
   *
   * @param externalUserId - External user ID
   *
   * @example
   * await calendarService.initializeDeltaSync(userId);
   * → Enables tracking of ALL future calendar changes (not limited to a window range)
   */
  async initializeDeltaSync(externalUserId: string): Promise<void> {
    this.logger.log(`Initializing delta sync tracking for user ${externalUserId}`);

    try {
      const { resourceBase } = await this.resolveGraphAuth(externalUserId);
      const client = this.createAuthRefreshingClient(externalUserId);

      // Convert external ID to internal ID
      const internalUserId = await this.userIdConverter.externalToInternal(externalUserId, {cache: false});

      // Initialize delta link WITHOUT date range = tracks ALL events going forward
      // Events returned are intentionally ignored - we only need the delta token
      await this.deltaSyncService.initializeDeltaLink(
        client,
        `${resourceBase}/events/delta`,
        internalUserId,
        ResourceType.CALENDAR
      );

      this.logger.log(`Delta tracking enabled for user ${externalUserId} (all events)`);
    } catch (error) {
      this.logger.error(
        `Failed to initialize delta sync for user ${externalUserId}: ${
          error instanceof Error ? error.message : "Unknown error"
        }`
      );
      throw error;
    }
  }

  /**
   * Fetch and process all pending delta changes for a user.
   *
   * Public entry point for on-demand delta sync (e.g. missed lifecycle events,
   * health-check recovery). Fetches changes via the delta API and emits
   * domain events for each change so downstream listeners can react.
   *
   * @param externalUserId - External user ID from the host application
   * @param subscriptionId - Optional subscription ID for event correlation
   * @returns Number of changes processed
   */
  async syncDeltaChanges(
    externalUserId: string,
    subscriptionId?: string,
  ): Promise<number> {
    const internalUserId = await this.userIdConverter.externalToInternal(externalUserId);

    const allChanges = await this.fetchAndSortChanges(externalUserId);

    if (allChanges.length === 0) {
      this.logger.debug(`[syncDeltaChanges] No pending changes for user ${externalUserId}`);
      return 0;
    }

    this.logger.log(
      `[syncDeltaChanges] Processing ${allChanges.length} delta changes for user ${externalUserId}`
    );

    for (const change of allChanges) {
      this.processDeltaEventChange(
        change,
        internalUserId,
        subscriptionId || '',
        '/me/events',
      );
    }

    this.logger.log(
      `[syncDeltaChanges] Completed: ${allChanges.length} changes processed for user ${externalUserId}`
    );

    return allChanges.length;
  }

  /**
   * Process delta changes using streaming mode (page-by-page)
   * Lower memory footprint, processes each page immediately as it arrives
   *
   * @param externalUserId External user ID
   * @param subscriptionId Subscription ID
   * @param resource Resource path
   * @returns Number of events processed
   */
  private async processChangesStreaming(
    internalUserId: number,
    subscriptionId: string,
    resource: string,
    webhookTraceId?: string,
  ): Promise<number> {
    let totalProcessed = 0;
    let batchCount = 0;

    const externalUserId = await this.userIdConverter.internalToExternal(internalUserId);
    this.logger.log(`[processChangesStreaming] Using STREAMING mode for user ${internalUserId}, webhookTraceId=${webhookTraceId || 'none'}`);

    // saveDeltaLink=false: peek at changes to emit trigger events without advancing the
    // cursor the reconciliation owns (see processChangesBuffering for the full rationale).
    for await (const changeBatch of this.streamCalendarChanges(externalUserId, false, undefined, false)) {
      batchCount++;
      this.logger.log(`[processChangesStreaming] Processing batch ${batchCount} with ${changeBatch.length} changes`);

      if (changeBatch.length === 0) {
        this.logger.warn(`[processChangesStreaming] Received empty batch ${batchCount}`);
        continue;
      }

      // Process each change in this batch
      for (const change of changeBatch) {
        this.processDeltaEventChange(
          change,
          internalUserId,
          subscriptionId,
          resource,
          webhookTraceId
        );
        totalProcessed++;
      }

      this.logger.log(`[processChangesStreaming] Batch ${batchCount} processed: ${changeBatch.length} events (total: ${totalProcessed})`);
    }

    this.logger.log(`[processChangesStreaming] Completed: ${totalProcessed} events across ${batchCount} batches`);
    return totalProcessed;
  }

  /**
   * Process delta changes using buffering mode (fetch all, then process)
   * Higher memory usage but fewer backend calls
   *
   * @param externalUserId External user ID
   * @param subscriptionId Subscription ID
   * @param resource Resource path
   * @returns Number of events processed
   */
  private async processChangesBuffering(
    internalUserId: number,
    subscriptionId: string,
    resource: string,
    webhookTraceId?: string,
  ): Promise<number> {
    const externalUserId = await this.userIdConverter.internalToExternal(internalUserId);

    this.logger.log(`[processChangesBuffering] Using BUFFERING mode for user ${internalUserId}, webhookTraceId=${webhookTraceId || 'none'}`);

    // Peek at the changed events WITHOUT advancing the delta cursor. The emitted
    // events trigger the reconciliation (nestjs-calendar-hub), which re-reads the
    // same cursor, persists the change durably, and only then commits the cursor.
    // Advancing here would leave the reconciliation reading an already-advanced
    // cursor (0 changes) and silently drop the event.
    const allChanges = await this.fetchAndSortChanges(externalUserId, false, undefined, false);

    if (allChanges.length === 0) {
      this.logger.warn(`[processChangesBuffering] No changes found`);
      return 0;
    }

    this.logger.log(`[processChangesBuffering] Fetched ${allChanges.length} changes, processing batch`);

    let totalProcessed = 0;

    // Process all changes
    for (const change of allChanges) {
      this.processDeltaEventChange(
        change,
        internalUserId,
        subscriptionId,
        resource,
        webhookTraceId
      );
      totalProcessed++;
    }

    this.logger.log(`[processChangesBuffering] Completed: ${totalProcessed} events processed`);
    return totalProcessed;
  }

  /**
   * Process a single delta event change and emit appropriate event
   * @param change The delta event change to process
   * @param externalUserId External user ID
   * @param subscriptionId Subscription ID
   * @param resource Resource path
   */
  private processDeltaEventChange(
    change: Event,
    internalUserId: number,
    subscriptionId: string,
    resource: string,
    webhookTraceId?: string,
  ): void {
    const eventType = detectEventType(change);

    this.logger.debug(
      `[processDeltaEventChange] Event ${change.id || "unknown"}: created=${change.createdDateTime}, modified=${change.lastModifiedDateTime}, type=${eventType}, webhookTraceId=${webhookTraceId || 'none'}`
    );

    const resourceData: OutlookResourceData = {
      id: change.id || "",
      userId: internalUserId,
      subscriptionId,
      resource,
      changeType: EVENT_TYPE_TO_CHANGE_TYPE[eventType],
      data: change as unknown as Record<string, unknown>,
      webhookTraceId,
    };

    // Emit the event
    this.eventEmitter.emit(eventType, resourceData);

    this.logger.log(
      `[processDeltaEventChange] Emitted ${eventType} for event ID: ${change.id || "unknown"}, webhookTraceId=${webhookTraceId || 'none'}`
    );
  }

  /**
   * Validate webhook subscription and extract user ID
   * @param subscriptionId - Subscription ID from notification
   * @param clientState - Client state from notification
   * @returns Validation result with user ID or error
   */
  private async validateWebhookSubscription(
    subscriptionId: string | undefined,
    clientState: string | null | undefined
  ): Promise<{ success: boolean; internalUserId?: number; message?: string }> {
    // Find the subscription in our database to verify it's legitimate
    const subscription =
      await this.subscriptionService.getSubscription(
        subscriptionId || ""
      );

    if (!subscription) {
      this.logger.warn(
        `Unknown subscription ID: ${subscriptionId || "unknown"}`
      );
      return { success: false, message: "Unknown subscription" };
    }

    // Verify the client state for additional security. A subscription with no
    // stored clientState is unverifiable — fail closed rather than skip the check.
    if (!subscription.clientState || clientState !== subscription.clientState) {
      this.logger.warn(
        subscription.clientState
          ? "Client state mismatch"
          : "Subscription has no stored clientState; cannot verify notification"
      );
      return { success: false, message: "Client state mismatch" };
    }

    const internalUserId = subscription.userId;

    if (!internalUserId) {
      this.logger.warn(
        "Could not determine internal user ID from client state"
      );
      return { success: false, message: "Invalid client state format" };
    }

    return { success: true, internalUserId };
  }

  /**
   * Build request URL for event import
   * @param options - Import options
   * @param batchSize - Batch size for pagination
   * @returns Request URL
   */
  private buildRequestUrl(
    options?: {
      startDate?: Date;
      endDate?: Date;
    },
    batchSize?: number,
    resourceBase: string = '/me'
  ): string {
    // Build the request URL for full import with date range
    // Use calendarView for proper date range queries and recurring event handling
    // Microsoft Graph API limits calendarView to max 1825 days (5 years) total range
    const dateinterval = 5 * 365 * 24 * 60 * 60 * 1000; // 5 years
    const defaultStartDate = new Date(); // Today
    const defaultEndDate = new Date(Date.now() + dateinterval); // 5 years from now
    const startDate = options?.startDate ?? defaultStartDate;
    const endDate = options?.endDate ?? defaultEndDate;

    const startDateStr = startDate.toISOString();
    const endDateStr = endDate.toISOString();

    // Build base URL with required parameters
    let url = `${resourceBase}/calendarView?startDateTime=${startDateStr}&endDateTime=${endDateStr}`;

    // Add ordering and pagination
    url += `&$orderby=start/dateTime&$top=${batchSize ?? 100}`;

    return url;
  }
}
