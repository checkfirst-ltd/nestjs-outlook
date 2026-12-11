import { randomUUID } from "crypto";
import { Injectable, Logger, Inject, forwardRef, Optional } from '@nestjs/common';
import { EventEmitter2 } from '@nestjs/event-emitter';
import { Cron } from '@nestjs/schedule';
import { InjectRepository } from '@nestjs/typeorm';
import { Repository, Not } from 'typeorm';
import axios from 'axios';
import { Subscription, BatchRequestPayload, BatchResponsePayload, BatchResponse } from '../../types';
import { MicrosoftAuthService } from '../auth/microsoft-auth.service';
import { AppOnlyAuthService } from '../auth/app-only-auth.service';
import { OutlookWebhookSubscriptionRepository } from '../../repositories/outlook-webhook-subscription.repository';
import { OutlookWebhookSubscription } from '../../entities/outlook-webhook-subscription.entity';
import { MicrosoftUser } from '../../entities/microsoft-user.entity';
import { MICROSOFT_CONFIG, OUTLOOK_LOCK_STORE } from '../../constants';
import { MicrosoftOutlookConfig } from '../../interfaces/config/outlook-config.interface';
import { OutlookEventTypes } from '../../enums/event-types.enum';
import { MicrosoftUserStatus } from '../../enums/microsoft-user-status.enum';
import { UserIdConverterService } from '../shared/user-id-converter.service';
import { GraphRateLimiterService } from '../shared/graph-rate-limiter.service';
import { OutlookLockStore } from '../shared/outlook-lock.store';
import { executeGraphApiCall } from '../../utils/outlook-api-executor.util';

/**
 * Microsoft Graph API subscription structure
 */
export interface MicrosoftSubscription {
  id: string;
  resource: string;
  changeType?: string;
  clientState?: string;
  notificationUrl?: string;
  expirationDateTime?: string;
  creatorId?: string;
}

/**
 * Filter function for subscriptions
 */
export type SubscriptionFilter = (subscription: MicrosoftSubscription) => boolean;

/**
 * Options for subscription cleanup
 */
export interface SubscriptionCleanupOptions {
  accessToken: string;
  filter?: SubscriptionFilter;
}

/**
 * Result of subscription cleanup operation
 */
export interface SubscriptionCleanupResult {
  totalFound: number;
  successfullyDeleted: number;
  failedToDelete: number;
  deletedSubscriptionIds: string[];
  errors: Array<{ subscriptionId: string; error: string }>;
}

/**
 * Result of bulk subscription delete operation for disconnect flow
 */
export interface BulkSubscriptionDeleteResult {
  totalFound: number;
  successfullyDeleted: number;
  failedToDelete: number;
  localOnlyDeactivated: number;
  deletedSubscriptionIds: string[];
  errors: Array<{ subscriptionId: string; error: string }>;
}

/**
 * Options for creating an app-only webhook subscription.
 * Used when the application authenticates on behalf of a tenant
 * rather than a specific user.
 */
export interface AppOnlySubscriptionOptions {
  /**
   * Microsoft tenant ID (Azure AD tenant/directory ID).
   * Format: GUID (e.g., "12345678-1234-1234-1234-123456789abc")
   */
  tenantId: string;

  /**
   * Microsoft user ID (immutable ID) for the user whose events to subscribe to.
   * This is the Azure AD object ID or immutable ID of the user.
   */
  microsoftUserId: string;

  /**
   * External user ID from the host application.
   * Used for correlation and stored in the subscription record.
   */
  externalUserId: string;

  /**
   * Optional: Internal user ID if already known.
   * If not provided, will be resolved from externalUserId.
   */
  internalUserId?: number;

  /**
   * Optional: subscription ids the create must NOT remove from the user's existing calendar
   * subscriptions. See {@link CreateWebhookSubscriptionOptions.preserveSubscriptionIds}.
   */
  preserveSubscriptionIds?: readonly string[];
}

/**
 * Options for creating a delegated webhook subscription.
 */
export interface CreateWebhookSubscriptionOptions {
  /**
   * Subscription ids the create must NOT remove (at Microsoft or locally) when it clears the
   * user's existing calendar subscriptions before creating the new one.
   *
   * The health check's expired-subscription recovery passes the expired rows it is replacing,
   * so a failed create leaves them active for the next run to retry. It deactivates them itself
   * only after the create succeeds.
   */
  preserveSubscriptionIds?: readonly string[];
}

/**
 * The `reason` carried by {@link OutlookEventTypes.SUBSCRIPTION_RECREATED} and
 * {@link OutlookEventTypes.SUBSCRIPTION_RECREATION_FAILED} when this service recreates a
 * subscription:
 * - `renewal_404`: a renewal found the subscription gone at Microsoft.
 * - `health_check_404`: the health check found the subscription gone at Microsoft.
 * - `health_check_expired`: the health check found a row still active after its expiry, for
 *   example after a token outage longer than the 72 h subscription lifetime.
 */
export type SubscriptionRecreatedReason = 'renewal_404' | 'health_check_404' | 'health_check_expired';

// ─── Health-check tuning constants ──────────────────────────────────
/** Microsoft Graph batch API allows at most 20 inner requests per /$batch call. */
const GRAPH_BATCH_SIZE = 20;
/** Only subs expiring within this window get a Graph /subscriptions/{id} verification call. */
const HEALTH_CHECK_WINDOW_HOURS = 24;
/** A sub expiring within this window is force-renewed during the health check. */
const FORCE_RENEWAL_WINDOW_HOURS = 12;
/** A sub with no notifications in this window is treated as stale. */
const STALE_NOTIFICATION_THRESHOLD_HOURS = 24;
/**
 * Max users one instance attempts to recover in one expired-subscription recovery pass. Bounds
 * the run's length (each recreate is a token + Graph create + validation callback) after a long
 * outage. Users past the cap are logged as deferred and picked up by the next 6-hourly run.
 * Users skipped because another instance holds their lock do not count toward it.
 */
const EXPIRED_RECOVERY_MAX_USERS_PER_RUN = 500;
/**
 * TTL of the per-user expired-recovery lock. A recreate takes seconds; the TTL only bounds how
 * long a crashed holder blocks the user.
 */
const EXPIRED_RECOVERY_LOCK_TTL_MS = 10 * 60 * 1000;

/**
 * Per-pass counters for the health check. Helpers return a freshly-allocated
 * instance and the orchestrator sums them — no shared mutable state.
 */
interface HealthCheckCounters {
  verified: number;
  recreated: number;
  renewed: number;
  staleDetected: number;
  /** Subs (verify pass) plus users (expired-recovery pass) that failed and will be retried. */
  failed: number;
  /** Users whose expired-but-active subscriptions were recreated. */
  recoveredExpired: number;
  /** Users whose expired rows were deactivated because the user is missing or inactive. */
  expiredDeactivated: number;
  /** Users with expired rows left for the next run because the per-run cap was reached. */
  expiredDeferred: number;
}

function emptyHealthCheckCounters(): HealthCheckCounters {
  return {
    verified: 0,
    recreated: 0,
    renewed: 0,
    staleDetected: 0,
    failed: 0,
    recoveredExpired: 0,
    expiredDeactivated: 0,
    expiredDeferred: 0,
  };
}

/** Fisher–Yates shuffle; returns the same array. */
function shuffleInPlace<T>(items: T[]): T[] {
  for (let i = items.length - 1; i > 0; i--) {
    const j = Math.floor(Math.random() * (i + 1));
    [items[i], items[j]] = [items[j], items[i]];
  }
  return items;
}

/** Outcome of the expired-subscription recovery for one user. */
type ExpiredRecoveryOutcome =
  /** Recreated, old rows deactivated, catch-up event emitted. */
  | 'recovered'
  /** Token or create failed (transient); rows left untouched for the next run. */
  | 'failed'
  /** User missing or inactive (permanent); rows deactivated without a recreate. */
  | 'deactivated'
  /** Another instance holds the user's lock, or the user no longer needs recovery. */
  | 'skipped';

/**
 * Centralized service for managing Microsoft Graph API subscriptions
 * Handles creation, renewal, deletion, health checks, and cleanup of
 * webhook subscriptions for calendar, email, and other Microsoft integrations
 */
@Injectable()
export class MicrosoftSubscriptionService {
  private readonly logger = new Logger(MicrosoftSubscriptionService.name);
  private readonly graphApiBaseUrl = 'https://graph.microsoft.com/v1.0';
  private readonly msAuthUrl = 'https://login.microsoftonline.com/common/oauth2/v2.0';

  constructor(
    @Inject(forwardRef(() => MicrosoftAuthService))
    private readonly microsoftAuthService: MicrosoftAuthService,
    @Optional()
    @Inject(forwardRef(() => AppOnlyAuthService))
    private readonly appOnlyAuthService: AppOnlyAuthService | null,
    private readonly webhookSubscriptionRepository: OutlookWebhookSubscriptionRepository,
    private readonly eventEmitter: EventEmitter2,
    @Inject(MICROSOFT_CONFIG)
    private readonly microsoftConfig: MicrosoftOutlookConfig,
    @InjectRepository(MicrosoftUser)
    private readonly microsoftUserRepository: Repository<MicrosoftUser>,
    private readonly userIdConverter: UserIdConverterService,
    private readonly rateLimiter: GraphRateLimiterService,
    // Per-user single-flight for the health check's expired-subscription recovery, shared
    // across instances when the Redis backend is configured. Optional so hand-built instances
    // keep working; without it the recovery relies on its in-step re-check alone.
    @Optional()
    @Inject(OUTLOOK_LOCK_STORE)
    private readonly lockStore: OutlookLockStore | null = null,
  ) {}

  // ─── Microsoft Graph API subscription queries ───────────────────────

  /**
   * Get all active subscriptions from Microsoft Graph API
   * @param accessToken - Valid Microsoft access token
   * @returns Array of all subscriptions
   */
  async getActiveSubscriptions(accessToken: string): Promise<MicrosoftSubscription[]> {
    try {
      const response = await executeGraphApiCall(
        () => axios.get(`${this.graphApiBaseUrl}/subscriptions`, {
          headers: {
            Authorization: `Bearer ${accessToken}`,
            'Content-Type': 'application/json',
            'Prefer': 'IdType="ImmutableId"',
          },
          timeout: 10000,
        }),
        {
          logger: this.logger,
          resourceName: 'get active subscriptions',
          maxRetries: 7,
        }
      );

      const data = response?.data as { value?: MicrosoftSubscription[] };

      return data.value || [];
    } catch (error: unknown) {
      const message = error instanceof Error ? error.message : 'Unknown error';
      this.logger.warn(`Failed to get subscriptions from Microsoft: ${message}`);
      return [];
    }
  }

  /**
   * Get subscriptions filtered by client ID pattern (client_{id}_)
   * @param clientId - The client ID to filter by
   * @param accessToken - Valid Microsoft access token
   * @returns Array of matching subscriptions
   */
  async getActiveSubscriptionsForClient(
    clientId: number,
    accessToken: string,
  ): Promise<MicrosoftSubscription[]> {
    const allSubscriptions = await this.getActiveSubscriptions(accessToken);
    return allSubscriptions.filter((sub) => sub.clientState?.includes(`client_${clientId}_`));
  }

  /**
   * Get subscriptions filtered by user ID pattern (user_{id}_)
   * @param userId - The user ID to filter by
   * @param accessToken - Valid Microsoft access token
   * @returns Array of matching subscriptions
   */
  async getActiveSubscriptionsForUser(
    userId: number,
    accessToken: string,
  ): Promise<MicrosoftSubscription[]> {
    const allSubscriptions = await this.getActiveSubscriptions(accessToken);
    return allSubscriptions.filter((sub) => sub.clientState?.includes(`user_${userId}_`));
  }

  // ─── Single subscription CRUD ───────────────────────────────────────

  /**
   * Delete a single subscription from Microsoft Graph API
   * @param subscriptionId - The subscription ID to delete
   * @param accessToken - Valid Microsoft access token
   * @throws Error if deletion fails (except 404 which is handled gracefully)
   */
  async deleteSubscription(subscriptionId: string, accessToken: string): Promise<void> {
    try {
      await executeGraphApiCall(
        () => axios.delete(`${this.graphApiBaseUrl}/subscriptions/${subscriptionId}`, {
          headers: {
            Authorization: `Bearer ${accessToken}`,
            'Prefer': 'IdType="ImmutableId"',
          },
          timeout: 10000,
        }),
        {
          logger: this.logger,
          resourceName: `delete subscription ${subscriptionId}`,
          maxRetries: 7,
          return404AsNull: true,
        }
      );
      this.logger.log(`✅ Deleted subscription ${subscriptionId} at Microsoft`);
    } catch (error: unknown) {
      throw error;
    }
  }

  /**
   * Resolve a Graph access token for a user, matching their auth mode: the tenant's app-only
   * token when the user (or an explicit `tenantId`) is tenant-mapped, the user's delegated
   * token otherwise. This is the generic, auth-mode-aware entry point — prefer it over calling
   * `MicrosoftAuthService.getUserAccessToken` (delegated-only) directly.
   *
   * Tenant/app-only users never have a usable per-user delegated token (their `token_expiry` is
   * epoch-0 and no refresh token is stored), so calling `getUserAccessToken` for them only churns
   * doomed refreshes ("Access token for user ID X is expired, refreshing…"). Routing through the
   * tenant's app-only certificate token is the correct — and only working — path.
   *
   * @returns a bearer token, or `null` when none can be obtained (e.g. app-only auth is not
   *   configured for a tenant user); callers treat `null` as "skip / inconclusive".
   */
  async resolveUserAccessToken(params: {
    internalUserId: number;
    tenantId?: string | null;
    includeInactive?: boolean;
    cache?: boolean;
  }): Promise<string | null> {
    // An explicit subscription tenantId wins; otherwise derive the auth mode from the user record
    // (works for inactive users too — the tenant mapping outlives the delegated token).
    let tenantId = params.tenantId ?? null;
    if (!tenantId) {
      const user = await this.microsoftUserRepository.findOne({
        where: { id: params.internalUserId },
        relations: ['tenant'],
      });
      tenantId = user?.tenant?.tenantId ?? null;
    }

    if (tenantId) {
      return this.appOnlyAuthService
        ? await this.appOnlyAuthService.getAccessToken(tenantId)
        : null;
    }

    return this.microsoftAuthService.getUserAccessToken({
      internalUserId: params.internalUserId,
      includeInactive: params.includeInactive,
      cache: params.cache,
    });
  }

  /**
   * Verify a stored subscription still exists at Microsoft Graph, using the token that matches
   * the subscription's own auth mode: the tenant's app-only token when `tenantId` is set, the
   * owning user's delegated token otherwise. Used by the health service for `verifyAtGraph`.
   *
   * @param subscription - The stored subscription (needs `subscriptionId`, `userId`, `tenantId`).
   * @returns `'present'` (still there), `'missing'` (404 / gone), or `'unknown'` (token or Graph
   *   error — treat as inconclusive, don't act on it).
   */
  async verifySubscriptionAtGraph(
    subscription: Pick<OutlookWebhookSubscription, 'subscriptionId' | 'userId' | 'tenantId'>,
  ): Promise<'present' | 'missing' | 'unknown'> {
    try {
      let accessToken: string | null = null;
      if (subscription.tenantId) {
        accessToken = this.appOnlyAuthService
          ? await this.appOnlyAuthService.getAccessToken(subscription.tenantId)
          : null;
      } else {
        accessToken = await this.microsoftAuthService.getUserAccessToken({
          internalUserId: subscription.userId,
          includeInactive: true,
          cache: false,
        });
      }

      if (!accessToken) {
        return 'unknown';
      }

      const response = await executeGraphApiCall(
        () => axios.get(`${this.graphApiBaseUrl}/subscriptions/${subscription.subscriptionId}`, {
          headers: {
            Authorization: `Bearer ${accessToken}`,
            'Prefer': 'IdType="ImmutableId"',
          },
          timeout: 10000,
        }),
        {
          logger: this.logger,
          resourceName: `verify subscription ${subscription.subscriptionId}`,
          maxRetries: 3,
          return404AsNull: true,
        }
      );

      return response ? 'present' : 'missing';
    } catch (error) {
      this.logger.warn(
        `[verifySubscriptionAtGraph] Could not verify subscription ${subscription.subscriptionId}: ${
          error instanceof Error ? error.message : 'Unknown error'
        }`,
      );
      return 'unknown';
    }
  }

  /**
   * Classify a stored subscription resource path as a calendar resource. Both delegated
   * (`/me/events`) and app-only (`/users/{id}/events`) calendar subscriptions end in
   * `/events`; email resources end in `/messages`.
   */
  private isCalendarResource(resource: string | null | undefined): boolean {
    return typeof resource === 'string' && resource.endsWith('/events');
  }

  /**
   * Remove any already-active CALENDAR webhook subscription for a user before a new one
   * is created, so a mailbox never has two live calendar subscriptions firing duplicate
   * notifications.
   *
   * Runs across BOTH auth modes, keyed by the shared internal `userId` on every
   * subscription row: a delegated user who joins a tenant (app-only create) has their old
   * `/me/events` sub removed, and an app-only-mapped user who later connects delegated has
   * their old `/users/{id}/events` sub removed.
   *
   * Best-effort: each stale sub is deleted at Microsoft with the token matching the
   * subscription's own auth mode (app-only token when `tenantId` is set, the user's
   * delegated token otherwise) and always deactivated locally. A missing token or a failed
   * Graph delete is logged and the row is still deactivated — the guard never throws, so it
   * cannot block creation of the new subscription.
   *
   * Uses the low-level `deleteSubscription` + `deactivateSubscription` rather than
   * `deleteWebhookSubscription`, deliberately skipping the user-lifecycle side effect that
   * would mark the user inactive when their "last" subscription is removed.
   *
   * @param internalUserId - Internal MicrosoftUser id shared by all of the user's subs.
   * @param correlationId - Correlation id from the calling create flow, for log tracing.
   * @param preserveSubscriptionIds - Subscriptions to leave alone; the caller handles them.
   */
  private async removeExistingCalendarSubscriptionsForUser(
    internalUserId: number,
    correlationId: string,
    preserveSubscriptionIds: readonly string[] = [],
  ): Promise<void> {
    try {
      const preserved = new Set(preserveSubscriptionIds);
      const active = await this.webhookSubscriptionRepository.findAllActiveByUserId(internalUserId);
      const staleCalendarSubs = active.filter(
        (sub) => this.isCalendarResource(sub.resource) && !preserved.has(sub.subscriptionId),
      );

      if (staleCalendarSubs.length === 0) {
        return;
      }

      this.logger.log(
        `[${correlationId}] Removing ${staleCalendarSubs.length} existing calendar ` +
        `subscription(s) for user ${internalUserId} before creating a new one`,
      );

      // Tiny per-user set — process sequentially; deleteSubscription carries its own 429
      // backoff/retry so we stay within Graph rate limits.
      for (const sub of staleCalendarSubs) {
        try {
          let accessToken: string | null = null;
          if (sub.tenantId) {
            // App-only subscription — delete with the tenant's app-only token.
            accessToken = this.appOnlyAuthService
              ? await this.appOnlyAuthService.getAccessToken(sub.tenantId)
              : null;
          } else {
            // Delegated subscription — delete with the user's delegated token.
            accessToken = await this.microsoftAuthService.getUserAccessToken({
              internalUserId,
              includeInactive: true,
              cache: false,
            });
          }

          if (accessToken) {
            await this.deleteSubscription(sub.subscriptionId, accessToken);
          } else {
            this.logger.warn(
              `[${correlationId}] No token available to delete subscription ` +
              `${sub.subscriptionId} at Microsoft; deactivating locally only`,
            );
          }
        } catch (error) {
          this.logger.warn(
            `[${correlationId}] Failed to delete existing subscription ${sub.subscriptionId} ` +
            `at Microsoft: ${error instanceof Error ? error.message : 'Unknown error'}. ` +
            `Deactivating locally.`,
          );
        } finally {
          // Always drop the local row so it stops being treated as active, even if the
          // Microsoft-side delete failed (the sub expires there within ≤3 days).
          try {
            await this.webhookSubscriptionRepository.deactivateSubscription(sub.subscriptionId);
          } catch (deactivateError) {
            this.logger.warn(
              `[${correlationId}] Failed to deactivate subscription ${sub.subscriptionId} ` +
              `locally: ${deactivateError instanceof Error ? deactivateError.message : 'Unknown error'}`,
            );
          }
        }
      }
    } catch (error) {
      // Never let dedup block a fresh subscription — log and continue.
      this.logger.warn(
        `[${correlationId}] Error while removing existing calendar subscriptions for user ` +
        `${internalUserId}: ${error instanceof Error ? error.message : 'Unknown error'}`,
      );
    }
  }

  // ─── Webhook subscription lifecycle ─────────────────────────────────

  /**
   * Creates a webhook subscription to receive notifications for calendar events
   * @param externalUserId - External user ID
   * @param options - Optional create options (see {@link CreateWebhookSubscriptionOptions})
   * @returns The created subscription data
   */
  async createWebhookSubscription(
    externalUserId: string,
    options?: CreateWebhookSubscriptionOptions,
  ): Promise<Subscription> {
    // Convert external user ID to internal database ID
    const internalUserId = await this.userIdConverter.externalToInternal(externalUserId, {cache: false});

    const correlationId = `webhook-${internalUserId}-${Date.now()}`;
    this.logger.log(`[${correlationId}] Starting webhook subscription creation for user ${internalUserId}`);

    // Drop any existing calendar subscription for this user (e.g. an app-only sub from a
    // prior tenant mapping) so the mailbox isn't double-subscribed. Best-effort, never throws.
    await this.removeExistingCalendarSubscriptionsForUser(
      internalUserId,
      correlationId,
      options?.preserveSubscriptionIds,
    );

    try {
      // Get a valid access token for this user
      this.logger.log(`[${correlationId}] Fetching access token for user ${internalUserId}`);

      const accessToken =
        await this.microsoftAuthService.getUserAccessToken({internalUserId, cache: false});

      this.logger.log(`[${correlationId}] Successfully obtained access token`);

      // Set expiration date (max 3 days as per Microsoft documentation)
      const expirationDateTime = new Date();
      expirationDateTime.setHours(expirationDateTime.getHours() + 72); // 3 days from now

      const appUrl =
        this.microsoftConfig.backendBaseUrl || "http://localhost:3000";
      const basePath = this.microsoftConfig.basePath;
      const basePathUrl = basePath ? `${appUrl}/${basePath}` : appUrl;

      const webhookPath = this.microsoftConfig.calendarWebhookPath || '/calendar/webhook/notification';
      const notificationUrl = `${basePathUrl}${webhookPath}`;

      // Generate the clientState we bind to this subscription. It must never be
      // empty — an empty stored value makes notifications unverifiable downstream.
      const clientState = `user_${internalUserId}_${randomUUID()}`;

      // Create subscription payload
      const subscriptionData = {
        changeType: "created,updated,deleted",
        notificationUrl,
        // Add lifecycleNotificationUrl for increased reliability
        lifecycleNotificationUrl: notificationUrl,
        resource: "/me/events",
        expirationDateTime: expirationDateTime.toISOString(),
        clientState,
      };

      this.logger.log(
        `[${correlationId}] Creating webhook subscription with notificationUrl: ${notificationUrl}`
      );

      this.logger.debug(
        `[${correlationId}] Subscription data: ${JSON.stringify(subscriptionData)}`
      );
      // Create the subscription with Microsoft Graph API
      this.logger.log(`[${correlationId}] Sending POST request to Microsoft Graph API`);
      const response = await executeGraphApiCall(
        () => axios.post<Subscription>(
          `${this.graphApiBaseUrl}/subscriptions`,
          subscriptionData,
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
          resourceName: `create webhook subscription for user ${internalUserId}`,
          maxRetries: 7,
        }
      );

      if (!response?.data) {
        throw new Error('Subscription creation returned null response');
      }

      this.logger.log(
        `[${correlationId}] Created webhook subscription ${response.data.id || "unknown"} for user ${internalUserId}`
      );

      // Persist the clientState we generated. Microsoft normally echoes it back;
      // if it didn't, fall back to our own value so the stored value is never empty.
      const storedClientState = response.data.clientState || clientState;
      if (!storedClientState) {
        throw new Error('Refusing to persist subscription with empty clientState');
      }

      // Save the subscription to the database
      this.logger.log(`[${correlationId}] Saving subscription to database (internalUserId: ${internalUserId}, externalUserId: ${externalUserId})`);
      await this.webhookSubscriptionRepository.saveSubscription({
        subscriptionId: response.data.id,
        userId: internalUserId,
        resource: response.data.resource,
        changeType: response.data.changeType,
        clientState: storedClientState,
        notificationUrl: response.data.notificationUrl,
        expirationDateTime: response.data.expirationDateTime
          ? new Date(response.data.expirationDateTime)
          : new Date(),
      });

      this.logger.log(`[${correlationId}] Successfully stored subscription in database`);
      this.logger.log(`[${correlationId}] Webhook subscription creation completed successfully`);

      return response.data;
    } catch (error) {
      if (axios.isAxiosError(error)) {
        this.logger.error(
          `[${correlationId}] Microsoft Graph API error: Status ${error.response?.status}, ` +
          `Message: ${JSON.stringify(error.response?.data)}`
        );
      } else {
        this.logger.error(`[${correlationId}] Failed to create webhook subscription:`, error);
      }
      throw new Error(`Failed to create webhook subscription: ${error instanceof Error ? error.message : 'Unknown error'}`);
    }
  }

  /**
   * Renew an existing webhook subscription
   *
   * This method validates the user exists before attempting renewal, and automatically
   * deactivates the subscription if the user is not found or inactive.
   *
   * @param subscriptionId - ID of the subscription to renew at Microsoft
   * @param internalUserId - Internal database user ID (MicrosoftUser.id primary key)
   * @returns The renewed subscription data from Microsoft Graph API
   * @throws Error if user not found (after deactivating subscription) or renewal fails
   */
  async renewWebhookSubscription(
    subscriptionId: string,
    internalUserId: number,
  ): Promise<Subscription> {
    const correlationId = `renew-${subscriptionId}-${Date.now()}`;

    try {
      this.logger.log(
        `[${correlationId}] Attempting to renew subscription ${subscriptionId} for user ${internalUserId}`
      );

      // GUARD: Validate user exists and is active
      const user = await this.microsoftUserRepository.findOne({
        where: { id: internalUserId, isActive: true }
      });

      if (!user) {
        // User doesn't exist or inactive - deactivate subscription to prevent future errors
        this.logger.warn(
          `[${correlationId}] User ${internalUserId} not found or inactive. ` +
          `Deactivating subscription ${subscriptionId}`
        );

        await this.webhookSubscriptionRepository.deactivateSubscription(
          subscriptionId
        );

        throw new Error(
          `Cannot renew subscription ${subscriptionId}: ` +
          `User ${internalUserId} not found or inactive. ` +
          `Subscription has been automatically deactivated.`
        );
      }

      this.logger.debug(
        `[${correlationId}] User ${internalUserId} validated successfully`
      );

      // Resolve the token matching the subscription's auth mode: app-only for tenant-mapped
      // users, delegated otherwise. Tenant users have no usable delegated token, so
      // getUserAccessToken would only churn failed refreshes.
      const accessToken = await this.resolveUserAccessToken({ internalUserId });
      if (!accessToken) {
        throw new Error(
          `No access token available to renew subscription ${subscriptionId} for user ${internalUserId}`
        );
      }

      this.logger.debug(`[${correlationId}] Access token obtained`);

      // Set new expiration date (max 3 days from now per Microsoft limits)
      const expirationDateTime = new Date();
      expirationDateTime.setHours(expirationDateTime.getHours() + 72);

      const renewalData = {
        expirationDateTime: expirationDateTime.toISOString(),
      };

      this.logger.debug(
        `[${correlationId}] Calling Microsoft Graph API to renew subscription`
      );

      // Make the request to Microsoft Graph API to renew the subscription with retry
      const response = await executeGraphApiCall(
        () => axios.patch<Subscription>(
          `${this.graphApiBaseUrl}/subscriptions/${subscriptionId}`,
          renewalData,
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
          resourceName: `renew webhook subscription ${subscriptionId} for user ${internalUserId}`,
          maxRetries: 7,
        }
      );

      if (!response?.data) {
        throw new Error('Subscription renewal returned null response');
      }

      this.logger.debug(
        `[${correlationId}] Microsoft Graph API returned status: ${response.status}`
      );

      // Update the expiration date in our local database
      if (response.data.expirationDateTime) {
        await this.webhookSubscriptionRepository.updateSubscriptionExpiration(
          subscriptionId,
          new Date(response.data.expirationDateTime)
        );

        this.logger.debug(
          `[${correlationId}] Updated local database with new expiration: ${response.data.expirationDateTime}`
        );
      }

      this.logger.log(
        `[${correlationId}] Successfully renewed subscription ${subscriptionId}. ` +
        `New expiration: ${response.data.expirationDateTime}`
      );

      return response.data;

    } catch (error: unknown) {
      const errorMessage = error instanceof Error ? error.message : "Unknown error";

      // Special handling for Microsoft API errors
      if (axios.isAxiosError(error)) {
        const statusCode = error.response?.status;

        // Subscription no longer exists at Microsoft — deactivate and attempt re-creation
        if (statusCode === 404) {
          const outcome = await this.handleSubscriptionNotFoundAtMicrosoft(
            subscriptionId,
            internalUserId,
            'renewal_404',
            correlationId,
          );
          if (outcome === 'recreated') {
            // The old subscription has been replaced by a fresh one.
            return {} as Subscription;
          }
          throw new Error(
            `Subscription ${subscriptionId} not found at Microsoft. ` +
            `Subscription has been deactivated and re-creation failed.`
          );
        }

        // User token issues (401, 403) — not transient, deactivate to stop zombie renewals
        if (statusCode === 401 || statusCode === 403) {
          this.logger.error(
            `[${correlationId}] Authentication failed for subscription ${subscriptionId}. ` +
            `Status: ${statusCode}, Response: ${JSON.stringify(error.response?.data)}. ` +
            `Deactivating subscription to prevent repeated failures.`
          );

          await this.webhookSubscriptionRepository.deactivateSubscription(
            subscriptionId
          );

          this.eventEmitter.emit(OutlookEventTypes.SUBSCRIPTION_AUTH_FAILED, {
            subscriptionId,
            userId: internalUserId,
            statusCode,
          });
        }

        // Rate limiting (429)
        if (statusCode === 429) {
          this.logger.warn(
            `[${correlationId}] Rate limited by Microsoft Graph API for subscription ${subscriptionId}`
          );
        }
      }

      this.logger.error(
        `[${correlationId}] Failed to renew subscription ${subscriptionId}: ${errorMessage}`
      );

      throw new Error(`Failed to renew webhook subscription: ${errorMessage}`);
    }
  }

  /**
   * Delete a calendar webhook subscription
   *
   * Deletes the subscription at Microsoft Graph API and deactivates it locally.
   * Supports both external user IDs (from host app) and internal database IDs.
   *
   * Disconnecting is a "make it so" operation, so the remote half is best-effort: a dead or
   * revoked token, an unresolvable user, a Graph 404, a Graph 5xx or a timeout are logged and
   * the local teardown still runs. Refusing to disconnect locally because Microsoft is
   * unreachable leaves the caller in a worse state than continuing — the subscription stays
   * active, the renewal cron keeps retrying it, and the user still reads as connected.
   *
   * This matches {@link deleteAllWebhookSubscriptions}, which has always behaved this way.
   *
   * @param subscriptionId - ID of the subscription to delete at Microsoft
   * @param userId - User ID (can be external string or internal number)
   * @returns True once the subscription is deactivated locally
   * @throws Error only if the local deactivation itself fails — the disconnect did not happen
   */
  async deleteWebhookSubscription(
    subscriptionId: string,
    userId: string | number,
  ): Promise<boolean> {
    const correlationId = `delete-sub-${subscriptionId}-${Date.now()}`;

    this.logger.log(
      `[${correlationId}] Deleting calendar subscription ${subscriptionId} for user ${userId}`
    );

    // Resolving the user is best-effort: a row with a missing or renamed externalUserId must
    // not stop us deactivating the subscription we were handed.
    let internalUserId: number | null = null;
    try {
      internalUserId = await this.userIdConverter.toInternalUserId(userId);
    } catch (lookupError: unknown) {
      const lookupErrorMsg = lookupError instanceof Error ? lookupError.message : 'Unknown error';
      this.logger.warn(
        `[${correlationId}] Could not resolve Microsoft user for ${userId}: ${lookupErrorMsg}. ` +
        `Deactivating subscription ${subscriptionId} locally only.`
      );

      await this.webhookSubscriptionRepository.deactivateSubscription(subscriptionId);
      return true;
    }

    // Resolve the token matching the subscription's auth mode (app-only for tenant-mapped
    // users, delegated otherwise), including inactive users since we're cleaning up.
    let accessToken: string | null = null;
    try {
      accessToken = await this.resolveUserAccessToken({
        internalUserId,
        includeInactive: true,
      });
    } catch (tokenError: unknown) {
      const tokenErrorMsg = tokenError instanceof Error ? tokenError.message : 'Unknown error';
      this.logger.warn(
        `[${correlationId}] Could not obtain access token: ${tokenErrorMsg}. ` +
        `Will deactivate subscription locally only.`
      );
    }

    if (accessToken) {
      this.logger.debug(
        `[${correlationId}] Calling Microsoft Graph API to delete subscription`
      );

      try {
        await this.deleteSubscription(subscriptionId, accessToken);

        this.logger.log(
          `[${correlationId}] Successfully deleted subscription ${subscriptionId} at Microsoft`
        );
      } catch (deleteError: unknown) {
        if (axios.isAxiosError(deleteError) && deleteError.response?.status === 404) {
          this.logger.log(
            `[${correlationId}] Subscription ${subscriptionId} not found at Microsoft (already deleted)`
          );
        } else {
          const deleteErrorMsg =
            deleteError instanceof Error ? deleteError.message : 'Unknown error';
          this.logger.warn(
            `[${correlationId}] Failed to delete subscription ${subscriptionId} at Microsoft: ` +
            `${deleteErrorMsg}. Deactivating locally anyway.`
          );
        }
      }
    } else {
      this.logger.warn(
        `[${correlationId}] No access token available for subscription ${subscriptionId}; ` +
        `deactivating locally only.`
      );
    }

    // Local teardown always runs — this is what actually disconnects the user. A failure here
    // means the disconnect genuinely did not happen, so it is allowed to propagate.
    await this.webhookSubscriptionRepository.deactivateSubscription(
      subscriptionId
    );

    this.logger.debug(
      `[${correlationId}] Deactivated subscription in local database`
    );

    // Check if user has OTHER active subscriptions before marking inactive
    const otherActiveSubscriptions = await this.webhookSubscriptionRepository.count({
      where: {
        userId: internalUserId,
        isActive: true,
        subscriptionId: Not(subscriptionId)
      }
    });

    // Only mark user inactive if this was the LAST subscription
    if (otherActiveSubscriptions === 0) {
      const updateCriteria = typeof userId === 'string' ? { externalUserId: userId } : { id: userId };
      await this.microsoftUserRepository.update(
        updateCriteria,
        { isActive: false }
      );

      this.logger.debug(
        `[${correlationId}] Marked Microsoft user as inactive - no other subscriptions remain`
      );
    } else {
      this.logger.debug(
        `[${correlationId}] User still has ${otherActiveSubscriptions} other active subscription(s), keeping user active`
      );
    }

    this.logger.log(
      `[${correlationId}] Successfully deleted calendar subscription ${subscriptionId}`
    );

    return true;
  }

  /**
   * Delete ALL active webhook subscriptions for a user (calendar, email, etc.)
   *
   * Iterates through all active subscriptions, deletes each from Microsoft Graph API,
   * and deactivates locally. Continues processing even if some deletions fail.
   * Handles 404s gracefully (subscription already gone at Microsoft).
   *
   * @param userId - User ID (can be external string or internal number)
   * @returns Result summary with success/failure counts
   */
  async deleteAllWebhookSubscriptions(
    userId: string | number,
  ): Promise<BulkSubscriptionDeleteResult> {
    const correlationId = `delete-all-subs-${Date.now()}`;

    const result: BulkSubscriptionDeleteResult = {
      totalFound: 0,
      successfullyDeleted: 0,
      failedToDelete: 0,
      localOnlyDeactivated: 0,
      deletedSubscriptionIds: [],
      errors: [],
    };

    try {
      this.logger.log(
        `[${correlationId}] Starting bulk subscription deletion for user ${userId}`
      );

      const internalUserId = await this.userIdConverter.toInternalUserId(userId);

      // Find ALL active subscriptions for this user
      const activeSubscriptions = await this.webhookSubscriptionRepository.findAllActiveByUserId(
        internalUserId
      );

      result.totalFound = activeSubscriptions.length;

      if (activeSubscriptions.length === 0) {
        this.logger.log(`[${correlationId}] No active subscriptions found for user ${userId}`);
        // Still mark user as inactive
        const updateCriteria = typeof userId === 'string' ? { externalUserId: userId } : { id: userId };
        await this.microsoftUserRepository.update(updateCriteria, { isActive: false });
        return result;
      }

      this.logger.log(
        `[${correlationId}] Found ${activeSubscriptions.length} active subscription(s) to delete`
      );

      // Try to get access token (may fail if user already disconnected)
      let accessToken: string | null = null;
      try {
        accessToken = await this.resolveUserAccessToken({
          internalUserId,
          includeInactive: true,
        });
        this.logger.debug(`[${correlationId}] Access token obtained`);
      } catch (tokenError) {
        const tokenErrorMsg = tokenError instanceof Error ? tokenError.message : 'Unknown error';
        this.logger.warn(
          `[${correlationId}] Could not obtain access token: ${tokenErrorMsg}. ` +
          `Will deactivate subscriptions locally only.`
        );
      }

      // Process each subscription
      for (const subscription of activeSubscriptions) {
        const subId = subscription.subscriptionId;

        try {
          // Try to delete at Microsoft if we have a token
          if (accessToken) {
            try {
              await this.deleteSubscription(subId, accessToken);
              this.logger.debug(
                `[${correlationId}] Deleted subscription ${subId} at Microsoft`
              );
            } catch (deleteError) {
              // Handle 404 gracefully (subscription already gone)
              if (axios.isAxiosError(deleteError) && deleteError.response?.status === 404) {
                this.logger.debug(
                  `[${correlationId}] Subscription ${subId} not found at Microsoft (already deleted)`
                );
              } else {
                // Log but continue processing other subscriptions
                const deleteErrorMsg = deleteError instanceof Error ? deleteError.message : 'Unknown error';
                this.logger.warn(
                  `[${correlationId}] Failed to delete subscription ${subId} at Microsoft: ${deleteErrorMsg}`
                );
                result.errors.push({ subscriptionId: subId, error: deleteErrorMsg });
              }
            }
          }

          // Always deactivate locally
          await this.webhookSubscriptionRepository.deactivateSubscription(subId);

          if (accessToken) {
            result.successfullyDeleted++;
          } else {
            result.localOnlyDeactivated++;
          }
          result.deletedSubscriptionIds.push(subId);

          this.logger.debug(
            `[${correlationId}] Deactivated subscription ${subId} in local database`
          );
        } catch (error) {
          const errorMsg = error instanceof Error ? error.message : 'Unknown error';
          result.failedToDelete++;
          result.errors.push({ subscriptionId: subId, error: errorMsg });
          this.logger.error(
            `[${correlationId}] Failed to process subscription ${subId}: ${errorMsg}`
          );
        }
      }

      // Always mark user as inactive after processing all subscriptions
      const updateCriteria = typeof userId === 'string' ? { externalUserId: userId } : { id: userId };
      await this.microsoftUserRepository.update(updateCriteria, { isActive: false });

      this.logger.log(
        `[${correlationId}] Bulk deletion complete: ${result.successfullyDeleted} deleted at Microsoft, ` +
        `${result.localOnlyDeactivated} deactivated locally only, ${result.failedToDelete} failed. ` +
        `User marked as inactive.`
      );

      return result;
    } catch (error) {
      const errorMessage = error instanceof Error ? error.message : 'Unknown error';
      this.logger.error(
        `[${correlationId}] Bulk subscription deletion failed: ${errorMessage}`
      );
      throw new Error(`Failed to delete all webhook subscriptions: ${errorMessage}`);
    }
  }

  // ─── Local database queries ─────────────────────────────────────────

  /**
   * Get a subscription from the local database by subscription ID
   */
  async getSubscription(subscriptionId: string): Promise<OutlookWebhookSubscription | null> {
    return this.webhookSubscriptionRepository.findBySubscriptionId(subscriptionId);
  }

  /**
   * Get active webhook subscription for a user
   * @param externalUserId - External user ID from host application
   * @returns Subscription ID if active subscription exists, null otherwise
   */
  async getActiveSubscriptionForUser(externalUserId: string): Promise<string | null> {
    try {
      // Convert external to internal ID
      const internalUserId = await this.userIdConverter.externalToInternal(externalUserId, {cache: false});

      // A CORRUPTED, SUBSCRIPTION_FAILED, or inactive user needs to re-authenticate —
      // report as not connected so the UI prompts a fresh OAuth flow.
      const user = await this.microsoftUserRepository.findOne({
        select: ['id', 'status', 'isActive'],
        where: { id: internalUserId },
      });
      if (!user || user.status !== MicrosoftUserStatus.ACTIVE || !user.isActive) {
        this.logger.debug(
          `[getActiveSubscriptionForUser] User ${externalUserId} is missing, not ACTIVE (status=${user?.status}), or inactive — reporting as not connected`
        );
        return null;
      }

      this.logger.log(`[getActiveSubscriptionForUser] Getting active subscription for user ${externalUserId} (internalUserId: ${internalUserId})`);
      const subscription = await this.webhookSubscriptionRepository.findActiveByUserId(internalUserId);
      this.logger.log(`[getActiveSubscriptionForUser] Found subscription: ${subscription?.subscriptionId}`);
      return subscription?.subscriptionId ?? null;
    } catch {
      // User may not have connected Microsoft account yet - this is not an error
      this.logger.debug(`No active subscription for user ${externalUserId}`);
      return null;
    }
  }

  /**
   * Update the last notification timestamp for a subscription.
   * Fire-and-forget safe — errors are logged internally and never thrown.
   * @param subscriptionId - The subscription ID to update
   */
  trackNotificationReceived(subscriptionId: string): void {
    this.webhookSubscriptionRepository
      .updateLastNotificationAt(subscriptionId)
      .catch((err: unknown) => {
        this.logger.warn(
          `Failed to update lastNotificationAt for subscription ${subscriptionId}: ${err instanceof Error ? err.message : 'Unknown error'}`
        );
      });
  }

  // ─── Cleanup operations ─────────────────────────────────────────────

  /**
   * Cleanup subscriptions with optional filtering
   * Continues on individual deletion failures to ensure maximum cleanup
   * @param options - Cleanup options including access token and optional filter
   * @returns Result summary with counts and errors
   */
  async cleanupSubscriptions(
    options: SubscriptionCleanupOptions,
  ): Promise<SubscriptionCleanupResult> {
    const { accessToken, filter } = options;

    const result: SubscriptionCleanupResult = {
      totalFound: 0,
      successfullyDeleted: 0,
      failedToDelete: 0,
      deletedSubscriptionIds: [],
      errors: [],
    };

    try {
      this.logger.log('🧹 Starting subscription cleanup');

      let subscriptions = await this.getActiveSubscriptions(accessToken);

      // Apply filter if provided
      if (filter) {
        subscriptions = subscriptions.filter(filter);
      }

      result.totalFound = subscriptions.length;

      if (subscriptions.length === 0) {
        this.logger.log('No subscriptions found to clean up');
        return result;
      }

      this.logger.log(`Found ${subscriptions.length} subscription(s) to delete`);

      // Delete each subscription individually, continue on errors
      for (const subscription of subscriptions) {
        try {
          await this.deleteSubscription(subscription.id, accessToken);
          result.successfullyDeleted++;
          result.deletedSubscriptionIds.push(subscription.id);
        } catch (deleteError: unknown) {
          const message = deleteError instanceof Error ? deleteError.message : 'Unknown error';
          result.failedToDelete++;
          result.errors.push({
            subscriptionId: subscription.id,
            error: deleteError instanceof Error ? deleteError.message : 'Unknown error',
          });
          this.logger.warn(`⚠️ Failed to delete subscription ${subscription.id}: ${message}`);
        }
      }

      this.logger.log(
        `🗑️ Cleanup completed: ${result.successfullyDeleted} deleted, ${result.failedToDelete} failed`,
      );
    } catch (error: unknown) {
      const message = error instanceof Error ? error.message : 'Unknown error';
      this.logger.error(`❌ Cleanup operation failed: ${message}`);
      throw error;
    }

    return result;
  }

  /**
   * Cleanup subscriptions for a specific client ID
   * @param clientId - The client ID to cleanup subscriptions for
   * @param accessToken - Valid Microsoft access token
   * @returns Result summary
   */
  async cleanupSubscriptionsForClient(
    clientId: number,
    accessToken: string,
  ): Promise<SubscriptionCleanupResult> {
    this.logger.log(`🧹 Cleaning up subscriptions for client ${clientId}`);
    return this.cleanupSubscriptions({
      accessToken,
      filter: (sub) => sub.clientState?.includes(`client_${clientId}_`) || false,
    });
  }

  /**
   * Cleanup subscriptions for a specific user ID
   * @param userId - The user ID to cleanup subscriptions for
   * @param accessToken - Valid Microsoft access token
   * @returns Result summary
   */
  async cleanupSubscriptionsForUser(
    userId: number,
    accessToken: string,
  ): Promise<SubscriptionCleanupResult> {
    this.logger.log(`🧹 Cleaning up subscriptions for user ${userId}`);
    return this.cleanupSubscriptions({
      accessToken,
      filter: (sub) => sub.clientState?.includes(`user_${userId}_`) || false,
    });
  }

  /**
   * Cleanup all active subscriptions for a user + resource, at Microsoft Graph
   * and in the local DB. Leaves subs for other resources untouched.
   *
   * @param externalUserId - External user ID from the host application
   * @param resource - Graph resource string (e.g. '/me/events', '/me/messages')
   * @returns Result summary from the Graph-side cleanup pass
   */
  async cleanupSubscriptionsForUserAndResource(
    externalUserId: string,
    resource: string,
  ): Promise<SubscriptionCleanupResult> {
    const internalUserId = await this.userIdConverter.externalToInternal(
      externalUserId,
      { cache: false },
    );
    const accessToken = await this.resolveUserAccessToken({
      internalUserId,
      cache: false,
    });
    if (!accessToken) {
      throw new Error(
        `No access token available to clean up ${resource} subscriptions for user ${internalUserId}`,
      );
    }

    this.logger.log(
      `🧹 Cleaning up ${resource} subscriptions for user ${internalUserId}`,
    );

    const result = await this.cleanupSubscriptions({
      accessToken,
      filter: (sub) =>
        sub.resource === resource &&
        (sub.clientState?.includes(`user_${internalUserId}_`) || false),
    });

    const dbRows = await this.webhookSubscriptionRepository
      .findAllActiveByUserIdAndResource(internalUserId, resource);
    for (const row of dbRows) {
      await this.webhookSubscriptionRepository.deactivateSubscription(
        row.subscriptionId,
      );
    }

    return result;
  }

  /**
   * Revoke Microsoft OAuth tokens
   * @param refreshToken - The refresh token to revoke
   */
  async revokeTokens(refreshToken: string): Promise<void> {
    try {
      if (!refreshToken) {
        this.logger.warn('⚠️ No refresh token available for revocation');
        return;
      }

      await axios.post(
        `${this.msAuthUrl}/logout`,
        new URLSearchParams({
          token: refreshToken,
          token_type_hint: 'refresh_token',
        }),
        {
          headers: { 'Content-Type': 'application/x-www-form-urlencoded' },
          timeout: 10000,
        },
      );

      this.logger.log('✅ Microsoft tokens revoked successfully');
    } catch (error: unknown) {
      const message = error instanceof Error ? error.message : 'Unknown error';
      this.logger.warn(`⚠️ Failed to revoke Microsoft tokens: ${message}`);
    }
  }

  /**
   * Full cleanup: revoke tokens and delete subscriptions
   * @param refreshToken - The refresh token to revoke
   * @param accessToken - Valid Microsoft access token
   * @param filter - Optional filter for subscriptions to delete
   * @returns Result summary
   */
  async fullCleanup(
    refreshToken: string,
    accessToken: string,
    filter?: SubscriptionFilter,
  ): Promise<SubscriptionCleanupResult> {
    this.logger.log('🔄 Starting full cleanup (tokens + subscriptions)');

    // 1. Cleanup subscriptions first
    const result = await this.cleanupSubscriptions({
      accessToken,
      filter,
    });

    // 2. Revoke tokens
    await this.revokeTokens(refreshToken);

    this.logger.log('✅ Full cleanup completed');
    return result;
  }

  // ─── Scheduled jobs ─────────────────────────────────────────────────

  /**
   * Scheduled job that verifies active subscriptions still exist at Microsoft
   * and detects stale subscriptions that stopped receiving notifications.
   *
   * Runs every 6 hours. Work is split into three passes:
   * 1. Stale-notification pass (in-memory, no Graph calls) — emits LIFECYCLE_MISSED
   *    for any sub whose lastNotificationAt is older than 24 h.
   * 2. Graph-verify pass (only subs expiring within 24 h) — grouped by user, batched
   *    via /$batch (20 per call), rate-limited per user. Handles 404 re-creation and
   *    "<12 h to expiry" forced renewal.
   * 3. Expired-recovery pass — rows still active after their expiry (renewals failed for
   *    longer than the 72 h lifetime, e.g. a token outage) are invisible to passes 1 and 2.
   *    Recreates them per user once a token works again, then emits LIFECYCLE_MISSED so the
   *    consumer's delta reconcile catches up. See {@link recoverExpiredSubscriptions}.
   */
  @Cron('0 */6 * * *')
  async verifySubscriptionHealth(): Promise<void> {
    const correlationId = `health-check-${Date.now()}`;

    try {
      // Find CORRUPTED users first so we can exclude their subs from the query
      // instead of loading all subs then filtering in-memory. Tenant-mapped users are
      // never excluded: CORRUPTED records a dead *delegated* token, while their app-only
      // subscription is created and renewed with the tenant's token — skipping it would
      // let a working subscription lapse unnoticed. "Tenant-mapped" = tenant AND
      // microsoft_user_id, matching resolveGraphAuth.
      const corruptedUsers = await this.microsoftUserRepository
        .createQueryBuilder('u')
        .select('u.id', 'id')
        .where('u.status = :status', { status: MicrosoftUserStatus.CORRUPTED })
        .andWhere('(u.tenant_id IS NULL OR u.microsoft_user_id IS NULL)')
        .getRawMany<{ id: number | string }>();
      const corruptedUserIds = corruptedUsers.map((u) => Number(u.id));

      if (corruptedUserIds.length > 0) {
        this.logger.log(
          `[${correlationId}] Excluding ${corruptedUserIds.length} CORRUPTED user(s) from health check`
        );
      }

      const excludeUserIds = corruptedUserIds.length > 0 ? corruptedUserIds : undefined;
      const activeSubs = await this.webhookSubscriptionRepository.findActiveSubscriptions(excludeUserIds);
      // Same CORRUPTED exclusion as the active query: a CORRUPTED delegated user can't get a
      // token until they re-authenticate, and re-auth creates a fresh subscription anyway.
      const expiredSubs = await this.webhookSubscriptionRepository.findExpiredActiveSubscriptions(excludeUserIds);

      if (activeSubs.length === 0 && expiredSubs.length === 0) {
        this.logger.debug(`[${correlationId}] No active subscriptions to verify`);
        return;
      }

      const expiringSoon = this.filterExpiringSoon(activeSubs, HEALTH_CHECK_WINDOW_HOURS);

      this.logger.log(
        `[${correlationId}] Health check: ${activeSubs.length} active, ${expiringSoon.length} expiring within ${HEALTH_CHECK_WINDOW_HOURS}h, ${expiredSubs.length} expired but still active`
      );

      const counters = emptyHealthCheckCounters();

      counters.staleDetected = this.detectStaleSubscriptions(activeSubs, correlationId);

      if (expiringSoon.length > 0) {
        const byUser = this.groupByUserId(expiringSoon);
        for (const [userId, userSubs] of byUser) {
          const perUser = await this.verifySubscriptionsForUser(userId, userSubs, correlationId);
          counters.verified += perUser.verified;
          counters.recreated += perUser.recreated;
          counters.renewed += perUser.renewed;
          counters.failed += perUser.failed;
        }
      }

      // Last, so renewals of still-live subscriptions are not queued behind a large recovery.
      if (expiredSubs.length > 0) {
        const recovery = await this.recoverExpiredSubscriptions(expiredSubs, correlationId);
        counters.recoveredExpired = recovery.recoveredExpired;
        counters.expiredDeactivated = recovery.expiredDeactivated;
        counters.expiredDeferred = recovery.expiredDeferred;
        counters.failed += recovery.failed;
      }

      // New fields are appended so parsers of the existing prefix keep working.
      this.logger.log(
        `[${correlationId}] Health check complete: ${counters.verified} verified, ${counters.recreated} recreated, ${counters.renewed} renewed, ${counters.staleDetected} stale-detected, ${counters.failed} failed, ${counters.recoveredExpired} recovered-expired, ${counters.expiredDeactivated} expired-deactivated, ${counters.expiredDeferred} expired-deferred`
      );

      this.eventEmitter.emit(OutlookEventTypes.HEALTH_CHECK_COMPLETED, {
        correlationId,
        totalActive: activeSubs.length,
        totalExpiredActive: expiredSubs.length,
        corruptedUsersExcluded: corruptedUserIds.length,
        ...counters,
      });
    } catch (error) {
      this.logger.error(`[${correlationId}] Subscription health check job failed:`, error);
    }
  }

  /**
   * Daily retry for users whose subscription creation failed with a non-retryable
   * error during auth. Finds SUBSCRIPTION_FAILED users with no active webhook
   * subscriptions and attempts to recreate them.
   */
  @Cron('0 3 * * *')
  async retryFailedSubscriptions(): Promise<void> {
    const correlationId = `retry-failed-subs-${Date.now()}`;
    try {
      const failedUsers = await this.microsoftUserRepository.find({
        where: {
          status: MicrosoftUserStatus.SUBSCRIPTION_FAILED,
          isActive: true,
        },
      });

      if (failedUsers.length === 0) {
        this.logger.debug(`[${correlationId}] No SUBSCRIPTION_FAILED users to retry`);
        return;
      }

      const failedUserIds = failedUsers.map((u) => u.id);
      const activeSubs = await this.webhookSubscriptionRepository.findActiveByUserIds(failedUserIds);
      const usersWithActiveSubs = new Set(activeSubs.map((s) => s.userId));

      const usersToRetry = failedUsers.filter((u) => !usersWithActiveSubs.has(u.id));

      this.logger.log(
        `[${correlationId}] Retrying subscriptions: ${failedUsers.length} SUBSCRIPTION_FAILED, ` +
        `${failedUsers.length - usersToRetry.length} already have subs, ${usersToRetry.length} to retry`
      );

      let succeeded = 0;
      let failed = 0;

      for (const user of usersToRetry) {
        try {
          await this.createWebhookSubscription(user.externalUserId);
          await this.microsoftUserRepository.update(
            { id: user.id },
            { status: MicrosoftUserStatus.ACTIVE },
          );
          succeeded++;
          this.logger.log(
            `[${correlationId}] Recreated subscription for user ${user.externalUserId}, status reset to ACTIVE`
          );
        } catch (err) {
          failed++;
          this.logger.warn(
            `[${correlationId}] Failed to recreate subscription for user ${user.externalUserId}: ` +
            (err instanceof Error ? err.message : String(err))
          );
        }
      }

      this.logger.log(
        `[${correlationId}] Retry complete: ${succeeded} succeeded, ${failed} failed`
      );

      this.eventEmitter.emit(OutlookEventTypes.RETRY_FAILED_SUBSCRIPTIONS_COMPLETED, {
        correlationId,
        totalFailed: failedUsers.length,
        alreadyHaveSubs: failedUsers.length - usersToRetry.length,
        attempted: usersToRetry.length,
        succeeded,
        failed,
      });
    } catch (error) {
      this.logger.error(`[${correlationId}] Retry failed subscriptions job failed:`, error);
    }
  }

  // ─── Health check helpers ───────────────────────────────────────────

  /**
   * Pure filter: returns subs whose expirationDateTime is within `hoursAhead` of now.
   */
  private filterExpiringSoon(
    subs: OutlookWebhookSubscription[],
    hoursAhead: number,
  ): OutlookWebhookSubscription[] {
    const threshold = new Date(Date.now() + hoursAhead * 3600 * 1000);
    return subs.filter((sub) => sub.expirationDateTime < threshold);
  }

  /**
   * Pure grouping: bucket subscriptions by their internal userId.
   */
  private groupByUserId(
    subs: OutlookWebhookSubscription[],
  ): Map<number, OutlookWebhookSubscription[]> {
    const byUser = new Map<number, OutlookWebhookSubscription[]>();
    for (const sub of subs) {
      const bucket = byUser.get(sub.userId);
      if (bucket) bucket.push(sub);
      else byUser.set(sub.userId, [sub]);
    }
    return byUser;
  }

  /**
   * Emit LIFECYCLE_MISSED for every sub whose last notification is older than 24 h.
   * Returns the count of stale subs detected. No Graph calls.
   */
  private detectStaleSubscriptions(
    subs: OutlookWebhookSubscription[],
    correlationId: string,
  ): number {
    const staleThreshold = new Date(Date.now() - STALE_NOTIFICATION_THRESHOLD_HOURS * 3600 * 1000);
    let staleDetected = 0;

    for (const sub of subs) {
      if (!sub.lastNotificationAt || sub.lastNotificationAt >= staleThreshold) continue;

      this.logger.warn(
        `[${correlationId}] Subscription ${sub.subscriptionId} has not received notifications since ${sub.lastNotificationAt.toISOString()}. Emitting LIFECYCLE_MISSED for delta sync.`
      );

      this.eventEmitter.emit(OutlookEventTypes.LIFECYCLE_MISSED, {
        subscriptionId: sub.subscriptionId,
        userId: sub.userId,
        reason: 'health_check_stale',
      });

      staleDetected++;
    }

    return staleDetected;
  }

  /**
   * Resolve one token for this user, then verify their subs in /$batch chunks of 20.
   * A failure to obtain the token counts every sub for this user as failed.
   */
  private async verifySubscriptionsForUser(
    userId: number,
    userSubs: OutlookWebhookSubscription[],
    correlationId: string,
  ): Promise<HealthCheckCounters> {
    const totals = emptyHealthCheckCounters();

    let externalUserId: string;
    let accessToken: string;
    try {
      externalUserId = await this.userIdConverter.internalToExternal(userId);
      const resolvedToken = await this.resolveUserAccessToken({ internalUserId: userId });
      if (!resolvedToken) {
        throw new Error(`No access token available for user ${userId}`);
      }
      accessToken = resolvedToken;
    } catch (error) {
      totals.failed += userSubs.length;
      this.logger.error(
        `[${correlationId}] Token fetch failed for user ${userId}; skipping ${userSubs.length} sub(s):`,
        error
      );
      return totals;
    }

    for (let offset = 0; offset < userSubs.length; offset += GRAPH_BATCH_SIZE) {
      const chunk = userSubs.slice(offset, offset + GRAPH_BATCH_SIZE);
      const chunkTotals = await this.verifySubscriptionsBatch(chunk, userId, externalUserId, accessToken, correlationId);
      totals.verified += chunkTotals.verified;
      totals.recreated += chunkTotals.recreated;
      totals.renewed += chunkTotals.renewed;
      totals.failed += chunkTotals.failed;
    }

    return totals;
  }

  /**
   * Issue one /$batch POST for up to 20 subs belonging to the same user.
   * Dispatches each inner response to `handleBatchResponseItem`.
   */
  private async verifySubscriptionsBatch(
    chunk: OutlookWebhookSubscription[],
    userId: number,
    externalUserId: string,
    accessToken: string,
    correlationId: string,
  ): Promise<HealthCheckCounters> {
    const totals = emptyHealthCheckCounters();

    await this.rateLimiter.acquirePermit(externalUserId);

    const batchPayload: BatchRequestPayload = {
      requests: chunk.map((sub, index) => ({
        id: String(index),
        method: 'GET',
        url: `/subscriptions/${sub.subscriptionId}`,
        headers: { 'Prefer': 'IdType="ImmutableId"' },
      })),
    };

    try {
      const response = await executeGraphApiCall(
        () => axios.post<BatchResponsePayload<Subscription>>(
          `${this.graphApiBaseUrl}/$batch`,
          batchPayload,
          {
            headers: {
              Authorization: `Bearer ${accessToken}`,
              'Content-Type': 'application/json',
            },
          }
        ),
        {
          logger: this.logger,
          resourceName: `verify batch (user ${userId}, ${chunk.length} subs)`,
          maxRetries: 2,
        }
      );

      if (!response?.data) {
        totals.failed += chunk.length;
        this.logger.error(`[${correlationId}] Batch verify returned null for user ${userId}`);
        return totals;
      }

      for (const item of response.data.responses) {
        const sub = chunk[parseInt(item.id, 10)] as OutlookWebhookSubscription | undefined;
        if (!sub) continue;
        const itemTotals = await this.handleBatchResponseItem(sub, item, correlationId);
        totals.verified += itemTotals.verified;
        totals.recreated += itemTotals.recreated;
        totals.renewed += itemTotals.renewed;
        totals.failed += itemTotals.failed;
      }
    } catch (error) {
      totals.failed += chunk.length;
      this.logger.error(
        `[${correlationId}] Batch verify failed for user ${userId} (${chunk.length} subs):`,
        error
      );
    }

    return totals;
  }

  /**
   * Branch on one inner /$batch response: 200 (possibly renew), 404 (re-create), other (log).
   */
  private async handleBatchResponseItem(
    sub: OutlookWebhookSubscription,
    item: BatchResponse<Subscription>,
    correlationId: string,
  ): Promise<HealthCheckCounters> {
    const totals = emptyHealthCheckCounters();

    if (item.status === 200) {
      totals.verified = 1;
      if (await this.maybeRenewIfExpiringSoon(sub, item.body, correlationId)) {
        totals.renewed = 1;
      }
      return totals;
    }

    if (item.status === 404) {
      const result = await this.handleSubscriptionNotFoundAtMicrosoft(sub.subscriptionId, sub.userId, 'health_check_404', correlationId);
      if (result === 'recreated') totals.recreated = 1;
      else totals.failed = 1;
      return totals;
    }

    totals.failed = 1;
    this.logger.error(
      `[${correlationId}] Unexpected status ${item.status} for sub ${sub.subscriptionId}: ${JSON.stringify(item.body)}`
    );
    return totals;
  }

  /**
   * If the Graph-side expirationDateTime is within 12 h, trigger a renewal.
   * Returns true iff a renewal was attempted.
   */
  private async maybeRenewIfExpiringSoon(
    sub: OutlookWebhookSubscription,
    graphSub: Subscription,
    correlationId: string,
  ): Promise<boolean> {
    if (!graphSub.expirationDateTime) return false;

    const expiration = new Date(graphSub.expirationDateTime);
    const renewalThreshold = new Date(Date.now() + FORCE_RENEWAL_WINDOW_HOURS * 3600 * 1000);
    if (expiration >= renewalThreshold) return false;

    this.logger.log(
      `[${correlationId}] Subscription ${sub.subscriptionId} expires within ${FORCE_RENEWAL_WINDOW_HOURS}h. Forcing renewal.`
    );
    try {
      await this.renewWebhookSubscription(sub.subscriptionId, sub.userId);
    } catch (error) {
      // Swallow — renewWebhookSubscription already logs + emits events on failure.
      this.logger.warn(
        `[${correlationId}] Forced renewal of ${sub.subscriptionId} failed: ${error instanceof Error ? error.message : 'Unknown error'}`
      );
    }
    return true;
  }

  /**
   * Expired-recovery pass. Rows still flagged active after their expiry never reach the
   * stale-notification or Graph-verify passes (both read only unexpired rows), so without this
   * pass a token outage longer than the 72 h subscription lifetime never heals.
   *
   * Calendar rows are grouped by user and recovered one user at a time (see
   * {@link recoverExpiredSubscriptionsForUser}). Non-calendar rows (email) are only counted:
   * this pass recreates calendar subscriptions and nothing else.
   *
   * Bounded per run: at most {@link EXPIRED_RECOVERY_MAX_USERS_PER_RUN} users get a token or
   * Graph attempt, and the rest are logged as deferred to the next run. A failed app-only token
   * is remembered for the rest of the run, so a tenant-wide outage costs one token request per
   * tenant rather than one per user.
   */
  private async recoverExpiredSubscriptions(
    expiredSubs: OutlookWebhookSubscription[],
    correlationId: string,
  ): Promise<HealthCheckCounters> {
    const totals = emptyHealthCheckCounters();

    const calendarSubs = expiredSubs.filter((sub) => this.isCalendarResource(sub.resource));
    const nonCalendarCount = expiredSubs.length - calendarSubs.length;
    if (nonCalendarCount > 0) {
      this.logger.warn(
        `[${correlationId}] ${nonCalendarCount} expired non-calendar subscription(s) left untouched; ` +
        `the expired-recovery pass only recreates calendar subscriptions`
      );
    }

    const byUser = this.groupByUserId(calendarSubs);
    // Every registration of the module on every instance starts this cron at the same moment.
    // A shuffled order keeps them off the same user at the same time: fewer lock collisions with
    // a shared (Redis) lock store, and a much smaller double-create window without one.
    const userIds = shuffleInPlace([...byUser.keys()]);
    const failedTenantTokens = new Map<string, string>();
    let attempted = 0;
    let skipped = 0;
    let visited = 0;

    for (const userId of userIds) {
      if (attempted >= EXPIRED_RECOVERY_MAX_USERS_PER_RUN) break;
      visited++;

      const outcome = await this.recoverExpiredSubscriptionsForUser(userId, failedTenantTokens, correlationId);
      switch (outcome) {
        case 'recovered':
          totals.recoveredExpired++;
          attempted++;
          break;
        case 'failed':
          totals.failed++;
          attempted++;
          break;
        case 'deactivated':
          totals.expiredDeactivated++;
          break;
        case 'skipped':
          skipped++;
          break;
      }
    }

    totals.expiredDeferred = byUser.size - visited;

    this.logger.log(
      `[${correlationId}] Expired-subscription recovery: ${byUser.size} user(s) with expired calendar subscriptions, ` +
      `${totals.recoveredExpired} recovered, ${totals.failed} failed (left for retry), ` +
      `${totals.expiredDeactivated} deactivated (user missing or inactive), ${skipped} skipped (locked or already live), ` +
      `${totals.expiredDeferred} deferred to the next run (cap ${EXPIRED_RECOVERY_MAX_USERS_PER_RUN} per run), ` +
      `lock=${this.lockStore?.kind ?? 'none'}`
    );

    return totals;
  }

  /**
   * Recover one user's expired-but-active calendar subscriptions.
   *
   * Safe to run on several instances at once and during an outage:
   * - A per-user lock (when a lock store is configured) lets only one instance work on a user.
   *   Inside it the user's rows are re-read, so a user another instance already recovered (or
   *   who reconnected) is skipped rather than subscribed twice.
   * - The token is resolved before anything changes. If it fails, or the create fails, the rows
   *   stay as they are and the next run retries. Rows are deactivated only after a successful
   *   recreate, so a health check that runs mid-outage never loses the recovery.
   * - Rows of a missing or inactive user are deactivated without a recreate, so they don't loop
   *   every 6 hours (the same rule `renewWebhookSubscription` applies).
   *
   * After a recreate, emits SUBSCRIPTION_RECREATED and LIFECYCLE_MISSED. The consumer answers
   * LIFECYCLE_MISSED with a delta reconcile from the stored delta link, which was not advanced
   * during the outage, so changes missed while the subscription was dead are synced.
   *
   * @param failedTenantTokens - Tenants whose app-only token already failed in this run.
   */
  private async recoverExpiredSubscriptionsForUser(
    userId: number,
    failedTenantTokens: Map<string, string>,
    correlationId: string,
  ): Promise<ExpiredRecoveryOutcome> {
    const lockKey = `expired-sub-recovery:${userId}`;
    let lockToken: string | null = null;
    if (this.lockStore) {
      lockToken = await this.lockStore.acquireLock(lockKey, EXPIRED_RECOVERY_LOCK_TTL_MS);
      if (!lockToken) {
        this.logger.debug(
          `[${correlationId}] Expired-recovery lock for user ${userId} is held elsewhere; skipping`
        );
        return 'skipped';
      }
    }

    try {
      // Re-read inside the lock: the list was loaded at the start of the run and another
      // instance (or a reconnect) may have replaced these rows since.
      const now = Date.now();
      const current = (await this.webhookSubscriptionRepository.findAllActiveByUserId(userId))
        .filter((sub) => this.isCalendarResource(sub.resource));
      const stillExpired = current.filter((sub) => new Date(sub.expirationDateTime).getTime() <= now);
      const live = current.filter((sub) => new Date(sub.expirationDateTime).getTime() > now);

      if (stillExpired.length === 0) {
        return 'skipped';
      }
      if (live.length > 0) {
        // A live calendar subscription already replaced these rows: drop the leftovers.
        this.logger.log(
          `[${correlationId}] User ${userId} already has live subscription ${live[0].subscriptionId}; ` +
          `deactivating ${stillExpired.length} expired leftover row(s)`
        );
        await this.deactivateExpiredRows(stillExpired, correlationId);
        return 'skipped';
      }

      const user = await this.microsoftUserRepository.findOne({
        where: { id: userId },
        relations: ['tenant'],
      });

      if (!user || !user.isActive) {
        this.logger.warn(
          `[${correlationId}] User ${userId} not found or inactive. ` +
          `Deactivating ${stillExpired.length} expired subscription(s) instead of recreating`
        );
        await this.deactivateExpiredRows(stillExpired, correlationId);
        return 'deactivated';
      }

      const tenantId = user.tenant?.tenantId ?? null;
      const tenantMapped = Boolean(tenantId && user.microsoftUserId);

      if (tenantMapped && tenantId && failedTenantTokens.has(tenantId)) {
        this.logger.warn(
          `[${correlationId}] Skipping expired-subscription recovery for user ${userId}: app-only token for ` +
          `tenant ${tenantId} already failed this run (${failedTenantTokens.get(tenantId)}). Rows left for the next run.`
        );
        return 'failed';
      }

      // Token first: during an outage nothing may change, so the next run can still recover.
      let accessToken: string | null = null;
      let tokenError = 'No access token available';
      try {
        accessToken = await this.resolveUserAccessToken(
          tenantMapped ? { internalUserId: userId, tenantId } : { internalUserId: userId, cache: false },
        );
      } catch (error) {
        tokenError = error instanceof Error ? error.message : 'Unknown error';
      }
      if (!accessToken) {
        if (tenantMapped && tenantId) failedTenantTokens.set(tenantId, tokenError);
        this.logger.warn(
          `[${correlationId}] Token unavailable for user ${userId} (${tokenError}); ` +
          `leaving ${stillExpired.length} expired subscription(s) for the next run`
        );
        return 'failed';
      }

      await this.rateLimiter.acquirePermit(user.externalUserId);

      const expiredIds = stillExpired.map((sub) => sub.subscriptionId);
      let created: Subscription;
      try {
        created = await this.recreateCalendarSubscription(user, expiredIds);
      } catch (error) {
        const message = error instanceof Error ? error.message : 'Unknown error';
        this.logger.error(
          `[${correlationId}] Failed to recreate expired subscription(s) for user ${userId}: ${message}. ` +
          `Rows left for the next run.`
        );
        this.eventEmitter.emit(OutlookEventTypes.SUBSCRIPTION_RECREATION_FAILED, {
          subscriptionId: expiredIds[0],
          userId,
          reason: 'health_check_expired' satisfies SubscriptionRecreatedReason,
          error: message,
        });
        return 'failed';
      }

      // Gone at Microsoft already, so a local deactivation is all that's needed.
      await this.deactivateExpiredRows(stillExpired, correlationId);

      this.logger.log(
        `[${correlationId}] Recovered expired subscription(s) ${expiredIds.join(', ')} for user ${userId} ` +
        `with new subscription ${created.id ?? 'unknown'}`
      );
      this.eventEmitter.emit(OutlookEventTypes.SUBSCRIPTION_RECREATED, {
        subscriptionId: expiredIds[0],
        newSubscriptionId: created.id,
        userId,
        reason: 'health_check_expired' satisfies SubscriptionRecreatedReason,
      });
      // Catch-up: the consumer's delta reconcile picks up changes made while the subscription was dead.
      this.eventEmitter.emit(OutlookEventTypes.LIFECYCLE_MISSED, {
        subscriptionId: expiredIds[0],
        userId,
        reason: 'health_check_expired',
      });
      return 'recovered';
    } catch (error) {
      // Unexpected (e.g. a DB error): leave the rows alone so the next run retries.
      this.logger.error(
        `[${correlationId}] Expired-subscription recovery for user ${userId} failed: ${
          error instanceof Error ? error.message : 'Unknown error'
        }`
      );
      return 'failed';
    } finally {
      if (this.lockStore && lockToken) {
        await this.lockStore.releaseLock(lockKey, lockToken);
      }
    }
  }

  /**
   * Deactivate expired rows locally (no Graph call: an expired subscription is already gone at
   * Microsoft). A failed update is logged and left for the next run, which sees the row next to
   * the live replacement and drops it.
   */
  private async deactivateExpiredRows(
    rows: OutlookWebhookSubscription[],
    correlationId: string,
  ): Promise<void> {
    for (const row of rows) {
      try {
        await this.webhookSubscriptionRepository.deactivateSubscription(row.subscriptionId);
      } catch (error) {
        this.logger.warn(
          `[${correlationId}] Failed to deactivate expired subscription ${row.subscriptionId}: ${
            error instanceof Error ? error.message : 'Unknown error'
          }`
        );
      }
    }
  }

  /**
   * Create a fresh calendar subscription through the path matching the user's auth mode:
   * app-only (`/users/{id}/events`) for a tenant-mapped user (tenant AND microsoftUserId, as in
   * resolveGraphAuth), delegated (`/me/events`) otherwise. A tenant-mapped user has no usable
   * delegated token, so the delegated create can't work for them.
   *
   * Both creates first remove the user's other calendar subscriptions, except
   * `preserveSubscriptionIds`.
   */
  private async recreateCalendarSubscription(
    user: MicrosoftUser,
    preserveSubscriptionIds: readonly string[] = [],
  ): Promise<Subscription> {
    const tenantId = user.tenant?.tenantId;
    if (tenantId && user.microsoftUserId) {
      return this.createAppOnlyWebhookSubscription({
        tenantId,
        microsoftUserId: user.microsoftUserId,
        externalUserId: user.externalUserId,
        internalUserId: user.id,
        preserveSubscriptionIds,
      });
    }
    return this.createWebhookSubscription(user.externalUserId, { preserveSubscriptionIds });
  }

  /**
   * Deactivate locally and attempt re-create through the user's auth mode. Emits
   * SUBSCRIPTION_RECREATED or SUBSCRIPTION_RECREATION_FAILED. Used by both the renewal 404
   * handler and the health-check batch response handler.
   */
  private async handleSubscriptionNotFoundAtMicrosoft(
    subscriptionId: string,
    internalUserId: number,
    reason: SubscriptionRecreatedReason,
    correlationId: string,
  ): Promise<'recreated' | 'failed'> {
    this.logger.warn(
      `[${correlationId}] Subscription ${subscriptionId} not found at Microsoft. Deactivating and attempting re-creation.`
    );

    await this.webhookSubscriptionRepository.deactivateSubscription(subscriptionId);

    try {
      const user = await this.microsoftUserRepository.findOne({
        where: { id: internalUserId },
        relations: ['tenant'],
      });
      if (!user) {
        throw new Error(`Microsoft user ${internalUserId} not found`);
      }
      await this.recreateCalendarSubscription(user);

      this.logger.log(
        `[${correlationId}] Successfully re-created subscription for user ${internalUserId} after 404`
      );
      this.eventEmitter.emit(OutlookEventTypes.SUBSCRIPTION_RECREATED, {
        subscriptionId,
        userId: internalUserId,
        reason,
      });
      return 'recreated';
    } catch (recreateError) {
      const recreateMsg = recreateError instanceof Error ? recreateError.message : 'Unknown error';
      this.logger.error(
        `[${correlationId}] Failed to re-create subscription for user ${internalUserId}: ${recreateMsg}`
      );
      this.eventEmitter.emit(OutlookEventTypes.SUBSCRIPTION_RECREATION_FAILED, {
        subscriptionId,
        userId: internalUserId,
        reason,
        error: recreateMsg,
      });
      return 'failed';
    }
  }

  // ─── App-only subscription methods ──────────────────────────────────

  /**
   * Creates a webhook subscription using app-only authentication.
   *
   * Unlike delegated subscriptions that use /me/events, app-only subscriptions
   * use /users/{microsoftUserId}/events to subscribe to a specific user's
   * calendar events on behalf of the tenant.
   *
   * @param options - App-only subscription options including tenant ID and Microsoft user ID
   * @returns The created subscription data
   * @throws Error if app-only auth is not configured or subscription creation fails
   */
  async createAppOnlyWebhookSubscription(
    options: AppOnlySubscriptionOptions,
  ): Promise<Subscription> {
    const { tenantId, microsoftUserId, externalUserId } = options;
    let { internalUserId } = options;

    // Ensure app-only auth is available
    if (!this.appOnlyAuthService) {
      throw new Error('App-only authentication is not configured');
    }

    const correlationId = `app-only-webhook-${microsoftUserId}-${Date.now()}`;
    this.logger.log(
      `[${correlationId}] Creating app-only webhook subscription for Microsoft user ${microsoftUserId} in tenant ${tenantId}`
    );

    try {
      // Resolve internal user ID if not provided
      if (internalUserId === undefined) {
        internalUserId = await this.userIdConverter.externalToInternal(externalUserId, { cache: false });
      }

      // Drop any existing calendar subscription for this user (e.g. a delegated /me/events
      // sub) so the mailbox isn't double-subscribed after joining the tenant. Best-effort.
      await this.removeExistingCalendarSubscriptionsForUser(
        internalUserId,
        correlationId,
        options.preserveSubscriptionIds,
      );

      // Get app-only access token for the tenant
      const accessToken = await this.appOnlyAuthService.getAccessToken(tenantId);
      this.logger.log(`[${correlationId}] Successfully obtained app-only access token`);

      // Set expiration date (max 3 days as per Microsoft documentation)
      const expirationDateTime = new Date();
      expirationDateTime.setHours(expirationDateTime.getHours() + 72);

      // Build notification URL
      const appUrl = this.microsoftConfig.backendBaseUrl || 'http://localhost:3000';
      const basePath = this.microsoftConfig.basePath;
      const basePathUrl = basePath ? `${appUrl}/${basePath}` : appUrl;
      const webhookPath = this.microsoftConfig.calendarWebhookPath || '/calendar/webhook/notification';
      const notificationUrl = `${basePathUrl}${webhookPath}`;

      // Generate clientState with tenant context
      const clientState = `tenant_${tenantId}_user_${internalUserId}_${randomUUID()}`;

      // Create subscription payload - use /users/{id}/events instead of /me/events
      const subscriptionData = {
        changeType: 'created,updated,deleted',
        notificationUrl,
        lifecycleNotificationUrl: notificationUrl,
        resource: `/users/${microsoftUserId}/events`,
        expirationDateTime: expirationDateTime.toISOString(),
        clientState,
      };

      this.logger.debug(
        `[${correlationId}] App-only subscription data: ${JSON.stringify(subscriptionData)}`
      );

      // Create the subscription with Microsoft Graph API
      const response = await executeGraphApiCall(
        () => axios.post<Subscription>(
          `${this.graphApiBaseUrl}/subscriptions`,
          subscriptionData,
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
          resourceName: `create app-only webhook subscription for user ${microsoftUserId}`,
          maxRetries: 7,
        }
      );

      if (!response?.data) {
        throw new Error('App-only subscription creation returned null response');
      }

      this.logger.log(
        `[${correlationId}] Created app-only webhook subscription ${response.data.id || 'unknown'} for Microsoft user ${microsoftUserId}`
      );

      // Persist the clientState
      const storedClientState = response.data.clientState || clientState;
      if (!storedClientState) {
        throw new Error('Refusing to persist app-only subscription with empty clientState');
      }

      // Save the subscription to the database with tenant context
      await this.webhookSubscriptionRepository.saveSubscription({
        subscriptionId: response.data.id,
        userId: internalUserId,
        tenantId,
        microsoftUserId,
        resource: response.data.resource,
        changeType: response.data.changeType,
        clientState: storedClientState,
        notificationUrl: response.data.notificationUrl,
        expirationDateTime: response.data.expirationDateTime
          ? new Date(response.data.expirationDateTime)
          : new Date(),
      });

      this.logger.log(`[${correlationId}] Successfully stored app-only subscription in database`);

      return response.data;
    } catch (error) {
      if (axios.isAxiosError(error)) {
        this.logger.error(
          `[${correlationId}] Microsoft Graph API error: Status ${error.response?.status}, ` +
          `Message: ${JSON.stringify(error.response?.data)}`
        );
      } else {
        this.logger.error(`[${correlationId}] Failed to create app-only webhook subscription:`, error);
      }
      throw new Error(
        `Failed to create app-only webhook subscription: ${error instanceof Error ? error.message : 'Unknown error'}`
      );
    }
  }

  /**
   * Renew an app-only webhook subscription.
   *
   * @param subscriptionId - ID of the subscription to renew at Microsoft
   * @param tenantId - Microsoft tenant ID for obtaining app-only token
   * @returns The renewed subscription data from Microsoft Graph API
   */
  async renewAppOnlyWebhookSubscription(
    subscriptionId: string,
    tenantId: string,
  ): Promise<Subscription> {
    const correlationId = `app-only-renew-${subscriptionId}-${Date.now()}`;

    if (!this.appOnlyAuthService) {
      throw new Error('App-only authentication is not configured');
    }

    try {
      this.logger.log(
        `[${correlationId}] Attempting to renew app-only subscription ${subscriptionId} for tenant ${tenantId}`
      );

      // Get app-only access token
      const accessToken = await this.appOnlyAuthService.getAccessToken(tenantId);

      // Set new expiration date (max 3 days from now per Microsoft limits)
      const expirationDateTime = new Date();
      expirationDateTime.setHours(expirationDateTime.getHours() + 72);

      const renewalData = {
        expirationDateTime: expirationDateTime.toISOString(),
      };

      // Make the request to Microsoft Graph API to renew the subscription
      const response = await executeGraphApiCall(
        () => axios.patch<Subscription>(
          `${this.graphApiBaseUrl}/subscriptions/${subscriptionId}`,
          renewalData,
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
          resourceName: `renew app-only webhook subscription ${subscriptionId}`,
          maxRetries: 7,
        }
      );

      if (!response?.data) {
        throw new Error('App-only subscription renewal returned null response');
      }

      // Update the expiration date in our local database
      if (response.data.expirationDateTime) {
        await this.webhookSubscriptionRepository.updateSubscriptionExpiration(
          subscriptionId,
          new Date(response.data.expirationDateTime)
        );
      }

      this.logger.log(
        `[${correlationId}] Successfully renewed app-only subscription ${subscriptionId}. ` +
        `New expiration: ${response.data.expirationDateTime}`
      );

      return response.data;
    } catch (error) {
      const errorMessage = error instanceof Error ? error.message : 'Unknown error';

      if (axios.isAxiosError(error)) {
        const statusCode = error.response?.status;

        if (statusCode === 404) {
          this.logger.warn(
            `[${correlationId}] App-only subscription ${subscriptionId} not found at Microsoft. Deactivating.`
          );
          await this.webhookSubscriptionRepository.deactivateSubscription(subscriptionId);
          throw new Error(`App-only subscription ${subscriptionId} not found at Microsoft`);
        }
      }

      this.logger.error(
        `[${correlationId}] Failed to renew app-only subscription ${subscriptionId}: ${errorMessage}`
      );
      throw new Error(`Failed to renew app-only webhook subscription: ${errorMessage}`);
    }
  }

  /**
   * Delete an app-only webhook subscription.
   *
   * @param subscriptionId - ID of the subscription to delete at Microsoft
   * @param tenantId - Microsoft tenant ID for obtaining app-only token
   * @returns True if deletion was successful
   */
  async deleteAppOnlyWebhookSubscription(
    subscriptionId: string,
    tenantId: string,
  ): Promise<boolean> {
    const correlationId = `app-only-delete-${subscriptionId}-${Date.now()}`;

    if (!this.appOnlyAuthService) {
      throw new Error('App-only authentication is not configured');
    }

    try {
      this.logger.log(
        `[${correlationId}] Deleting app-only subscription ${subscriptionId} for tenant ${tenantId}`
      );

      // Get app-only access token
      const accessToken = await this.appOnlyAuthService.getAccessToken(tenantId);

      // Delete subscription at Microsoft
      await this.deleteSubscription(subscriptionId, accessToken);

      // Deactivate locally
      await this.webhookSubscriptionRepository.deactivateSubscription(subscriptionId);

      this.logger.log(
        `[${correlationId}] Successfully deleted app-only subscription ${subscriptionId}`
      );

      return true;
    } catch (error) {
      const errorMessage = error instanceof Error ? error.message : 'Unknown error';

      // If 404, subscription doesn't exist at Microsoft - still clean up locally
      if (axios.isAxiosError(error) && error.response?.status === 404) {
        this.logger.log(
          `[${correlationId}] App-only subscription ${subscriptionId} not found at Microsoft, cleaning up locally`
        );
        await this.webhookSubscriptionRepository.deactivateSubscription(subscriptionId);
        return true;
      }

      this.logger.error(
        `[${correlationId}] Failed to delete app-only subscription ${subscriptionId}: ${errorMessage}`
      );
      throw new Error(`Failed to delete app-only webhook subscription: ${errorMessage}`);
    }
  }

  /**
   * Get all active app-only subscriptions for a tenant.
   *
   * @param tenantId - Microsoft tenant ID to filter by
   * @returns Array of active subscriptions for the tenant
   */
  async getAppOnlySubscriptionsForTenant(
    tenantId: string,
  ): Promise<OutlookWebhookSubscription[]> {
    return this.webhookSubscriptionRepository.findAllActiveByTenantId(tenantId);
  }

  /**
   * Get active app-only subscription for a specific Microsoft user.
   *
   * @param tenantId - Microsoft tenant ID
   * @param microsoftUserId - Microsoft user ID
   * @returns Subscription ID if active subscription exists, null otherwise
   */
  async getActiveAppOnlySubscriptionForUser(
    tenantId: string,
    microsoftUserId: string,
  ): Promise<string | null> {
    const subscription = await this.webhookSubscriptionRepository.findActiveByTenantAndMicrosoftUser(
      tenantId,
      microsoftUserId
    );
    return subscription?.subscriptionId ?? null;
  }

  /**
   * Delete ALL active app-only webhook subscriptions for a tenant.
   *
   * Used during tenant disconnect flow to clean up all subscriptions.
   * Continues processing even if some deletions fail.
   *
   * @param tenantId - Microsoft tenant ID
   * @returns Result summary with success/failure counts
   */
  async deleteAllAppOnlySubscriptionsForTenant(
    tenantId: string,
  ): Promise<BulkSubscriptionDeleteResult> {
    const correlationId = `app-only-bulk-delete-${tenantId}-${Date.now()}`;

    const result: BulkSubscriptionDeleteResult = {
      totalFound: 0,
      successfullyDeleted: 0,
      failedToDelete: 0,
      localOnlyDeactivated: 0,
      deletedSubscriptionIds: [],
      errors: [],
    };

    try {
      this.logger.log(
        `[${correlationId}] Starting bulk subscription deletion for tenant ${tenantId}`
      );

      // Find all active subscriptions for this tenant
      const activeSubscriptions = await this.webhookSubscriptionRepository.findAllActiveByTenantId(
        tenantId
      );

      result.totalFound = activeSubscriptions.length;

      if (activeSubscriptions.length === 0) {
        this.logger.log(`[${correlationId}] No active subscriptions found for tenant ${tenantId}`);
        return result;
      }

      this.logger.log(
        `[${correlationId}] Found ${activeSubscriptions.length} active subscription(s) to delete`
      );

      // Try to get an app-only token so we can delete at Microsoft. If unavailable, we still
      // deactivate everything locally below (the subs expire at Microsoft within ≤3 days).
      let accessToken: string | null = null;
      if (this.appOnlyAuthService) {
        try {
          accessToken = await this.appOnlyAuthService.getAccessToken(tenantId);
          this.logger.debug(`[${correlationId}] App-only access token obtained`);
        } catch (tokenError) {
          const tokenErrorMsg = tokenError instanceof Error ? tokenError.message : 'Unknown error';
          this.logger.warn(
            `[${correlationId}] Could not obtain app-only token: ${tokenErrorMsg}. ` +
            `Will deactivate subscriptions locally only.`
          );
        }
      }

      if (accessToken) {
        // Delete at Microsoft in batches of 20 (Graph $batch limit) — ~20x fewer round-trips
        // than one DELETE per subscription, and each batch respects retry/429 backoff.
        const subscriptionIds = activeSubscriptions.map((s) => s.subscriptionId);
        const batchResults = await this.deleteSubscriptionsBatch(
          subscriptionIds,
          accessToken,
          correlationId
        );
        for (const item of batchResults) {
          if (item.success) {
            result.successfullyDeleted++;
            result.deletedSubscriptionIds.push(item.id);
          } else {
            result.failedToDelete++;
            result.errors.push({ subscriptionId: item.id, error: item.error ?? 'Unknown error' });
          }
        }
      } else {
        result.localOnlyDeactivated = activeSubscriptions.length;
      }

      // Deactivate every local row for this tenant in ONE statement, regardless of the
      // per-item Microsoft outcome — after a disconnect these rows must not stay active.
      const deactivatedCount = await this.webhookSubscriptionRepository.deactivateAllByTenantId(
        tenantId
      );

      this.logger.log(
        `[${correlationId}] Bulk deletion complete for tenant ${tenantId}: ` +
        `${result.successfullyDeleted} deleted at Microsoft, ` +
        `${result.localOnlyDeactivated} deactivated locally only, ` +
        `${result.failedToDelete} failed; ${deactivatedCount} local row(s) deactivated.`
      );

      return result;
    } catch (error) {
      const errorMessage = error instanceof Error ? error.message : 'Unknown error';
      this.logger.error(
        `[${correlationId}] Bulk subscription deletion failed for tenant ${tenantId}: ${errorMessage}`
      );
      throw new Error(`Failed to delete all app-only webhook subscriptions: ${errorMessage}`);
    }
  }

  /**
   * Delete subscriptions at Microsoft Graph using the `/$batch` endpoint (max 20 per call).
   *
   * Batches are sent sequentially so we never burst the Graph API; each batch goes through
   * `executeGraphApiCall` for retry/429 backoff. A `204` (deleted) or `404` (already gone)
   * counts as success. Results are correlated to subscription IDs by the per-request `id`,
   * so an out-of-order batch response is still matched to the right subscription.
   *
   * @param subscriptionIds - Microsoft subscription IDs to delete.
   * @param accessToken - App-only access token for the tenant.
   * @param correlationId - Correlation id for log tracing.
   * @returns Per-subscription success/failure (order not guaranteed).
   */
  private async deleteSubscriptionsBatch(
    subscriptionIds: string[],
    accessToken: string,
    correlationId: string,
  ): Promise<{ id: string; success: boolean; error?: string }[]> {
    const results: { id: string; success: boolean; error?: string }[] = [];
    const BATCH_SIZE = 20;

    for (let i = 0; i < subscriptionIds.length; i += BATCH_SIZE) {
      const chunk = subscriptionIds.slice(i, i + BATCH_SIZE);
      // Map the per-request id (index within the chunk) back to the subscription id.
      const subIdByRequestId = new Map<string, string>();

      const batchPayload: BatchRequestPayload = {
        requests: chunk.map((subscriptionId, index) => {
          subIdByRequestId.set(`${index}`, subscriptionId);
          return {
            id: `${index}`,
            method: 'DELETE',
            url: `/subscriptions/${subscriptionId}`,
          };
        }),
      };

      this.logger.log(
        `[${correlationId}] Deleting batch of ${chunk.length} subscription(s) at Microsoft`
      );

      try {
        const response = await executeGraphApiCall(
          () => axios.post<BatchResponsePayload>(
            'https://graph.microsoft.com/v1.0/$batch',
            batchPayload,
            {
              headers: {
                Authorization: `Bearer ${accessToken}`,
                'Content-Type': 'application/json',
              },
            }
          ),
          {
            logger: this.logger,
            resourceName: `batch delete ${chunk.length} subscriptions`,
            maxRetries: 7,
          }
        );

        const batchResponse = response?.data;
        if (!batchResponse) {
          throw new Error('Batch request returned null response');
        }

        for (const item of batchResponse.responses) {
          const subscriptionId = subIdByRequestId.get(item.id) ?? item.id;
          // 200/204 = deleted, 404 = already gone — all treated as success.
          if (item.status === 200 || item.status === 204 || item.status === 404) {
            results.push({ id: subscriptionId, success: true });
          } else {
            const errorMessage = item.body ? JSON.stringify(item.body) : `HTTP ${item.status}`;
            results.push({
              id: subscriptionId,
              success: false,
              error: `HTTP ${item.status}: ${errorMessage}`,
            });
            this.logger.warn(
              `[${correlationId}] Failed to delete subscription ${subscriptionId} at Microsoft: ${errorMessage}`
            );
          }
        }
      } catch (error) {
        // Whole batch failed — mark every subscription in this chunk as failed at Graph.
        const errorMessage = error instanceof Error ? error.message : 'Unknown error';
        this.logger.warn(
          `[${correlationId}] Batch delete request failed for ${chunk.length} subscription(s): ${errorMessage}`
        );
        for (const subscriptionId of chunk) {
          results.push({
            id: subscriptionId,
            success: false,
            error: `Batch request failed: ${errorMessage}`,
          });
        }
      }
    }

    return results;
  }
}
