import { Injectable, Logger, Inject, forwardRef } from '@nestjs/common';
import { EventEmitter2 } from '@nestjs/event-emitter';
import axios from 'axios';
import { TokenResponse } from '../../interfaces/outlook/token-response.interface';
import { EmailService } from '../email/email.service';
import { MicrosoftSubscriptionService } from '../subscription/microsoft-subscription.service';
import { MICROSOFT_CONFIG, OUTLOOK_LOCK_STORE } from '../../constants';
import { OutlookLockStore } from '../shared/outlook-lock.store';
import { MicrosoftOutlookConfig } from '../../interfaces/config/outlook-config.interface';
import { OutlookEventTypes } from '../../enums/event-types.enum';
import * as crypto from 'crypto';
import { Cron, CronExpression } from '@nestjs/schedule';
import { MicrosoftCsrfTokenRepository } from '../../repositories/microsoft-csrf-token.repository';
import { MicrosoftTokenApiResponse } from '../../interfaces/microsoft-auth/microsoft-token-api-response.interface';
import { StateObject } from '../../interfaces/microsoft-auth/state-object.interface';
import { PermissionScope } from '../../enums/permission-scope.enum';
import { InjectRepository } from '@nestjs/typeorm';
import { FindOptionsWhere, Repository } from 'typeorm';
import { MicrosoftUser } from '../../entities/microsoft-user.entity';
import { retryWithBackoff, isNonRetryableError, classifySubscriptionError } from '../../utils/retry.util';
import { TtlCache } from '../../utils/ttl-cache.util';
import { describeError, errorStack } from '../../utils/safe-error.util';
import { MailboxInactiveError } from '../../errors/mailbox-inactive.error';
import { CsrfValidationError } from '../../errors/csrf-validation.error';
import { MicrosoftRefreshTokenInvalidError } from '../../errors/microsoft-refresh-token-invalid.error';
import { MicrosoftUserStatus } from '../../enums/microsoft-user-status.enum';
import { SubscriptionSetupError, SubscriptionFailureReason } from '../../errors/subscription-setup.error';

/**
 * OAuth2 `error` values from Microsoft's token endpoint that explicitly mean
 * "the user must re-authenticate." Transient errors (network, 5xx, rate limits)
 * and caller-side bugs (invalid_client, invalid_request) are intentionally excluded —
 * marking a user CORRUPTED for those would force an unnecessary re-auth.
 */
const CORRUPTED_TRIGGER_ERROR_CODES: ReadonlySet<string> = new Set([
  'invalid_grant',          // refresh token expired / revoked / consent withdrawn
  'interaction_required',   // conditional access / MFA challenge
  'consent_required',       // admin consent lapsed or new permissions needed
  'login_required',         // session forgotten
]);

/**
 * Important terminology:
 *
 * - externalUserId (string): The ID of the user in the host application that uses this library.
 *   This is what we store in the MicrosoftUser entity to identify which external user
 *   the Microsoft tokens belong to.
 *
 * - internalUserId (number): The auto-generated primary key (MicrosoftUser.id) used for
 *   internal database relationships. Not exposed in public APIs.
 *
 * @see docs/USER_ID_TERMINOLOGY.md for detailed explanation
 */

/**
 * Summary counts returned by {@link MicrosoftAuthService.backfillOutlookEmails}.
 */
export interface OutlookEmailBackfillResult {
  /** Delegated rows examined (outlook_email IS NULL with stored tokens). */
  processed: number;
  /** Rows updated with a freshly-resolved email. */
  updated: number;
  /** Rows where Graph /me returned no mail/UPN, so nothing was persisted. */
  skipped: number;
  /** Rows that errored (expired/revoked refresh token, Graph error, etc.). */
  failed: number;
}

@Injectable()
export class MicrosoftAuthService {
  private readonly logger = new Logger(MicrosoftAuthService.name);
  private readonly clientId: string;
  private readonly clientSecret: string;
  private readonly tenantId = 'common';
  private readonly redirectUri: string;
  private readonly tokenEndpoint: string;
  // Required Microsoft scopes that are always included
  private readonly requiredScopes = ['offline_access', 'User.Read'];
  private readonly defaultScopes: PermissionScope[] = [
    PermissionScope.CALENDAR_READ,
    PermissionScope.CALENDAR_WRITE,
    PermissionScope.EMAIL_SEND,
    PermissionScope.EMAIL_READ,
    PermissionScope.EMAIL_WRITE,
  ];
  // CSRF token expiration time (30 minutes)
  private readonly CSRF_TOKEN_EXPIRY = 30 * 60 * 1000;
  // Default TTL for the "revocation email already sent this cycle" dedupe flag.
  // Cleared earlier on re-auth (see saveMicrosoftUser); this bounds a flag that
  // is never reset because the user never reconnects. Override via config.
  private readonly DEFAULT_REVOCATION_EMIT_FLAG_TTL_MS = 7 * 24 * 60 * 60 * 1000; // 1 week
  // Map to track subscription creation in progress for a user (keyed by external user ID)
  private subscriptionInProgress = new Map<string, boolean>();
  // In-memory cache for MicrosoftUser lookups (keyed by `${idKind}:${idValue}:${activeScope}`)
  private readonly microsoftUserCache = new TtlCache<string, MicrosoftUser>(30000);

  constructor(
    private readonly eventEmitter: EventEmitter2,
    @Inject(forwardRef(() => EmailService))
    private readonly emailService: EmailService,
    @Inject(forwardRef(() => MicrosoftSubscriptionService))
    private readonly subscriptionService: MicrosoftSubscriptionService,
    @Inject(MICROSOFT_CONFIG)
    private readonly microsoftConfig: MicrosoftOutlookConfig,
    private readonly csrfTokenRepository: MicrosoftCsrfTokenRepository,
    @InjectRepository(MicrosoftUser)
    private readonly microsoftUserRepository: Repository<MicrosoftUser>,
    @Inject(OUTLOOK_LOCK_STORE)
    private readonly lockStore: OutlookLockStore,
  ) {
    this.validateConfig(this.microsoftConfig);

    this.clientId = this.microsoftConfig.clientId;
    this.clientSecret = this.microsoftConfig.clientSecret;
    this.redirectUri = this.buildRedirectUri(this.microsoftConfig);
    this.tokenEndpoint = 'https://login.microsoftonline.com/common/oauth2/v2.0/token';

    this.logger.log(`Microsoft OAuth redirect URI set to: ${this.redirectUri}`);
  }

  private validateConfig(config: MicrosoftOutlookConfig): void {
    const missing: string[] = [];
    if (!config.clientId) missing.push('clientId');
    if (!config.clientSecret) missing.push('clientSecret');
    if (!config.redirectPath) missing.push('redirectPath');
    if (!config.backendBaseUrl) missing.push('backendBaseUrl');

    if (missing.length > 0) {
      throw new Error(
        `MicrosoftOutlookModule is missing required config field(s): ${missing.join(', ')}. ` +
        'Ensure all required fields are provided when calling MicrosoftOutlookModule.forRoot() or MicrosoftOutlookModule.forRootAsync().',
      );
    }
  }

  /**
   * Maps generic permission scopes to Microsoft-specific permission scopes
   */
  private mapToMicrosoftScopes(scopes: PermissionScope[]): string[] {
    const scopeMapping: Record<PermissionScope, string[]> = {
      [PermissionScope.CALENDAR_READ]: ['Calendars.Read'],
      [PermissionScope.CALENDAR_WRITE]: ['Calendars.ReadWrite'],
      [PermissionScope.EMAIL_READ]: ['Mail.Read'],
      [PermissionScope.EMAIL_WRITE]: ['Mail.ReadWrite'],
      [PermissionScope.EMAIL_SEND]: ['Mail.Send'],
    };

    // Flatten and deduplicate scopes
    const microsoftScopes = new Set<string>();
    
    // Add required scopes
    this.requiredScopes.forEach(scope => microsoftScopes.add(scope));
    
    // Add mapped scopes
    scopes.forEach(scope => {
      scopeMapping[scope].forEach(mappedScope => microsoftScopes.add(mappedScope));
    });
    
    return Array.from(microsoftScopes);
  }

  /**
   * Builds redirect URI based on configuration values
   * Format: backendBaseUrl/[basePath]/redirectPath
   * @param config Microsoft Outlook Configuration
   * @returns Complete redirect URI
   */
  private buildRedirectUri(config: MicrosoftOutlookConfig): string {
    // If redirectPath already contains a full URL, use it directly
    if (config.redirectPath.startsWith('http')) {
      this.logger.log(`Using complete redirect URI from config: ${config.redirectPath}`);
      return config.redirectPath;
    }

    // If no backendBaseUrl is provided, use default localhost
    const baseUrl = config.backendBaseUrl;

    // Remove trailing slash from baseUrl if exists
    const cleanBaseUrl = baseUrl.endsWith('/') ? baseUrl.slice(0, -1) : baseUrl;

    // Build path components
    let path = '';

    // Add basePath if it exists
    if (config.basePath) {
      // Remove leading and trailing slashes, then add a single leading slash
      const cleanBasePath = config.basePath.replace(/^\/+|\/+$/g, '');
      path += `/${cleanBasePath}`;
    }

    // Add redirectPath (removing leading slash if it exists)
    if (config.redirectPath) {
      const cleanRedirectPath = config.redirectPath.replace(/^\/+/g, '');
      path += `/${cleanRedirectPath}`;
    }

    // Ensure the path doesn't have double slashes
    path = path.replace(/\/+/g, '/');

    const finalUri = `${cleanBaseUrl}${path}`;
    this.logger.debug(`Constructed redirect URI: ${finalUri}`);
    this.logger.debug(
      `Using config: baseUrl=${baseUrl}, basePath=${config.basePath || ''}, redirectPath=${config.redirectPath || ''}`,
    );

    return finalUri;
  }

  /**
   * Scheduled job to clean up expired tokens
   * Runs every day at midnight
   */
  @Cron(CronExpression.EVERY_DAY_AT_MIDNIGHT)
  async cleanupExpiredTokens() {
    try {
      await this.csrfTokenRepository.cleanupExpiredTokens();
      this.logger.log('Cleaned up expired CSRF tokens');
    } catch (error) {
      this.logger.error(
        `Error cleaning up expired tokens: ${error instanceof Error ? error.message : 'Unknown error'}`,
      );
    }
  }

  /**
   * Generate a secure CSRF token
   * @param externalUserId - The external user ID from the host application
   */
  private async generateCsrfToken(externalUserId: string | number): Promise<string> {
    const token = crypto.randomBytes(32).toString('hex');

    // Save token in the database
    await this.csrfTokenRepository.saveToken(token, externalUserId, this.CSRF_TOKEN_EXPIRY);

    return token;
  }

  /**
   * Parse state parameter from OAuth callback
   */
  public parseState(state: string): StateObject | null {
    try {
      // Add padding back if needed
      const paddingNeeded = 4 - (state.length % 4);
      const paddedState = paddingNeeded < 4 ? state + '='.repeat(paddingNeeded) : state;

      const decoded = Buffer.from(paddedState, 'base64').toString();
      return JSON.parse(decoded) as StateObject;
    } catch (error) {
      this.logger.error(
        `Failed to parse state: ${error instanceof Error ? error.message : 'Unknown error'}`,
      );
      return null;
    }
  }

  /**
   * Verify a CSRF token and its associated timestamp
   * @param token The CSRF token to validate
   * @param timestamp Optional timestamp for additional expiration check
   * @returns String error message if validation fails, null if token is valid
   */
  public async validateCsrfToken(token: string, timestamp?: number): Promise<string | null> {
    // Check if token exists
    if (!token) {
      return 'Missing CSRF token';
    }

    // Find and validate token from database
    const csrfToken = await this.csrfTokenRepository.findAndValidateToken(token);

    // If token doesn't exist or has expired
    if (!csrfToken) {
      this.logger.warn('CSRF token not found or expired');
      return 'Invalid or expired CSRF token';
    }

    // If timestamp is provided, validate it as well
    if (timestamp && Date.now() - timestamp > this.CSRF_TOKEN_EXPIRY) {
      this.logger.warn(`Request timestamp expired for user ${csrfToken.userId}`);
      return 'Authorization request has expired';
    }

    // Token is valid
    return null;
  }

  /**
   * Get the Microsoft login URL
   * @param externalUserId - External user ID from the host application
   * @param scopes - Optional array of permission scopes, uses default scopes if not provided
   */
  async getLoginUrl(
    externalUserId: string,
    scopes: PermissionScope[] = this.defaultScopes
  ): Promise<string> {
    // Generate a secure CSRF token linked to this user
    const csrf = await this.generateCsrfToken(externalUserId);

    // Generate state with user ID, CSRF token, and requested scopes
    const stateObj = {
      userId: externalUserId,
      csrf,
      timestamp: Date.now(),
      requestedScopes: scopes,
    };
    const stateJson = JSON.stringify(stateObj);
    const state = Buffer.from(stateJson).toString('base64').replace(/=/g, ''); // Remove padding '=' characters

    this.logger.debug(`State object: ${JSON.stringify(stateObj)}`);

    // Build scope string and encode it
    const scopeString = this.mapToMicrosoftScopes(scopes).join(' ');
    const encodedScope = encodeURIComponent(scopeString);
    
    // Ensure proper URI encoding for parameters
    const encodedRedirectUri = encodeURIComponent(this.redirectUri);

    this.logger.debug(`Requested generic scopes: ${scopes.join(', ')}`);
    this.logger.debug(`Mapped to Microsoft scopes: ${scopeString}`);
    this.logger.debug(`Redirect URI (raw): ${this.redirectUri}`);
    this.logger.debug(`Redirect URI (encoded): ${encodedRedirectUri}`);

    const authorizeUrl =
      `https://login.microsoftonline.com/${this.tenantId}/oauth2/v2.0/authorize` +
      `?client_id=${this.clientId}` +
      `&response_type=code` +
      `&redirect_uri=${encodedRedirectUri}` +
      `&response_mode=query` +
      `&scope=${encodedScope}` +
      `&state=${state}`;

    this.logger.debug(`Final Microsoft login URL: ${authorizeUrl}`);

    return authorizeUrl;
  }

  /**
   * Save a Microsoft user with token information and scopes
   * On reconnection, reuses existing inactive user record instead of creating duplicates
   */
  private async saveMicrosoftUser(
    externalUserId: string,
    accessToken: string,
    refreshToken: string,
    expiresIn: number,
    scopes: string,
    outlookEmail: string | null
  ): Promise<void> {
    // Find existing user (including inactive ones) or create a new one
    let user = await this.microsoftUserRepository.findOne({
      where: { externalUserId: externalUserId },
      // Load the tenant relation so the save() below preserves tenant_id for
      // app-only users when re-authenticating (delegated flow).
      relations: ['tenant'],
    });

    if (!user) {
      user = new MicrosoftUser();
      user.externalUserId = externalUserId;
      this.logger.log(`Creating new Microsoft user for external user ${externalUserId}`);
    } else {
      this.logger.log(`Reusing existing Microsoft user record (id: ${user.id}) for external user ${externalUserId}`);
    }

    // Update token information
    user.accessToken = accessToken;
    user.refreshToken = refreshToken;
    user.tokenExpiry = new Date(Date.now() + expiresIn * 1000);
    user.scopes = scopes;
    user.outlookEmail = outlookEmail; // Refresh the connected mailbox email on each (re)auth
    user.isActive = true; // Reactivate if previously inactive
    user.status = MicrosoftUserStatus.ACTIVE; // Clear CORRUPTED on successful re-auth

    await this.microsoftUserRepository.save(user);
    this.invalidateUserCache(user);

    // Reset the revocation-email dedupe flag: this successful re-auth ends the
    // current disconnection cycle, so a future revocation should emit again.
    await this.lockStore.clearLock(this.revocationEmitFlagKey(externalUserId));
  }

  /**
   * Get Microsoft user by internal ID or external user ID
   *
   * @param params - Object with either internalUserId or externalUserId
   * @param includeInactive - If true, includes inactive users in the search (default: false)
   * @returns Microsoft user entity or null if not found
   */
  private async getMicrosoftUser(params: { internalUserId?: number; externalUserId?: string; includeInactive?: boolean; cache?: boolean }): Promise<MicrosoftUser | null> {
    const { internalUserId, externalUserId, includeInactive = false, cache = true } = params;

    if (!internalUserId && !externalUserId) {
      throw new Error('Either internalUserId or externalUserId must be provided');
    }

    const cacheKey = this.buildUserCacheKey({ internalUserId, externalUserId, includeInactive });
    if (cache) {
      const cached = this.microsoftUserCache.get(cacheKey);
      if (cached !== undefined) return cached;
    }

    const whereCondition: FindOptionsWhere<MicrosoftUser> = {};

    // Only filter by isActive if we don't want to include inactive users
    if (!includeInactive) {
      whereCondition.isActive = true;
    }

    if (internalUserId !== undefined) {
      whereCondition.id = internalUserId;
    }

    if (externalUserId !== undefined) {
      whereCondition.externalUserId = externalUserId;
    }

    const user = await this.microsoftUserRepository.findOne({
      where: whereCondition,
    });

    if (cache && user) {
      this.microsoftUserCache.set(cacheKey, user);
    }

    return user;
  }

  private buildUserCacheKey(params: { internalUserId?: number; externalUserId?: string; includeInactive: boolean }): string {
    const scope = params.includeInactive ? 'any' : 'active';
    if (params.internalUserId !== undefined) return `int:${String(params.internalUserId)}:${scope}`;
    return `ext:${params.externalUserId ?? ''}:${scope}`;
  }

  private invalidateUserCache(user: MicrosoftUser): void {
    for (const scope of ['active', 'any']) {
      this.microsoftUserCache.delete(`int:${String(user.id)}:${scope}`);
      this.microsoftUserCache.delete(`ext:${user.externalUserId}:${scope}`);
    }
  }

  /**
   * Gets a valid access token for a user, REFRESH it if necessary
   *
   * @param params - Object with either internalUserId or externalUserId
   * @param params.includeInactive - If true, allows getting tokens for inactive users (useful for cleanup operations)
   * @returns Valid access token string
   */
  async getUserAccessToken(params: { internalUserId?: number; externalUserId?: string; includeInactive?: boolean; cache?: boolean }): Promise<string> {
    try {
      const { internalUserId, externalUserId, includeInactive = false, cache = true } = params;

      // Guard clause
      if (!internalUserId && !externalUserId) {
        throw new Error('Either internalUserId or externalUserId must be provided');
      }

      // Get the Microsoft user by internal or external user ID
      const user = await this.getMicrosoftUser({
        internalUserId,
        externalUserId,
        includeInactive,
        cache
      });

      // Guard clause
      if (!user) {
        const identifier = internalUserId ? `internal ID ${String(internalUserId)}` : `external ID ${externalUserId}`;
        throw new Error(`No Microsoft user found with ${identifier}`);
      }

      // A user that only has app-only (tenant) access has no delegated tokens. Delegated
      // token retrieval is not possible for them until they complete the OAuth flow.
      //
      // Only accessToken + refreshToken define "has delegated credentials". A missing
      // tokenExpiry is NOT an app-only signal: legacy delegated rows (created before the
      // tokenExpiry column existed, and never re-authenticated since) still hold valid
      // access/refresh tokens with a null expiry. Treat those as "expiry unknown" and let
      // processTokenInfo refresh them, which repopulates tokenExpiry — rather than
      // falsely rejecting the user as app-only / not authenticated.
      if (user.accessToken == null || user.refreshToken == null) {
        throw new Error(
          `Microsoft user ${String(user.id)} has no delegated auth tokens (app-only user or not yet authenticated)`
        );
      }

      // Extract & REFRESH the token information
      return await this.processTokenInfo({
        accessToken: user.accessToken,
        refreshToken: user.refreshToken,
        tokenExpiry: user.tokenExpiry,
        scopes: user.scopes ?? ''
      }, user.id);
    }

    // Error handling
    catch (error) {
      // Preserve typed error so callers can discriminate "user needs re-auth"
      // from generic token failures.
      if (error instanceof MicrosoftRefreshTokenInvalidError) throw error;
      const identifier = params.internalUserId
        ? `internal user ID ${String(params.internalUserId)}`
        : `external user ID ${params.externalUserId}`;
      this.logger.error(`Error getting access token for ${identifier}: ${describeError(error)}`, errorStack(error));
      throw new Error(`Failed to get valid access token: ${error instanceof Error ? error.message : 'Unknown error'}`);
    }
  }

  /**
   * Backfill `outlook_email` for existing users whose column is still null — in **both** auth
   * modes.
   *
   * Exploits the credentials already stored in `microsoft_users`: for each candidate it resolves
   * an access token via the auth-mode-aware {@link MicrosoftSubscriptionService.resolveUserAccessToken}
   * (delegated token — refreshed when expired — for OAuth users; the tenant's app-only certificate
   * token for tenant-mapped users), reads the profile from Graph (`/me` for delegated,
   * `/users/{microsoftUserId}` for app-only), and persists `mail` (falling back to
   * `userPrincipalName`). Intended to be run once by the host app after deploying the
   * `outlook_email` migration — e.g. from a one-off command, an admin endpoint, or a bootstrap hook:
   *
   * ```ts
   * const result = await microsoftAuthService.backfillOutlookEmails();
   * logger.log(`Outlook email backfill: ${JSON.stringify(result)}`);
   * ```
   *
   * Fault-tolerant: a failure for one user (expired/revoked refresh token, app-only not configured,
   * Graph error) is logged and counted, never aborting the run. Users with neither a delegated
   * refresh token nor a tenant mapping are excluded by the candidate query. Safe to re-run —
   * populated rows are skipped, and rows that failed simply retry on the next run.
   *
   * Only the `outlook_email` column is written (via a targeted UPDATE), so a token refresh
   * triggered during the run is never clobbered by a stale in-memory entity.
   *
   * **Resource safety** — this is a long-running maintenance job, so it is bounded on every axis:
   * - **Sequential (concurrency = 1):** users are processed strictly one-by-one; only a single
   *   token refresh / Graph call / DB write is ever in flight. It never fans out. Set
   *   `delayMsBetweenUsers` to additionally space out Graph calls (e.g. to stay under throttling).
   * - **Bounded memory:** rows are streamed one page at a time (`batchSize`), never loaded all at once.
   * - **Guaranteed termination:** pagination uses a strictly-increasing id cursor over a finite set,
   *   and a monotonic-progress backstop aborts if the cursor ever fails to advance — so it cannot
   *   loop forever. `maxUsers` caps the work of a single run as an extra hard stop.
   * - **No locks:** the loop acquires no locks, so it cannot deadlock.
   *
   * @param options.batchSize - Rows fetched per page (default 100).
   * @param options.includeInactive - Also backfill deactivated users (default false).
   * @param options.maxUsers - Hard cap on users processed in a single run (default: unlimited).
   *   The run stops early once reached; remaining users are picked up on the next run.
   * @param options.delayMsBetweenUsers - Optional pause between users to throttle Graph calls
   *   (default 0 = no pause).
   * @returns Summary counts of processed / updated / skipped / failed rows.
   */
  async backfillOutlookEmails(
    options: {
      batchSize?: number;
      includeInactive?: boolean;
      maxUsers?: number;
      delayMsBetweenUsers?: number;
    } = {},
  ): Promise<OutlookEmailBackfillResult> {
    const { batchSize = 100, includeInactive = false, maxUsers, delayMsBetweenUsers = 0 } = options;
    const result: OutlookEmailBackfillResult = { processed: 0, updated: 0, skipped: 0, failed: 0 };
    const correlationId = `email-backfill-${Date.now()}`;

    this.logger.log(
      `[${correlationId}] Starting Outlook email backfill (batchSize=${batchSize}, includeInactive=${includeInactive})`,
    );

    // Cursor on id keeps pagination stable as rows leave the candidate set (their
    // outlook_email becomes non-null on success). Failed rows keep a null email, so an
    // id cursor — not an offset — guarantees forward progress and termination.
    let lastId = 0;
    let capReached = false;

    for (;;) {
      // Candidates: any user missing an email that we can still authenticate — either a
      // delegated user (has a refresh token) or a tenant-mapped app-only user (has a tenant).
      const qb = this.microsoftUserRepository
        .createQueryBuilder('user')
        .leftJoinAndSelect('user.tenant', 'tenant')
        .where('user.outlookEmail IS NULL')
        .andWhere('(user.refreshToken IS NOT NULL OR tenant.id IS NOT NULL)')
        .andWhere('user.id > :lastId', { lastId })
        .orderBy('user.id', 'ASC')
        .take(batchSize);

      if (!includeInactive) {
        qb.andWhere('user.isActive = :isActive', { isActive: true });
      }

      const candidates = await qb.getMany();
      if (candidates.length === 0) break;

      // Monotonic-progress backstop: rows are ordered by ascending id, so the last one carries the
      // batch's max id. If it does not exceed the cursor, the cursor is not advancing and the same
      // page would be re-fetched forever — bail out instead of looping. (Should never happen; this
      // guards against a broken query/driver rather than normal operation.)
      const batchMaxId = candidates[candidates.length - 1].id;
      if (batchMaxId <= lastId) {
        this.logger.error(
          `[${correlationId}] Cursor failed to advance (lastId=${lastId}, batchMaxId=${batchMaxId}); aborting to avoid an infinite loop.`,
        );
        break;
      }

      for (const user of candidates) {
        // Hard per-run cap: bounds total work regardless of table size. Remaining users are
        // picked up on the next run (they are still outlook_email IS NULL).
        if (maxUsers !== undefined && result.processed >= maxUsers) {
          this.logger.log(
            `[${correlationId}] Reached maxUsers cap (${maxUsers}); stopping this run. Re-run to continue.`,
          );
          capReached = true;
          break;
        }

        lastId = user.id;
        result.processed++;
        try {
          // Auth-mode-aware token: app-only (tenant certificate) for tenant-mapped users,
          // delegated (refreshed when expired) otherwise. cache: false so we always act on a
          // fresh token during the one-off backfill.
          const accessToken = await this.subscriptionService.resolveUserAccessToken({
            internalUserId: user.id,
            includeInactive,
            cache: false,
          });
          if (!accessToken) {
            result.skipped++;
            this.logger.warn(
              `[${correlationId}] No token resolved for user ${user.id} (ext ${user.externalUserId}) — skipped`,
            );
            continue;
          }

          // Tenant-mapped users can't use /me (delegated-only); their profile lives at
          // /users/{microsoftUserId}. Delegated users use /me (microsoftUserId omitted).
          const microsoftUserId = user.tenant ? user.microsoftUserId : null;
          if (user.tenant && !microsoftUserId) {
            result.skipped++;
            this.logger.warn(
              `[${correlationId}] Tenant user ${user.id} (ext ${user.externalUserId}) has no microsoftUserId — skipped`,
            );
            continue;
          }

          const email = await this.fetchOutlookEmail(accessToken, correlationId, microsoftUserId);
          if (!email) {
            result.skipped++;
            this.logger.warn(
              `[${correlationId}] No email resolved for user ${user.id} (ext ${user.externalUserId}) — skipped`,
            );
            continue;
          }

          // Targeted column update — avoids overwriting token columns that a delegated
          // refresh may have just written on this row.
          await this.microsoftUserRepository.update(user.id, { outlookEmail: email });
          this.invalidateUserCache(user);
          result.updated++;
          this.logger.log(
            `[${correlationId}] Backfilled email for user ${user.id} (ext ${user.externalUserId})`,
          );
        } catch (error) {
          result.failed++;
          this.logger.error(
            `[${correlationId}] Failed to backfill user ${user.id} (ext ${user.externalUserId}): ${error instanceof Error ? error.message : String(error)}`,
          );
        }

        // Optional spacing between users to ease Graph throttling. Sequential processing already
        // serializes calls; this only adds a deliberate gap when configured.
        if (delayMsBetweenUsers > 0) {
          await new Promise((resolve) => setTimeout(resolve, delayMsBetweenUsers));
        }
      }

      if (capReached) break;
    }

    this.logger.log(
      `[${correlationId}] Outlook email backfill complete: ${JSON.stringify(result)}`,
    );
    return result;
  }

  /**
   * Common helper to process token information and refresh if needed
   * @param tokenInfo - Token information with access token, refresh token, expiry date and scopes
   * @param userId - Internal user ID for refreshing tokens
   * @returns Valid access token
   */
  private async processTokenInfo(
    tokenInfo: {
      accessToken: string;
      refreshToken: string;
      tokenExpiry: Date | null;
      scopes: string;
    },
    internalUserId: number
  ): Promise<string> {
    // Check if the token is still valid
    if (!this.isTokenExpired(tokenInfo.tokenExpiry)) {
      // Token is still valid, return it
      return tokenInfo.accessToken;
    }
    
    // Token is expired, refresh it
    this.logger.log(`Access token for user ID ${String(internalUserId)} is expired, refreshing...`);
    
    const accessToken = await this.refreshAccessToken(tokenInfo.refreshToken, internalUserId);
    
    return accessToken;
  }

  /**
   * Exchange authorization code for tokens
   * @param code Authorization code
   * @param state Base64 encoded state string
   */
  async exchangeCodeForToken(
    code: string,
    state: string
  ): Promise<TokenResponse> {
    // Parse the state
    const stateData = this.parseState(state);

    if (!stateData?.userId) {
      throw new Error('Invalid state parameter - missing user ID');
    }

    const correlationId = `auth-${stateData.userId}-${Date.now()}`;
    this.logger.log(`[${correlationId}] Starting token exchange for user ${stateData.userId}`);

    // Validate CSRF token (timestamp validation is now included in validateCsrfToken)
    const csrfError = await this.validateCsrfToken(stateData.csrf, stateData.timestamp);

    if (csrfError) {
      this.logger.error(`[${correlationId}] CSRF validation failed for user ${String(stateData.userId)}: ${csrfError}`);
      throw new CsrfValidationError(csrfError);
    }

    // Define these outside try block so they're accessible in catch
    const scopesToUse = stateData.requestedScopes || this.defaultScopes;
    const scopeString = this.mapToMicrosoftScopes(scopesToUse).join(' ');

    try {
      this.logger.log(`[${correlationId}] Exchanging code for token with redirect URI: ${this.redirectUri}`);
      this.logger.log(`[${correlationId}] Using scopes for token exchange (enum): ${scopesToUse.join(', ')}`);
      this.logger.log(`[${correlationId}] Mapped Microsoft scopes: ${scopeString}`);

      const postData = new URLSearchParams({
        client_id: this.clientId,
        scope: scopeString,
        code: code,
        redirect_uri: this.redirectUri,
        grant_type: 'authorization_code',
        client_secret: this.clientSecret,
      });

      const tokenResponse = await axios.post<MicrosoftTokenApiResponse>(
        this.tokenEndpoint,
        postData,
        {
          headers: {
            'Content-Type': 'application/x-www-form-urlencoded',
          },
        },
      );

      this.logger.log(`[${correlationId}] Successfully received token from Microsoft`);

      // Convert the API response to our internal TokenResponse format
      const tokenData: TokenResponse = {
        access_token: tokenResponse.data.access_token,
        refresh_token: tokenResponse.data.refresh_token || '',
        expires_in: tokenResponse.data.expires_in,
      };

      // Fetch the connected mailbox email from Graph /me (fail-open — null on error)
      const outlookEmail = await this.fetchOutlookEmail(tokenData.access_token, correlationId);

      // Save Microsoft user with their tokens and scopes for later use
      this.logger.log(`[${correlationId}] Saving Microsoft user to database`);
      await this.saveMicrosoftUser(
        stateData.userId,
        tokenData.access_token,
        tokenData.refresh_token,
        tokenData.expires_in,
        scopeString, // Store the exact Microsoft scopes used
        outlookEmail
      );

      // Validate mailbox is accessible before proceeding with calendar setup
      this.logger.log(`[${correlationId}] Validating mailbox access`);
      await this.validateMailboxAccess(tokenData.access_token, correlationId);

      // Emit event that the user has been authenticated
      this.logger.log(`[${correlationId}] Emitting USER_AUTHENTICATED event`);
      await Promise.resolve(
        this.eventEmitter.emit(OutlookEventTypes.USER_AUTHENTICATED, stateData.userId, {
          externalUserId: stateData.userId,
          scopes: scopesToUse,
          outlookEmail
        }),
      );

      // Setup subscriptions (awaited — errors propagate to controller for user-facing HTML)
      this.logger.log(`[${correlationId}] Starting subscription setup`);
      await this.setupSubscriptions(stateData.userId, scopesToUse);

      this.logger.log(`[${correlationId}] Token exchange completed successfully`);
      return tokenData;
    } catch (error) {
      if (error instanceof SubscriptionSetupError) {
        throw error; // Let controller handle with user-friendly message
      }
      if (error instanceof MailboxInactiveError) {
        // Mark as SUBSCRIPTION_FAILED so the daily retry cron (3 AM) can attempt
        // subscription creation later when the mailbox may become accessible.
        await this.markSubscriptionFailed(stateData.userId, correlationId);
        throw error; // Let controller handle with user-friendly message
      }
      if (axios.isAxiosError(error)) {
        this.logger.error(
          `[${correlationId}] Microsoft token exchange failed:`,
          {
            status: error.response?.status,
            statusText: error.response?.statusText,
            data: error.response?.data as unknown,
            requestScopes: scopeString,
            message: error.message
          }
        );
      } else {
        this.logger.error(`[${correlationId}] Error exchanging code for token: ${describeError(error)}`, errorStack(error));
      }
      throw new Error('Failed to exchange code for token');
    }
  }

  /**
   * Validates that the user's calendar is accessible via Microsoft Graph.
   * Catches inactive, soft-deleted, or on-premise mailboxes early — before
   * calendar import is attempted.
   *
   * Uses /me/calendars to validate calendar access.
   *
   * @param accessToken - The access token to use for the request.
   * @param correlationId - The correlation ID to use for the request.
   * @returns void
   * @throws CalendarInactiveError if the calendar is inaccessible.
   */
  private async validateMailboxAccess(accessToken: string, correlationId: string): Promise<void> {
    try {
      await axios.get('https://graph.microsoft.com/v1.0/me/calendars', {
        headers: { Authorization: `Bearer ${accessToken}` },
      });
    } catch (error) {
      if (axios.isAxiosError(error)) {
        const status = error.response?.status;
        const responseData = error.response?.data as { error?: { code?: string; message?: string } } | undefined;
        const graphError = responseData?.error;
        const code = graphError?.code;
        const message: string = graphError?.message || error.message;

        // 401/403/404 on /me/calendars = calendar inaccessible.
        // With a freshly-obtained access token these are not transient.
        if (status === 401 || status === 403 || status === 404) {
          this.logger.warn(
            `[${correlationId}] Mailbox validation failed (HTTP ${status}): ${code ?? 'no code'} — ${message}`
          );
          throw new MailboxInactiveError(message);
        }
      }
      // Truly transient: network errors, 429, 5xx — don't block auth
      this.logger.warn(
        `[${correlationId}] Mailbox validation call failed (non-blocking): ${error instanceof Error ? error.message : String(error)}`
      );
    }
  }

  /**
   * Fetches a user's Outlook mailbox email from Microsoft Graph. Returns `mail` when present,
   * falling back to `userPrincipalName` (some Azure AD accounts have a null `mail`). Fail-open:
   * any error is logged and `null` is returned so a transient Graph failure never blocks the
   * caller.
   *
   * Endpoint depends on auth mode:
   * - **Delegated** (default): `/me` — the signed-in user, via the delegated token's `User.Read`.
   * - **App-only**: `/users/{microsoftUserId}` — `/me` has no meaning with an app-only token, so
   *   the caller passes the tenant user's object id.
   *
   * @param accessToken - The Graph bearer token (delegated or app-only).
   * @param correlationId - The correlation ID for log tracing.
   * @param microsoftUserId - Azure AD object id for the app-only `/users/{id}` lookup; omit for `/me`.
   * @returns The mailbox email/UPN, or null if unavailable.
   */
  private async fetchOutlookEmail(
    accessToken: string,
    correlationId: string,
    microsoftUserId?: string | null,
  ): Promise<string | null> {
    const url = microsoftUserId
      ? `https://graph.microsoft.com/v1.0/users/${microsoftUserId}`
      : 'https://graph.microsoft.com/v1.0/me';
    try {
      const response = await axios.get<{ mail?: string | null; userPrincipalName?: string | null }>(
        url,
        {
          headers: { Authorization: `Bearer ${accessToken}` },
          params: { '$select': 'mail,userPrincipalName' },
        },
      );
      const email = response.data.mail ?? response.data.userPrincipalName ?? null;
      this.logger.log(`[${correlationId}] Fetched Outlook email from ${microsoftUserId ? `/users/${microsoftUserId}` : '/me'}: ${email ?? 'none'}`);
      return email;
    } catch (error) {
      this.logger.warn(
        `[${correlationId}] Failed to fetch Outlook email (non-blocking): ${error instanceof Error ? error.message : String(error)}`,
      );
      return null;
    }
  }

  /**
   * Marks a Microsoft user as SUBSCRIPTION_FAILED when subscription creation
   * encounters a non-retryable error (401, 403, 404, 410). The daily retry
   * cron can use this status to attempt re-creation later.
   */
  private async markSubscriptionFailed(externalUserId: string, correlationId: string): Promise<void> {
    try {
      await this.microsoftUserRepository.update(
        { externalUserId } as FindOptionsWhere<MicrosoftUser>,
        { status: MicrosoftUserStatus.SUBSCRIPTION_FAILED },
      );
      this.logger.warn(
        `[${correlationId}] Marked user ${externalUserId} as SUBSCRIPTION_FAILED due to non-retryable error`
      );
    } catch (err) {
      this.logger.error(
        `[${correlationId}] Failed to update status for user ${externalUserId}: ${err instanceof Error ? err.message : String(err)}`
      );
    }
  }

  /**
   * Setup webhook subscriptions for a user based on requested scopes
   * @param externalUserId - External user ID from the host application
   * @param scopes - Requested permission scopes
   */
  private async setupSubscriptions(
    externalUserId: string,
    scopes: PermissionScope[] = this.defaultScopes
  ): Promise<void> {
    // Check if subscription setup is already in progress for this user
    if (this.subscriptionInProgress.get(externalUserId)) {
      this.logger.log(`Subscription setup already in progress for user ${externalUserId}`);
      return;
    }

    const correlationId = `auth-${externalUserId}-${Date.now()}`;
    this.logger.log(`[${correlationId}] Starting subscription setup for user ${externalUserId}`);

    const errors: string[] = [];
    let failureReason: SubscriptionFailureReason = SubscriptionFailureReason.UNKNOWN;

    try {
      // Mark subscription setup as in progress
      this.subscriptionInProgress.set(externalUserId, true);

      // Check if calendar.read permissions were requested
      if (this.hasCalendarSubscriptionPermission(scopes)) {
        try {
          this.logger.log(`[${correlationId}] Cleaning up existing calendar subscriptions before recreate`);
          const cleanup = await this.subscriptionService
            .cleanupSubscriptionsForUserAndResource(externalUserId, '/me/events');
          this.logger.log(
            `[${correlationId}] Calendar cleanup: found=${cleanup.totalFound}, deleted=${cleanup.successfullyDeleted}, failed=${cleanup.failedToDelete}`
          );
        } catch (cleanupError) {
          this.logger.warn(
            `[${correlationId}] Calendar cleanup failed, proceeding with creation: ${cleanupError instanceof Error ? cleanupError.message : 'Unknown error'}`
          );
        }

        // Create webhook subscription for the user's calendar with retry
        try {
          this.logger.log(`[${correlationId}] Creating calendar webhook subscription with retry logic`);
          await retryWithBackoff(
            () => this.subscriptionService.createWebhookSubscription(externalUserId),
            {
              maxRetries: 2,
              retryDelayMs: 1000,
              logger: this.logger,
              operationName: `create webhook subscription for user ${externalUserId}`,
            }
          );
          this.logger.log(`[${correlationId}] Successfully created calendar webhook subscription for user ${externalUserId}`);
        } catch (calendarError) {
          const errorMsg = `Failed to create calendar webhook subscription after retries: ${calendarError instanceof Error ? calendarError.message : 'Unknown error'}`;
          this.logger.error(`[${correlationId}] ${errorMsg}`);
          errors.push(errorMsg);
          failureReason = classifySubscriptionError(calendarError);

          const nonRetryable = isNonRetryableError(calendarError);

          this.eventEmitter.emit(OutlookEventTypes.SUBSCRIPTION_CREATION_FAILED, {
            userId: externalUserId,
            subscriptionType: 'calendar',
            error: errorMsg,
            isNonRetryable: nonRetryable,
          });

          if (nonRetryable) {
            await this.markSubscriptionFailed(externalUserId, correlationId);
          }
        }
      }

      // Check if email.read permissions were requested
      if (this.hasEmailSubscriptionPermission(scopes)) {
        try {
          this.logger.log(`[${correlationId}] Cleaning up existing email subscriptions before recreate`);
          const cleanup = await this.subscriptionService
            .cleanupSubscriptionsForUserAndResource(externalUserId, '/me/messages');
          this.logger.log(
            `[${correlationId}] Email cleanup: found=${cleanup.totalFound}, deleted=${cleanup.successfullyDeleted}, failed=${cleanup.failedToDelete}`
          );
        } catch (cleanupError) {
          this.logger.warn(
            `[${correlationId}] Email cleanup failed, proceeding with creation: ${cleanupError instanceof Error ? cleanupError.message : 'Unknown error'}`
          );
        }

        // Create webhook subscription for the user's email with retry
        try {
          this.logger.log(`[${correlationId}] Creating email webhook subscription with retry logic`);
          await retryWithBackoff(
            () => this.emailService.createWebhookSubscription(externalUserId),
            {
              maxRetries: 2,
              retryDelayMs: 1000,
              logger: this.logger,
              operationName: `create email subscription for user ${externalUserId}`,
            }
          );
          this.logger.log(`[${correlationId}] Successfully created email webhook subscription for user ${externalUserId}`);
        } catch (emailError) {
          const errorMsg = `Failed to create email webhook subscription after retries: ${emailError instanceof Error ? emailError.message : 'Unknown error'}`;
          this.logger.error(`[${correlationId}] ${errorMsg}`);
          errors.push(errorMsg);
          failureReason = classifySubscriptionError(emailError);

          const nonRetryable = isNonRetryableError(emailError);

          this.eventEmitter.emit(OutlookEventTypes.SUBSCRIPTION_CREATION_FAILED, {
            userId: externalUserId,
            subscriptionType: 'email',
            error: errorMsg,
            isNonRetryable: nonRetryable,
          });

          if (nonRetryable) {
            await this.markSubscriptionFailed(externalUserId, correlationId);
          }
        }
      }

      if (errors.length > 0) {
        const combined = errors.join('; ');
        this.logger.error(
          `[${correlationId}] Subscription setup completed with errors for user ${externalUserId} (reason: ${failureReason}): ${combined}`
        );
        throw new SubscriptionSetupError(combined, failureReason);
      } else {
        this.logger.log(`[${correlationId}] All subscriptions created successfully for user ${externalUserId}`);
      }
    } catch (error) {
      // Re-throw SubscriptionSetupError so the controller can show user-facing HTML
      if (error instanceof SubscriptionSetupError) {
        throw error;
      }
      this.logger.error(
        `[${correlationId}] Unexpected error setting up subscriptions: ${error instanceof Error ? error.message : 'Unknown error'}`
      );
      throw new SubscriptionSetupError('Unexpected error during subscription setup');
    } finally {
      // Mark subscription setup as complete
      this.subscriptionInProgress.set(externalUserId, false);
      this.logger.log(`[${correlationId}] Subscription setup process finished for user ${externalUserId}`);
    }
  }

  /**
   * Refresh an access token using a refresh token
   *
   * ⚠️ **ADVANCED USAGE**: This method uses internal database IDs (MicrosoftUser.id).
   *
   * **Most applications should use `getUserAccessToken({ internalUserId })` instead**,
   * which handles token refresh automatically without needing to manage tokens manually.
   *
   * **Only use this method if:**
   * - You're directly accessing and managing `MicrosoftUser` entities
   * - You need fine-grained control over the token refresh process
   * - You already have the refresh token and internal user ID from the database
   *
   * **Typical usage (advanced):**
   * ```typescript
   * const microsoftUser = await microsoftUserRepo.findOne({...});
   * if (isTokenExpired(microsoftUser.tokenExpiry)) {
   *   const newToken = await authService.refreshAccessToken(
   *     microsoftUser.refreshToken,
   *     microsoftUser.id  // Internal database ID
   *   );
   * }
   * ```
   *
   * @param refreshToken - The refresh token to use for obtaining a new access token
   * @param internalUserId - Internal database user ID (MicrosoftUser.id primary key)
   * @returns New access token
   *
   * @see getUserAccessToken For standard usage with automatic token refresh
   */
  async refreshAccessToken(
    refreshToken: string,
    internalUserId: number
  ): Promise<string> {
    try {
      // Get the user to access its properties
      const internalUser = await this.microsoftUserRepository.findOne({
        where: { id: internalUserId }
      });

      if (!internalUser) {
        throw new Error(`No user found with ID ${String(internalUserId)}`);
      }

      const scopeString = internalUser.scopes ?? '';
      this.logger.debug(`Using saved scopes from database: ${scopeString}`);

      this.logger.debug(`Refreshing token for user ID ${String(internalUserId)} with scopes: ${scopeString}`);

      // Prepare parameters as specified in Microsoft documentation
      const payload = new URLSearchParams({
        client_id: this.clientId,
        client_secret: this.clientSecret,
        refresh_token: refreshToken,
        grant_type: 'refresh_token',
        scope: scopeString,
      });

      try {
        const response = await axios.post<MicrosoftTokenApiResponse>(
          this.tokenEndpoint,
          payload.toString(),
          {
            headers: {
              'Content-Type': 'application/x-www-form-urlencoded',
            },
          },
        );

        // Validate required fields
        if (!response.data.access_token || !response.data.expires_in) {
          throw new Error('Invalid token refresh response from Microsoft');
        }

        // Microsoft might not return a new refresh token, in which case we should reuse the old one
        const newRefreshToken = response.data.refresh_token || refreshToken;
        const newAccessToken = response.data.access_token;

        // Update Microsoft user record with new tokens
        internalUser.accessToken = newAccessToken;
        internalUser.refreshToken = newRefreshToken;
        internalUser.tokenExpiry = new Date(Date.now() + response.data.expires_in * 1000);

        // Targeted update. save(internalUser) would rewrite the whole row, and
        // since this query does not load the `tenant` relation it would null out
        // tenant_id for app-only users.
        await this.microsoftUserRepository.update(
          { id: internalUserId },
          {
            accessToken: newAccessToken,
            refreshToken: newRefreshToken,
            tokenExpiry: internalUser.tokenExpiry,
          },
        );
        this.invalidateUserCache(internalUser);

        // Return just the access token
        return newAccessToken;
      } catch (error) {
        if (axios.isAxiosError(error) && error.response) {
          // Log detailed API error information
          this.logger.error(
            `Microsoft API error refreshing token for user ID ${String(internalUserId)}: Status: ${String(error.response.status)}, Response: ${JSON.stringify(error.response.data)}`
          );

          // Any OAuth2 `error` code that means "user must re-authenticate" flips
          // the user to CORRUPTED. Transient errors (no error field, server_error)
          // fall through unchanged so Microsoft outages don't mass-mark users.
          const errorCode = (error.response.data as { error?: string }).error;
          if (errorCode && CORRUPTED_TRIGGER_ERROR_CODES.has(errorCode)) {
            await this.markUserAsCorrupted(internalUser, errorCode);
            throw new MicrosoftRefreshTokenInvalidError(internalUserId);
          }
        }
        throw error; // Re-throw for the outer catch to handle
      }
    } catch (error) {
      if (error instanceof MicrosoftRefreshTokenInvalidError) throw error;
      this.logger.error(`Error refreshing access token for user ID ${String(internalUserId)}: ${describeError(error)}`, errorStack(error));
      throw new Error('Failed to refresh access token from Microsoft');
    }
  }

  /**
   * Flip a user to CORRUPTED so the host app can prompt re-authentication.
   * A subsequent successful saveMicrosoftUser flips it back to ACTIVE.
   * Fail-open: DB errors are logged, never thrown.
   *
   * Emits USER_REFRESH_TOKEN_INVALID exactly once per disconnection cycle, so
   * consumers can map the event 1:1 to user-facing notifications without their
   * own dedupe.
   *
   * The "emit once" gate is the distributed lock store, NOT the in-memory user
   * row. A burst of concurrent webhooks each loads its own MicrosoftUser (still
   * ACTIVE) and would each pass a stale `status === CORRUPTED` check — a TOCTOU
   * race that previously sent multiple revocation emails (ClickUp 86ca37pux).
   * `acquireLock` is atomic both within a process (in-memory backend) and across
   * the ECS fleet (Redis SET NX), so only the first caller emits. The flag is
   * intentionally not released — its presence IS "already emitted this cycle";
   * it is cleared on successful re-auth (see saveMicrosoftUser). The flag also
   * carries a TTL (default one week) as a self-heal bound for users who never
   * reconnect; override via config.revocationEmitFlagTtlMs.
   */
  /**
   * Whether the user is mapped into a tenant for app-only access — the same test
   * `resolveGraphAuth` uses to pick the app-only path (tenant AND microsoftUserId).
   *
   * Reloads the row because the token-refresh query deliberately does not load the
   * `tenant` relation. Fail-closed to "not mapped": if the lookup fails we fall back
   * to the old behaviour (mark CORRUPTED) rather than silently skipping it.
   */
  private async isTenantMapped(internalUserId: number): Promise<boolean> {
    try {
      const row = await this.microsoftUserRepository.findOne({
        where: { id: internalUserId },
        relations: ['tenant'],
      });
      return Boolean(row?.tenant && row.microsoftUserId);
    } catch (error) {
      this.logger.warn(
        `Could not check tenant mapping for user ${String(internalUserId)}: ${
          error instanceof Error ? error.message : 'unknown'
        }`,
      );
      return false;
    }
  }

  private revocationEmitFlagKey(externalUserId: string): string {
    return `revocation-emit:${externalUserId}`;
  }

  private async markUserAsCorrupted(
    user: MicrosoftUser,
    reason: string,
  ): Promise<void> {
    // CORRUPTED means "delegated sync is dead until the user re-authenticates". A tenant-mapped
    // user syncs on an app-only token, so a dead *leftover* delegated token says nothing about
    // them — and flagging them is actively harmful: hosts skip CORRUPTED users from sync and
    // health checks, and the event below asks the auditor to reconnect for no reason. This path
    // is hit when a tenant connect cleans up the user's old delegated subscription and the
    // delegated refresh token has long since expired.
    if (await this.isTenantMapped(user.id)) {
      this.logger.warn(
        `User ${String(user.id)} is tenant-mapped; ignoring dead delegated token (reason: ${reason}), not marking CORRUPTED`,
      );
      return;
    }

    try {
      user.status = MicrosoftUserStatus.CORRUPTED;
      // Targeted update. save(user) would rewrite the whole row, and if the
      // `tenant` relation is not loaded on this instance it would null out
      // tenant_id for app-only users.
      await this.microsoftUserRepository.update(
        { id: user.id },
        { status: MicrosoftUserStatus.CORRUPTED },
      );
      this.invalidateUserCache(user);
      this.logger.warn(`User ${String(user.id)} marked CORRUPTED (reason: ${reason})`);
    } catch (dbErr) {
      this.logger.error(
        `Failed to mark user ${String(user.id)} as CORRUPTED: ${dbErr instanceof Error ? dbErr.message : 'unknown'}`,
      );
      return;
    }

    // Distributed single-flight gate: only the first caller this cycle emits.
    // Flag is cleared on re-auth (see saveMicrosoftUser); the TTL only bounds the
    // case where the user never reconnects. Defaults to one week; override via
    // config.revocationEmitFlagTtlMs.
    const emitToken = await this.lockStore.acquireLock(
      this.revocationEmitFlagKey(user.externalUserId),
      this.microsoftConfig.revocationEmitFlagTtlMs ??
        this.DEFAULT_REVOCATION_EMIT_FLAG_TTL_MS,
    );
    if (!emitToken) {
      // Another webhook (this instance or another) already claimed the emit.
      return;
    }

    // Emit event that the user's refresh token is invalid
    // usage: to handle the error in the host app
    this.eventEmitter.emit(
      OutlookEventTypes.USER_REFRESH_TOKEN_INVALID,
      user.externalUserId,
      {
        internalUserId: user.id,
        externalUserId: user.externalUserId,
        errorCode: reason,
      },
    );
  }

  /**
   * Revoke Microsoft tokens using the refresh token
   * @param refreshToken - The refresh token to use
   * @returns void
   */
  async revokeRefreshToken(refreshToken: string): Promise<void> {
    try {
      if (!refreshToken) {
        this.logger.warn('⚠️ No refresh token available for revocation');
        return;
      }

      await axios.post(
        'https://login.microsoftonline.com/common/oauth2/v2.0/logout',
        new URLSearchParams({
          token: refreshToken,
          token_type_hint: 'refresh_token',
        }),
        {
          headers: { 'Content-Type': 'application/x-www-form-urlencoded' },
        },
      );

      this.logger.log('✅ Microsoft tokens revoked successfully');
    } catch (error) {
      this.logger.warn(
        `⚠️ Failed to revoke Microsoft tokens: ${error instanceof Error ? error.message : 'Unknown error'}`,
      );
    }
  }

  /**
   * Helper method to determine if calendar permissions were requested
   */
  private hasCalendarSubscriptionPermission(scopes: PermissionScope[]): boolean {
    return scopes.some(scope => 
      scope === PermissionScope.CALENDAR_READ
    );
  }

  /**
   * Helper method to determine if email permissions were requested
   */  
  private hasEmailSubscriptionPermission(scopes: PermissionScope[]): boolean {
    return scopes.some(scope => 
      scope === PermissionScope.EMAIL_READ
    );
  }

  /**
   * Check if a token is expired
   * @param tokenExpiry - Token expiry date
   * @param bufferMinutes - Buffer time in minutes before actual expiry to consider token expired
   * @returns Boolean indicating if token is expired
   */
  isTokenExpired(tokenExpiry: Date | null | undefined, bufferMinutes = 5): boolean {
    // Unknown expiry (e.g. legacy delegated rows predating the tokenExpiry column) is
    // treated as expired so the caller refreshes and repopulates it.
    if (tokenExpiry == null) return true;
    // Add buffer time to current time to prevent using tokens that will expire very soon
    const currentTimeWithBuffer = new Date(Date.now() + bufferMinutes * 60 * 1000);
    return tokenExpiry < currentTimeWithBuffer;
  }
} 