---
dep:
  type: reference
  audience:
    - app-developer
    - ai-agent
  owner: "@checkfirst-ltd"
  created: 2026-06-23
  last_verified: 2026-12-11T16:51:52.519+02:00
  confidence: high
  depends_on:
    - src/services/subscription/microsoft-subscription.service.ts
  tags:
    - subscriptions
    - webhooks
    - service
    - api
  links:
    - target: ../how-to/subscribe-to-webhooks.md
      rel: NEXT
    - target: ./event-types.md
      rel: USES
---

# MicrosoftSubscriptionService Reference

Injectable service that manages Microsoft Graph webhook subscriptions. Exported from
`@checkfirst/nestjs-outlook`. Graph subscriptions expire after ~3 days; the module renews
them on a schedule.

## Lifecycle methods

| Method | Signature | Returns | Notes |
|--------|-----------|---------|-------|
| `createWebhookSubscription` | `(externalUserId: string, options?: CreateWebhookSubscriptionOptions)` | `Promise<Subscription>` | Creates a delegated (`/me/events`) Graph subscription and stores it with a generated `clientState`. Removes any existing calendar subscription for the user first (see invariant below), except the ids in `options.preserveSubscriptionIds`. |
| `createAppOnlyWebhookSubscription` | `(options: AppOnlySubscriptionOptions)` | `Promise<Subscription>` | Creates a tenant-wide app-only (`/users/{id}/events`) subscription. Removes any existing calendar subscription for the user first (see invariant below), except the ids in `options.preserveSubscriptionIds`. |
| `renewWebhookSubscription` | `(subscriptionId: string, internalUserId: number)` | `Promise<Subscription>` | Renews an existing subscription; on `404` recreates it through the user's auth mode (app-only for a tenant-mapped user, delegated otherwise). |
| `deleteSubscription` | `(subscriptionId: string, accessToken: string)` | `Promise<void>` | Deletes a single subscription at Graph. |
| `deleteWebhookSubscription` | `(...)` | `Promise<void>` | Deletes a subscription at Graph and in the local DB. |
| `deleteAllWebhookSubscriptions` | `(userId: string \| number)` | `Promise<BulkSubscriptionDeleteResult>` | Removes all subscriptions for a user (Graph + DB). |
| `revokeTokens` | `(refreshToken: string)` | `Promise<void>` | Revokes the user's refresh token at Microsoft. |

### Invariant: one active calendar subscription per user

A user is identified across auth modes by the same internal `userId` on every subscription row
(delegated rows have `tenantId = null`; app-only rows carry `tenantId` + `microsoftUserId`). Both
`createWebhookSubscription` and `createAppOnlyWebhookSubscription` therefore remove any
already-active **calendar** subscription for that user (resource ending in `/events`) before
creating the new one — deleting it at Microsoft Graph with the token matching the old
subscription's own auth mode, and deactivating it locally.

This prevents duplicate notifications when a user connected via delegated OAuth is later mapped
into a tenant (or vice-versa). It is best-effort: a failed Graph delete still deactivates the row
locally (the subscription expires at Microsoft within ≤3 days) and never blocks creation of the
new subscription. Email subscriptions (`/me/messages`) are left untouched.

`preserveSubscriptionIds` exempts specific subscriptions from this removal. The health check's
expired-subscription recovery uses it so a failed create never deactivates the rows it was
replacing.

## Scheduled jobs

| Method | Schedule | What it does |
|--------|----------|--------------|
| `verifySubscriptionHealth` | every 6 hours (`0 */6 * * *`) | Three passes. **Stale:** emits `LIFECYCLE_MISSED` for subscriptions silent for more than 24 h. **Verify:** checks subscriptions expiring within 24 h at Graph (`/$batch`), recreates a `404` and renews one with less than 12 h left. **Expired recovery:** recreates calendar subscriptions that are still active after their expiry (see below). Emits `HEALTH_CHECK_COMPLETED`. |
| `retryFailedSubscriptions` | daily at 03:00 | Recreates subscriptions for `SUBSCRIPTION_FAILED` users with no active subscription. Emits `RETRY_FAILED_SUBSCRIPTIONS_COMPLETED`. |

The health check skips CORRUPTED delegated users, who need to re-authenticate. Tenant-mapped
users (tenant and `microsoftUserId` set) are never skipped, because they sync on the tenant's
app-only token.

### Expired-subscription recovery

If renewals fail for longer than a subscription's 72 h lifetime (for example during a token
outage), its row stays `isActive` with a past `expirationDateTime`. The stale and verify passes
read only unexpired rows, so they never see it again. The recovery pass handles these rows, one
user at a time:

1. It takes a per-user lock from the lock store, then re-reads the user's rows. A user who
   already has a live calendar subscription is not recreated; their expired leftovers are
   deactivated.
2. If the user is missing or inactive, the expired rows are deactivated and nothing is
   recreated.
3. It resolves a token for the user's auth mode. If that fails, the rows stay as they are and
   the next run retries. A failed app-only token is remembered for the rest of the run, so a
   tenant-wide outage costs one token request per tenant.
4. It recreates the subscription through the user's auth mode. Only after this succeeds are the
   expired rows deactivated (locally only: an expired subscription is already gone at Microsoft).
5. It emits `SUBSCRIPTION_RECREATED` (`reason: 'health_check_expired'`) and `LIFECYCLE_MISSED`,
   so a consumer can catch up on the changes it missed (nestjs-calendar-hub runs a delta
   reconcile).

Each instance attempts at most 500 users per run and logs the rest as deferred to the next run.
Users locked by another instance don't count toward that limit. Only calendar subscriptions are
recreated; expired email subscriptions are counted in the log and left alone.

The lock prevents two instances from subscribing the same mailbox twice only when it is shared,
which means the Redis backend ([shared state stores](shared-state-stores.md)). With the in-memory
backend, run the health check on one instance, or accept a small chance of a duplicate
subscription after a mass expiry.

## Query methods

| Method | Signature | Returns |
|--------|-----------|---------|
| `getActiveSubscriptions` | `(accessToken: string)` | `Promise<MicrosoftSubscription[]>` |
| `getActiveSubscriptionsForClient` | `(...)` | `Promise<MicrosoftSubscription[]>` |
| `getActiveSubscriptionsForUser` | `(...)` | `Promise<MicrosoftSubscription[]>` |
| `getSubscription` | `(subscriptionId: string)` | `Promise<OutlookWebhookSubscription \| null>` |
| `getActiveSubscriptionForUser` | `(externalUserId: string)` | `Promise<string \| null>` |

## Cleanup methods

| Method | Signature | Returns |
|--------|-----------|---------|
| `cleanupSubscriptions` | `({ accessToken, filter? })` | `Promise<SubscriptionCleanupResult>` |
| `cleanupSubscriptionsForClient` | `(...)` | `Promise<SubscriptionCleanupResult>` |
| `cleanupSubscriptionsForUser` | `(userId: number, accessToken: string)` | `Promise<SubscriptionCleanupResult>` |
| `cleanupSubscriptionsForUserAndResource` | `(externalUserId: string, resource: string)` | `Promise<SubscriptionCleanupResult>` |

## Observability

| Method | Signature | Description |
|--------|-----------|-------------|
| `trackNotificationReceived` | `(subscriptionId: string): void` | Records that a notification arrived for a subscription. |

## Used by

- [Subscribe to webhooks](../how-to/subscribe-to-webhooks.md).
- [Event types](event-types.md) — events emitted on subscription lifecycle changes.
