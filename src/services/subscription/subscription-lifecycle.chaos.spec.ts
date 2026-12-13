import { Logger } from '@nestjs/common';
import axios from 'axios';
import {
  buildChaosWorld,
  ChaosWorld,
  SeedUser,
  AxiosMockLike,
  installChaosTimers,
  uninstallChaosTimers,
  drain,
} from '../../mock/chaos';
import { OutlookEventTypes } from '../../enums/event-types.enum';
import { MicrosoftUserStatus } from '../../enums/microsoft-user-status.enum';

jest.mock('axios');
const mockedAxios = axios as jest.Mocked<typeof axios> as unknown as AxiosMockLike;

jest.setTimeout(120_000);

/**
 * Chaos + scale tests for the calendar SUBSCRIPTION lifecycle, run against BOTH auth models:
 *
 *  - `delegated`  → MicrosoftSubscriptionService.createWebhookSubscription (per-user OAuth,
 *                   MicrosoftAuthService token, resource `/me/events`).
 *  - `app-only`   → MicrosoftSubscriptionService.createAppOnlyWebhookSubscription (tenant-wide,
 *                   AppOnlyAuthService token, resource `/users/{id}/events`).
 *
 * Both drive the SAME real service + the SAME Graph POST /subscriptions boundary (behind the
 * chaos layer), so the resilience guarantees a scaled deployment relies on — tally conservation,
 * the retry ceiling, no local duplicates, and the documented at-least-once Graph duplicate on a
 * lost response — are asserted identically for each auth model via `describe.each`.
 *
 * The existing tenant-provisioning / disconnect / health chaos suites cover the tenant
 * orchestration; this suite is the auth-mode-symmetric view of the subscription create path.
 */

interface ModeSpec {
  label: 'delegated' | 'app-only';
  seedKind: SeedUser['kind'];
  /** Graph resource prefix a created subscription of this mode carries. */
  resourcePrefix: '/me/' | '/users/';
  /** The ChaosEngine plan key for this user's `subs.create` route. */
  createKey: (world: ChaosWorld, externalUserId: string) => string;
  /** Drive one subscription create through the real service for this mode. */
  create: (world: ChaosWorld, externalUserId: string) => Promise<unknown>;
}

const MODES: ModeSpec[] = [
  {
    label: 'delegated',
    seedKind: 'delegated',
    resourcePrefix: '/me/',
    // Delegated createWebhookSubscription binds clientState `user_{internalId}_…`, which the
    // fake Graph maps to the plan key `me:{internalId}`.
    createKey: (world, ext) => `me:${world.helpers.internalIdOf(ext)}`,
    create: (world, ext) =>
      world.services.subscriptionService.createWebhookSubscription(ext),
  },
  {
    label: 'app-only',
    seedKind: 'app-only',
    resourcePrefix: '/users/',
    // App-only subscriptions live at `/users/{msUserId}/events`; the plan key is that msUserId.
    createKey: (world, ext) => world.helpers.msIdOf(ext),
    create: (world, ext) =>
      world.services.subscriptionService.createAppOnlyWebhookSubscription({
        tenantId: world.defaultTenantId,
        microsoftUserId: world.helpers.msIdOf(ext),
        externalUserId: ext,
        internalUserId: world.helpers.internalIdOf(ext),
      }),
  },
];

describe.each(MODES)(
  'MicrosoftSubscriptionService — $label subscription lifecycle under chaos',
  (mode) => {
    const SEED = Number(process.env.CHAOS_SEED ?? 20260714);

    /** Users that already have a microsoft_users row of the right kind (create needs it). */
    const users = (n: number, prefix = 'u'): SeedUser[] =>
      Array.from({ length: n }, (_, i) => ({
        externalUserId: `${mode.label}-${prefix}-${i}`,
        email: `${mode.label}-${prefix}-${i}@contoso.com`,
        kind: mode.seedKind,
        inDb: true,
        sub: null,
      }));

    const createAll = (world: ChaosWorld, seeds: SeedUser[]) =>
      Promise.allSettled(seeds.map((s) => mode.create(world, s.externalUserId)));

    beforeAll(() => {
      Logger.overrideLogger(false);
    });

    beforeEach(() => {
      jest.clearAllMocks();
      installChaosTimers();
    });

    afterEach(() => {
      uninstallChaosTimers();
    });

    it('baseline (no chaos): creates one subscription per user, exactly one Graph call each', async () => {
      const seeds = users(60);
      const world = buildChaosWorld(mockedAxios, { seed: SEED, users: seeds });

      const results = await drain(createAll(world, seeds));

      expect(results.every((r) => r.status === 'fulfilled')).toBe(true);
      // Exactly one create attempt per user — no retries with no chaos.
      expect(world.metrics.attemptsFor('subs.create')).toBe(60);

      for (const s of seeds) {
        const subs = world.helpers.activeDbSubsOf(s.externalUserId);
        expect(subs).toHaveLength(1);
        expect(subs[0].resource.startsWith(mode.resourcePrefix)).toBe(true);
        expect(world.graph.subscriptions.has(subs[0].subscriptionId)).toBe(true);
      }
      expect(
        world.graph.subscriptionIdsForResourcePrefix(mode.resourcePrefix),
      ).toHaveLength(60);

      console.log(world.metrics.report(`sub-create baseline ${mode.label} N=60 seed=${SEED}`));
    });

    it('chaos storm: conserves tallies, stays under the retry ceiling, never duplicates locally', async () => {
      const N = 120;
      const seeds = users(N, 'storm');
      const world = buildChaosWorld(mockedAxios, {
        seed: SEED,
        users: seeds,
        graphRates: {
          throttle429: 0.15,
          unavailable503: 0.05,
          serverError500: 0.05,
          networkError: 0.05,
        },
        graphLatencyMs: { min: 1, max: 20 },
      });

      const results = await drain(createAll(world, seeds));

      const fulfilled = results.filter((r) => r.status === 'fulfilled').length;
      const rejected = results.filter((r) => r.status === 'rejected').length;

      // Conservation: every create is accounted for as success or failure.
      expect(fulfilled + rejected).toBe(N);
      // Retry ceiling: executeGraphApiCall caps at maxRetries=7 → ≤8 attempts per user.
      expect(world.metrics.attemptsFor('subs.create')).toBeLessThanOrEqual(8 * N);

      // No LOCAL duplicates: a successful user holds exactly one active DB subscription; a failed
      // one holds none. (Graph-side duplicates from lost responses are covered separately below.)
      for (const s of seeds) {
        expect(world.helpers.activeDbSubsOf(s.externalUserId).length).toBeLessThanOrEqual(1);
      }
      const localSubs = seeds.reduce(
        (acc, s) => acc + world.helpers.activeDbSubsOf(s.externalUserId).length,
        0,
      );
      expect(localSubs).toBe(fulfilled);

      console.log(world.metrics.report(`sub-create storm ${mode.label} N=${N} seed=${SEED}`));
    });

    it('at-least-once: a response lost AFTER the Graph create leaves a duplicate at Graph', async () => {
      const seeds = users(30, 'alo');
      const world = buildChaosWorld(mockedAxios, { seed: SEED, users: seeds });

      // Afflict the first 8 users: their first create mutates Graph, then the response is lost
      // (network). executeGraphApiCall retries → a SECOND Graph subscription is created; the retry
      // succeeds and is persisted. Result: one local row, two subscriptions at Graph — the
      // production at-least-once wart this suite documents.
      const afflicted = seeds.slice(0, 8);
      for (const s of afflicted) {
        world.engine.failTimesAfterExecute('subs.create', mode.createKey(world, s.externalUserId), 1, 'network');
      }

      const results = await drain(createAll(world, seeds));

      expect(results.every((r) => r.status === 'fulfilled')).toBe(true);
      // Each user has exactly one LOCAL subscription (the successful retry's persisted row).
      for (const s of seeds) {
        expect(world.helpers.activeDbSubsOf(s.externalUserId)).toHaveLength(1);
      }
      // Graph is over-provisioned by exactly the afflicted count (the orphaned first creates).
      expect(
        world.graph.subscriptionIdsForResourcePrefix(mode.resourcePrefix),
      ).toHaveLength(seeds.length + afflicted.length);

      console.log(world.metrics.report(`sub-create at-least-once ${mode.label} seed=${SEED}`));
    });

    it('planned hard failures: a targeted subset fails, the rest succeed, tallies conserved', async () => {
      const seeds = users(50, 'plan');
      const world = buildChaosWorld(mockedAxios, { seed: SEED, users: seeds });

      // 12 users whose create always 500s (past the retry ceiling) → they must fail; the other 38
      // must succeed. Isolating failures is the guarantee a bulk connect relies on.
      const doomed = seeds.slice(0, 12);
      for (const s of doomed) {
        world.engine.alwaysFail('subs.create', mode.createKey(world, s.externalUserId), 500);
      }

      const results = await drain(createAll(world, seeds));

      const fulfilled = results.filter((r) => r.status === 'fulfilled').length;
      const rejected = results.filter((r) => r.status === 'rejected').length;
      expect(fulfilled).toBe(38);
      expect(rejected).toBe(12);

      for (const s of doomed) {
        expect(world.helpers.activeDbSubsOf(s.externalUserId)).toHaveLength(0);
      }
      for (const s of seeds.slice(12)) {
        expect(world.helpers.activeDbSubsOf(s.externalUserId)).toHaveLength(1);
      }

      console.log(world.metrics.report(`sub-create planned-fail ${mode.label} seed=${SEED}`));
    });

    // Production incident (Dec 2026): token outage past the 72 h subscription lifetime, so every
    // subscription expired and stayed isActive=true. Two replicas run the 6-hourly health check
    // at the same moment (as every ECS task does), over one Graph, one DB and one lock store.
    it('outage longer than 72 h, then recovery: two replicas heal every user exactly once', async () => {
      const seed = (
        prefix: string,
        n: number,
        extra: Partial<SeedUser> = {},
      ): SeedUser[] =>
        Array.from({ length: n }, (_, i) => ({
          externalUserId: `${mode.label}-${prefix}-${i}`,
          email: `${mode.label}-${prefix}-${i}@contoso.com`,
          kind: mode.seedKind,
          // Expired during the outage, so already gone at Microsoft.
          sub: { mode: mode.label, expired: true, presentAtGraph: false },
          ...extra,
        }));
      const healthy = seed('outage', 40);
      const inactive = seed('inactive', 2, { isActive: false });
      // CORRUPTED is excluded only for delegated users; tenant-mapped ones sync on the tenant token.
      const corrupted = seed('corrupted', 2, { status: MicrosoftUserStatus.CORRUPTED });
      const seeds = [...healthy, ...inactive, ...corrupted];

      // Graph latency makes the two replicas' creates overlap in (virtual) time.
      const replicaA = buildChaosWorld(mockedAxios, {
        seed: SEED,
        users: seeds,
        graphLatencyMs: { min: 1, max: 20 },
      });
      const replicaB = buildChaosWorld(mockedAxios, { seed: SEED + 1, reuse: replicaA.substrate });
      const world = replicaA;
      const runBothReplicas = () =>
        drain(
          Promise.all([
            replicaA.services.subscriptionService.verifySubscriptionHealth(),
            replicaB.services.subscriptionService.verifySubscriptionHealth(),
          ]),
        );
      const eventsOnBoth = (name: string) => [
        ...replicaA.helpers.eventsNamed(name),
        ...replicaB.helpers.eventsNamed(name),
      ];
      const tokenRoutes: Array<[string, string]> =
        mode.label === 'app-only'
          ? [['auth.appOnlyToken', world.defaultTenantId]]
          : seeds.map((s) => ['auth.delegatedToken', String(world.helpers.internalIdOf(s.externalUserId))]);
      /** The expired rows seeded for `users` (one each). */
      const seededRowsOf = (users: SeedUser[]) => {
        const ids = new Set(users.map((s) => world.helpers.internalIdOf(s.externalUserId)));
        const rows = world.db.subscriptions.filter(
          (sub) => ids.has(sub.userId) && sub.subscriptionId.startsWith('seed-sub-'),
        );
        expect(rows).toHaveLength(users.length);
        return rows;
      };

      // ── 1. A health check DURING the outage changes nothing it could need later ────────────
      for (const [route, key] of tokenRoutes) world.engine.alwaysFail(route, key, 500);
      await runBothReplicas();

      expect(world.metrics.attemptsFor('subs.create')).toBe(0);
      expect(seededRowsOf([...healthy, ...corrupted]).every((row) => row.isActive)).toBe(true);
      expect(eventsOnBoth(OutlookEventTypes.LIFECYCLE_MISSED)).toHaveLength(0);
      // Permanent failures don't wait for tokens: an inactive user's rows are dropped right away.
      expect(seededRowsOf(inactive).every((row) => !row.isActive)).toBe(true);

      // ── 2. Tokens work again: the next run heals ──────────────────────────────────────────
      for (const [route, key] of tokenRoutes) world.engine.clearPlan(route, key);
      await runBothReplicas();

      const recovered = mode.label === 'app-only' ? [...healthy, ...corrupted] : healthy;
      for (const s of recovered) {
        const subs = world.helpers.activeDbSubsOf(s.externalUserId);
        expect(subs).toHaveLength(1);
        expect(subs[0].resource.startsWith(mode.resourcePrefix)).toBe(true);
        expect(subs[0].expirationDateTime.getTime()).toBeGreaterThan(Date.now());
        expect(world.graph.subscriptions.has(subs[0].subscriptionId)).toBe(true);
      }
      expect(seededRowsOf(recovered).every((row) => !row.isActive)).toBe(true);
      // Exactly one create per recovered user across BOTH replicas: no double-subscribed mailbox.
      expect(world.metrics.attemptsFor('subs.create')).toBe(recovered.length);
      expect(world.graph.subscriptionIdsForResourcePrefix(mode.resourcePrefix)).toHaveLength(recovered.length);
      // One catch-up (delta reconcile) trigger per recovered user.
      const missed = eventsOnBoth(OutlookEventTypes.LIFECYCLE_MISSED).map(
        (e) => (e.payload as { userId: number }).userId,
      );
      expect(missed.sort((a, b) => a - b)).toEqual(
        recovered.map((s) => world.helpers.internalIdOf(s.externalUserId)).sort((a, b) => a - b),
      );
      expect(
        eventsOnBoth(OutlookEventTypes.SUBSCRIPTION_RECREATED).filter(
          (e) => (e.payload as { reason: string }).reason === 'health_check_expired',
        ),
      ).toHaveLength(recovered.length);
      for (const s of inactive) {
        expect(world.helpers.activeDbSubsOf(s.externalUserId)).toHaveLength(0);
      }
      if (mode.label === 'delegated') {
        // CORRUPTED delegated users are left for re-auth: rows untouched.
        expect(seededRowsOf(corrupted).every((row) => row.isActive)).toBe(true);
      }

      // ── 3. Idempotent: another run finds nothing to do ────────────────────────────────────
      await runBothReplicas();
      expect(world.metrics.attemptsFor('subs.create')).toBe(recovered.length);
      expect(eventsOnBoth(OutlookEventTypes.LIFECYCLE_MISSED)).toHaveLength(recovered.length);

      console.log(world.metrics.report(`expired-recovery ${mode.label} seed=${SEED}`));
    });
  },
);
