import { Logger } from '@nestjs/common';
import { EventEmitter2 } from '@nestjs/event-emitter';
import axios, { AxiosError } from 'axios';
import { MicrosoftSubscriptionService, AppOnlySubscriptionOptions } from './microsoft-subscription.service';
import { OutlookWebhookSubscriptionRepository } from '../../repositories/outlook-webhook-subscription.repository';
import { OutlookWebhookSubscription } from '../../entities/outlook-webhook-subscription.entity';
import { MicrosoftAuthService } from '../auth/microsoft-auth.service';
import { AppOnlyAuthService } from '../auth/app-only-auth.service';
import { UserIdConverterService } from '../shared/user-id-converter.service';
import { GraphRateLimiterService } from '../shared/graph-rate-limiter.service';
import { InMemoryOutlookLockStore } from '../shared/outlook-lock.store';
import { MicrosoftOutlookConfig } from '../../interfaces/config/outlook-config.interface';
import { OutlookEventTypes } from '../../enums/event-types.enum';

jest.mock('axios');
const mockedAxios = axios as jest.Mocked<typeof axios>;

// Helper to create axios-like errors that pass axios.isAxiosError check
function createAxiosError(status: number, data?: unknown): AxiosError {
  const error = new Error() as AxiosError;
  error.isAxiosError = true;
  error.response = {
    status,
    data: data ?? {},
    statusText: '',
    headers: {},
    config: {} as any,
  };
  // Make axios.isAxiosError return true for this error
  (axios.isAxiosError as unknown as jest.Mock).mockImplementation(
    (err: unknown) => err === error || (err as any)?.isAxiosError === true
  );
  return error;
}

/**
 * Tests for app-only webhook subscription methods in MicrosoftSubscriptionService.
 *
 * These tests cover the tenant-wide subscription functionality that uses
 * app-only (client credentials) authentication instead of delegated user auth.
 */
describe('MicrosoftSubscriptionService - App-Only Methods', () => {
  let service: MicrosoftSubscriptionService;
  let mockWebhookRepo: jest.Mocked<OutlookWebhookSubscriptionRepository>;
  let mockAppOnlyAuthService: jest.Mocked<AppOnlyAuthService>;
  let mockMicrosoftAuthService: jest.Mocked<MicrosoftAuthService>;
  let mockUserIdConverter: jest.Mocked<UserIdConverterService>;
  let mockRateLimiter: jest.Mocked<GraphRateLimiterService>;
  let mockEventEmitter: jest.Mocked<EventEmitter2>;
  let mockMicrosoftUserRepo: jest.Mocked<any>;

  const testDelegatedToken = 'delegated-user-token-abc';

  const mockConfig: MicrosoftOutlookConfig = {
    clientId: 'test-client-id',
    clientSecret: 'test-client-secret',
    redirectPath: '/auth/callback',
    backendBaseUrl: 'https://api.example.com',
    basePath: 'api/v1',
    calendarWebhookPath: '/calendar/webhook/notification',
  };

  const testTenantId = '12345678-1234-1234-1234-123456789abc';
  const testMicrosoftUserId = 'user-guid-12345';
  const testExternalUserId = 'ext-user-1';
  const testInternalUserId = 42;
  const testSubscriptionId = 'sub-12345-abcde';
  const testAccessToken = 'app-only-access-token-xyz';

  beforeEach(() => {
    jest.clearAllMocks();

    // Create mocks
    mockWebhookRepo = {
      saveSubscription: jest.fn(),
      findBySubscriptionId: jest.fn(),
      updateSubscriptionExpiration: jest.fn(),
      deactivateSubscription: jest.fn(),
      deactivateAllByTenantId: jest.fn().mockResolvedValue(0),
      findAllActiveByTenantId: jest.fn(),
      findActiveByTenantAndMicrosoftUser: jest.fn(),
      findActiveSubscriptions: jest.fn(),
      findExpiredActiveSubscriptions: jest.fn().mockResolvedValue([]),
      findActiveByUserId: jest.fn(),
      findAllActiveByUserId: jest.fn().mockResolvedValue([]),
    } as unknown as jest.Mocked<OutlookWebhookSubscriptionRepository>;

    mockAppOnlyAuthService = {
      getAccessToken: jest.fn().mockResolvedValue(testAccessToken),
      isEnabled: jest.fn().mockReturnValue(true),
    } as unknown as jest.Mocked<AppOnlyAuthService>;

    mockUserIdConverter = {
      externalToInternal: jest.fn().mockResolvedValue(testInternalUserId),
      internalToExternal: jest.fn().mockResolvedValue(testExternalUserId),
    } as unknown as jest.Mocked<UserIdConverterService>;

    mockRateLimiter = {
      acquirePermit: jest.fn().mockResolvedValue(undefined),
    } as unknown as jest.Mocked<GraphRateLimiterService>;

    mockEventEmitter = {
      emit: jest.fn(),
    } as unknown as jest.Mocked<EventEmitter2>;

    // MicrosoftAuthService — supplies the user's delegated token for delegated create
    // and for deleting a stale delegated subscription during the dedup guard.
    mockMicrosoftAuthService = {
      getUserAccessToken: jest.fn().mockResolvedValue(testDelegatedToken),
    } as unknown as jest.Mocked<MicrosoftAuthService>;

    // Create mock MicrosoftUser repository
    mockMicrosoftUserRepo = {
      findOne: jest.fn(),
    } as unknown as jest.Mocked<any>;

    // Create the service with mocks
    service = new MicrosoftSubscriptionService(
      mockMicrosoftAuthService,
      mockAppOnlyAuthService,
      mockWebhookRepo,
      mockEventEmitter,
      mockConfig,
      mockMicrosoftUserRepo,
      mockUserIdConverter,
      mockRateLimiter,
    );
  });

  describe('createAppOnlyWebhookSubscription', () => {
    const subscriptionOptions: AppOnlySubscriptionOptions = {
      tenantId: testTenantId,
      microsoftUserId: testMicrosoftUserId,
      externalUserId: testExternalUserId,
      internalUserId: testInternalUserId,
    };

    it('should create app-only webhook subscription with /users/{id}/events resource', async () => {
      const mockGraphResponse = {
        data: {
          id: testSubscriptionId,
          resource: `/users/${testMicrosoftUserId}/events`,
          changeType: 'created,updated,deleted',
          clientState: 'test-client-state',
          notificationUrl: 'https://api.example.com/api/v1/calendar/webhook',
          expirationDateTime: new Date(Date.now() + 72 * 60 * 60 * 1000).toISOString(),
        },
      };

      mockedAxios.post.mockResolvedValueOnce(mockGraphResponse);
      mockWebhookRepo.saveSubscription.mockResolvedValueOnce({
        id: 1,
        subscriptionId: testSubscriptionId,
        userId: testInternalUserId,
        tenantId: testTenantId,
        microsoftUserId: testMicrosoftUserId,
      } as OutlookWebhookSubscription);

      const result = await service.createAppOnlyWebhookSubscription(subscriptionOptions);

      // Verify app-only token was obtained
      expect(mockAppOnlyAuthService.getAccessToken).toHaveBeenCalledWith(testTenantId);

      // Verify Graph API call used correct resource path
      expect(mockedAxios.post).toHaveBeenCalledWith(
        'https://graph.microsoft.com/v1.0/subscriptions',
        expect.objectContaining({
          resource: `/users/${testMicrosoftUserId}/events`,
          changeType: 'created,updated,deleted',
        }),
        expect.objectContaining({
          headers: expect.objectContaining({
            Authorization: `Bearer ${testAccessToken}`,
            'Prefer': 'IdType="ImmutableId"',
          }),
        }),
      );

      // Verify subscription was saved with tenant context
      expect(mockWebhookRepo.saveSubscription).toHaveBeenCalledWith(
        expect.objectContaining({
          subscriptionId: testSubscriptionId,
          userId: testInternalUserId,
          tenantId: testTenantId,
          microsoftUserId: testMicrosoftUserId,
        }),
      );

      expect(result.id).toBe(testSubscriptionId);
      expect(result.resource).toBe(`/users/${testMicrosoftUserId}/events`);
    });

    it('should resolve internal user ID if not provided', async () => {
      const optionsWithoutInternalId: AppOnlySubscriptionOptions = {
        tenantId: testTenantId,
        microsoftUserId: testMicrosoftUserId,
        externalUserId: testExternalUserId,
      };

      mockedAxios.post.mockResolvedValueOnce({
        data: {
          id: testSubscriptionId,
          resource: `/users/${testMicrosoftUserId}/events`,
          clientState: 'test-state',
          expirationDateTime: new Date().toISOString(),
        },
      });
      mockWebhookRepo.saveSubscription.mockResolvedValueOnce({} as OutlookWebhookSubscription);

      await service.createAppOnlyWebhookSubscription(optionsWithoutInternalId);

      expect(mockUserIdConverter.externalToInternal).toHaveBeenCalledWith(
        testExternalUserId,
        { cache: false },
      );
    });

    it('should throw error when app-only auth is not configured', async () => {
      // Create service without AppOnlyAuthService
      const serviceWithoutAppOnly = new MicrosoftSubscriptionService(
        {} as MicrosoftAuthService,
        null, // No app-only auth service
        mockWebhookRepo,
        mockEventEmitter,
        mockConfig,
        {} as any,
        mockUserIdConverter,
        mockRateLimiter,
      );

      await expect(
        serviceWithoutAppOnly.createAppOnlyWebhookSubscription(subscriptionOptions),
      ).rejects.toThrow('App-only authentication is not configured');
    });

    it('should throw error when Graph API returns error', async () => {
      const axiosError = createAxiosError(403, {
        error: { code: 'AccessDenied', message: 'Insufficient privileges' },
      });
      mockedAxios.post.mockRejectedValueOnce(axiosError);

      await expect(
        service.createAppOnlyWebhookSubscription(subscriptionOptions),
      ).rejects.toThrow('Failed to create app-only webhook subscription');
    });
  });

  describe('renewAppOnlyWebhookSubscription', () => {
    it('should renew app-only subscription with tenant token', async () => {
      const newExpiration = new Date(Date.now() + 72 * 60 * 60 * 1000).toISOString();

      mockedAxios.patch.mockResolvedValueOnce({
        data: {
          id: testSubscriptionId,
          expirationDateTime: newExpiration,
        },
      });

      const result = await service.renewAppOnlyWebhookSubscription(
        testSubscriptionId,
        testTenantId,
      );

      // Verify app-only token was obtained
      expect(mockAppOnlyAuthService.getAccessToken).toHaveBeenCalledWith(testTenantId);

      // Verify Graph API call
      expect(mockedAxios.patch).toHaveBeenCalledWith(
        `https://graph.microsoft.com/v1.0/subscriptions/${testSubscriptionId}`,
        expect.objectContaining({
          expirationDateTime: expect.any(String),
        }),
        expect.objectContaining({
          headers: expect.objectContaining({
            Authorization: `Bearer ${testAccessToken}`,
          }),
        }),
      );

      // Verify local database was updated
      expect(mockWebhookRepo.updateSubscriptionExpiration).toHaveBeenCalledWith(
        testSubscriptionId,
        expect.any(Date),
      );

      expect(result.id).toBe(testSubscriptionId);
    });

    it('should deactivate subscription when Microsoft returns 404', async () => {
      const axiosError = createAxiosError(404);
      mockedAxios.patch.mockRejectedValueOnce(axiosError);

      await expect(
        service.renewAppOnlyWebhookSubscription(testSubscriptionId, testTenantId),
      ).rejects.toThrow(/not found at Microsoft/);

      expect(mockWebhookRepo.deactivateSubscription).toHaveBeenCalledWith(testSubscriptionId);
    });
  });

  describe('deleteAppOnlyWebhookSubscription', () => {
    it('should delete subscription at Microsoft and deactivate locally', async () => {
      mockedAxios.delete.mockResolvedValueOnce({ status: 204 });

      const result = await service.deleteAppOnlyWebhookSubscription(
        testSubscriptionId,
        testTenantId,
      );

      expect(mockAppOnlyAuthService.getAccessToken).toHaveBeenCalledWith(testTenantId);
      expect(mockedAxios.delete).toHaveBeenCalledWith(
        `https://graph.microsoft.com/v1.0/subscriptions/${testSubscriptionId}`,
        expect.objectContaining({
          headers: expect.objectContaining({
            Authorization: `Bearer ${testAccessToken}`,
          }),
        }),
      );
      expect(mockWebhookRepo.deactivateSubscription).toHaveBeenCalledWith(testSubscriptionId);
      expect(result).toBe(true);
    });

    it('should clean up locally even when Microsoft returns 404', async () => {
      const axiosError = createAxiosError(404);
      mockedAxios.delete.mockRejectedValueOnce(axiosError);

      const result = await service.deleteAppOnlyWebhookSubscription(
        testSubscriptionId,
        testTenantId,
      );

      expect(mockWebhookRepo.deactivateSubscription).toHaveBeenCalledWith(testSubscriptionId);
      expect(result).toBe(true);
    });
  });

  describe('deleteAllAppOnlySubscriptionsForTenant', () => {
    // Build a Graph $batch response body for the given per-request HTTP statuses.
    const batchResponse = (statuses: number[]) => ({
      data: {
        responses: statuses.map((status, i) => ({ id: `${i}`, status, body: null })),
      },
    });

    it('deletes all subscriptions via $batch and bulk-deactivates locally', async () => {
      const mockSubscriptions: Partial<OutlookWebhookSubscription>[] = [
        { subscriptionId: 'sub-1', tenantId: testTenantId, microsoftUserId: 'user-1' },
        { subscriptionId: 'sub-2', tenantId: testTenantId, microsoftUserId: 'user-2' },
        { subscriptionId: 'sub-3', tenantId: testTenantId, microsoftUserId: 'user-3' },
      ];

      mockWebhookRepo.findAllActiveByTenantId.mockResolvedValueOnce(
        mockSubscriptions as OutlookWebhookSubscription[],
      );
      mockedAxios.post.mockResolvedValueOnce(batchResponse([204, 204, 204]));
      mockWebhookRepo.deactivateAllByTenantId.mockResolvedValueOnce(3);

      const result = await service.deleteAllAppOnlySubscriptionsForTenant(testTenantId);

      expect(mockWebhookRepo.findAllActiveByTenantId).toHaveBeenCalledWith(testTenantId);
      expect(mockAppOnlyAuthService.getAccessToken).toHaveBeenCalledWith(testTenantId);

      // One $batch call, not one DELETE per subscription.
      expect(mockedAxios.post).toHaveBeenCalledTimes(1);
      expect(mockedAxios.post).toHaveBeenCalledWith(
        'https://graph.microsoft.com/v1.0/$batch',
        expect.objectContaining({
          requests: expect.arrayContaining([
            expect.objectContaining({ method: 'DELETE', url: '/subscriptions/sub-1' }),
          ]),
        }),
        expect.objectContaining({
          headers: expect.objectContaining({ Authorization: `Bearer ${testAccessToken}` }),
        }),
      );

      // Local rows deactivated in ONE statement, not per-subscription.
      expect(mockWebhookRepo.deactivateAllByTenantId).toHaveBeenCalledWith(testTenantId);
      expect(mockWebhookRepo.deactivateSubscription).not.toHaveBeenCalled();

      expect(result.totalFound).toBe(3);
      expect(result.successfullyDeleted).toBe(3);
      expect(result.failedToDelete).toBe(0);
      expect(result.deletedSubscriptionIds).toEqual(['sub-1', 'sub-2', 'sub-3']);
    });

    it('chunks into batches of 20 (Graph limit)', async () => {
      const mockSubscriptions = Array.from({ length: 45 }, (_, i) => ({
        subscriptionId: `sub-${i}`,
        tenantId: testTenantId,
      })) as OutlookWebhookSubscription[];

      mockWebhookRepo.findAllActiveByTenantId.mockResolvedValueOnce(mockSubscriptions);
      mockedAxios.post
        .mockResolvedValueOnce(batchResponse(new Array(20).fill(204)))
        .mockResolvedValueOnce(batchResponse(new Array(20).fill(204)))
        .mockResolvedValueOnce(batchResponse(new Array(5).fill(204)));
      mockWebhookRepo.deactivateAllByTenantId.mockResolvedValueOnce(45);

      const result = await service.deleteAllAppOnlySubscriptionsForTenant(testTenantId);

      // 45 subs → 3 batch calls (20 + 20 + 5), not 45 individual deletes.
      expect(mockedAxios.post).toHaveBeenCalledTimes(3);
      expect(result.successfullyDeleted).toBe(45);
      expect(mockWebhookRepo.deactivateAllByTenantId).toHaveBeenCalledWith(testTenantId);
    });

    it('should return empty result when no subscriptions exist', async () => {
      mockWebhookRepo.findAllActiveByTenantId.mockResolvedValueOnce([]);

      const result = await service.deleteAllAppOnlySubscriptionsForTenant(testTenantId);

      expect(result.totalFound).toBe(0);
      expect(result.successfullyDeleted).toBe(0);
      expect(result.deletedSubscriptionIds).toEqual([]);
      expect(mockedAxios.post).not.toHaveBeenCalled();
      expect(mockWebhookRepo.deactivateAllByTenantId).not.toHaveBeenCalled();
    });

    it('records per-item failures from the batch and still bulk-deactivates', async () => {
      const mockSubscriptions: Partial<OutlookWebhookSubscription>[] = [
        { subscriptionId: 'sub-1', tenantId: testTenantId },
        { subscriptionId: 'sub-2', tenantId: testTenantId },
      ];

      mockWebhookRepo.findAllActiveByTenantId.mockResolvedValueOnce(
        mockSubscriptions as OutlookWebhookSubscription[],
      );
      // sub-1 deleted (204), sub-2 fails (403).
      mockedAxios.post.mockResolvedValueOnce(batchResponse([204, 403]));
      mockWebhookRepo.deactivateAllByTenantId.mockResolvedValueOnce(2);

      const result = await service.deleteAllAppOnlySubscriptionsForTenant(testTenantId);

      expect(result.totalFound).toBe(2);
      expect(result.successfullyDeleted).toBe(1);
      expect(result.failedToDelete).toBe(1);
      expect(result.deletedSubscriptionIds).toEqual(['sub-1']);
      expect(result.errors[0].subscriptionId).toBe('sub-2');
      // Local rows still deactivated regardless of Microsoft outcome.
      expect(mockWebhookRepo.deactivateAllByTenantId).toHaveBeenCalledWith(testTenantId);
    });

    it('deactivates locally only when token acquisition fails (no batch call)', async () => {
      const mockSubscriptions: Partial<OutlookWebhookSubscription>[] = [
        { subscriptionId: 'sub-1', tenantId: testTenantId },
      ];

      mockWebhookRepo.findAllActiveByTenantId.mockResolvedValueOnce(
        mockSubscriptions as OutlookWebhookSubscription[],
      );
      mockAppOnlyAuthService.getAccessToken.mockRejectedValueOnce(
        new Error('Token acquisition failed'),
      );
      mockWebhookRepo.deactivateAllByTenantId.mockResolvedValueOnce(1);

      const result = await service.deleteAllAppOnlySubscriptionsForTenant(testTenantId);

      expect(mockedAxios.post).not.toHaveBeenCalled();
      expect(mockWebhookRepo.deactivateAllByTenantId).toHaveBeenCalledWith(testTenantId);
      expect(result.localOnlyDeactivated).toBe(1);
      expect(result.successfullyDeleted).toBe(0);
    });
  });

  describe('getActiveAppOnlySubscriptionForUser', () => {
    it('should get active subscription for specific user', async () => {
      const mockSubscription: Partial<OutlookWebhookSubscription> = {
        subscriptionId: testSubscriptionId,
        tenantId: testTenantId,
        microsoftUserId: testMicrosoftUserId,
        isActive: true,
      };

      mockWebhookRepo.findActiveByTenantAndMicrosoftUser.mockResolvedValueOnce(
        mockSubscription as OutlookWebhookSubscription,
      );

      const result = await service.getActiveAppOnlySubscriptionForUser(
        testTenantId,
        testMicrosoftUserId,
      );

      expect(mockWebhookRepo.findActiveByTenantAndMicrosoftUser).toHaveBeenCalledWith(
        testTenantId,
        testMicrosoftUserId,
      );
      expect(result).toBe(testSubscriptionId);
    });

    it('should return null when no active subscription exists', async () => {
      mockWebhookRepo.findActiveByTenantAndMicrosoftUser.mockResolvedValueOnce(null);

      const result = await service.getActiveAppOnlySubscriptionForUser(
        testTenantId,
        testMicrosoftUserId,
      );

      expect(result).toBeNull();
    });
  });

  describe('getAppOnlySubscriptionsForTenant', () => {
    it('should return all active subscriptions for tenant', async () => {
      const mockSubscriptions: Partial<OutlookWebhookSubscription>[] = [
        { subscriptionId: 'sub-1', tenantId: testTenantId, microsoftUserId: 'user-1' },
        { subscriptionId: 'sub-2', tenantId: testTenantId, microsoftUserId: 'user-2' },
      ];

      mockWebhookRepo.findAllActiveByTenantId.mockResolvedValueOnce(
        mockSubscriptions as OutlookWebhookSubscription[],
      );

      const result = await service.getAppOnlySubscriptionsForTenant(testTenantId);

      expect(mockWebhookRepo.findAllActiveByTenantId).toHaveBeenCalledWith(testTenantId);
      expect(result).toHaveLength(2);
    });
  });

  describe('duplicate calendar subscription guard', () => {
    const buildSub = (overrides: Partial<OutlookWebhookSubscription>): OutlookWebhookSubscription =>
      ({
        id: 1,
        subscriptionId: 'old-sub',
        userId: testInternalUserId,
        resource: '/me/events',
        tenantId: null,
        microsoftUserId: null,
        isActive: true,
        ...overrides,
      }) as OutlookWebhookSubscription;

    const appOnlyGraphResponse = {
      data: {
        id: testSubscriptionId,
        resource: `/users/${testMicrosoftUserId}/events`,
        changeType: 'created,updated,deleted',
        clientState: `tenant_${testTenantId}_user_${testInternalUserId}_uuid`,
        notificationUrl: 'https://api.example.com/api/v1/calendar/webhook',
        expirationDateTime: new Date(Date.now() + 72 * 60 * 60 * 1000).toISOString(),
      },
    };

    const appOnlyOptions: AppOnlySubscriptionOptions = {
      tenantId: testTenantId,
      microsoftUserId: testMicrosoftUserId,
      externalUserId: testExternalUserId,
      internalUserId: testInternalUserId,
    };

    it('app-only create removes a pre-existing delegated calendar subscription', async () => {
      mockWebhookRepo.findAllActiveByUserId.mockResolvedValueOnce([
        buildSub({ subscriptionId: 'old-delegated', resource: '/me/events', tenantId: null }),
      ]);
      mockedAxios.delete.mockResolvedValueOnce({ data: {} });
      mockedAxios.post.mockResolvedValueOnce(appOnlyGraphResponse);
      mockWebhookRepo.saveSubscription.mockResolvedValueOnce({ id: 2 } as OutlookWebhookSubscription);

      await service.createAppOnlyWebhookSubscription(appOnlyOptions);

      // Deleted the stale delegated sub with the USER's delegated token.
      expect(mockMicrosoftAuthService.getUserAccessToken).toHaveBeenCalledWith(
        expect.objectContaining({ internalUserId: testInternalUserId, includeInactive: true }),
      );
      expect(mockedAxios.delete).toHaveBeenCalledWith(
        expect.stringContaining('/subscriptions/old-delegated'),
        expect.objectContaining({
          headers: expect.objectContaining({ Authorization: `Bearer ${testDelegatedToken}` }),
        }),
      );
      expect(mockWebhookRepo.deactivateSubscription).toHaveBeenCalledWith('old-delegated');
      // New app-only sub still created.
      expect(mockWebhookRepo.saveSubscription).toHaveBeenCalledWith(
        expect.objectContaining({ subscriptionId: testSubscriptionId, tenantId: testTenantId }),
      );
    });

    it('delegated create removes a pre-existing app-only calendar subscription', async () => {
      mockWebhookRepo.findAllActiveByUserId.mockResolvedValueOnce([
        buildSub({
          subscriptionId: 'old-apponly',
          resource: `/users/${testMicrosoftUserId}/events`,
          tenantId: testTenantId,
          microsoftUserId: testMicrosoftUserId,
        }),
      ]);
      mockedAxios.delete.mockResolvedValueOnce({ data: {} });
      mockedAxios.post.mockResolvedValueOnce({
        data: {
          id: testSubscriptionId,
          resource: '/me/events',
          changeType: 'created,updated,deleted',
          clientState: `user_${testInternalUserId}_uuid`,
          notificationUrl: 'https://api.example.com/api/v1/calendar/webhook',
          expirationDateTime: new Date(Date.now() + 72 * 60 * 60 * 1000).toISOString(),
        },
      });
      mockWebhookRepo.saveSubscription.mockResolvedValueOnce({ id: 3 } as OutlookWebhookSubscription);

      await service.createWebhookSubscription(testExternalUserId);

      // Deleted the stale app-only sub with the tenant's APP-ONLY token.
      expect(mockAppOnlyAuthService.getAccessToken).toHaveBeenCalledWith(testTenantId);
      expect(mockedAxios.delete).toHaveBeenCalledWith(
        expect.stringContaining('/subscriptions/old-apponly'),
        expect.objectContaining({
          headers: expect.objectContaining({ Authorization: `Bearer ${testAccessToken}` }),
        }),
      );
      expect(mockWebhookRepo.deactivateSubscription).toHaveBeenCalledWith('old-apponly');
      // New delegated sub still created.
      expect(mockWebhookRepo.saveSubscription).toHaveBeenCalled();
    });

    it('leaves email subscriptions untouched', async () => {
      mockWebhookRepo.findAllActiveByUserId.mockResolvedValueOnce([
        buildSub({ subscriptionId: 'email-sub', resource: '/me/messages', tenantId: null }),
      ]);
      mockedAxios.post.mockResolvedValueOnce(appOnlyGraphResponse);
      mockWebhookRepo.saveSubscription.mockResolvedValueOnce({ id: 4 } as OutlookWebhookSubscription);

      await service.createAppOnlyWebhookSubscription(appOnlyOptions);

      expect(mockedAxios.delete).not.toHaveBeenCalled();
      expect(mockWebhookRepo.deactivateSubscription).not.toHaveBeenCalledWith('email-sub');
    });

    it('is best-effort: still creates the new sub when deleting the old one fails', async () => {
      mockWebhookRepo.findAllActiveByUserId.mockResolvedValueOnce([
        buildSub({ subscriptionId: 'old-delegated', resource: '/me/events', tenantId: null }),
      ]);
      // No token available for the stale delegated sub — MS delete is skipped.
      mockMicrosoftAuthService.getUserAccessToken.mockRejectedValueOnce(new Error('token gone'));
      mockedAxios.post.mockResolvedValueOnce(appOnlyGraphResponse);
      mockWebhookRepo.saveSubscription.mockResolvedValueOnce({ id: 5 } as OutlookWebhookSubscription);

      await expect(service.createAppOnlyWebhookSubscription(appOnlyOptions)).resolves.toBeDefined();

      expect(mockedAxios.delete).not.toHaveBeenCalled();
      // Local deactivation still happens so the row stops counting as active.
      expect(mockWebhookRepo.deactivateSubscription).toHaveBeenCalledWith('old-delegated');
      // New sub created despite the failed cleanup.
      expect(mockWebhookRepo.saveSubscription).toHaveBeenCalled();
    });

    it('creates normally when there are no existing subscriptions', async () => {
      mockWebhookRepo.findAllActiveByUserId.mockResolvedValueOnce([]);
      mockedAxios.post.mockResolvedValueOnce(appOnlyGraphResponse);
      mockWebhookRepo.saveSubscription.mockResolvedValueOnce({ id: 6 } as OutlookWebhookSubscription);

      await service.createAppOnlyWebhookSubscription(appOnlyOptions);

      expect(mockedAxios.delete).not.toHaveBeenCalled();
      expect(mockWebhookRepo.deactivateSubscription).not.toHaveBeenCalled();
      expect(mockWebhookRepo.saveSubscription).toHaveBeenCalled();
    });
  });

  // Regression: the generic renew/delete/health/cleanup paths must acquire the token that
  // matches the subscription's auth mode. A tenant/app-only user has no usable delegated
  // token, so falling back to getUserAccessToken there only churns doomed refreshes.
  describe('generic renew — auth mode routing', () => {
    const newExpiration = new Date(Date.now() + 72 * 60 * 60 * 1000).toISOString();

    it('uses the tenant app-only token for a tenant-mapped user (never a delegated refresh)', async () => {
      mockMicrosoftUserRepo.findOne.mockResolvedValue({
        id: testInternalUserId,
        isActive: true,
        microsoftUserId: testMicrosoftUserId,
        tenant: { tenantId: testTenantId },
      });
      mockedAxios.patch.mockResolvedValueOnce({
        data: { id: testSubscriptionId, expirationDateTime: newExpiration },
      });

      await service.renewWebhookSubscription(testSubscriptionId, testInternalUserId);

      expect(mockAppOnlyAuthService.getAccessToken).toHaveBeenCalledWith(testTenantId);
      expect(mockMicrosoftAuthService.getUserAccessToken).not.toHaveBeenCalled();
      // The Graph renewal is authorized with the app-only token, not a stale delegated one.
      expect(mockedAxios.patch).toHaveBeenCalledWith(
        `https://graph.microsoft.com/v1.0/subscriptions/${testSubscriptionId}`,
        expect.any(Object),
        expect.objectContaining({
          headers: expect.objectContaining({
            Authorization: `Bearer ${testAccessToken}`,
          }),
        }),
      );
    });

    it('uses the delegated token for a non-tenant (delegated) user', async () => {
      mockMicrosoftUserRepo.findOne.mockResolvedValue({
        id: testInternalUserId,
        isActive: true,
        microsoftUserId: null,
        tenant: null,
      });
      mockedAxios.patch.mockResolvedValueOnce({
        data: { id: testSubscriptionId, expirationDateTime: newExpiration },
      });

      await service.renewWebhookSubscription(testSubscriptionId, testInternalUserId);

      expect(mockMicrosoftAuthService.getUserAccessToken).toHaveBeenCalledWith(
        expect.objectContaining({ internalUserId: testInternalUserId }),
      );
      expect(mockAppOnlyAuthService.getAccessToken).not.toHaveBeenCalled();
      expect(mockedAxios.patch).toHaveBeenCalledWith(
        `https://graph.microsoft.com/v1.0/subscriptions/${testSubscriptionId}`,
        expect.any(Object),
        expect.objectContaining({
          headers: expect.objectContaining({
            Authorization: `Bearer ${testDelegatedToken}`,
          }),
        }),
      );
    });

    it('recreates a tenant-mapped user through the app-only path after a renewal 404', async () => {
      mockMicrosoftUserRepo.findOne.mockResolvedValue({
        id: testInternalUserId,
        externalUserId: testExternalUserId,
        isActive: true,
        microsoftUserId: testMicrosoftUserId,
        tenant: { tenantId: testTenantId },
      });
      mockedAxios.patch.mockRejectedValueOnce(createAxiosError(404));
      mockedAxios.post.mockResolvedValueOnce({
        data: {
          id: 'recreated-sub',
          resource: `/users/${testMicrosoftUserId}/events`,
          changeType: 'created,updated,deleted',
          clientState: 'cs',
          notificationUrl: 'https://api.example.com/api/v1/calendar/webhook/notification',
          expirationDateTime: newExpiration,
        },
      });

      await service.renewWebhookSubscription(testSubscriptionId, testInternalUserId);

      // App-only create: /users/{id}/events with the tenant token, never a delegated token.
      expect(mockedAxios.post).toHaveBeenCalledWith(
        'https://graph.microsoft.com/v1.0/subscriptions',
        expect.objectContaining({ resource: `/users/${testMicrosoftUserId}/events` }),
        expect.objectContaining({
          headers: expect.objectContaining({ Authorization: `Bearer ${testAccessToken}` }),
        }),
      );
      expect(mockMicrosoftAuthService.getUserAccessToken).not.toHaveBeenCalled();
      expect(mockEventEmitter.emit).toHaveBeenCalledWith(OutlookEventTypes.SUBSCRIPTION_RECREATED, {
        subscriptionId: testSubscriptionId,
        userId: testInternalUserId,
        reason: 'renewal_404',
      });
    });
  });

  // Production incident (Dec 2026): a token outage longer than the 72 h subscription lifetime
  // left every row isActive=true with a past expiry. The active-only queries never saw them
  // again, so nothing recovered once tokens worked. These cover the recovery pass.
  describe('verifySubscriptionHealth — expired-subscription recovery', () => {
    const HOUR_MS = 3600 * 1000;
    const otherInternalUserId = 43;

    const expiredRow = (overrides: Partial<OutlookWebhookSubscription> = {}): OutlookWebhookSubscription =>
      ({
        id: 10,
        subscriptionId: 'expired-sub',
        userId: testInternalUserId,
        resource: '/me/events',
        tenantId: null,
        microsoftUserId: null,
        isActive: true,
        expirationDateTime: new Date(Date.now() - 30 * HOUR_MS),
        lastNotificationAt: new Date(Date.now() - 100 * HOUR_MS),
        ...overrides,
      }) as OutlookWebhookSubscription;

    const delegatedUser = {
      id: testInternalUserId,
      externalUserId: testExternalUserId,
      isActive: true,
      status: 'ACTIVE',
      microsoftUserId: null,
      tenant: null,
    };
    const tenantUser = {
      ...delegatedUser,
      microsoftUserId: testMicrosoftUserId,
      tenant: { tenantId: testTenantId },
    };

    const graphCreated = (resource: string, id = 'new-sub') => ({
      data: {
        id,
        resource,
        changeType: 'created,updated,deleted',
        clientState: 'cs',
        notificationUrl: 'https://api.example.com/api/v1/calendar/webhook/notification',
        expirationDateTime: new Date(Date.now() + 72 * HOUR_MS).toISOString(),
      },
    });

    let corruptedQb: Record<string, jest.Mock>;

    const emitted = (event: OutlookEventTypes): unknown[] =>
      mockEventEmitter.emit.mock.calls.filter(([name]) => name === event).map(([, payload]) => payload);
    const completedPayload = (): Record<string, unknown> =>
      emitted(OutlookEventTypes.HEALTH_CHECK_COMPLETED)[0] as Record<string, unknown>;

    /** Seed the expired rows the run starts from; the in-step re-read returns the same rows. */
    const seedExpired = (rows: OutlookWebhookSubscription[]): void => {
      mockWebhookRepo.findExpiredActiveSubscriptions.mockResolvedValue(rows);
      mockWebhookRepo.findAllActiveByUserId.mockImplementation((userId: number) =>
        Promise.resolve(rows.filter((row) => row.userId === userId)),
      );
    };

    const buildServiceWithLock = (lockStore: InMemoryOutlookLockStore): MicrosoftSubscriptionService =>
      new MicrosoftSubscriptionService(
        mockMicrosoftAuthService,
        mockAppOnlyAuthService,
        mockWebhookRepo,
        mockEventEmitter,
        mockConfig,
        mockMicrosoftUserRepo,
        mockUserIdConverter,
        mockRateLimiter,
        lockStore,
      );

    beforeEach(() => {
      mockedAxios.post.mockReset();
      mockedAxios.delete.mockReset();
      corruptedQb = {
        select: jest.fn().mockReturnThis(),
        where: jest.fn().mockReturnThis(),
        andWhere: jest.fn().mockReturnThis(),
        getRawMany: jest.fn().mockResolvedValue([]),
      };
      mockMicrosoftUserRepo.createQueryBuilder = jest.fn().mockReturnValue(corruptedQb);
      mockWebhookRepo.findActiveSubscriptions.mockResolvedValue([]);
      mockWebhookRepo.saveSubscription.mockImplementation((sub: Partial<OutlookWebhookSubscription>) =>
        Promise.resolve(sub as OutlookWebhookSubscription),
      );
    });

    it('token OK: recreates, then deactivates the old rows and emits the catch-up event', async () => {
      seedExpired([expiredRow()]);
      mockMicrosoftUserRepo.findOne.mockResolvedValue(delegatedUser);
      mockedAxios.post.mockResolvedValueOnce(graphCreated('/me/events'));

      await service.verifySubscriptionHealth();

      // Recreated through the delegated path.
      expect(mockedAxios.post).toHaveBeenCalledTimes(1);
      expect(mockedAxios.post).toHaveBeenCalledWith(
        'https://graph.microsoft.com/v1.0/subscriptions',
        expect.objectContaining({ resource: '/me/events' }),
        expect.objectContaining({
          headers: expect.objectContaining({ Authorization: `Bearer ${testDelegatedToken}` }),
        }),
      );
      expect(mockRateLimiter.acquirePermit).toHaveBeenCalledWith(testExternalUserId);

      // Old row deactivated locally, only after the new one was saved. No Graph DELETE.
      expect(mockWebhookRepo.saveSubscription).toHaveBeenCalledWith(
        expect.objectContaining({ subscriptionId: 'new-sub', userId: testInternalUserId }),
      );
      expect(mockWebhookRepo.deactivateSubscription).toHaveBeenCalledTimes(1);
      expect(mockWebhookRepo.deactivateSubscription).toHaveBeenCalledWith('expired-sub');
      expect(mockWebhookRepo.deactivateSubscription.mock.invocationCallOrder[0]).toBeGreaterThan(
        mockWebhookRepo.saveSubscription.mock.invocationCallOrder[0],
      );
      expect(mockedAxios.delete).not.toHaveBeenCalled();

      expect(emitted(OutlookEventTypes.SUBSCRIPTION_RECREATED)).toEqual([
        {
          subscriptionId: 'expired-sub',
          newSubscriptionId: 'new-sub',
          userId: testInternalUserId,
          reason: 'health_check_expired',
        },
      ]);
      // nestjs-calendar-hub answers LIFECYCLE_MISSED { userId } with a delta reconcile.
      expect(emitted(OutlookEventTypes.LIFECYCLE_MISSED)).toEqual([
        { subscriptionId: 'expired-sub', userId: testInternalUserId, reason: 'health_check_expired' },
      ]);
      expect(completedPayload()).toEqual(
        expect.objectContaining({
          totalActive: 0,
          totalExpiredActive: 1,
          recoveredExpired: 1,
          expiredDeactivated: 0,
          expiredDeferred: 0,
          failed: 0,
        }),
      );
    });

    it('token fails: leaves the rows untouched and counts a failure for the next run', async () => {
      seedExpired([expiredRow()]);
      mockMicrosoftUserRepo.findOne.mockResolvedValue(delegatedUser);
      mockMicrosoftAuthService.getUserAccessToken.mockRejectedValue(new Error('token endpoint down'));

      await service.verifySubscriptionHealth();

      expect(mockedAxios.post).not.toHaveBeenCalled();
      expect(mockWebhookRepo.deactivateSubscription).not.toHaveBeenCalled();
      expect(mockWebhookRepo.saveSubscription).not.toHaveBeenCalled();
      expect(emitted(OutlookEventTypes.LIFECYCLE_MISSED)).toEqual([]);
      expect(emitted(OutlookEventTypes.SUBSCRIPTION_RECREATED)).toEqual([]);
      expect(completedPayload()).toEqual(
        expect.objectContaining({ recoveredExpired: 0, expiredDeactivated: 0, failed: 1 }),
      );
    });

    it('tenant-wide token outage: one token request per tenant, every row left untouched', async () => {
      seedExpired([
        expiredRow({ subscriptionId: 'exp-a', resource: `/users/${testMicrosoftUserId}/events`, tenantId: testTenantId }),
        expiredRow({ subscriptionId: 'exp-b', userId: otherInternalUserId, resource: '/users/ms-b/events', tenantId: testTenantId }),
      ]);
      mockMicrosoftUserRepo.findOne.mockImplementation(({ where }: { where: { id: number } }) =>
        Promise.resolve(
          where.id === testInternalUserId
            ? tenantUser
            : { ...tenantUser, id: otherInternalUserId, externalUserId: 'ext-user-2', microsoftUserId: 'ms-b' },
        ),
      );
      mockAppOnlyAuthService.getAccessToken.mockRejectedValue(new Error('AADSTS700027'));

      await service.verifySubscriptionHealth();

      expect(mockAppOnlyAuthService.getAccessToken).toHaveBeenCalledTimes(1);
      expect(mockedAxios.post).not.toHaveBeenCalled();
      expect(mockWebhookRepo.deactivateSubscription).not.toHaveBeenCalled();
      expect(completedPayload()).toEqual(expect.objectContaining({ recoveredExpired: 0, failed: 2 }));
    });

    it('tenant-mapped user: recreates through the app-only path with the tenant token', async () => {
      seedExpired([
        expiredRow({
          resource: `/users/${testMicrosoftUserId}/events`,
          tenantId: testTenantId,
          microsoftUserId: testMicrosoftUserId,
        }),
      ]);
      mockMicrosoftUserRepo.findOne.mockResolvedValue(tenantUser);
      mockedAxios.post.mockResolvedValueOnce(graphCreated(`/users/${testMicrosoftUserId}/events`));

      await service.verifySubscriptionHealth();

      expect(mockAppOnlyAuthService.getAccessToken).toHaveBeenCalledWith(testTenantId);
      expect(mockMicrosoftAuthService.getUserAccessToken).not.toHaveBeenCalled();
      expect(mockedAxios.post).toHaveBeenCalledWith(
        'https://graph.microsoft.com/v1.0/subscriptions',
        expect.objectContaining({ resource: `/users/${testMicrosoftUserId}/events` }),
        expect.objectContaining({
          headers: expect.objectContaining({ Authorization: `Bearer ${testAccessToken}` }),
        }),
      );
      expect(mockWebhookRepo.saveSubscription).toHaveBeenCalledWith(
        expect.objectContaining({ subscriptionId: 'new-sub', tenantId: testTenantId }),
      );
      expect(mockWebhookRepo.deactivateSubscription).toHaveBeenCalledWith('expired-sub');
      expect(mockedAxios.delete).not.toHaveBeenCalled();
      expect(emitted(OutlookEventTypes.LIFECYCLE_MISSED)).toHaveLength(1);
      expect(completedPayload()).toEqual(expect.objectContaining({ recoveredExpired: 1, failed: 0 }));
    });

    it('excludes CORRUPTED delegated users from the expired query (tenant-mapped users never excluded)', async () => {
      corruptedQb.getRawMany.mockResolvedValue([{ id: '77' }]);
      seedExpired([]);

      await service.verifySubscriptionHealth();

      expect(corruptedQb.where).toHaveBeenCalledWith('u.status = :status', { status: 'CORRUPTED' });
      expect(corruptedQb.andWhere).toHaveBeenCalledWith('(u.tenant_id IS NULL OR u.microsoft_user_id IS NULL)');
      expect(mockWebhookRepo.findExpiredActiveSubscriptions).toHaveBeenCalledWith([77]);
      expect(mockWebhookRepo.findActiveSubscriptions).toHaveBeenCalledWith([77]);
    });

    it.each([
      ['inactive', { ...delegatedUser, isActive: false }],
      ['missing', null],
    ])('%s user: deactivates the expired rows without recreating', async (_label, userRow) => {
      seedExpired([expiredRow()]);
      mockMicrosoftUserRepo.findOne.mockResolvedValue(userRow);

      await service.verifySubscriptionHealth();

      expect(mockWebhookRepo.deactivateSubscription).toHaveBeenCalledWith('expired-sub');
      expect(mockedAxios.post).not.toHaveBeenCalled();
      expect(mockMicrosoftAuthService.getUserAccessToken).not.toHaveBeenCalled();
      expect(emitted(OutlookEventTypes.LIFECYCLE_MISSED)).toEqual([]);
      expect(completedPayload()).toEqual(
        expect.objectContaining({ recoveredExpired: 0, expiredDeactivated: 1, failed: 0 }),
      );
    });

    it('create fails at Graph: rows stay active for the next run and RECREATION_FAILED is emitted', async () => {
      seedExpired([expiredRow()]);
      mockMicrosoftUserRepo.findOne.mockResolvedValue(delegatedUser);
      mockedAxios.post.mockRejectedValueOnce(createAxiosError(403, { error: { code: 'Forbidden' } }));

      await service.verifySubscriptionHealth();

      expect(mockWebhookRepo.deactivateSubscription).not.toHaveBeenCalled();
      expect(emitted(OutlookEventTypes.SUBSCRIPTION_RECREATION_FAILED)).toEqual([
        expect.objectContaining({
          subscriptionId: 'expired-sub',
          userId: testInternalUserId,
          reason: 'health_check_expired',
        }),
      ]);
      expect(emitted(OutlookEventTypes.LIFECYCLE_MISSED)).toEqual([]);
      expect(completedPayload()).toEqual(expect.objectContaining({ recoveredExpired: 0, failed: 1 }));
    });

    it('skips a user whose recovery lock another instance holds', async () => {
      const lockStore = new InMemoryOutlookLockStore();
      await lockStore.acquireLock(`expired-sub-recovery:${testInternalUserId}`, 60_000);
      seedExpired([expiredRow()]);
      mockMicrosoftUserRepo.findOne.mockResolvedValue(delegatedUser);

      await buildServiceWithLock(lockStore).verifySubscriptionHealth();

      expect(mockedAxios.post).not.toHaveBeenCalled();
      expect(mockWebhookRepo.deactivateSubscription).not.toHaveBeenCalled();
      expect(completedPayload()).toEqual(
        expect.objectContaining({ recoveredExpired: 0, failed: 0, expiredDeferred: 0 }),
      );
    });

    it('releases the recovery lock after the user is processed', async () => {
      const lockStore = new InMemoryOutlookLockStore();
      seedExpired([expiredRow()]);
      mockMicrosoftUserRepo.findOne.mockResolvedValue(delegatedUser);
      mockedAxios.post.mockResolvedValueOnce(graphCreated('/me/events'));

      await buildServiceWithLock(lockStore).verifySubscriptionHealth();

      expect(completedPayload()).toEqual(expect.objectContaining({ recoveredExpired: 1 }));
      await expect(
        lockStore.acquireLock(`expired-sub-recovery:${testInternalUserId}`, 60_000),
      ).resolves.not.toBeNull();
    });

    it('re-check: a user who already has a live subscription is not recreated; leftovers are dropped', async () => {
      const expired = expiredRow();
      const live = expiredRow({
        id: 11,
        subscriptionId: 'live-sub',
        expirationDateTime: new Date(Date.now() + 48 * HOUR_MS),
      });
      mockWebhookRepo.findExpiredActiveSubscriptions.mockResolvedValue([expired]);
      // Another instance (or a reconnect) created live-sub after this run loaded its list.
      mockWebhookRepo.findAllActiveByUserId.mockResolvedValue([expired, live]);
      mockMicrosoftUserRepo.findOne.mockResolvedValue(delegatedUser);

      await service.verifySubscriptionHealth();

      expect(mockedAxios.post).not.toHaveBeenCalled();
      expect(mockWebhookRepo.deactivateSubscription).toHaveBeenCalledTimes(1);
      expect(mockWebhookRepo.deactivateSubscription).toHaveBeenCalledWith('expired-sub');
      expect(emitted(OutlookEventTypes.LIFECYCLE_MISSED)).toEqual([]);
      expect(completedPayload()).toEqual(expect.objectContaining({ recoveredExpired: 0, failed: 0 }));
    });

    it('leaves expired email subscriptions alone (only calendar subscriptions are recreated)', async () => {
      seedExpired([expiredRow({ subscriptionId: 'expired-email', resource: '/me/messages' })]);
      mockMicrosoftUserRepo.findOne.mockResolvedValue(delegatedUser);

      await service.verifySubscriptionHealth();

      expect(mockedAxios.post).not.toHaveBeenCalled();
      expect(mockWebhookRepo.deactivateSubscription).not.toHaveBeenCalled();
      expect(completedPayload()).toEqual(
        expect.objectContaining({ totalExpiredActive: 1, recoveredExpired: 0, failed: 0 }),
      );
    });

    it('caps the users attempted per run and reports the rest as deferred', async () => {
      Logger.overrideLogger(false);
      try {
        const total = 502;
        const rows = Array.from({ length: total }, (_, i) =>
          expiredRow({ id: 1000 + i, subscriptionId: `expired-${i + 1}`, userId: i + 1 }),
        );
        seedExpired(rows);
        mockMicrosoftUserRepo.findOne.mockImplementation(({ where }: { where: { id: number } }) =>
          Promise.resolve({ ...delegatedUser, id: where.id, externalUserId: `ext-${where.id}` }),
        );
        mockUserIdConverter.externalToInternal.mockImplementation((externalUserId: string) =>
          Promise.resolve(Number(externalUserId.slice('ext-'.length))),
        );
        let seq = 0;
        mockedAxios.post.mockImplementation(() => {
          seq += 1;
          return Promise.resolve(graphCreated('/me/events', `new-${seq}`));
        });

        await service.verifySubscriptionHealth();

        expect(mockedAxios.post).toHaveBeenCalledTimes(500);
        expect(completedPayload()).toEqual(
          expect.objectContaining({ recoveredExpired: 500, expiredDeferred: 2, failed: 0 }),
        );
      } finally {
        Logger.overrideLogger(true);
      }
    });
  });
});
