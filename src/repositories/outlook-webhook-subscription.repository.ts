import { Injectable } from '@nestjs/common';
import { InjectRepository } from '@nestjs/typeorm';
import { Repository, MoreThan, LessThanOrEqual, In, Not } from 'typeorm';
import { OutlookWebhookSubscription } from '../entities/outlook-webhook-subscription.entity';
import { TtlCache } from '../utils/ttl-cache.util';

@Injectable()
export class OutlookWebhookSubscriptionRepository {
  private readonly bySubscriptionId = new TtlCache<string, OutlookWebhookSubscription>(60000);
  private readonly byUserId = new TtlCache<number, OutlookWebhookSubscription>(60000);

  constructor(
    @InjectRepository(OutlookWebhookSubscription)
    private readonly repository: Repository<OutlookWebhookSubscription>,
  ) {}

  private invalidate(subscription?: Partial<OutlookWebhookSubscription> | null): void {
    if (subscription?.subscriptionId) this.bySubscriptionId.delete(subscription.subscriptionId);
    if (subscription?.userId !== undefined) this.byUserId.delete(subscription.userId);
  }

  async saveSubscription(
    subscription: Partial<OutlookWebhookSubscription>,
  ): Promise<OutlookWebhookSubscription> {
    // Check if a subscription with this subscriptionId already exists
    if (subscription.subscriptionId) {
      const existingSubscription = await this.repository.findOne({
        where: { subscriptionId: subscription.subscriptionId }
      });

      if (existingSubscription) {
        // Update the existing subscription but preserve the auto-generated id
        const originalId = existingSubscription.id;
        Object.assign(existingSubscription, subscription);
        existingSubscription.id = originalId; // Ensure ID doesn't get overwritten
        const saved = await this.repository.save(existingSubscription);
        this.invalidate(saved);
        return saved;
      }
    }

    // Create a new subscription if none exists
    // Use TypeORM's create method which safely copies properties while excluding 'id'
    const subscriptionWithoutId = { ...subscription };
    delete subscriptionWithoutId.id;
    const newSubscription = this.repository.create(subscriptionWithoutId);

    const saved = await this.repository.save(newSubscription);
    this.invalidate(saved);
    return saved;
  }

  async findBySubscriptionId(subscriptionId: string): Promise<OutlookWebhookSubscription | null> {
    const cached = this.bySubscriptionId.get(subscriptionId);
    if (cached !== undefined) return cached;

    const result = await this.repository.findOne({ where: { subscriptionId, isActive: true } });
    if (result) this.bySubscriptionId.set(subscriptionId, result);
    return result;
  }

  async updateSubscriptionExpiration(
    subscriptionId: string,
    expirationDateTime: Date,
  ): Promise<void> {
    const update: Partial<OutlookWebhookSubscription> = {
      expirationDateTime,
      updatedAt: new Date(),
    };

    await this.repository.update({ subscriptionId, isActive: true }, update);
    this.bySubscriptionId.delete(subscriptionId);
    // userId unknown here; clear conservatively
    this.byUserId.clear();
  }

  async deactivateSubscription(subscriptionId: string): Promise<void> {
    await this.repository.update({ subscriptionId }, { isActive: false, updatedAt: new Date() });
    this.bySubscriptionId.delete(subscriptionId);
    this.byUserId.clear();
  }

  /**
   * Deactivate ALL active subscriptions for a tenant in a single UPDATE statement.
   *
   * Used by the tenant-disconnect teardown so we flip N rows inactive at once instead of
   * issuing one UPDATE per subscription. Returns the number of rows affected. Because the
   * change spans many (unknown) subscriptionIds/userIds, both caches are cleared.
   */
  async deactivateAllByTenantId(tenantId: string): Promise<number> {
    const result = await this.repository.update(
      { tenantId, isActive: true },
      { isActive: false, updatedAt: new Date() },
    );
    this.bySubscriptionId.clear();
    this.byUserId.clear();
    return result.affected ?? 0;
  }

  async findActiveSubscriptions(excludeUserIds?: number[]): Promise<OutlookWebhookSubscription[]> {
    const now = new Date();
    if (excludeUserIds && excludeUserIds.length > 0) {
      return this.repository.find({
        where: {
          isActive: true,
          expirationDateTime: MoreThan(now),
          userId: Not(In(excludeUserIds)),
        },
      });
    }
    return this.repository.find({
      where: {
        isActive: true,
        expirationDateTime: MoreThan(now),
      },
    });
  }

  /**
   * Find rows still flagged `isActive` whose `expirationDateTime` has already passed: the
   * subscription is gone at Microsoft but was never renewed or replaced locally (for example
   * because tokens failed for longer than the 72 h subscription lifetime).
   *
   * The complement of {@link findActiveSubscriptions}, which keeps only unexpired rows. Used by
   * the health check's expired-subscription recovery pass. Ordered oldest-expiry first.
   *
   * @param excludeUserIds - Internal user ids to leave out (for example CORRUPTED delegated users).
   */
  async findExpiredActiveSubscriptions(
    excludeUserIds?: number[],
  ): Promise<OutlookWebhookSubscription[]> {
    const now = new Date();
    return this.repository.find({
      where: {
        isActive: true,
        expirationDateTime: LessThanOrEqual(now),
        ...(excludeUserIds && excludeUserIds.length > 0
          ? { userId: Not(In(excludeUserIds)) }
          : {}),
      },
      order: { expirationDateTime: 'ASC', id: 'ASC' },
    });
  }

  async findActiveByUserIds(userIds: number[]): Promise<OutlookWebhookSubscription[]> {
    if (userIds.length === 0) return [];
    const now = new Date();
    return this.repository.find({
      where: {
        userId: In(userIds),
        isActive: true,
        expirationDateTime: MoreThan(now),
      },
    });
  }

  async findActiveByUserId(userId: number): Promise<OutlookWebhookSubscription | null> {
    const cached = this.byUserId.get(userId);
    if (cached !== undefined) return cached;

    const result = await this.repository.findOne({
      where: { userId, isActive: true },
    });
    if (result) this.byUserId.set(userId, result);
    return result;
  }

  /**
   * Find ALL active subscriptions for a user (calendar, email, etc.)
   * Used for bulk disconnect operations.
   * @param userId - Internal user ID
   * @returns Array of all active subscriptions for this user
   */
  async findAllActiveByUserId(userId: number): Promise<OutlookWebhookSubscription[]> {
    return this.repository.find({
      where: { userId, isActive: true },
    });
  }

  async findAllActiveByUserIdAndResource(
    userId: number,
    resource: string,
  ): Promise<OutlookWebhookSubscription[]> {
    return this.repository.find({
      where: { userId, resource, isActive: true },
    });
  }

  async updateLastNotificationAt(subscriptionId: string): Promise<void> {
    await this.repository.update(
      { subscriptionId, isActive: true },
      { lastNotificationAt: new Date() },
    );
    this.bySubscriptionId.delete(subscriptionId);
  }

  async findStaleSubscriptions(staleThresholdHours: number): Promise<OutlookWebhookSubscription[]> {
    const threshold = new Date();
    threshold.setHours(threshold.getHours() - staleThresholdHours);

    return this.repository
      .createQueryBuilder('sub')
      .where('sub.isActive = :active', { active: true })
      .andWhere('sub.expirationDateTime > :now', { now: new Date() })
      .andWhere(
        '(sub.lastNotificationAt IS NULL OR sub.lastNotificationAt < :threshold)',
        { threshold },
      )
      .getMany();
  }

  async count(options: Parameters<Repository<OutlookWebhookSubscription>['count']>[0]): Promise<number> {
    return await this.repository.count(options);
  }

  // ─── App-only subscription methods ──────────────────────────────────

  /**
   * Find all active subscriptions for a specific tenant.
   * @param tenantId - Microsoft tenant ID
   * @returns Array of active subscriptions for the tenant
   */
  async findAllActiveByTenantId(tenantId: string): Promise<OutlookWebhookSubscription[]> {
    const now = new Date();
    return this.repository.find({
      where: {
        tenantId,
        isActive: true,
        expirationDateTime: MoreThan(now),
      },
    });
  }

  /**
   * Find active subscription for a specific Microsoft user within a tenant.
   * @param tenantId - Microsoft tenant ID
   * @param microsoftUserId - Microsoft user ID
   * @returns Active subscription or null
   */
  async findActiveByTenantAndMicrosoftUser(
    tenantId: string,
    microsoftUserId: string,
  ): Promise<OutlookWebhookSubscription | null> {
    const now = new Date();
    return this.repository.findOne({
      where: {
        tenantId,
        microsoftUserId,
        isActive: true,
        expirationDateTime: MoreThan(now),
      },
    });
  }

  /**
   * Find all app-only subscriptions (those with a tenantId set).
   * Used for health checks and renewal operations.
   * @param excludeTenantIds - Optional tenant IDs to exclude
   * @returns Array of active app-only subscriptions
   */
  async findActiveAppOnlySubscriptions(
    excludeTenantIds?: string[],
  ): Promise<OutlookWebhookSubscription[]> {
    const now = new Date();
    const queryBuilder = this.repository
      .createQueryBuilder('sub')
      .where('sub.isActive = :active', { active: true })
      .andWhere('sub.expirationDateTime > :now', { now })
      .andWhere('sub.tenantId IS NOT NULL');

    if (excludeTenantIds && excludeTenantIds.length > 0) {
      queryBuilder.andWhere('sub.tenantId NOT IN (:...excludeTenantIds)', { excludeTenantIds });
    }

    return queryBuilder.getMany();
  }
}
