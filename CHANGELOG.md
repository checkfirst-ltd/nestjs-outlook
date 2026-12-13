# Changelog

## [10.5.3](https://github.com/checkfirst-ltd/nestjs-outlook/compare/v10.5.2...v10.5.3) (2026-12-13)


### Bug Fixes

* **calendar:** retry throttled items in batch requests ([#229](https://github.com/checkfirst-ltd/nestjs-outlook/issues/229)) ([1a1dff0](https://github.com/checkfirst-ltd/nestjs-outlook/commit/1a1dff098abe775ec96d6e1468b06b103d992e10))

## [10.5.2](https://github.com/checkfirst-ltd/nestjs-outlook/compare/v10.5.1...v10.5.2) (2026-12-10)


### Bug Fixes

* **auth:** stop logging the token request payload ([#225](https://github.com/checkfirst-ltd/nestjs-outlook/issues/225)) ([6e66f74](https://github.com/checkfirst-ltd/nestjs-outlook/commit/6e66f74f20dd949933cf3ead916d41b466f5e3bf))

## [10.5.1](https://github.com/checkfirst-ltd/nestjs-outlook/compare/v10.5.0...v10.5.1) (2026-11-19)


### Bug Fixes

* **calendar:** adopt the event that already holds a create's transactionId ([#223](https://github.com/checkfirst-ltd/nestjs-outlook/issues/223)) ([022211f](https://github.com/checkfirst-ltd/nestjs-outlook/commit/022211f8435e2952bf2e4bf4b5c6bec195c2ef86))

## [10.5.0](https://github.com/checkfirst-ltd/nestjs-outlook/compare/v10.4.6...v10.5.0) (2026-10-25)


### Features

* **calendar:** all-day event helpers for free Outlook sync ([#221](https://github.com/checkfirst-ltd/nestjs-outlook/issues/221)) ([6d0490c](https://github.com/checkfirst-ltd/nestjs-outlook/commit/6d0490cfbf3986f7af7a2c5ea56fb8e2de418220))

## [10.4.6](https://github.com/checkfirst-ltd/nestjs-outlook/compare/v10.4.5...v10.4.6) (2026-10-08)


### Bug Fixes

* **auth:** never flag tenant-mapped users CORRUPTED ([#219](https://github.com/checkfirst-ltd/nestjs-outlook/issues/219)) ([c7fee36](https://github.com/checkfirst-ltd/nestjs-outlook/commit/c7fee3629e0ae3fc7a5b08afad30ba91a31dd1e6))

## [10.4.5](https://github.com/checkfirst-ltd/nestjs-outlook/compare/v10.4.4...v10.4.5) (2026-09-23)


### Bug Fixes

* **recurrence:** expand recurring series in yearly slices ([#217](https://github.com/checkfirst-ltd/nestjs-outlook/issues/217)) ([259b3a4](https://github.com/checkfirst-ltd/nestjs-outlook/commit/259b3a4cb11eb39725ceda329bfaf5f4eddae711))

## [10.4.4](https://github.com/checkfirst-ltd/nestjs-outlook/compare/v10.4.3...v10.4.4) (2026-09-15)


### Bug Fixes

* **subscription:** degrade deleteWebhookSubscription instead of throwing ([#211](https://github.com/checkfirst-ltd/nestjs-outlook/issues/211)) ([74d692d](https://github.com/checkfirst-ltd/nestjs-outlook/commit/74d692df2bc9ad18f7431925d88013929c68c263))

## [10.4.3](https://github.com/checkfirst-ltd/nestjs-outlook/compare/v10.4.2...v10.4.3) (2026-09-14)


### Bug Fixes

* **calendar:** bound the retry ladder on recurring instance fetches ([#214](https://github.com/checkfirst-ltd/nestjs-outlook/issues/214)) ([85b01e1](https://github.com/checkfirst-ltd/nestjs-outlook/commit/85b01e136786005c87a984e1e7a625fcbb2f9eaa))

## [10.4.2](https://github.com/checkfirst-ltd/nestjs-outlook/compare/v10.4.1...v10.4.2) (2026-08-27)


### Bug Fixes

* **webhook:** default subscriptions to the v2 notification path ([#212](https://github.com/checkfirst-ltd/nestjs-outlook/issues/212)) ([ae15683](https://github.com/checkfirst-ltd/nestjs-outlook/commit/ae156831039f4816382bd165f7d14e2c1ece4816))

## [10.4.1](https://github.com/checkfirst-ltd/nestjs-outlook/compare/v10.4.0...v10.4.1) (2026-08-23)


### Bug Fixes

* **health:** treat a never-notified subscription as healthy, not stale ([#209](https://github.com/checkfirst-ltd/nestjs-outlook/issues/209)) ([e8d15aa](https://github.com/checkfirst-ltd/nestjs-outlook/commit/e8d15aadb3721ada72b12d09e6c57a6a816b191c))

## [10.4.0](https://github.com/checkfirst-ltd/nestjs-outlook/compare/v10.3.0...v10.4.0) (2026-08-18)


### Features

* **delta-sync:** surface 410 resync as DeltaResyncRequiredError ([#207](https://github.com/checkfirst-ltd/nestjs-outlook/issues/207)) ([3c5dbef](https://github.com/checkfirst-ltd/nestjs-outlook/commit/3c5dbef10bee1b8c94e1a3b1d53acdb8e7b62d91))

## [10.3.0](https://github.com/checkfirst-ltd/nestjs-outlook/compare/v10.2.3...v10.3.0) (2026-08-16)


### Features

* **auth:** backfill outlook_email for existing users from stored tokens ([#206](https://github.com/checkfirst-ltd/nestjs-outlook/issues/206)) ([f40d980](https://github.com/checkfirst-ltd/nestjs-outlook/commit/f40d980450adf2d0010b99e24fee15c34b91c1d4))
* **auth:** capture connected Outlook email on delegated OAuth connect ([#204](https://github.com/checkfirst-ltd/nestjs-outlook/issues/204)) ([a134e23](https://github.com/checkfirst-ltd/nestjs-outlook/commit/a134e23aaf1f114d77f5d1c2279ddf327faf730d))

## [10.2.3](https://github.com/checkfirst-ltd/nestjs-outlook/compare/v10.2.2...v10.2.3) (2026-08-16)


### Bug Fixes

* **outlook:** refresh Graph token per request + route subscription auth by tenant mode ([#201](https://github.com/checkfirst-ltd/nestjs-outlook/issues/201)) ([598e511](https://github.com/checkfirst-ltd/nestjs-outlook/commit/598e511c87a44d82a720968f178ef26e42aa885c))

## [10.2.2](https://github.com/checkfirst-ltd/nestjs-outlook/compare/v10.2.1...v10.2.2) (2026-08-12)


### Bug Fixes

* **auth:** don't reject delegated users with a null tokenExpiry ([#198](https://github.com/checkfirst-ltd/nestjs-outlook/issues/198)) ([5c4de30](https://github.com/checkfirst-ltd/nestjs-outlook/commit/5c4de302315dcc20c6f40d282e15eb4e0761a049))
* **calendar:** preserve tenant_id when persisting Microsoft user updates ([#199](https://github.com/checkfirst-ltd/nestjs-outlook/issues/199)) ([12adf41](https://github.com/checkfirst-ltd/nestjs-outlook/commit/12adf4126dc545dbc61ce77ee1edf46c0d5b48d1))

## [10.2.1](https://github.com/checkfirst-ltd/nestjs-outlook/compare/v10.2.0...v10.2.1) (2026-08-04)


### Bug Fixes

* **calendar:** correct Outlook delta-cursor race and app-only tenant_id persistence ([#196](https://github.com/checkfirst-ltd/nestjs-outlook/issues/196)) ([c5aec4c](https://github.com/checkfirst-ltd/nestjs-outlook/commit/c5aec4c9809e5eccd1424d661365cb3b9d90dd67))

## [10.2.0](https://github.com/checkfirst-ltd/nestjs-outlook/compare/v10.1.0...v10.2.0) (2026-08-01)


### Features

* **rate-limit:** per-mailbox concurrency ceiling + throttle load-shedding ([#194](https://github.com/checkfirst-ltd/nestjs-outlook/issues/194)) ([78f7ba2](https://github.com/checkfirst-ltd/nestjs-outlook/commit/78f7ba2c32cb3ced8790a8e57fbe5cdb97189757))

## [10.1.0](https://github.com/checkfirst-ltd/nestjs-outlook/compare/v10.0.3...v10.1.0) (2026-07-14)


### Features

* tenant user lifecycle — dedupe subs, disconnect-at-scale, bulk-connect, health ([#170](https://github.com/checkfirst-ltd/nestjs-outlook/issues/170)) ([8a663df](https://github.com/checkfirst-ltd/nestjs-outlook/commit/8a663dff21157b1fd721012fb99972f57701b49f))

## [10.0.3](https://github.com/checkfirst-ltd/nestjs-outlook/compare/v10.0.2...v10.0.3) (2026-07-12)


### Bug Fixes

* validate required config fields at startup with clear error mess… ([#168](https://github.com/checkfirst-ltd/nestjs-outlook/issues/168)) ([82d368a](https://github.com/checkfirst-ltd/nestjs-outlook/commit/82d368a5682ba5c1133c1be443b402fd799758c5))

## [10.0.2](https://github.com/checkfirst-ltd/nestjs-outlook/compare/v10.0.1...v10.0.2) (2026-07-12)


### Bug Fixes

* restore ioredis peer deps dropped from package-lock.json ([#166](https://github.com/checkfirst-ltd/nestjs-outlook/issues/166)) ([cba2db6](https://github.com/checkfirst-ltd/nestjs-outlook/commit/cba2db61fa5cab8cd8f7d47b73d58b6ac0856b1d))

## [10.0.1](https://github.com/checkfirst-ltd/nestjs-outlook/compare/v10.0.0...v10.0.1) (2026-07-12)


### Bug Fixes

* upgrade Node.js to 22.x and actions/checkout to v4 in npm-publish workflow ([#164](https://github.com/checkfirst-ltd/nestjs-outlook/issues/164)) ([bd3d20d](https://github.com/checkfirst-ltd/nestjs-outlook/commit/bd3d20d24770deb132401269002b6710fd19ac2f))

## [10.0.0](https://github.com/checkfirst-ltd/nestjs-outlook/compare/v9.0.3...v10.0.0) (2026-07-12)


### ⚠ BREAKING CHANGES

* **tenant:** tenant-wide calendar access via app-only auth ([#161](https://github.com/checkfirst-ltd/nestjs-outlook/issues/161))

### Features

* **tenant:** tenant-wide calendar access via app-only auth ([#161](https://github.com/checkfirst-ltd/nestjs-outlook/issues/161)) ([3a1dbeb](https://github.com/checkfirst-ltd/nestjs-outlook/commit/3a1dbebd21abe8b3fa763cedc1c6215cdd206286))

## [9.0.3](https://github.com/checkfirst-ltd/nestjs-outlook/compare/v9.0.2...v9.0.3) (2026-06-30)


### Bug Fixes

* dummy change for ([#158](https://github.com/checkfirst-ltd/nestjs-outlook/issues/158)) ([#159](https://github.com/checkfirst-ltd/nestjs-outlook/issues/159)) ([cb9b6a5](https://github.com/checkfirst-ltd/nestjs-outlook/commit/cb9b6a5c1103202622b06b6661cb39674b02e218))

## [9.0.2](https://github.com/checkfirst-ltd/nestjs-outlook/compare/v9.0.1...v9.0.2) (2026-06-29)


### Bug Fixes

* subscription renewal threshold ([#156](https://github.com/checkfirst-ltd/nestjs-outlook/issues/156)) ([f023b96](https://github.com/checkfirst-ltd/nestjs-outlook/commit/f023b968a9161038fa31c55f5864a6bdcd3fdc0a))

## [9.0.1](https://github.com/checkfirst-ltd/nestjs-outlook/compare/v9.0.0...v9.0.1) (2026-06-18)


### Bug Fixes

* webhook authorization + testing ([#153](https://github.com/checkfirst-ltd/nestjs-outlook/issues/153)) ([7f4bf5f](https://github.com/checkfirst-ltd/nestjs-outlook/commit/7f4bf5ff917007a991aefe0f54c6cceb693e0de9))

## [9.0.0](https://github.com/checkfirst-ltd/nestjs-outlook/compare/v8.0.3...v9.0.0) (2026-06-14)


### ⚠ BREAKING CHANGES

* **security:** add clientState validation to webhook endpoints ([#151](https://github.com/checkfirst-ltd/nestjs-outlook/issues/151))

### Features

* **security:** add clientState validation to webhook endpoints ([#151](https://github.com/checkfirst-ltd/nestjs-outlook/issues/151)) ([e3b16f4](https://github.com/checkfirst-ltd/nestjs-outlook/commit/e3b16f47d5f442692f5e8635c4d33b1ea1f62495))


### Bug Fixes

* **subscription:** add bulk delete for disconnect flow ([#150](https://github.com/checkfirst-ltd/nestjs-outlook/issues/150)) ([076ba59](https://github.com/checkfirst-ltd/nestjs-outlook/commit/076ba59da5a1574ffda212e40536db2844af5d7b))

## [8.0.3](https://github.com/checkfirst-ltd/nestjs-outlook/compare/v8.0.2...v8.0.3) (2026-06-04)


### Features

* adopt redis client ([#148](https://github.com/checkfirst-ltd/nestjs-outlook/issues/148)) ([7eaae6a](https://github.com/checkfirst-ltd/nestjs-outlook/commit/7eaae6af56f847e3d5525030d78e8f26aaf7a81c))

## [8.0.2](https://github.com/checkfirst-ltd/nestjs-outlook/compare/v8.0.1...v8.0.2) (2026-05-13)


### Bug Fixes

* scoping issues with mailboxSettings endpoint ([#145](https://github.com/checkfirst-ltd/nestjs-outlook/issues/145)) ([2e9e1fa](https://github.com/checkfirst-ltd/nestjs-outlook/commit/2e9e1fa32453d60bca318cfeba74f6e8be291c55))

## [8.0.1](https://github.com/checkfirst-ltd/nestjs-outlook/compare/v8.0.0...v8.0.1) (2026-05-12)


### Bug Fixes

* subscription validation failed 403 handling by marking user SUBSCRIPTION_FAILED ([#143](https://github.com/checkfirst-ltd/nestjs-outlook/issues/143)) ([8edca4a](https://github.com/checkfirst-ltd/nestjs-outlook/commit/8edca4ae4aa0792d8d5ee9cdf79a85f8022e6d5d))

## [8.0.0](https://github.com/checkfirst-ltd/nestjs-outlook/compare/v7.2.2...v8.0.0) (2026-05-07)


### ⚠ BREAKING CHANGES

* subscription passing errors to the host app ([#141](https://github.com/checkfirst-ltd/nestjs-outlook/issues/141))

### Bug Fixes

* subscription decouple with auth ([#139](https://github.com/checkfirst-ltd/nestjs-outlook/issues/139)) ([8a62577](https://github.com/checkfirst-ltd/nestjs-outlook/commit/8a6257750b71fe3d30300d6cd0b630bd09d9c23a))
* subscription passing errors to the host app ([#141](https://github.com/checkfirst-ltd/nestjs-outlook/issues/141)) ([f78e8e8](https://github.com/checkfirst-ltd/nestjs-outlook/commit/f78e8e896576e194c6e3af09517a60ce81d34714))

## [7.2.2](https://github.com/checkfirst-ltd/nestjs-outlook/compare/v7.2.1...v7.2.2) (2026-05-06)


### Bug Fixes

* csrf html page as main trigger for csrf expiration ([#137](https://github.com/checkfirst-ltd/nestjs-outlook/issues/137)) ([0161bf9](https://github.com/checkfirst-ltd/nestjs-outlook/commit/0161bf9638608e4d00e35a2be74ec649b0445f87))

## [7.2.1](https://github.com/checkfirst-ltd/nestjs-outlook/compare/v7.2.0...v7.2.1) (2026-05-03)


### Bug Fixes

* csrf token handling the error ([#135](https://github.com/checkfirst-ltd/nestjs-outlook/issues/135)) ([b731a98](https://github.com/checkfirst-ltd/nestjs-outlook/commit/b731a98a9dfb88c72f19c64faf953f0e9128a756))

## [7.2.0](https://github.com/checkfirst-ltd/nestjs-outlook/compare/v7.1.5...v7.2.0) (2026-04-29)


### Features

* handle Outlook 503 with Retry-After and circuit breaker ([#132](https://github.com/checkfirst-ltd/nestjs-outlook/issues/132)) ([321c8f1](https://github.com/checkfirst-ltd/nestjs-outlook/commit/321c8f1de47671571954f2737b046bd5d7322c45))
* send an event when the user refresh token revoked ([#134](https://github.com/checkfirst-ltd/nestjs-outlook/issues/134)) ([cb23921](https://github.com/checkfirst-ltd/nestjs-outlook/commit/cb23921bb8a35745110f677bfbd45ecbb3050eac))

## [7.1.5](https://github.com/checkfirst-ltd/nestjs-outlook/compare/v7.1.4...v7.1.5) (2026-04-21)


### Bug Fixes

* removing unused endpoint from the last patch ([#129](https://github.com/checkfirst-ltd/nestjs-outlook/issues/129)) ([5db33c2](https://github.com/checkfirst-ltd/nestjs-outlook/commit/5db33c202f424c0b0aa659a7265901c52ddf4e41))
* reset subscirptions on fresh login ([#131](https://github.com/checkfirst-ltd/nestjs-outlook/issues/131)) ([7658a5c](https://github.com/checkfirst-ltd/nestjs-outlook/commit/7658a5ccb6a99052538011c234a1c4d475eb7da2))

## [7.1.4](https://github.com/checkfirst-ltd/nestjs-outlook/compare/v7.1.3...v7.1.4) (2026-04-20)


### Bug Fixes

* invalid refresh token ([#126](https://github.com/checkfirst-ltd/nestjs-outlook/issues/126)) ([a15ca97](https://github.com/checkfirst-ltd/nestjs-outlook/commit/a15ca971fd64fd9fbf2e617e24b842f0ee0e08c7))
* remove ungrauded endpoint ([#128](https://github.com/checkfirst-ltd/nestjs-outlook/issues/128)) ([b534b1e](https://github.com/checkfirst-ltd/nestjs-outlook/commit/b534b1e32983f95e01cf5e6b463a8a304741e733))

## [7.1.3](https://github.com/checkfirst-ltd/nestjs-outlook/compare/v7.1.2...v7.1.3) (2026-04-20)


### Bug Fixes

* subscription lifecycle edge cases ([#124](https://github.com/checkfirst-ltd/nestjs-outlook/issues/124)) ([ecc48ef](https://github.com/checkfirst-ltd/nestjs-outlook/commit/ecc48ef0f42b3096b6fe8d7bf650542a56436a7a))

## [7.1.2](https://github.com/checkfirst-ltd/nestjs-outlook/compare/v7.1.1...v7.1.2) (2026-04-16)


### Bug Fixes

* some mailboxes not supporting REST API ([#122](https://github.com/checkfirst-ltd/nestjs-outlook/issues/122)) ([7bd8c7d](https://github.com/checkfirst-ltd/nestjs-outlook/commit/7bd8c7dee1d1c394ad5badd81b194a4733077092))

## [7.1.1](https://github.com/checkfirst-ltd/nestjs-outlook/compare/v7.1.0...v7.1.1) (2026-04-15)


### Bug Fixes

* dummy change to correct github action ([#120](https://github.com/checkfirst-ltd/nestjs-outlook/issues/120)) ([20b4d83](https://github.com/checkfirst-ltd/nestjs-outlook/commit/20b4d831f2ccd8bf1b901c4e5b17c5c649352a6c))

## [7.1.0](https://github.com/checkfirst-ltd/nestjs-outlook/compare/v7.0.3...v7.1.0) (2026-04-07)


### Features

* elevate observability by emitting events ([#117](https://github.com/checkfirst-ltd/nestjs-outlook/issues/117)) ([74bb280](https://github.com/checkfirst-ltd/nestjs-outlook/commit/74bb280e74f2fae8b91dbae7757767fb67614b9a))

## [7.0.3](https://github.com/checkfirst-ltd/nestjs-outlook/compare/v7.0.2...v7.0.3) (2026-03-31)


### Bug Fixes

* recurrent events fetching window ([#115](https://github.com/checkfirst-ltd/nestjs-outlook/issues/115)) ([6e5874d](https://github.com/checkfirst-ltd/nestjs-outlook/commit/6e5874d0b59ad42bb3365259b511d995f1da0217))

## [7.0.2](https://github.com/checkfirst-ltd/nestjs-outlook/compare/v7.0.1...v7.0.2) (2026-03-26)


### Bug Fixes

* recurrence minimal notification default handling ([#113](https://github.com/checkfirst-ltd/nestjs-outlook/issues/113)) ([32ab44c](https://github.com/checkfirst-ltd/nestjs-outlook/commit/32ab44cc7712f745c3f4b5b59c348c8ec9ac4033))

## [7.0.1](https://github.com/checkfirst-ltd/nestjs-outlook/compare/v7.0.0...v7.0.1) (2026-03-10)


### Bug Fixes

* populate immutable id preference over all batching endpoints ([#111](https://github.com/checkfirst-ltd/nestjs-outlook/issues/111)) ([e1bcca6](https://github.com/checkfirst-ltd/nestjs-outlook/commit/e1bcca6654b4b6e57834438c70305d94543ccd1b))

## [7.0.0](https://github.com/checkfirst-ltd/nestjs-outlook/compare/v6.3.0...v7.0.0) (2026-03-04)


### ⚠ BREAKING CHANGES

* use immutable ids ([#109](https://github.com/checkfirst-ltd/nestjs-outlook/issues/109))

### Features

* use immutable ids ([#109](https://github.com/checkfirst-ltd/nestjs-outlook/issues/109)) ([b299c87](https://github.com/checkfirst-ltd/nestjs-outlook/commit/b299c87166b0182fe0987676dbc7392a0a79212f))

## [6.3.0](https://github.com/checkfirst-ltd/nestjs-outlook/compare/v6.2.1...v6.3.0) (2026-03-03)


### Features

* dummy commit for previous PR ([#107](https://github.com/checkfirst-ltd/nestjs-outlook/issues/107)) ([23ff9da](https://github.com/checkfirst-ltd/nestjs-outlook/commit/23ff9da0d81c4efeb5d0b97decffc34388b6a2e0))

## [6.2.1](https://github.com/checkfirst-ltd/nestjs-outlook/compare/v6.2.0...v6.2.1) (2026-03-02)


### Bug Fixes

* caching user query for fresh users ([#104](https://github.com/checkfirst-ltd/nestjs-outlook/issues/104)) ([d2402b3](https://github.com/checkfirst-ltd/nestjs-outlook/commit/d2402b3b1082f6f673bdb6a7c2d5c2c068d08e78))

## [6.2.0](https://github.com/checkfirst-ltd/nestjs-outlook/compare/v6.1.3...v6.2.0) (2026-03-02)


### Features

* add progress tracking in batch streaming ([#101](https://github.com/checkfirst-ltd/nestjs-outlook/issues/101)) ([997a99b](https://github.com/checkfirst-ltd/nestjs-outlook/commit/997a99bee9da15df7a01d4baae6f316871717343))

## [6.1.3](https://github.com/checkfirst-ltd/nestjs-outlook/compare/v6.1.2...v6.1.3) (2026-03-01)


### Bug Fixes

* using microsoft graph api handler unified for all api requests ([#99](https://github.com/checkfirst-ltd/nestjs-outlook/issues/99)) ([da34a85](https://github.com/checkfirst-ltd/nestjs-outlook/commit/da34a856b1d492e85b425023816816ec8bd8bb1c))

## [6.1.2](https://github.com/checkfirst-ltd/nestjs-outlook/compare/v6.1.1...v6.1.2) (2026-02-22)


### Bug Fixes

* email/calendar unsubscribing create orphaned renewal for the other ([#98](https://github.com/checkfirst-ltd/nestjs-outlook/issues/98)) ([c384dd9](https://github.com/checkfirst-ltd/nestjs-outlook/commit/c384dd9be4e5ea52a2f789b47399d9f22ee30f38))
* initial subscription caching race condition ([#96](https://github.com/checkfirst-ltd/nestjs-outlook/issues/96)) ([ca4c45b](https://github.com/checkfirst-ltd/nestjs-outlook/commit/ca4c45bc0c3c460ecb7ed0a00db35fa56608e181))

## [6.1.1](https://github.com/checkfirst-ltd/nestjs-outlook/compare/v6.1.0...v6.1.1) (2026-02-17)


### Bug Fixes

* webhook notification endpoint ([#94](https://github.com/checkfirst-ltd/nestjs-outlook/issues/94)) ([01144f1](https://github.com/checkfirst-ltd/nestjs-outlook/commit/01144f10a546144e973ed8f26e480ff543e40967))

## [6.1.0](https://github.com/checkfirst-ltd/nestjs-outlook/compare/v6.0.0...v6.1.0) (2026-02-16)


### Features

* Add per-user rate limiter for better control ([#92](https://github.com/checkfirst-ltd/nestjs-outlook/issues/92)) ([919334e](https://github.com/checkfirst-ltd/nestjs-outlook/commit/919334effbc53c02c26882277190357c10979105))

## [6.0.0](https://github.com/checkfirst-ltd/nestjs-outlook/compare/v5.6.0...v6.0.0) (2026-02-15)


### ⚠ BREAKING CHANGES

* return the delta link after dry run of delta changes ([#90](https://github.com/checkfirst-ltd/nestjs-outlook/issues/90))

### Features

* return the delta link after dry run of delta changes ([#90](https://github.com/checkfirst-ltd/nestjs-outlook/issues/90)) ([39c785f](https://github.com/checkfirst-ltd/nestjs-outlook/commit/39c785f48d95498c44641e03aed3b6dee742fc92))

## [5.6.0](https://github.com/checkfirst-ltd/nestjs-outlook/compare/v5.5.0...v5.6.0) (2026-02-13)


### Features

* recurring event handlers' ([#88](https://github.com/checkfirst-ltd/nestjs-outlook/issues/88)) ([a93f713](https://github.com/checkfirst-ltd/nestjs-outlook/commit/a93f7132141ca55ea7b409dc3aa7cd0a71b4b12a))

## [5.5.0](https://github.com/checkfirst-ltd/nestjs-outlook/compare/v5.4.1...v5.5.0) (2026-02-12)


### Features

* add webhook endpoint that pass the notification directly ([#86](https://github.com/checkfirst-ltd/nestjs-outlook/issues/86)) ([8841160](https://github.com/checkfirst-ltd/nestjs-outlook/commit/884116059111f55f660067263799dba88be3fdcc))

## [5.4.1](https://github.com/checkfirst-ltd/nestjs-outlook/compare/v5.4.0...v5.4.1) (2026-02-10)


### Bug Fixes

* microsoft graph api batching requests with retry ([#84](https://github.com/checkfirst-ltd/nestjs-outlook/issues/84)) ([19f1000](https://github.com/checkfirst-ltd/nestjs-outlook/commit/19f10003b9720db8fe17eb537bd0fb8b1a91afa8))

## [5.4.0](https://github.com/checkfirst-ltd/nestjs-outlook/compare/v5.3.2...v5.4.0) (2026-02-09)


### Features

* Support microsoft graph api batching requests ([#82](https://github.com/checkfirst-ltd/nestjs-outlook/issues/82)) ([d5f0f27](https://github.com/checkfirst-ltd/nestjs-outlook/commit/d5f0f274faa0c57ead72458fe7310204ddb8abf2))

## [5.3.2](https://github.com/checkfirst-ltd/nestjs-outlook/compare/v5.3.1...v5.3.2) (2026-02-08)


### Bug Fixes

* delete subscription blocked if user is inactive ([#80](https://github.com/checkfirst-ltd/nestjs-outlook/issues/80)) ([c4de1af](https://github.com/checkfirst-ltd/nestjs-outlook/commit/c4de1afa23b1a0f8e30b4314753367bb4be21bcd))

## [5.3.1](https://github.com/checkfirst-ltd/nestjs-outlook/compare/v5.3.0...v5.3.1) (2026-02-07)


### Bug Fixes

* finding active subscription while handling the missed notification lifecycle ([#78](https://github.com/checkfirst-ltd/nestjs-outlook/issues/78)) ([f19316b](https://github.com/checkfirst-ltd/nestjs-outlook/commit/f19316b764930f4633003852b37e4af9bdf6ed8b))

## [5.3.0](https://github.com/checkfirst-ltd/nestjs-outlook/compare/v5.2.1...v5.3.0) (2026-02-06)


### Features

* get the recurring events through master series id ([#76](https://github.com/checkfirst-ltd/nestjs-outlook/issues/76)) ([d645553](https://github.com/checkfirst-ltd/nestjs-outlook/commit/d6455538d2efe7d858f315a5cc54ab5f4152e794))

## [5.2.1](https://github.com/checkfirst-ltd/nestjs-outlook/compare/v5.2.0...v5.2.1) (2026-02-05)


### Bug Fixes

* constant errors due to orphaned subscription ([#73](https://github.com/checkfirst-ltd/nestjs-outlook/issues/73)) ([be1b097](https://github.com/checkfirst-ltd/nestjs-outlook/commit/be1b097c985b137c3d9d9fbb644dea2092534316))
* delete event user access ([#74](https://github.com/checkfirst-ltd/nestjs-outlook/issues/74)) ([7c946d3](https://github.com/checkfirst-ltd/nestjs-outlook/commit/7c946d31682db67352f6f149ef9f89408e3d3a71))

## [5.2.0](https://github.com/checkfirst-ltd/nestjs-outlook/compare/v5.1.3...v5.2.0) (2026-01-28)


### Features

* add update event to act as upsert based on trasnaction id ([#71](https://github.com/checkfirst-ltd/nestjs-outlook/issues/71)) ([0d5abf0](https://github.com/checkfirst-ltd/nestjs-outlook/commit/0d5abf071e91d585e156b6e2a40b62a480276fc5))

## [5.1.3](https://github.com/checkfirst-ltd/nestjs-outlook/compare/v5.1.2...v5.1.3) (2026-01-19)


### Bug Fixes

* Delta Link Expired with error stateNotFound ([#69](https://github.com/checkfirst-ltd/nestjs-outlook/issues/69)) ([0f24e87](https://github.com/checkfirst-ltd/nestjs-outlook/commit/0f24e87901240c34377617ab5ebf8a6746552900))

## [5.1.2](https://github.com/checkfirst-ltd/nestjs-outlook/compare/v5.1.1...v5.1.2) (2026-01-18)


### Bug Fixes

* delete event with exponential backoff and observability ([#67](https://github.com/checkfirst-ltd/nestjs-outlook/issues/67)) ([03e35d6](https://github.com/checkfirst-ltd/nestjs-outlook/commit/03e35d667d53f4ca073d16759ce8e2a360415ad7))

## [5.1.1](https://github.com/checkfirst-ltd/nestjs-outlook/compare/v5.1.0...v5.1.1) (2026-01-14)


### Bug Fixes

* correct user ID handling in webhook and delta sync operations ([#63](https://github.com/checkfirst-ltd/nestjs-outlook/issues/63)) ([442a884](https://github.com/checkfirst-ltd/nestjs-outlook/commit/442a8840101d17908fa4d1a19460d5ac191ac07f))

## [5.1.0](https://github.com/checkfirst-ltd/nestjs-outlook/compare/v5.0.1...v5.1.0) (2026-01-13)


### Features

* **Calendar:** expose the event status types for host app usage ([#64](https://github.com/checkfirst-ltd/nestjs-outlook/issues/64)) ([2ceacae](https://github.com/checkfirst-ltd/nestjs-outlook/commit/2ceacae7496ef14f4f04987e2ded3c8e0b6e21a7))

## [5.0.1](https://github.com/checkfirst-ltd/nestjs-outlook/compare/v5.0.0...v5.0.1) (2026-01-12)


### Bug Fixes

* Fix/early checkings ([#61](https://github.com/checkfirst-ltd/nestjs-outlook/issues/61)) ([7dccd6a](https://github.com/checkfirst-ltd/nestjs-outlook/commit/7dccd6a4013da6be6078a183a9fd8f86175f523f))

## [5.0.0](https://github.com/checkfirst-ltd/nestjs-outlook/compare/v4.7.0...v5.0.0) (2026-01-11)


### ⚠ BREAKING CHANGES

* get active subscription by external user id ([#58](https://github.com/checkfirst-ltd/nestjs-outlook/issues/58))

### Features

* get active subscription by external user id ([#58](https://github.com/checkfirst-ltd/nestjs-outlook/issues/58)) ([29a7463](https://github.com/checkfirst-ltd/nestjs-outlook/commit/29a7463a57a33f69df0e1b7bf536c2b27dcefc81))

## [4.7.0](https://github.com/checkfirst-ltd/nestjs-outlook/compare/v4.6.1...v4.7.0) (2026-01-11)


### Features

* handling lifecycle events ([#56](https://github.com/checkfirst-ltd/nestjs-outlook/issues/56)) ([c3c49fb](https://github.com/checkfirst-ltd/nestjs-outlook/commit/c3c49fb4d7ee40b0b1fa3a8c6a0f8ac01d91f937))

## [4.6.1](https://github.com/checkfirst-ltd/nestjs-outlook/compare/v4.6.0...v4.6.1) (2025-12-24)


### Bug Fixes

* minor bug in odata.type comparison ([#54](https://github.com/checkfirst-ltd/nestjs-outlook/issues/54)) ([617eba5](https://github.com/checkfirst-ltd/nestjs-outlook/commit/617eba5f8fd9cbb565be50e88072646519cdb253))

## [4.6.0](https://github.com/checkfirst-ltd/nestjs-outlook/compare/v4.5.1...v4.6.0) (2025-12-22)


### Features

* use delta sync as a unified source for importing events on first and second connection attempt ([#50](https://github.com/checkfirst-ltd/nestjs-outlook/issues/50)) ([20786f6](https://github.com/checkfirst-ltd/nestjs-outlook/commit/20786f6c30420ac717aae990c69a7770649cb017))

## [4.5.1](https://github.com/checkfirst-ltd/nestjs-outlook/compare/v4.5.0...v4.5.1) (2025-12-22)


### Bug Fixes

* outlook sends notification with empty resources ([#51](https://github.com/checkfirst-ltd/nestjs-outlook/issues/51)) ([1e2aeb4](https://github.com/checkfirst-ltd/nestjs-outlook/commit/1e2aeb43a36d803902bb77d84ee50be7cb985b0f))

## [4.5.0](https://github.com/checkfirst-ltd/nestjs-outlook/compare/v4.4.1...v4.5.0) (2025-12-18)


### Features

* revoke Refresh Token ([#48](https://github.com/checkfirst-ltd/nestjs-outlook/issues/48)) ([4f9e2c6](https://github.com/checkfirst-ltd/nestjs-outlook/commit/4f9e2c6cdc9c5da33c2307c8e686cb1ea12442dc))

## [4.4.1](https://github.com/checkfirst-ltd/nestjs-outlook/compare/v4.4.0...v4.4.1) (2025-12-04)


### Bug Fixes

* create subscription only if there's a READ permission ([#46](https://github.com/checkfirst-ltd/nestjs-outlook/issues/46)) ([ad7fb76](https://github.com/checkfirst-ltd/nestjs-outlook/commit/ad7fb76b0d348381194a6ef2cab1d7a8c503f6d6))

## [4.4.0](https://github.com/checkfirst-ltd/nestjs-outlook/compare/v4.3.0...v4.4.0) (2025-11-19)


### Features

* Migrate publishing to NPM to use OIDC ([e77198d](https://github.com/checkfirst-ltd/nestjs-outlook/commit/e77198d9aec3ca0530cfb154263bcbfc8d94fd99))

## [4.3.0](https://github.com/checkfirst-ltd/nestjs-outlook/compare/v4.2.2...v4.3.0) (2025-11-18)


### Features

* **Calendar:** import calendar events in streamable chunks ([#39](https://github.com/checkfirst-ltd/nestjs-outlook/issues/39)) ([6c3d865](https://github.com/checkfirst-ltd/nestjs-outlook/commit/6c3d865df0590c7a9c434048dc45ce1aec82848d))

## [4.2.2](https://github.com/checkfirst-ltd/nestjs-outlook/compare/v4.2.1...v4.2.2) (2025-10-10)


### Bug Fixes

* **disconnect:** set isActive = false after deleting subscription ([#36](https://github.com/checkfirst-ltd/nestjs-outlook/issues/36)) ([05dfba3](https://github.com/checkfirst-ltd/nestjs-outlook/commit/05dfba33cd0d0bf3075f21ebc78b6928ce8176f1))

## [4.2.1](https://github.com/checkfirst-ltd/nestjs-outlook/compare/v4.2.0...v4.2.1) (2025-09-24)


### Bug Fixes

* external-user-id ([#33](https://github.com/checkfirst-ltd/nestjs-outlook/issues/33)) ([2914f3a](https://github.com/checkfirst-ltd/nestjs-outlook/commit/2914f3a4d4cb29fbcb2d0ca1fc49b8933a076efc))

## [4.2.0](https://github.com/checkfirst-ltd/nestjs-outlook/compare/v4.1.1...v4.2.0) (2025-09-23)


### Features

* add delete event ([#30](https://github.com/checkfirst-ltd/nestjs-outlook/issues/30)) ([7c0527a](https://github.com/checkfirst-ltd/nestjs-outlook/commit/7c0527a33cdb33c1df9ec6b06a3e14e43e41664f))

## [4.1.1](https://github.com/checkfirst-ltd/nestjs-outlook/compare/v4.1.0...v4.1.1) (2025-09-23)


### Bug Fixes

* Fix webhooks sync ([#28](https://github.com/checkfirst-ltd/nestjs-outlook/issues/28)) ([c769ebd](https://github.com/checkfirst-ltd/nestjs-outlook/commit/c769ebd29e629f4b738a48344547745ff203312b))

## [4.1.0](https://github.com/checkfirst-ltd/nestjs-outlook/compare/v4.0.1...v4.1.0) (2025-08-06)


### Features

* added sorting and delta sync ([#23](https://github.com/checkfirst-ltd/nestjs-outlook/issues/23)) ([2eac017](https://github.com/checkfirst-ltd/nestjs-outlook/commit/2eac0176a14784b162fabccbe1462bbac38e9b0f))

## [4.0.1](https://github.com/checkfirst-ltd/nestjs-outlook/compare/v4.0.0...v4.0.1) (2025-05-16)


### Bug Fixes

* Remove unncessary defaults ([dea21c4](https://github.com/checkfirst-ltd/nestjs-outlook/commit/dea21c4e558f12988958bfae1ee577937bdeb558))

## [4.0.0](https://github.com/checkfirst-ltd/nestjs-outlook/compare/v3.1.0...v4.0.0) (2025-05-10)


### ⚠ BREAKING CHANGES

* **auth:** centralize token management with MicrosoftUser entity

### Features

* **auth:** centralize token management with MicrosoftUser entity ([25a538d](https://github.com/checkfirst-ltd/nestjs-outlook/commit/25a538d68b0d6ac522e91e47bcb20d76a8ae8217))

## [3.1.0](https://github.com/checkfirst-ltd/nestjs-outlook/compare/v3.0.0...v3.1.0) (2025-05-10)


### Features

* Implement customizable permission scopes ([05a60b3](https://github.com/checkfirst-ltd/nestjs-outlook/commit/05a60b367d9bd625928e959bac42aa255e335249))


### Bug Fixes

* Make basepath mandatory ([47e4ec9](https://github.com/checkfirst-ltd/nestjs-outlook/commit/47e4ec97fba1d8ac09c88202d474bfac60a99baf))

## [3.0.0](https://github.com/checkfirst-ltd/nestjs-outlook/compare/v2.0.0...v3.0.0) (2025-05-08)


### ⚠ BREAKING CHANGES

* Add support for sending emails

### Features

* Add support for sending emails ([cd66ecd](https://github.com/checkfirst-ltd/nestjs-outlook/commit/cd66ecd3cc05536c54b724c68ec73566b09cc4d0))
* Notify when emails are created/updated/deleted ([eacdfba](https://github.com/checkfirst-ltd/nestjs-outlook/commit/eacdfba7d5667c848a576d043107e2a3962fc121))


### Bug Fixes

* Fix basePath in webhook notifications ([f1b3ff7](https://github.com/checkfirst-ltd/nestjs-outlook/commit/f1b3ff7ae23d60543922911b06eb9c1114273268))

## [2.0.0](https://github.com/checkfirst-ltd/nestjs-outlook/compare/v1.0.0...v2.0.0) (2025-05-05)


### ⚠ BREAKING CHANGES

* **types:** Changed import source for Microsoft Graph types from '@microsoft/microsoft-graph-types' to local types. While functionally identical (re-exports), this change breaks type compatibility for library consumers who directly use these types.

### Features

* **types:** replace Microsoft Graph types with local re-exports ([2110d39](https://github.com/checkfirst-ltd/nestjs-outlook/commit/2110d39d601820bbece827aab262ee157e210f5a))

## 1.0.0 (2025-05-04)


### Features

* initial working module ([64ac682](https://github.com/checkfirst-ltd/nestjs-outlook/commit/64ac6820aa3ba8143bd9919db1d837992e999ec9))
