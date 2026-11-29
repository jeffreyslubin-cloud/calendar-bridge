# Fast Bulk Import — Slice 8 benchmark

This is a **deterministic mocked-service benchmark**, not a live Google Calendar timing test.
Run with `node test/sync-bulk-benchmark.test.js` or the repository's CI suite.

## Request-count baseline (170 new appointments)

| Operation | Original appointment-at-a-time design | Grouped design |
| --- | ---: | ---: |
| Calendar create HTTP requests | 170 | 17 multipart requests, 10 parts each |
| Calendar event create operations | 170 | 170 (Google counts parts separately) |
| Drive history commits (pending + confirmed) | 340 | 34 |
| GET-by-ID checks | Multiple per event | 510 total (three checks per appointment) |
| Full Google scans | Per-appointment in original initial import | Per group in new engine |
| Additional bulk approver steps | Original import limit 170 | Maximum 20 groups per approval |

The grouped implementation does **not** reduce the number of Calendar create operations counted by Google; it reduces request overhead and Drive commit frequency. GETs are deliberately retained for deterministic-ID collision protection and independent confirmation.

## Modeled latency results

Each mock operation has an assigned service duration and the simulator adds those durations. It **does not model true network concurrency or Google throttling**; numbers should not be presented as observed elapsed time. With the initial default assumptions (Google GET 130 ms, full scan 150 ms, Drive read 120 ms, Drive append 300 ms, batch POST 320 ms):

| Scenario | Group HTTP POSTs | Drive commits | Modeled serialized service time |
| --- | ---: | ---: | ---: |
| 170 appointments, groups of 10 | 17 | 34 | 93.73 s |
| 170 appointments, groups of 5 | 34 | 68 | 120.62 s |
| 90 appointments, groups of 10 | 9 | 18 | 50.13 s |
| 3 appointments, one group | 1 | 2 | 3.80 s |
| 170 appointments, high-latency assumptions | 17 | 34 | 287.50 s |

The high-latency scenario demonstrates that our **three-minute target is not guaranteed**. Original import times included substantial repeated Google scans and Drive operations. The historical lower-bound estimate in the test only counts two Drive appends and a single Google POST per event, so it is not a fair end-to-end old-vs-new wall-clock comparison.

## Slice 8 optimization

Three independent read-only phases in a group (preflight deterministic ID lookups, post-write reconciliation and pre-commit independent confirmation) use **bounded concurrency of up to three GET requests**. All outputs are correlated by input index. The pool performs no writes and does not retry failures. Group POSTs and durable history commits remain serialized and protected by the existing run-wide lock. The simulator's additive service-time model intentionally does **not** discount parallel work.

## Criteria before live use

- Existing and new regression tests pass, including 170 mapped events and idempotent re-review.
- No auto-retry of uncertain creates; a partly completed group remains recoverable by GET-only reconciliation.
- Keep the working extension and `main` unchanged until explicit approval.
- On the small live validation, **record actual wall-clock duration, HTTP request counts, and any 403/429 failures**. Decide whether further tuning is needed from observed measurements rather than this simulation.
