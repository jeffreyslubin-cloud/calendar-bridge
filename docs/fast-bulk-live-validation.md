# Fast bulk-import Slice 9 — controlled live validation

Status: **development-branch integration complete; human-operated live validation pending.**

The ordinary `Review sync now` / `Sync reviewed safe changes` workflow remains the default. The experimental tool is inside a **collapsed** `Experimental fast bulk import — small LIVE validation` section.

## Preconditions

1. Confirm GitHub Actions passes on `feature-fast-bulk-import`; keep `main` untouched.
2. Back up the working extension folder (and do not discard your existing Calendar Bridge backup/history).
3. Install the **development branch exactly once** in Chrome for the planned local test. Do not install or merge until ready to test live.
4. Open Outlook Web Calendar with the intended export range. Confirm Google Calendar destination resolves to the correct **full ID**, especially if using the primary calendar. Confirm the Google account matches existing history.
5. There must be **at least one genuinely new, unmapped Outlook appointment**. The tool will refuse a write if none exists, or if pending/ambiguous history blocks it. Do not fabricate appointments just to force a test.

## Controlled test

1. Expand `Experimental fast bulk import — small LIVE validation`.
2. Click **Review fast-import test (NO changes)**. Verify the exact displayed appointment title/start time and destination.
3. Approve the **separate** live-test checkbox only if those are intended real appointments.
4. Click **Run approved fast-import LIVE test (max 3)**. Keep the Chrome extension popup open until it finishes.
5. The engine creates **at most three new events** in **one** Google multipart batch; it never updates or deletes existing events. It persists pending-intent history before any POST and only records results after authoritative GET-by-ID checks.
6. Inspect the newly created appointments in Google Calendar, and run ordinary **Review sync now** (read-only). Check zero repeat additions for those appointments and confirm existing appointments are intact.
7. Record the returned **Performance** measurements and any HTTP 403/409/429 errors. Compare with the existing workflow; do not claim the three-minute goal is met on the basis of a three-event test.

## If interrupted

Do not click the live-import button again without fresh review. In the same experimental section, click **Review pending bulk creations (NO changes)**, approve GET-only reconciliation and click **Reconcile pending bulk creations (GET-only)**. This performs **no Calendar POST** and can finalize verified events in a grouped Drive snapshot. Missing or altered Google events remain pending, requiring deliberate review before new imports.

## Release gate

Do **not** merge, release, increase the test cap, or enable bulk import automatically until the small test is verified, the ordinary sync review succeeds, and the observed Google request and Drive history results are checked. If the test finds bugs, fix them on the feature branch and rerun CI before another local installation.

The popup's experimental control is dormant unless manually expanded and separately approved. No automated live test exists in CI.
