# MF Central — Fetch Flow Notes (mapped 11-Jul-2026 via browser)

Site: https://app.mfcentral.com  (React + MUI single-page app; navigation is JS-driven, no anchor hrefs)

## The key finding: it is an ASYNC (queued) process, not an instant download

Requesting a CAS or Capital Gains statement does NOT download a file immediately.
Clicking the download/submit button **submits a request**; MF Central generates the
report in the background (popup states: "You can download CAS only 30 mins after the
submission of request"). The finished file then appears under the **My Downloads**
sub-tab with a "Download" link (shows "In Progress" until ready).

So any automation is inherently **two-phase**:
1. Phase A — submit requests for all 5 people.
2. Wait ~30 minutes.
3. Phase B — log back in for each person, open My Downloads, click Download.

This is essentially the same mailback model as the CAMS/KFintech email route, just
delivered to the portal instead of email.

## Login flow
1. `https://app.mfcentral.com/investor/signin`
   - PAN field:      `input#textinput` (name="userId")
   - Password field: `input#outlined-adornment-password` (name="password")
   - Password/OTP toggle: `input[name="signInToggle"]` (leave on Password)
   - reCAPTCHA "I'm not a robot" checkbox — **must be solved by a human**
   - Submit: `button#submit-id` ("Sign In")
2. Security question page `/investor/signin-questionnaire`
   - Answer field: `input[name="answer"]`  (static answer: "punemh" for all 5)
   - Submit: `button#submit-id`
3. Lands on `/portal/home`; dismiss the "Please Note" popup (its close button).

## Navigate to statements
Left sidebar → "Statement" (5th item) → `/portal/sebi-cas`
Two top tabs:
- "Consolidated Account Statement" (CAS)
- "Consolidated Capital Gains Statement" (CGS)

## CAS (Consolidated Account Statement)
Sub-tabs: Summary | **Detailed (includes transaction listing)** | My Downloads
Detailed tab:
- Period radios: `input[name="select-period"]` values:
  `CURRENT_FINANCIAL_YEAR`, `PREVIOUS_FINANCIAL_YEAR`, `SPECIFIC_FINANCIAL_YEAR`
- For **Specific period**: two text inputs `placeholder="dd/mm/yyyy"` (MUI masked
  date pickers — free typing is ignored; must use the calendar picker or set the
  value via React-aware events / per-segment keying).
- **Full history works**: an existing My Downloads row had From=01-01-2023, To=today,
  confirming multi-year Specific periods are allowed. This is how the dashboard's
  full-history CAS file was produced.
- Buttons: "Download as Excel" (this is what the dashboard parser needs), "Download as PDF"
- After clicking, a NOTE popup confirms the request; its "Download" button jumps to My Downloads.

My Downloads table columns: S.NO | REQUESTED DATE & TIME | FROM DATE | TO DATE | ACTION
ACTION is a "Download" link when ready, or "In Progress" while generating.
The downloaded Excel is a plain (non-encrypted) .xlsx — same format the dashboard already parses.

## CGS (Consolidated Capital Gains Statement)
Sub-tabs: **Detailed** | My Downloads
- Period radios: `input[name="select-period"]` values:
  `CURRENT_FINANCIAL_YEAR`, `PREVIOUS_FINANCIAL_YEAR`, `LAST_LAST_FINANCIAL_YEAR`
  (no free "specific period" — financial-year granularity only)
- Single "Submit" button → queues to My Downloads (same async model).

## Implications for automation
- A standalone Playwright/Selenium script is possible but has three real weaknesses:
  1. reCAPTCHA: a script-launched browser is fingerprinted as automation and often gets
     hard/blocked challenges even when a human tries to solve them; the user's own signed-in
     Chrome passes with a single checkbox click.
  2. Two-phase 30-min wait means the script must run twice (or sleep), with a captcha each
     time, per person → up to ~10 human captcha clicks per full refresh.
  3. MUI date picker for Specific Period needs careful handling.
- The proven-working method is Claude driving the user's real Chrome (Claude-in-Chrome):
  during exploration it completed login form fill, security answer, navigation, and request
  submission successfully. Human effort = tick captcha + click Sign In per person.
