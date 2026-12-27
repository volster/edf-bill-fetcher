# Changelog

All notable changes to the EDF Energy Billing Evidence Collector
project. Dates are YYYY-MM-DD.

The format is loosely [Keep a Changelog](https://keepachangelog.com),
semver-friendly.

## [Unreleased]

### Fixed

- A full mutation-testing pass over the critical financial/integrity modules
  surfaced several real coverage gaps, closed here with new or strengthened
  tests (no production-code bugs were found live, but the gaps meant a
  regression could have slipped through):
  - The Rebilling ledger/components sheets' "Included" Yes/No column had no
    test asserting it actually reflects each record's inclusion decision.
  - `build_reconciliation`'s validation-issue messages (empty membership,
    missing account identity, conflicting fuel/meter/register) were
    triggered by existing tests but never checked for their exact text.
  - `_credit_episodes` (compensation estimates) had no test pinning down
    that events dated after the `as_of` valuation date are excluded from
    interest accrual, rather than merely unparsable ones.
  - `_link_statement_observations` (historical account-statement matching)
    had no "happy path" coverage at all: every existing test only checked
    that a *bad* match correctly failed to link, never that a *good* one
    succeeds, including the HTM-sourced "Charge" reclassification rule and
    the stale-match revalidation reset.
  - `review_inputs`'s audit-trail history entries were checked only for
    which field changed, never for the entry's actual before/after values,
    row/invoice identity, or reason text.
  - `normalize_record` had no coverage for several of its inference
    branches: HTM-sourced balance detection regardless of entry type,
    the `Review Explicit Amounts` flag's protection against overwriting a
    human-confirmed figure, the Payment/Refund/Ongoing Balance transaction
    sign/amount inference chains, the Unit Rate "Extracted" fallback, and
    that it deep-copies its input rather than aliasing it.
  - `_same_event` (duplicate-detection) had no isolated coverage for its
    individual matching paths: a shared transaction ID, a shared source
    row/page occurrence, the cross-source "same New Bill" match and its
    required-complete-period/different-source conditions, and the
    New Bill same-invoice shortcut incorrectly firing for different
    invoice numbers.
  - `component_facts` (free-text bill line-item extraction for energy
    usage, standing charges, VAT, cancellations and the Direct Debit
    discount) had no direct unit coverage at all for its regex parsing:
    the extracted units/rate/amount/detail fields, the energy line's
    lookback period, and the cancellation/discount credit amounts
    staying at exactly zero rather than silently becoming 1.
  - `_validate_ledger` (saved-result decode validation) had no coverage
    for its per-component date/amount validation actually running rather
    than being silently skipped, for duplicate comparison pairs being
    rejected, or for the matched/unallocated validator selection that
    decides whether a missing comparison amount is acceptable.
  - `validate_state` (claim review input validation) had its title,
    credit-reason and separation-reason length/required checks exercised
    only for the trigger, never for the exact rejection message, plus no
    coverage for the exact positive-pound credit boundary or for
    separation group lists being copied rather than aliased.
  - `resolve_ledger_context` had no coverage for a successful SAP/Kraken
    account alias actually merging two records, for an alias being
    rejected without any origin evidence, for the Source File fallback
    when no Source ID is present, for two legacy accounts that both
    alias to the same modern account being correctly treated as
    ambiguous rather than merged, for the Fuel Type fallback, or for a
    stale `Ledger Identity Basis` note being cleared when no longer
    warranted.
  - `reference_sheet` (the shared reference-table layout helper behind
    the rebilling ledger, components and claim reference sheets) had no
    direct test at all for the worksheet properties it sets: the title
    banner, note height, header row, freeze panes, print titles, page
    setup (orientation, paper size, fit-to-page) and the detail-column
    width rule.
  - `build_ledger` had no coverage for a skipped, unrecognized entry
    type incorrectly halting processing of every later record, for the
    document sort order actually following account/fuel/meter/register
    before invoice date, for the cutoff-date leap-year clamp only
    applying in February, or for a comparison's `same_period` flag being
    computed from the real period dates rather than silently defaulting
    to a mismatch.
  - `validate_schedule` had no coverage for the 100000-decision length
    cap, for a schedule referencing a row id that matches no record at
    all (as opposed to a non-bill record) or an unhashable row id, for
    the same bill being scheduled twice, for the exact 4000-character
    explanation-length boundary, for a present challenged amount with a
    blank proposed reduction being left as blank rather than normalized,
    for the £0 and £1,000,000,000,000 amount boundaries, for year-2
    first-demand dates, or for several rejection messages actually
    naming the problem rather than any `ValueError`.
  - `analysis_frame` had no coverage at all in the mutation-testing
    pool: the test files that exercise it were missing from mutmut's
    test selection (see Changed, below). Once restored, its remaining
    gaps were the default `analysis_min` of zero when no config is
    given, a non-bill row's unparseable date never producing the
    "unparseable dates" warning, a bill's merely *missing* date or
    period start not producing that warning either, the 365-versus-366
    day late-exemption boundary, a charge exactly at `analysis_min`
    being kept, and the returned frame never exposing a raw `index`
    column or losing its original row order among same-day entries.
  - `_validate_models` (saved-result SAP/payment/compensation payload
    validation) had several rejection messages never checked for their
    actual text, a stored model payload that isn't an object being
    accepted, the ledger overview's exact 100,000-row cap, a non-string
    scope part, an invalid or non-canonical ledger balance, a
    non-ISO-format ledger observation date, an invalid precomputed
    analyses frame, a non-`SapBackBillingEvent` event object, and a
    non-object row inside a SAP position's events/reconciliation lists
    all going unchecked.
  - `link_posting_sequences` (cross-source payment/credit identity
    linking between account histories and statements) had almost no
    direct coverage: a stale `Transaction Identity Review` note being
    cleared even when unrelated to a match, a blank account never being
    matched, two unrelated single-source postings never being
    cross-matched, and -- the most significant gap -- a pre-existing
    `Reconciled Event ID` being reused (as the lexical minimum) rather
    than replaced with a fresh token, and that reused token being
    propagated to any other row that shared the old id, while a row
    whose id was never part of the match is left untouched.
  - `_validate_claims` (saved-result claim-reconciliation payload
    validation) had several rejection messages never checked for their
    actual text, a non-object group `input`, a duplicate claim group id,
    a group marked ready despite a withdrawn status or a missing further
    reduction, a `relief_received`/`cancellation_offsets` value wrongly
    allowed to be optional, the overlap list's exact 500,000-entry cap,
    an overlap referencing the same group twice or with the wrong number
    of groups, a non-text overlap reason, a duplicate group within one
    ledger entry, and an invalid or non-canonical ledger balance all
    going unchecked.
  - `decode_result` had several rejection messages never checked for
    their actual text, a nonfinite JSON value (NaN/Infinity) anywhere in
    the stored payload going unvalidated, a missing `sap_financial_rows`
    legacy history crashing instead of cleanly rejecting any SAP event
    that references it, and a reconciliation detail on the "edf" side
    referencing the contracts table using the wrong row count to bound
    its index.
  - `group_digest` (the claim-group staleness fingerprint) had no
    coverage at all: a merely *suggested* revision link wrongly
    affecting the digest, the digest being insensitive to a member's
    actual dispute position or `needs_review` flag, a missing
    `needs_review` key not defaulting to `False`, and a credit
    referencing a row absent from the ledger's documents crashing
    instead of being tolerated.
  - `corrected_record` had gaps around a shallow instead of deep copy
    of the supplied changes leaking a later mutation back into the
    result, a derived transaction amount being wrongly recomputed or
    crashing when only the charge changed, the "every tracked field
    changed" check being inverted, reading the wrong field for a
    Balance-role amount, an off-by-one on the zero-amount boundary for
    payments/credits/refunds, and a newly contradictory period not
    being rejected when the user edits both of its endpoints at once.
  - `components` had gaps around splitting `Sub Periods` on whitespace
    instead of semicolons, a malformed sub-period wrongly stopping all
    later ones from being read, and a rebilling-component's period,
    units, rate and detail each being read from the wrong field.
  - `write_ledger_sheets` had further gaps, on top of an earlier pass,
    around most of its document, component and comparison fields each
    being read from the wrong key, the "Closing Reading Type"/"Reading"
    fallback, cell alignment and number formats, row heights, column
    widths and hidden/filtered ranges on all three sheets, and the
    component and comparison row/column counters.
  - `_link_statement_observations` had further gaps, on top of an
    earlier pass's happy-path coverage, around the account/period guard
    only skipping when *both* were missing instead of either, every
    clause of the duplicate-statement-line detection (document role,
    HTM/New-Bill reclassification, scope, source identity falling back
    to Attachment Name, and the matched-field set), an early rejection
    inside the candidate search or the ambiguity branches abandoning the
    rest of the batch instead of moving on, the issue-date boundary
    wrongly rejecting a same-day original, and two candidates sharing a
    scope but differing only by Invoice # not being flagged ambiguous.
  - `review_inputs` had further gaps, on top of an earlier pass's
    before/after/reason coverage, around the Excel-reimport verification
    auto-reset only touching rows whose record or inclusion actually
    changed, the review-status/revision/dispute-position/claim-
    reconciliation audit trails each tracking rows added to or dropped
    from their respective previous state (not just rows present in both),
    the aware-UTC timestamp on every history entry, the persisted
    imported-workbook path, and a cached `records` blob from an older
    import being dropped rather than carried forward.
  - `estimate_compensation` and its `_credit_episodes` helper
    (compensation estimates) had gaps around: an invalid `credit_hold_days`
    raising the documented error rather than crashing; a second,
    independent credit episode starting its interest, accrued-day count
    and peak balance cleanly rather than carrying over state from a
    closed one; a credit episode spanning several ledger rows summing
    the days accrued across every segment; a balance landing on exactly
    zero or a small positive fraction correctly closing an open episode
    and starting a fresh one, rather than being mistaken for a
    continuation; a blank mid-episode row (no Balance or Transaction
    Amount) preserving the carried balance instead of wiping it; interest
    accruing on a 365-day year and every reported amount keeping its
    cents rather than being truncated to a whole pound; the exact
    `legal_basis` wording on both a credit-hold-interest row and a
    back-billing-excess row; two independent accounts each keeping their
    own back-billing-excess row, in first-seen order, even when the
    configured interest rate is the default no-op zero; a rebilling
    killer recognised only via the reversal-credit signal still
    dominating (excluding) the invoice it killed; and several back-billing
    invoices over an overlapping period each allocating only their
    marginal, not-yet-claimed unlawful charge, including one that is
    fully already claimed being skipped without losing a later one; and
    a missing or unparseable `as_of` valuation date falling back to
    today's date rather than crashing.
  - `_link_statement_observations`'s repeated-statement-line ambiguity
    check had gaps around: two historical lines whose Account normalizes
    to the same scope but differs in raw text being wrongly treated as
    the same line; and the same for a differing Period From or Period
    To. It also had a gap where every successful match across the whole
    run was given the same Reconciled Event ID token instead of one
    derived from the matched event's own details.
  - `_link_account_history_formats` had no mutation-testing coverage at
    all. It now has tests around: a New Bill history event reclassifying
    as a Charge to match its HTML/PDF pair; two dissimilar history rows,
    or rows differing only in Period From, Period To, a blank Source ID
    or a null Transaction Amount, never being merged; a skipped row or a
    skipped group of rows never blocking a later genuine merge; two
    independent merges each getting their own distinct token; an
    existing Reconciled Event ID in a group being adopted rather than
    replaced; and the exact wording of the repeated-event message.
  - `prepare_evidence` also had essentially no direct coverage. It now has
    tests around: the invalid-`as_of` error message's exact wording; a
    non-historical duplicate always winning over a historical one, and a
    more complete duplicate over a less complete one, regardless of input
    order; the source-precedence, and Source/Date tie-breaks, in both the
    initial dedup ordering and the final record ordering, again
    regardless of input order; unrelated events never being merged into
    one kept record; undated records always sorting after dated ones;
    the exact wording and content of the "Duplicate Of" label and of
    every field folded into a kept record's Source Occurrences; the
    Cancel/Rebill Admitted flag accumulating via OR rather than being
    overwritten by a duplicate; the `amalgamate_duplicates` option
    defaulting to off and, once enabled, backfilling only a kept
    record's genuinely blank fields without overwriting real values or
    aliasing a mutable one.
  - `_same_event`'s period and transaction-amount equality checks had
    gaps where a differing Period From, Period To, or Transaction
    Amount (£) between two otherwise-identical records (sharing a
    Transaction ID) failed to prevent them being treated as the same
    event.
  - `analysis_frame` had gaps around: Ongoing Balance entries not being
    subject to the `analysis_min` threshold like other bills; and the
    unparseable-date warning not being attributed to its immediate
    caller (its stacklevel).
  - `balance_frame` had no coverage at all, direct or indirect. It now
    has tests around: the legacy "bare balance series" input shape
    (an `Amount (£)`-only frame with no Entry Type, Amount Kind or
    Balance (£) columns) being recognised, and the presence of any one
    of those three columns correctly preventing that rewrite; and the
    returned frame never exposing a raw index column.
  - `monthly_balance_frame` also had no coverage at all. It now has
    tests around: rows spanning more than one account correctly
    returning nothing, rather than mixing their balances together; and
    the resampled output's month-end date formatting and its Balance
    (£)/Amount Kind column names and values.
  - `identity`, `number` and `money` had gaps around: every case
    variation of the "unknown" and "<na>" sentinel values being
    recognised as blank by `identity`; `number` stripping both the
    pound sign and thousands commas from a raw amount; and `money`
    rounding an exact half-pence up rather than to the nearest even
    value.
  - `normalize_record` had gaps around: a nested mutable value in the
    input record being shared with, rather than deep-copied into, the
    returned row; the HTM-source and Statement-Reconciliation paths to
    an inferred Balance role each working independently of the other;
    a Late Payment entry being classified as a Transaction rather than
    left Unknown, and taking its transaction value from Amount when no
    Period Charge is present; an unmapped Entry Type falling back to
    the literal "Unknown" role; the `Review Explicit Amounts` opt-out
    actually suppressing the Balance inference, not just the opt-in
    protecting it; a Payment's or Refund's transaction value preferring
    Period Charge over Amount, and resolving to no value (rather than
    crashing) without either a charge or a Transaction role; an Ongoing
    Balance entry taking a transaction value only when a Period Charge
    is actually present; the canonical Amount (£), Amount Kind and
    Cancel/Rebill Admitted fields holding the function's own normalized
    values rather than stale raw input; Account, Meter, Register and
    Fuel defaulting to an empty string, not None, under their own exact
    keys; an already-present Energy Unit Rate never being overridden by
    the "Extracted" Unit Rate Basis fallback, and that fallback actually
    filling a missing rate under both its output keys; and % Change
    always being reset to None under its own exact key.
  - `build_reconciliation` had gaps around: a multi-account link needing
    a shared meter/fuel and an account-link reason still being required
    when only one of the meter or fuel actually differs, or when only
    one row of a pair is missing its meter or fuel; a changed group
    being flagged stale; an excluded member bill or one without a
    current challenged position naming its own invoice number; credit
    allocations against the same transaction accumulating before their
    limit is checked, rather than being checked independently per
    allocation; a transaction that is no longer negative blocking a
    credit allocation against it even when the credit itself is too
    small to otherwise exceed it; relief received and cancellation
    offsets each accumulating across several credits rather than only
    keeping the last one; relief exactly equal to, or in excess of, the
    proposed reduction; a draft group being flagged by its exact status
    and message; a withdrawn group being excluded from overlap and
    readiness checks, not merely left unready itself; a credit allocated
    across more than one reviewed group marking those groups not ready
    with the literal `False`, not some other falsy value; a
    non-overlapping group pair not aborting the check for a later,
    actually overlapping pair; an overlap decision's reason being
    carried through exactly, including its empty default; the
    shared-document and overlapping-period messages naming both groups
    in the right order; and a ledger balance candidate that is excluded,
    or whose Date cannot be parsed, not aborting the search for a later,
    valid one, including a candidate dated in ISO rather than
    day/month/year format.
  - The claim-reconciliation input validators had gaps around: the exact
    length boundary and default limit for free text fields, and the
    exact wording of their error messages, including when a field is
    merely too long versus actually required; the exact wording of the
    invalid-digest and invalid-money error messages, and the upper
    bound on an accepted money value; a group's account scope excluding
    a bill with no account rather than recording it as a blank entry; a
    single-day billing period still counting as a valid period; and two
    groups' periods still being treated as overlapping when one period
    sits entirely inside the other, or the two periods merely touch at
    a shared boundary day, and a shared meter still confirming an
    account link between two groups with different accounts.
  - `validate_state` had gaps around: an unsupported state value being
    rejected cleanly rather than crashing; the exact wording of every
    one of its error messages; claim IDs that are entirely lowercase
    still being accepted; the exact boundary on how many groups,
    overlap decisions, members or credit allocations a single claim
    submission may hold; a non-list members value being rejected
    cleanly rather than crashing; and a reviewed group that is missing
    its members or its challenged/reduction amounts being rejected with
    its own distinct message.

### Changed

- Six more test files -- the ones that actually cover
  `edf_bill_fetcher/domain/money.py`,
  `edf_bill_fetcher/processors/financial.py`,
  `edf_bill_fetcher/processors/compensation.py` and
  `edf_bill_fetcher/processors/preparation.py` through a local import
  inside a test function, or (`tests/test_web.py`) through the FastAPI
  app rather than importing the module by name -- were missing from
  mutmut's `pytest_add_cli_args_test_selection`, so those four modules'
  mutants were being tested against none of their real tests. Added.

### Added

- `edf-web` and the Docker Compose setup now default to the first free port
  (searching upward from 8000, or 8000-8020 for Compose's published-port
  range) instead of failing when something else already uses the default —
  a common collision with tools like Portainer. An explicit `--port` or
  `EDF_WEB_PORT` still pins an exact port and fails loudly if it's taken.

### Security

- Updated `pdfjs-dist` (5.7.284 → 6.5.438) and `vite` (7.1.0 → 7.3.8),
  clearing GitHub's flagged arbitrary-JavaScript-execution and
  development-server advisories.
- CI now runs a required gitleaks secret scan on every push and PR.
- Each tagged release publishes a software bill of materials, a SLSA build
  provenance attestation, and a keyless cosign signature bundle for every
  release asset. See [verifying a release](docs/CI.md#verifying-a-releases-signature-and-provenance).

## [0.7.0] - 2026-12-19

### Added

- Explanatory tooltips across the desktop app's controls, and a **Help** menu
  (also <kbd>F1</kbd>) that renders the README and the "Using the app" guides
  inside the app itself, from the same Markdown files published in `docs/`.
- Added browser upload pause/resume and recovery when a chunk or final confirmation
  response is lost. Completed file selections reset for reuse; invalid collection
  sizes and duplicate paths are rejected before creating a source.
- Added concurrent upload/review checks for both databases, browser recovery tests,
  and an opt-in multi-user HTTP stress check for large files and ZIP collections.
- New web installations start with `admin` / `admin` and require account setup
  before accessing evidence. Passwords no longer have a 12-character minimum;
  existing accounts retain their credentials and have a terminal recovery command.
- Added private workspaces, owner/editor/viewer sharing, account administration,
  session revocation and audited access/review changes. Permissions apply to
  uploads, original documents, reports, events, drafts and queued jobs.
- Added PostgreSQL isolation, concurrency and migration checks to required CI,
  plus browser coverage for first-login setup and live workspace sharing.
- `edf-web`, `python main.py --web` and the Docker image now print the
  server's address as a clickable terminal link once it is ready.

### Changed

- The README points to GitHub Releases, which need no sign-in, as the primary
  download. The CI workflow artifact (which needs a GitHub sign-in and isn't
  practically available to most users) is no longer mentioned there; it is
  still documented in `docs/CI.md` and `docs/BUILDING.md` for contributors.
- Minimum supported Python raised to 3.11; the CI matrix and bootstrap
  launcher now target Python 3.11–3.12 instead of 3.10–3.12.
- Failed storage writes invalidate verification and attempt partial-chunk rollback;
  completed upload confirmations can be repeated without changing finalised originals.
- Docker Compose now runs PostgreSQL 17 with durable metadata and evidence
  volumes. Existing catalogues migrate with their account IDs, saved drafts and
  original links; source installations retain a compatible local SQLite option.

### Fixed

- A hidden review-workbook payload chunk starting with `+` (a valid base64
  character) was silently corrupted by the formula-injection guard that
  prefixes an apostrophe to cells starting with `+`, `-`, `=` or `@`, breaking
  the round trip on decode.
- Signing out awaited the `/logout` request before clearing local session
  state; a background session-refresh poll already in flight could resolve
  afterward and re-populate the account, leaving the old authenticated view
  mounted behind the sign-in screen.

### Removed

- The `tomli` backport dependency and its `sys.version_info` branch in
  `helpers/version.py`, now that Python 3.10 (which lacked the standard-library
  `tomllib`) is no longer supported.
- Python 3.13 support, dropped from the CI matrix and bootstrap launcher.

## [0.6.0] - 2026-12-18

A large accumulation of unreleased work (claims and complaint packs, the
rebilling ledger, EML/MSG ingestion, the HTML report surface, `--diff`,
the compensation estimator and schema-v3 saved results) plus a round of
evidence-integrity and presentation fixes found during a top-to-bottom
code review: a chronological sort that could silently leave a whole
sheet unsorted, a formula-injection guard gap on the primary Evidence
Report and complaint-pack sheets, and a compensation-category grouping
that could have silently dropped rows.

### Removed

- Retired the unused Tk desktop and its Tcl/Tk preflight, recovery wrapper and tests. Qt is the supported GUI; source setup and frozen builds no longer require Tk.

### Added

- On `feature/web-ui`: authenticated React browser workspace, source/LAN/Docker hosting, persistent jobs and review drafts, source PDFs, Excel regeneration, claim/complaint review, comparisons and diagnostics using the shared application services.
- Resumable folder/file uploads with per-file hash verification; mixed evidence inspection, safe bounded ZIP expansion, explicit unsupported-file inventory and reusable intake plans across web, desktop and CLI.
- Shared complete configuration controls and scriptable review commands with persistent undo/redo.

- Consolidated claim groups and credit allocations shared by the app and Excel, with overlap review, evidence bindings, audited changes and a proposal that remains separate from recorded balances.
- A focused complaint draft in HTML, Word and PDF, with a reference schedule, verified relevant originals, original page references, evidence manifest and portable ZIP. Unresolved claims and missing sources stay visible as review gaps.

- A full rebilling history, source-linked component comparisons and an editable dispute schedule shared by the desktop, Excel and regenerated HTML/PDF/DOCX packs. Positions preserve original account figures, flag changed evidence for review, and never automatically sum overlapping challenges or turn credits into a second reduction.

- Source setup through `bootstrap.py run|develop|build`, with native prerequisite installation and working OCR checks.
- `build_all.py` dispatches the three native GitHub builds, waits for its exact request, and downloads its platform artifacts.
- Extraction readiness in the desktop, explicit acknowledgement of missing OCR/MSG support, `--doctor` diagnostics, and source revision information in About and packaged builds.
- **EML and MSG email ingestion** — the engine now accepts folders of
  `.eml` (parsed via stdlib `email`) and `.msg` (parsed via the optional
  `extract-msg` package) messages alongside the existing PST/OST/PDF/HTM
  sources, wired through the GUI source picker and the `--eml-dir` /
  `--msg-dir` CLI flags. Missing `extract-msg` is reported cleanly and the
  rest of the pipeline continues.
- **HTML report surface** — a third report format generated from the same
  section registry as PDF/DOCX, produced via the `--html-report` CLI flag
  and the GUI. A structural parity test pins the PDF/DOCX/HTML dispatchers
  and the registry to the same section-key set.
- **`--diff` record comparison** — a CLI command (`edf-collector --diff
  old.json new.json [--diff-output out.xlsx]`) that reports added/removed/
  changed records between two records.json exports, with an optional
  three-sheet Excel diff workbook.
- **Compensation estimator** — a deterministic, pure-pandas estimator of
  indicative compensation claims (SLC 7A back-billing excess, credit-hold
  interest, late-credit interest) from the evidence records, surfacing in
  both a `Compensation` workbook sheet and a `Compensation Analysis`
  report section (PDF/DOCX/HTML), each carrying an indicative-figures
  disclaimer.
- **Saved accepted analysis** — schema-v3 `result.json` preserves observations,
  preparation, settings, valuation date and calculated models for rerendering.
  Explicit compatibility exports remain version 2 JSON. Legacy pickle loading is
  an internal compatibility API, not a supported report interchange format.

### Changed

- Source bootstrap prefers an existing named Conda project environment, creates it with Python 3.11 when needed, and falls back to venv when Conda is absent. Explicit environment selection and read-only readiness checks are supported.
- Expanded the README and supporting user/developer guides with source setup,
  configuration, review/recovery, output/status meanings, worked claim examples
  and native build/CI provenance. Manual pip setup remains supported.

- The main GUI window is scrollable and sized to fit 768px-tall screens.

### Fixed

- Email extraction distinguishes overdue/full outstanding demands from annual
  quotes, scheduled Direct Debits and failed collections. Supporting amounts,
  dates and sources are retained without inventing a paid transaction or debt;
  specific balance anchors retain priority over supporting context.
- Data-quality checks share one presentation across Excel, PDF, Word and HTML.
  Bill completeness excludes reminders, payments and supporting documents;
  missing charge/transaction values cannot be satisfied by an account balance.
  Removed duplicates are informational history, while retained duplicates and
  ambiguous postings require review. Duplicate rates use the observation count
  before removal, and distribution rows no longer inflate the check total.
- Explicitly unknown monetary meaning survives normalization instead of being
  inferred again from a document's type. Saved results retain their original
  accepted figures; legacy quality metrics are labelled with their saved scope.
- Payment reminders now extract an explicit demand before generic balance patterns;
  fee thresholds and conditional meter-reading advice do not become balances or readings.
- Repeated payment-history rows retain their parent-invoice identity across merged
  and individual PDFs. Statement/history postings require a corroborated multi-date
  sequence and per-source uniqueness; ambiguous observations remain visible for review.
- SAP candidates require temporal support. Amount similarity cannot pair events
  years apart, and event summaries assign only a unique High-confidence invoice.
- Source-backed legacy/Kraken aliases and unambiguous ledger context link analyses
  without rewriting observed identities. A stored Ledger overview exposes dated
  balances and transactions; original SAP rows remain byte-for-byte equivalent in persistence.
- SAP read-source descriptions take precedence over raw codes. Repeated deemed
  opening readings are one displayed observation with an occurrence count.
- Positive net rebills retain the gross replacement-charge calculation basis when
  cancellation components are present. Public adjustment labels distinguish automatic
  scenarios from reviewed claims and compensation awards.
- PDF and Word reports link to mapped original sources/pages, alongside HTML,
  workbook and index links; missing or changed sources are not linked.
- Annual balance summaries use dated balance observations, so unrelated supporting
  documents do not hide a valid single-ledger summary.

- Source-preview controls remain reachable with larger Windows font metrics. The review splitter now reports a bounded height while allowing the enclosing scroll area to include all controls, including the dispute workspace.

- Native readiness checks stay hidden on Windows and discard late results safely during application shutdown.
- The compensation estimator skips NaN amounts in the refund scan and
  NaN period charges, so they can no longer phantom-match a refund or
  emit NaN money rows.
- Dispute Timeline's chronological sort no longer relies on `NaT`'s
  truthiness (it is `True`, not `False`): a single event with an
  unparseable date could previously leave the whole sheet in its
  pre-sort order instead of flagging only that event.
- `literal_cell` — used for the EDF Evidence Report and the complaint
  pack's Claim Schedule — now apostrophe-prefixes a leading
  `=`/`+`/`-`/`@` in addition to pinning `data_type='s'`, matching the
  belt-and-braces guard `text()` already applied elsewhere, for readers
  that don't honour the data_type pin.
- The Compensation sheet groups by whatever categories the estimator
  actually emits (known categories first, in their canonical order),
  instead of a fixed allow-list that could silently drop rows in a
  category it didn't list, going out of step with the DOCX/HTML/PDF
  reports' totals.
- Back-billing Analysis and Superseded Reconciliation's banner, legal
  context and instruction rows span the sheet's actual column count
  instead of a stale literal, so the coloured banner no longer stops
  short of (or runs past) the table beneath it.
- HTM account-history late-payment rows record their own regex trace
  instead of reusing the "charged account" trace.

### Verification

- Full local suite on Python 3.11 (Windows): 2,953 passed, 8 skipped.
- `ruff check`, `ruff format --check` and `mypy` clean.
- Coverage 95.71% (gate: 95.0%).
- CI matrix (Linux/macOS/Windows × Python 3.10-3.12) runs on push.

## [0.5.0] - 2026-08-21

This release adds a Superseded Reconciliation view for the back-billing
pipeline and a round of evidence-integrity fixes: malformed SAP rows are
now surfaced instead of silently padded, the pickled engine no longer
drops its SAP/source-path state, and the workbook renders how each
unlawful charge was derived.

### Added

- Superseded Reconciliation worksheet recording each superseded
  back-billing invoice with its `KILLER` group header, jump links to the
  survivor's Back-billing Analysis row and the original Evidence Report
  row, and `file://` links to both saved PDFs.
- Back-billing Analysis now shows only live rows with a single union
  (no-double-count) unlawful-charge total; superseded invoices move to
  the reconciliation view.
- `Sub-Period Basis` provenance column on Back-billing Analysis, showing
  whether each unlawful charge came from per-sub-period rates or the
  day-ratio fallback.
- Evidence Report `Attachment Name` cells link to the saved PDFs; evidence
  files are named by invoice number (sanitised, deduped).
- Evidence-bundle `saved`/`missing`/`ambiguous` counts surfaced in the GUI
  summary when files are missing or an attachment is referenced by
  multiple invoices.

### Changed

- Extracted the SLC 7A 12-month limit into a named `backbilling_cutoff`
  helper (a deliberate fixed 365-day interval), with leap-day and
  month-end boundary tests.

### Fixed

- Malformed SAP CSV rows (fewer/more fields than the header) are counted
  and reported into the parse-error log instead of silently accepted.
- `EvidenceEngine` pickle round-trip now persists `sap_*_rows` and
  `source_paths`, with backwards-compatible defaults for older pickles.
- `View superseded` links point at the survivor's own `KILLER:` header row
  on the reconciliation sheet.

### Verification

- CI matrix green across Python 3.10, 3.11, and 3.12 on Linux, macOS, and
  Windows.
- 1,470 tests passed, 9 skipped, with 92.39% coverage at release
  preparation.

## [0.4.0] - 2026-08-13

This release makes the dispute-analysis pipeline substantially more reliable,
particularly for late billing, cancelled/reissued invoices, and SAP-ledger
cross-checking. It also improves report consistency, packaging, and CI
reliability.

### Added

- Legal back-billing analysis based on bill date versus consumption period,
  including unlawful-slice proration and a documented `Period Charge (£)` to
  `Amount (£)` fallback.
- Recursive rebilling supersession analysis with preserved audit rows,
  `Status`, `Superseded By`, and `Partial Overlap` fields.
- SAP back-billing matching using posting and clearing dates, period-charge
  amounts, and internal-mechanism cluster labels.
- Packaged OFGEM quarterly price-cap data loaded from JSON with validation.
- Typed `BillingRecord` and shared `PaymentAnalysis` models.
- Shared sheet-layout helpers for back-billing, evidence, payment, and SAP
  worksheets.

### Changed

- Shared parsing, matching, reconciliation, formatting, and anomaly helpers
  now have canonical implementations instead of duplicated copies.
- PyInstaller builds include packaged data files for one-file bundles.

### Fixed

- Corrected the back-billing eligibility gate to use bill date versus
  `Period From`, rather than period length or `Period To` alone.
- Corrected period-charge selection so running account balances are not used
  as the primary deduction amount.
- Corrected unlawful-charge proration, recursive supersession, and SAP
  amount/date matching edge cases.
- Fixed report payment-analysis divergence between Excel, PDF, and DOCX.
- Fixed evidence links, sheet ordering, report formatting, carry-forward,
  non-numeric amounts, date fallbacks, and dispute deltas.
- Added strict empty-extraction handling through the CLI `--strict` option.
- Hardened macOS application signing/DMG packaging and Windows Tcl/Tk CI
  reliability.

### Verification

- CI matrix green across Python 3.10, 3.11, and 3.12 on Linux, macOS, and
  Windows.
- 1,411 tests passed, 9 skipped, with 92.55% coverage at release preparation.

Adds four Excel analysis tabs (Back-billing Analysis, Rebilling &
Corrections, Meter Readings, Contract History) backed by four
pure-pandas detectors, plus multi-invoice PDF support and admit-
phrase extraction. No existing sheet writer is modified; the new
tabs append after the existing set. Test count rises from 395 to
498 (+103 new tests across 9 new test files). Gate stays green
across all 9 CI legs (Python 3.10/3.11/3.12 × linux/macos/windows).

### Added — features

- **Multi-invoice PDF slicing** (`slice_pdf_pages`): a PDF's per-page
  text is sliced at `Invoice number:` or `Page 1 of N` boundaries
  (variants `1 of 4`, `one of four`, `1/4`), so each invoice in a
  merged PDF becomes its own row. Single-invoice PDFs are unchanged
  (one slice = whole document). `process_pdf_file` dispatches each
  slice through the existing format-detect path with the `#i` slice
  index suffixed to `detail_label` and `attachment_name`. Per-slice
  try/except isolates a bad slice from the rest of the file.
- **Admit-phrase extraction** (`extract_admit_phrase`): recognises
  EDF's cover-page wording (the "we've recently cancelled some
  charges for you" family) under the new `_ADMIT_RE` regex. Returns
  the matched substring or `None`; rejects `cancel your direct
  debit`-style false positives that lack the operative charge-
  cancellation verb.
- **Back-billing detector** (`detect_back_billing`): surfaces any
  single invoice whose `Period From` → `Period To` window exceeds
  the SLC 7A 12-month limit (>365 days). `Reason Assessment` is a
  deterministic narrative (no LLM) calling out the excess days and
  whether the cover page admits a cancellation. `Cancel/Rebill
  Admitted` column comes from the admit-phrase extractor.
- **Rebilling detector** (`detect_rebilling`): pairs of invoices
  where a "killer" later-issued bill cancels and reposts a "killed"
  earlier bill. Fires on period overlap > 30 days OR jump-back > 30
  days OR long-period (≥60 days) killer whose Period From ≤ the
  killed's Period From. `Trigger Reason` lists every trigger that
  fired, joined by `; `.
- **Meter rollover detector** (`detect_meter_rollover`): walks
  Actual/Smart readings, computes delta on the `Units (kWh)` column,
  and emits a row when the delta is negative with `abs(delta)` above
  `rollover_threshold` (default 94,999 = 99,999 − 5,000). Caller-
  supplied threshold lets the algorithm tune for shorter or longer
  meter caps.
- **Contract inferrer** (`infer_contracts`): groups consecutive rows
  with the same `Tariff` value into one contract, merging adjacent
  same-tariff runs whose inter-group gap is < `merge_gap_days`
  (default 30). `N/A` tariffs are skipped.
- **Back-billing Analysis tab** (`write_back_billing_sheet`): title
  banner with SAP account, legal-context header citing Electricity
  Act 1989 s.84B and Ofgem's back-billing rule, 10-col table, total
  retrospective charges footer. `Cancel/Rebill Disclosed` carries
  one of `Admitted phrase`, `Period overlap`, `Admitted + overlap`,
  or blank, taking the row's admit-phrase flag plus an optional set
  of overlapping invoice numbers supplied by the rebilling
  detector.
- **Rebilling & Corrections tab** (`write_rebilling_sheet`): title
  banner, subheader paragraph, 7-col table.
- **Meter Readings tab** (`write_meter_readings_sheet`): A/E/M
  timeline (`A`=Actual, `E`=Estimated, `M`=Meter rollover
  candidate). Estimated Source mirrors the row's `Details` column
  for Estimated rows. Rollover rows flagged `M` show a Notes blurb
  pointing at the rollover table.
- **Contract History tab** (`write_contract_history_sheet`):
  title, 5-col table.
- **Orchestrator** (`run_analysers`): thin wrapper returning a dict
  of the four detector outputs so `export_to_excel` calls them with
  one line.
- **Wiring**: `export_to_excel` now calls `run_analysers(dfc)` after
  the existing sheet writers and before `wb.save`, appending the
  four new tabs. Account label pulled from `config['acc_num']`. No
  existing sheet writer touched.

## [Unreleased] — UI refresh (2026-07-11)

A focused QOL pass on the tkinter desktop GUI. No changes to the
extraction pipeline, the dedup walker, or the report renderers
beyond plumbing the already-existing `amalgamate_duplicates` config
key through to the UI. Test count rose from 347 to 395 (+48 new
tests, 8 new test files). Gate stays green across all 9 CI legs
(Python 3.10/3.11/3.12 × linux/macos/windows).

### Added — features

- **Output Folder picker** in Section 1. Empty value falls back to
  the first source-file's directory at run time, preserving the
  pre-refresh default behaviour.
- **Sequential non-overwriting file naming**: `<stem>_<YYYY-MM-DD>_<N>.xlsx`
  and `_Report.pdf` / `_Report.docx` variants. Counter is per-day
  per-folder and shared across all outputs in one EXTRACT batch.
- **Auto-generate report after extraction** checkbox in Section 2.
  When ON, EXTRACT also runs the configured PDF / DOCX report
  generators with the same batch counter as the xlsx. When OFF, only
  the xlsx is written (today's behaviour).
- **Report Options** button in the action bar (replaces the former
  EXPORT REPORT button). Opens the same `ReportOptionsDialog`; the
  selected format + sections are persisted to the config file on OK.
- **`~/.edf_collector/config.json`** persistence for GUI state and
  report options. Atomic write (temp + fsync + `os.replace`),
  `0o600` permissions, silent fallback to defaults when the file is
  missing or malformed. Deleting the file resets state cleanly.
- **Amalgamate toggle** now surfaces as a third nested checkbox in
  Section 3, enabled only when both *Drop duplicates found across
  sources* and *Record dropped duplicates on side sheet* are ON.
  Default OFF (matches the `export_to_excel` default).
- **Three-state EXTRACT button**: `EXTRACT TO EXCEL` → `Cancel`
  (navy) → `Cancelling...` (grey) → `EXTRACT TO EXCEL`. The separate
  Cancel button is gone; clicks on the running button call
  `_cancel`, which flips the button to `Cancelling...` and disables
  further clicks until `_finish` resets it to Idle.

### Changed — labels

- "Filter duplicate records (same date & amount)" → "Drop
  duplicates found across sources".
- "Save duplicates to separate worksheet" → "Record dropped
  duplicates on side sheet (Duplicate Entries)".
- "Save filtered-out records to worksheet" → "Keep filtered-out
  records on side sheet (Filtered (Below Min))" (relocated as an
  indented child of the filter-below row).
- "Output filename:" row moved from Section 2 to Section 1, beside
  the new Output Folder picker.

### Removed — dead code

- `App.export_report` and `App._export_legacy` deleted
  (~270 LOC). The three-state button + auto-generate flow removes
  any call site that previously reached them.

### Tests

- `test_config_persistence.py` (7) — round-trip, missing/malformed
  file, atomic write, permissions, report_options persistence.
- `test_output_folder_var.py` (4) — App declares new tk vars.
- `test_sequential_naming.py` (7) — empty folder, increment, shared
  batch counter, per-day reset, non-numeric suffix ignored.
- `test_output_folder_picker.py` (4) — label exists, var set/get,
  empty default.
- `test_ui_section2_section3.py` (14) — relocated save_filtered,
  enable/disable chain, auto-gen checkbox, relabelled dedup labels,
  amalgamate toggle state wiring.
- `test_extract_button_state.py` (8) — three-state flip + buttons.
- `test_report_dialog_persist.py` (2) — OK persists, cancel no-op.
- `test_dead_code_removed.py` (2) — export_report/_export_legacy
  are gone.

### CI

- `tests/conftest.py` probes for a usable Tk display and skips the
  GUI test files via `collect_ignore` when none is found
  (headless Linux / macOS runners). The Windows-only failure on
  `test_save_config_file_permissions_0600` is skipped via
  `@pytest.mark.skipif(os.name == "nt", ...)` because `os.chmod`
  doesn't enforce Unix mode bits there.

---

## [Dev-branch review pass] (2026-06 → 2026-07)

Two audit passes landed on the `dev` branch. The June pass hardened
the public API surface and the test/gate contract; the July pass
resolved a cluster of correctness and contract regressions in the
report renderers and the dedup walker. The combined work lifted the
test count from 162 → 347 with no behavioural regressions to the
existing suite contract.

CI matrix green across all 9 legs (Python 3.10/3.11/3.12 ×
linux/macos/windows). Same four-step gate as the June round
(`ruff check`, `ruff format --check`, `mypy`, `pytest`) enforced
locally before every push.

### Added — features

- **`EvidenceEngine.process_pst_file(path)` and
  `process_ost_file(path)`** per-file wrappers round out the public
  source-processing API. Pre-fix, only `process_pdf_file` and
  `process_htm_file` existed; PST/OST ingestion was reachable only
  via `crawl_pst(folder)` which required a pre-opened `pypff.file()`.
  `process_ost_file` is an alias since `libpff-python` accepts both
  formats.
- **`amalgamate_duplicates` config toggle** (default `False`). When
  `True`, the dedup walker produces a single *hybrid* row per
  duplicate cluster instead of the most-complete row. Each
  per-column value on the hybrid row is the first populated value
  pulled from any sibling in completeness-descending order; `Source`
  is pinned to the completeness-winner's identity. Every
  non-surviving sibling still surfaces on the Duplicate Entries
  sheet ("never drop without recording" contract). Toggle `OFF`
  preserves the most-complete-row behaviour.
- **Dedup walker kept-set selector now ranks by completeness.**
  Pre-fix the dedup sort was `["_src_pri", "_sort"]` (`keep="first"`)
  so a sparser row from a higher-precedence source would beat a
  richer row from a lower-precedence source. Post-fix the sort is
  `["_completeness" (desc), "_src_pri" (asc), "_sort" (asc)]`.
  Helper columns are stripped before the writer so saved workbook
  geometry is unchanged.
- **`report_sections` config key** lets the GUI / programmatic
  caller select a subset of sections to render. Section titles and
  numbering are derived from `REPORT_SECTIONS` so the TOC and body
  always agree regardless of which sections a user selects.

### Added — tests

- `tests/test_audit_pass_1.py` — 34 regression tests pinning
  reading-pattern ordering, `detect_pdf_format`, `process_text`
  heuristic-fallback paths, `_detect_payment_patterns`,
  `_analyze_tariff_impact`, `_data_quality_report`,
  `process_pst/ost_file`, and `compute_dispute_flags` ordering
  invariants.
- `tests/test_report_version.py` — pins the package-version helper
  (`_get_package_version`): string return, `pyproject.toml` value,
  `0.1.0` fallback on read failure.
- `tests/test_dispatch_parity.py` — 7 structural tests asserting the
  PDF and DOCX dispatchers expose the same key set as
  `REPORT_SECTIONS`, and `RenderContext()` defaults to rendering
  every registry section.
- `tests/test_integration_pipeline.py` — 2 end-to-end tests that
  drive the bundled synthetic fixture PDF
  (`tests/fixtures/sample_bill.pdf`) through the full pipeline:
  extract → reportlab PDF + openpyxl XLSX. Fixture auto-regenerated
  when missing.
- `tests/fixtures/generate_bill_fixture.py` — deterministic KI-style
  EDF bill PDF generator using `reportlab`. Renders purely
  synthetic placeholder data (no real EDF account numbers, addresses,
  or amounts).
- `tests/fixtures/sample_bill.pdf` — committed; ~3.6 KB;
  `.gitignore` carrier exception `!tests/fixtures/*.pdf` keeps it.
- `tests/test_docx_critical_fixes.py` — 10 tests pinning the DOCX
  cover-page / glossary / OFGEM-carry-forward triple-bug fix.
- `tests/test_pdf_xml_injection.py` — 9 tests pinning the reportlab
  `Paragraph(...)` XML-injection escape at every user-data callsite.
- `tests/test_pdf_tablecell_xml.py` — 3 tests pinning the reportlab
  `Table(...)` cell escape against the evidence-index and appendix
  builders, using `pdfplumber.extract_tables()` for cell-boundary-
  preserving assertions.
- `tests/test_dedup_most_complete.py` — pinned the Spec 2 "most
  complete version of the information presented" sort contract.
- `tests/test_amalgamate_duplicates.py` — 3 tests pinning the
  hybrid-row contract (column-wise merge, dup-sheet completeness,
  toggle-OFF preserves the most-complete row).
- `tests/test_amalgamate_pass2.py` — 3 tests pinning the Pass-2
  anchor unification; the dedup walker's second pass now
  hybridizes via the same `anchor_to_dup_indices` map used by
  Pass-1 instead of dropping Pass-2 duplicates silently.
- `tests/test_nat_cluster_split.py` — 2 tests pinning the NaT-
  cluster-split fix; rows with an unparseable `Period To` no longer
  fall back to the parsed `Date` (which caused unrelated same-Amount
  events to collapse via NaT-as-equal in `duplicated`).
- `tests/test_dedup_helpers.py` — 17 unit tests on `_is_populated`,
  `_completeness_score`, `_amalgamate_cluster` (parametrised over
  truthy/falsy values, N/A markers, NaN-aware scoring).
- `tests/test_save_dups_toggle.py` — 3 tests pinning the
  `save_dups=True` (drop siblings into the Duplicate Entries sheet)
  vs `save_dups=False` (skip dedup entirely; user manually prunes
  in Excel with analysis sheets recomputing via live formulas).
- `tests/test_evidence_dup_marker.py` — 2 tests pinning the
  Duplicate Entries sheet's presence/absence per the `save_dups`
  toggle and the "Duplicate Entries" sheet name.
- `tests/test_dispute_flag_warnings.py` — 2 tests pinning the
  `compute_dispute_flags` silent-`pass` → `warnings.warn(...)`
  rewrite.

### Changed

- **`pip install -e .` is now feature-complete.**
  `libpff-python` (PST/OST ingestion) and `statsmodels`
  (Holt-Winters forecasting) are pulled in by the default install
  instead of sitting behind `[pst]` and `[statsmodels]` extras.
  Optional extras reduced to `[dev]` (test/lint/typecheck
  toolchain) and `[build]` (PyInstaller).
- **`extract_new_invoice_fields` and `extract_new_credit_fields`**
  account-number regex now match both EDF renderings: compact
  `A-NNNNNNNN` and grouped `NNN NNN NNN NNN`. Pre-fix, the spaced
  form was silently dropped and the `--acc-filter` could not match.
- **`edf_report._get_package_version`** reads the version from
  `pyproject.toml`. The cover page now displays the on-disk version
  rather than the stale `v0.1.0` literal that was hardcoded there.
- **`edf_report.generate_ombudsman_pdf`** no longer offers
  `appendix_filtered` as a candidate section that has no builder.
  Removed from `all_sections` to keep request → render honest.
- **`save_dups=False` now skips dedup entirely.** Pre-fix both arms
  of the `if config.get("save_dups", True)` block set
  `dup_df = df[is_dup].copy()` verbatim — the toggle was dead.
  Per the product spec ("never drop without being recorded"), the
  contract is: `save_dups=True` runs dedup, drops duplicates into
  the Duplicate Entries sheet, and the main report sheet carries
  only the kept row; `save_dups=False` skips dedup so every row
  stays in `df`, the analysis sheets recompute against the full
  set via their IFERROR/SUM/AVERAGEIFS formulas, and the user
  manually prunes in Excel.

### Fixed

- **DOCX cover-page labels were invisible.** Pre-fix
  `python-docx`'s `Cell.__eq__` does not compare across freshly-
  fetched proxies, so the existing `cell == row.cells[0]` check
  silently evaluated `False` for every column. Column-zero labels
  were never styled NAVY/bold — they were styled DARK_GREY regular.
  Fixed by switching to `enumerate(row.cells)` + `col_idx == 0`.
- **DOCX glossary header row was blank.** Pre-fix the glossary
  builder allocated rows for header + terms but never wrote the
  header cells (it started the term loop at index 1, leaving row 0
  empty). Fixed by writing `["Term", "Definition"]` into row 0
  before the iteration.
- **DOCX OFGEM section silently marked out-of-window quarters as
  `CAP DATA UNAVAILABLE`.** Pre-fix the DOCX runner only inspected
  the hard-coded `_load_ofgem_caps()` table; quarters beyond it
  were marked unavailable even though the PDF surfaces the
  `_LATEST_KNOWN` carry-forward sentinel. Fixed by porting the
  PDF carry-forward branch verbatim: `config` parameter,
  `_load_ofgem_caps(auto_carry=False)`, sentinel consumption, and
  the `COMPLIANT (CARRIED)` summary verdict.
- **CRITICAL — `edf_report.py` Paragraph XML-injection.** Nine
  `Paragraph(...)` callsites interpolated user-derived strings (PDF /
  PST / HTM source data, exec-summary period dates, evidence-index
  source labels, methodology config bullets, dispatcher exception
  text) into the f-string passed to `Paragraph(...)` *without* XML
  escaping. Reportlab's `Paragraph` interprets inline markup
  (`<b>`, `<i>`, `<font>`, `<br/>`) plus `&`/`<`/`>` as XML, so a
  malicious payload injects new tags or parse-fails the document.
  Pre-fix behaviour confirmed by
  `ValueError: Parse error: saw </b> instead of expected </para>`.
  Fixed by `xml_escape(...)` wrapping each untrusted segment.
  Defense-in-depth: `report_date` (a trusted `datetime.now()` value)
  is now also escape-wrapped so a future producer change cannot
  regress silently.
- **PDF `Table(...)` cells with `&` / `<` / `>` characters** now
  route through the same `xml_escape` helper at six user-data
  callsites (`Source`, `Invoice #`, `Entry Type`, `Reading`,
  `Period From`/`To`, `Units`, etc.) inside `create_appendix_full_
  evidence` and `create_evidence_index`. Reportlab Tables do not
  pass cells through the miniHTML parser, but the escaped entity
  form (`<bad>`) is cleaner to read in an audit-grade report
  than a literal `<bad>` token that a reviewer might mistake for
  markup.
- **`compute_dispute_flags` silently swallowed parse errors.** Five
  `except (ValueError, TypeError, KeyError): pass` clauses dropped
  the row whenever a missing key or unparseable string bit the
  heuristic. Fixed by routing each clause through a `warnings.warn`
  helper (`_flag_or_warn`) with the row index, flag name, and
  exception. The function still completes the run when a row
  unparses so the heuristic doesn't crash; a row that fails to
  evaluate now logs a `UserWarning` instead of vanishing.
- **`process_pdf_file` page-level exception was over-broad.**
  Pre-fix `except Exception as page_err` swallowed every per-page
  pdfplumber failure including unexpected runtime errors.
  Narrowed to `(pdfplumber.utils.exceptions.PdfminerException,
  ValueError, TypeError)` so PDF-syntax and text-coercion errors
  log + skip the page but unexpected errors propagate.
- **Dedup walker NaT-cluster merging.** Pre-fix `_dedup_date` fell
  back to the parsed `Date` when `Period To` was unparseable. For
  a no-period PDF row whose `Date` was also unparseable, both
  cluster keys collapsed to NaT and `duplicated(keep="first")`
  merged unrelated same-Amount rows via NaT-as-equal. Post-fix
  `_dedup_date` stays NaT for unparseable rows; Pass-1 routes NaT
  dedup dates through the no-period bucket, which views them as
  distinct unless their own (date, amount) overlaps a 60-day
  window.

### Tightened

- Pickle surface restricted via `_RestrictedUnpickler.find_class`
  whitelist. Pickle is used for cached engine state; the restricted
  unpicker blocks arbitrary-class instantiation so a hostile
  `--engine` pickle file cannot escalate.

### Test pyramid track

| Stage | Pass count | Δ |
| --- | --- | --- |
| Pre-audit baseline (2026-06) | 162 | — |
| Audit pass A (READING fix, pypff wrappers, dead-code cleanup) | 162 → 214 | +52 |
| Audit pass B (version literals, appendix_filtered removal) | 214 → 217 | +3 |
| Audit pass C (dispatcher parity tests) | 217 → 224 | +7 |
| Windows runner CI fix (cross-platform CI) | 224 | same count |
| Dev-branch review Round 1 (DOCX triple-bug) | 224 → 301 | +77 |
| Dev-branch review Round 2 (PDF XML-injection) | 301 → 310 | +9 |
| Dev-branch review Round 3 (reconciliation warnings) | 310 → 312 | +2 |
| Dev-branch review Round 4 (save_dups toggle + dup marker) | 312 → 317 | +5 |
| Dev-branch review Round 5 (most-complete selection) | 317 → 319 | +2 |
| Dev-branch review Round 6 (amalgamate hybrid) | 319 → 322 | +3 |
| Dev-branch review Round 7 (Pass-2 anchor unification, NaT split, helper unit tests) | 322 → 347 | +25 |

Net: **+185 tests across the audit work, 0 behavioural
regressions in the previous-suite contract.** Final gate is green
at 347 passed, 2 skipped.

### CI matrix results

- Test (Python 3.10, ubuntu-latest) — green
- Test (Python 3.11, ubuntu-latest) — green
- Test (Python 3.12, ubuntu-latest) — green
- Test (Python 3.10, windows-latest) — green
- Test (Python 3.11, windows-latest) — green
- Test (Python 3.12, windows-latest) — green
- Test (Python 3.10, macos-latest) — green
- Test (Python 3.11, macos-latest) — green
- Test (Python 3.12, macos-latest) — green

All passing — `ruff check`, `ruff format --check`, `mypy`, `pytest`.

### Verification gate (latest session)

- `ruff check .` ✓ (no findings)
- `ruff format --check .` ✓ (41 files, all formatted)
- `mypy .` ✓ (47 source files, no issues)
- `pytest` ✓ (347 passed, 2 skipped, 10 warnings, 5.40s)

## Project history

The project is in alpha (Development Status :: 3 - Alpha on PyPI
classifiers). The original authored iteration was for a personal
EDF billing dispute. Long-time self-hosted workflow with PST/OST
email archives, local PDF folders, and HTM account exports as
input sources.
