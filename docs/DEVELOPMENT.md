# Development

[Documentation index](README.md) · [Architecture](ARCHITECTURE.md) · [CI troubleshooting](CI.md)

## Set up once

Follow [source setup](BUILDING.md) and use `bootstrap.py develop --install-system`
to reuse or create the project Conda environment (or `.venv` if Conda is absent),
install constrained `[dev,build,msg]` dependencies and check native prerequisites.
Use `--conda-env NAME` for a custom project environment or `--venv .venv` to force venv.

Commands below use `python` to mean that environment's interpreter. For Conda,
run `conda activate edf-bill-fetcher` first or prefix commands with
`conda run --no-capture-output -n edf-bill-fetcher`. For venv without activation,
use `.venv/bin/python` on macOS/Linux or `.\.venv\Scripts\python.exe` on Windows.

## Daily checks

```console
python -m ruff check .
python -m ruff format --check .
python -m mypy .
python -m pytest tests/test_excel_review.py
```

Choose tests for the behavior you change. Use `python -m ruff format <paths>` to
format edited Python files. For the full suite with the same coverage/reporting
command as CI:

```console
python ci_pytest.py
```

That runner executes the suite once and preserves its exit code, JUnit and coverage
reports. See [coverage guidance](COVERAGE.md) for measurement details. CI runs on
Python 3.11, 3.12 and 3.13 across Ubuntu, Windows and macOS; a local pass does not
establish results for the other platforms.

Useful pytest options are `-k expression` to select names, `-x` to stop on the first
failure, `--lf` to rerun previous failures and `-q` for shorter output. For example:

```console
python -m pytest tests/test_claim_reconciliation.py -q
python -m pytest -k "reconciliation" -x
```

### GUI and native checks

Tests automatically select Qt's offscreen platform on headless Linux. CI sets
`QT_QPA_PLATFORM=offscreen` on every OS. For an interactive Linux desktop check,
select the desktop's platform, such as `QT_QPA_PLATFORM=xcb`, instead. Normal
app startup does not force the test platform. Tk and Xvfb are not prerequisites.

Use `python ci_runtime.py` for the workspace startup preflight and
`python main.py --doctor` for installed capabilities. Worker, cancellation,
shutdown and layout changes also need a real desktop check. Frozen application
changes need the [native build checks](BUILDING.md#build-for-this-computer);
source tests alone do not exercise bundled dependencies.

## Where to make a change

| Change | Main areas and useful regression examples |
| --- | --- |
| PDF/email extraction | `collectors/`, `io/adapters/`, `processors/`; `test_integration_pipeline.py`, `test_extraction_recovery.py`. |
| Financial interpretation or deduplication | Preparation/analysis services and processors; `test_financial_contracts.py`, `test_review_financial_2026.py`. |
| Saved results and rerendering | `domain/`, `io/persistence/`, `models/report_view.py`; `test_result_snapshot.py`, `test_saved_result_validation.py`, `test_saved_result_rendering.py`. |
| Corrections or review drafts | `application/record_review.py`, `review_session.py`, `io/review_workbook.py`, Qt review widgets; `test_excel_review.py`, `test_native_review.py`, `test_native_review_ui.py`. |
| Claims and complaint packs | `processors/claim_reconciliation.py`, `io/claim_workbook.py`, `application/complaint_pack.py`; `test_claim_reconciliation.py`, `test_claim_outputs.py`, `test_claim_ui.py`. |
| Desktop behavior | `ui/qt_app.py` and related Qt modules; `test_qt_desktop.py`, `test_review_gui_2026.py`. |
| In-app Help | `helpers/docs.py` (`HELP_TOPICS`), `ui/qt_help.py`; `test_qt_desktop.py::test_help_*`. |
| Browser accounts, workspace access or catalogue migrations | `web/accounts.py`, `web/storage.py`, `web/migrations/`, `web/api.py`, `frontend/src/accounts.tsx`; `test_web_accounts.py`, `test_web_migration_boundaries.py`, `frontend/tests/accounts.spec.ts`. |
| Output presentation | `io/writers/`, `io/reporters/`, shared table models; `test_output_usability.py`, `test_dispatch_parity.py`. |

Test filenames in the table are under `tests/`. Read the
[architecture contracts](ARCHITECTURE.md) before changing shared calculations or
persistence. Use synthetic evidence: private bills, account exports and complaint
positions must not enter repository fixtures.

### Add an analysis or output section

1. Define the analytical result and compute it through the preparation/analysis
   services. Keep financial calculations out of renderers.
2. Store it in the accepted snapshot and expose it through `ReportView`. Define
   missing/insufficient-data behavior and compatibility with older saved results.
3. For an Excel view, follow a nearby writer's actual signature and wire it into
   `io/writers/export.py`. Re-export a new public writer through
   `io/writers/__init__.py` when needed.
4. For a document section, add its key/title to
   `models/report_sections.py` and wire all three PDF, DOCX and HTML dispatchers.
   The Qt report selector reads this registry.
5. Verify independently calculated expected values, persistence round trips and
   consistent rendering across formats. Extend dispatch-parity checks where
   appropriate. Rerender a saved result with calculation functions disabled to
   prove that formatting does not silently recompute it.

Legacy generator entry points still capture/analyse data and delegate to the
shared pipeline. New features should work through the accepted result. The old
root `edf_collector.py` and `edf_report*.py` modules have been removed; canonical
imports live under `edf_bill_fetcher`. Some processors still use the historical
`writers` helper facade. Avoid adding renderer dependencies to analysis code.

### Add a review input

Use the shared validation/audit contract for native and Excel edits. Preserve
original observations, stable IDs and evidence bindings. Changed evidence must
invalidate dependent decisions rather than quietly retain their old approval.
Exercise both import paths, missing/invalid inputs, draft recovery and repeated
review rounds. A reviewed pack is a new accepted result; it must not overwrite
the input pack.

### Write a useful regression

Reproduce the defect at its public boundary with a small synthetic example and
an expected result derived independently of the implementation. For monetary
changes, show the arithmetic. Include a plausible neighboring case that should
behave differently, such as a repeated balance versus a new transaction.

Use temporary files for I/O and mock external boundaries where needed. For GUI
tests, inspect user-visible state and behavior. Call counts are useful only when
the count itself is the contract, such as preventing duplicate publication.
Preserve failure and cancellation evidence, source hashes and filename mappings.
Read/write JSON and other UTF-8 artifacts with an explicit encoding; Windows'
default encoding can differ from Linux/macOS.

## Reproduce and document a defect

For a bug report, capture the source revision and environment, the input shape,
the observed result, and the independently expected result. A useful financial
regression might say “£120 charge − £30 credit − £50 payment = £40 movement;
the £200 printed balance is a separate observation.” Do not derive the expected
answer by calling the same helper you are testing.

Use source links and page ranges to decide whether a defect is extraction,
interpretation, preparation, analysis or presentation. Fixing the HTML label will
not correct a misclassified transaction in the accepted model. A parser fix also
needs a new extraction before it can change a user's old accepted result.

### Synthetic fixtures

Keep real dispute material outside the repository. Build the smallest synthetic
PDF/message/DataFrame that exhibits the layout or relationship. Retain the
important trigger: spacing, page breaks, missing text, repeated demands or account
identity, for example. Use fictional account/invoice references and inspect the
fixture's visible text and metadata before committing it.

[`tests/fixtures/generate_bill_fixture.py`](../tests/fixtures/generate_bill_fixture.py)
creates the simple bill fixture used by the pipeline tests. OCR, merged-document,
review and claim regressions have more specialized fixtures in their test files;
follow the nearest example instead of changing a global sample for every case.
If a new binary fixture is needed, include its synthetic generator or a clear
construction explanation so a future maintainer can reproduce it.

### A change-specific validation record

| Change | Useful evidence beyond a green aggregate percentage |
| --- | --- |
| Parser/identity | Extracted scalar fields, original page/occurrence references and a neighboring document that must remain distinct. |
| Money/claims | Hand-calculated values, unknown/zero/sign cases, overlapping history and actual credit capacity. |
| Review/persistence | Equivalent Excel/native edits, unchanged baseline bytes, stale-decision rejection and a second review round. |
| Renderer | Matching accepted values across formats, unavailable labels, real links and preservation after injected failure. |
| Environment/bootstrap | Selection/creation/failure tests; a live check in each available environment, clearly distinguished from simulated Conda/Windows cases. |
| Documentation | Resolve links/anchors, check flags against help/source and execute changed examples with synthetic inputs where meaningful. |

Record what ran, its revision and any limits. Routine doc-only edits do not need
another full application suite. A GUI screenshot does not establish cancellation
cleanup, and a source run does not establish frozen native-library inclusion.

## Style and type checking

`pyproject.toml` is the source of truth for Ruff, mypy and pytest settings. Ruff
checks style, imports, docstrings and additional correctness rules; tests have
specified per-file exceptions. Do not copy a partial rule list into a new config.

Prefer complete annotations for new functions. Mypy checks untyped function
bodies and rejects partially annotated signatures (`check_untyped_defs` and
`disallow_incomplete_defs` are enabled). Fully unannotated definitions are still
allowed by the current configuration; they do not fail merely for lacking types.
If you annotate a test, include its fixture parameters and return type.

Coverage is a useful gap detector, not proof of correctness. Do not lower the
95% overall gate, weaken the critical integrity checks or add exclusions to make
a failing change pass. See the
[coverage policy](COVERAGE.md#coverage-exclusions).

## Browser and database changes

Install the Python `[dev,msg,web]` extras and follow [browser setup](WEB_UI.md)
for the frontend toolchain. When API contracts change, regenerate the committed
client types with `npm run generate --prefix frontend`, then run
`npm run build --prefix frontend`. Browser workflows run through
`npm test --prefix frontend`; Playwright manages the synthetic test server.
See [CI](CI.md) for the browser installation commands and platform checks.

Account and permission contracts run against SQLite by default:

```console
python -m pytest tests/test_web_accounts.py tests/test_web_migration_boundaries.py
```

To exercise PostgreSQL too, set `EDF_TEST_DATABASE_URL` to a dedicated test
database URL using the `postgresql+psycopg://` scheme. The account fixture creates
an isolated `edf_test_*` schema per test and drops it afterward; its database user
must be allowed to create schemas. Use a test database rather than an operational
catalogue. Without this variable, PostgreSQL-specific cases are reported as skips.
`EDF_DATABASE_URL` configures the application itself and does not opt tests into
the PostgreSQL contracts.

Changes to roles must cover both successful operations and denied requests,
including existing sessions, queued jobs, source files and generated downloads.
Migration changes must preserve existing identities, evidence references and
review revisions. Update [administration](WEB_ADMINISTRATION.md) alongside any
change to setup, recovery, sharing, storage or upgrade behavior.
For changes affecting large folders, ZIP discovery or concurrent uploaders, also
run the opt-in [HTTP stress check](WEB_RELIABILITY.md#repeatable-http-stress-check).

## Documentation and delivery

Update the guide that owns the changed behavior. User instructions belong in
[the user guides](README.md#using-the-app), implementation contracts in
[architecture](ARCHITECTURE.md), and setup/build commands in [building](BUILDING.md).
Keep the root README readable while retaining enough detail to choose a workflow;
link full reference material from it. Record notable product changes in
[CHANGELOG.md](../CHANGELOG.md); historical checks must be labelled as historical.

The app's **Help** menu renders the README and the "Using the app" guides
in-app, from `HELP_TOPICS` in `helpers/docs.py`; it reads them directly from
the source tree, and `ci_build.py` bundles the same files, listed there, for a
packaged build. Adding, removing or renaming one of those guides needs no
other change to ship it in the app; a guide not listed there is not shown.

Use a commit subject that describes the concrete change. Existing history uses
both plain subjects and prefixes such as `fix:`, `feat:` and `docs:`; no commit
prefix is enforced by the project tooling.

CI is configured for pushes and pull requests targeting the branches listed in
[ci.yml](../.github/workflows/ci.yml), and is reusable for releases. Its aggregate
validation requires all nine native matrix legs, three browser engines, both
container architectures and PostgreSQL contracts to pass. Automatic executable
builds use the validated revision; manually dispatched builds remain labelled
`manual-unvalidated`. Tagged releases validate the tagged revision before building
and publishing it. See [CI](CI.md) for diagnostics and provenance.

Workflow changes need review of the dependency graph, including whether a failing
matrix leg blocks publication. Record actual local and remote checks separately;
YAML validation alone does not establish that a packaged app runs.
