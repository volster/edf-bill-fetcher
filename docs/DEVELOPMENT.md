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
lint-imports
python -m bandit -c pyproject.toml -r edf_bill_fetcher
python -m pip_audit --ignore-vuln PYSEC-2026-1845 --ignore-vuln CVE-2026-137940
python -m pytest tests/test_excel_review.py
```

Choose tests for the behavior you change. Use `python -m ruff format <paths>` to
format edited Python files. Add `-n auto` to a pytest invocation to run across
all CPU cores with `pytest-xdist`; the suite has no shared ports, fixed file
paths or other cross-test state, so this is safe and considerably faster for a
large subset or the full suite. For the full suite with the same
coverage/reporting command as CI:

```console
python ci_pytest.py
```

That runner executes the suite once and preserves its exit code, JUnit and coverage
reports. See [coverage guidance](COVERAGE.md) for measurement details. CI runs on
Python 3.11 and 3.12 across Ubuntu, Windows and macOS; a local pass does not
establish results for the other platforms.

Useful pytest options are `-k expression` to select names, `-x` to stop on the first
failure, `--lf` to rerun previous failures and `-q` for shorter output. For example:

```console
python -m pytest tests/test_claim_reconciliation.py -q
python -m pytest -k "reconciliation" -x
```

### Pre-push hook

`.githooks/pre-push` runs the daily checks above (`ruff check`,
`ruff format --check`, `mypy`, `lint-imports`) plus bandit and pip-audit
against the whole repo before `git push` is allowed to leave your machine,
so a push CI would reject on those grounds is caught locally in seconds
instead of after a CI round trip. It does not run the test suite — the only
one of these slow enough to justify leaving out of every push — so still run
tests yourself for a substantive change. Enable it once per clone/worktree:

```console
git config core.hooksPath .githooks
```

Skip it deliberately for one push with `git push --no-verify`.

The hook checks your own venv's already-installed dependencies, not a fresh
install from `.github/ci-constraints.txt` — it can still miss a tool that is
pinned or upgraded only in CI's install step and not in yours (this is
exactly how setuptools's CVE reached CI once: locally upgraded by hand,
never reinstalled through the pinned command CI actually runs). After
changing a version in `.github/ci-constraints.txt` or a CI-pinned tool,
reinstall locally the same way CI does before trusting a local check again:

```console
python -m pip install -c .github/ci-constraints.txt -e ".[dev,msg,web]"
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

### Architecture boundaries (import-linter)

`[tool.importlinter]` in `pyproject.toml` enforces two import-direction
contracts with `lint-imports`: `domain/` never imports anything else in the
package (it is a pure leaf of value types like `domain/money.py`), and
`domain/`, `processors/` and `application/` never import `ui/` or `web/` (the
business logic never depends on a presentation layer). The wider import graph
is not a strict set of layers — the CLI's composition root (`io/cli.py`)
reaches into `ui/`/`web/` with lazy, in-function imports to launch the GUI or
browser app on demand, and a few narrower spots are pre-existing debt — so the
contracts are deliberately scoped to the two boundaries that hold today and
matter most, rather than a sweeping layers contract requiring an unrelated
refactor to pass. A genuine new violation of either contract is a real design
question, not something to silence by adding to `ignore_imports`.

### Security and dependency scanning (bandit, pip-audit)

CI's security job runs `bandit` (common misuse patterns: shell injection,
unsafe deserialization, hardcoded credentials) and `pip-audit` (known CVEs in
installed dependencies) alongside gitleaks; the [pre-push hook](#pre-push-hook)
runs both too. Run either locally with
`python -m bandit -c pyproject.toml -r edf_bill_fetcher` or
`python -m pip_audit`. `[tool.bandit]` in `pyproject.toml` documents, per
rule ID, why each project-wide skip is a reviewed false positive rather than
a silenced real finding (for example: every `subprocess` call in this
codebase uses a fixed argv list with no shell); a one-off false positive gets
an inline `# nosec <rule>` with a reason instead. `pip-audit` is run with
`--ignore-vuln PYSEC-2026-1845 --ignore-vuln CVE-2026-137940`. The first is
pytest's known CVE: the fix is pytest 9.0.3, a major jump (this project pins
`<8`) that needs its own dedicated upgrade and suite-wide verification, not a
reactive bump here; remove that ignore once pytest is upgraded, not before.
The second is Pillow's known CVE (an `ImageMath` integer overflow on crafted
mode-I TIFFs): Pillow is only a transitive dependency here, pulled in by
`pdfplumber`/`reportlab`, and this codebase never calls `PIL.ImageMath`
directly; the fix is merged upstream but not yet in a released Pillow version.
Remove that ignore once a Pillow release containing the fix ships, not
before.

### Property-based tests (Hypothesis)

A handful of pure, input-shaped functions — `domain/money.py`'s `parse_money`
is the first, in `tests/test_money_properties.py` — have Hypothesis tests
alongside their example-based ones. Reach for Hypothesis when a function's
contract is better stated as an invariant across its whole input space (never
raises, round-trips, is always quantized to a fixed precision) than as a list
of specific values; it is well suited to the regex- and text-parsing code
that reads OCR'd or hand-typed bill text, where handwritten examples rarely
anticipate the input that actually breaks something. `tests/conftest.py`
disables Hypothesis's per-example deadline for the whole suite, since a
loaded CI runner or dev machine measures its own noise under a wall-clock
deadline, not a regression in the code under test.

### Mutation testing (mutmut)

100% coverage on the critical integrity contracts (see the
[coverage policy](COVERAGE.md)) proves every line *ran* during the suite, not
that a test would actually fail if the logic were wrong. `[tool.mutmut]` in
`pyproject.toml` scopes a mutation-testing campaign to exactly that file
list, with `pytest_add_cli_args_test_selection` limited to the tests that
import one of them (found by grepping imports, not guessed), so a campaign
doesn't have to run the full multi-thousand-test suite per mutant. Run it
with:

```console
.venv\Scripts\mutmut.exe run --max-children 8
mutmut results
mutmut show <id>
```

Invoke the `mutmut.exe` console script directly, not `python -m mutmut`:
Windows' multiprocessing "spawn" start method cannot reconstruct
`sys.modules['__main__']` when Python was started with `-m`, and crashes
every worker with `AttributeError: Can't get attribute
'_init_mutant_generation_worker' on <module '__main__' (built-in)>` — a
platform bug in how `-m` interacts with `spawn`, not a mutmut or project
problem. That fix is independent of `--max-children`: pick a worker count
to match your machine's cores (8 above assumes a common 8-core/16-thread
desktop; raise or lower it to match yours) rather than leaving it at 1,
which only serializes the run onto a single core for no safety reason. A
full campaign takes a while even scoped this way (mutant generation and
the coverage-instrumented baseline test pass alone can run several
minutes, and are not sped up by `--max-children`); treat it as a periodic
manual audit of the critical-file test suite's real sensitivity, not a
per-push or per-PR CI gate.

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
