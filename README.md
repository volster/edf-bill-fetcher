# EDF Evidence Collector

[![CI](https://github.com/volster/edf-bill-fetcher/actions/workflows/ci.yml/badge.svg?branch=how-its-going)](https://github.com/volster/edf-bill-fetcher/actions/workflows/ci.yml)
[![Latest release](https://img.shields.io/github/v/release/volster/edf-bill-fetcher)](https://github.com/volster/edf-bill-fetcher/releases)
[![Licence: MIT](https://img.shields.io/github/license/volster/edf-bill-fetcher)](LICENSE)

Turn a folder of EDF bills and emails into an organised evidence pack you can
check, correct and use to prepare a billing complaint.

The app brings together invoices, payments, meter readings and account history.
You can compare records with their original PDFs, trace revised bills and credits,
and review the figures in the desktop app, a browser workspace, or Excel. When you
make corrections, it creates a new pack and keeps a record of what changed.

Three interfaces — the **desktop app**, a **browser workspace** (source or Docker),
and the **command line** — call the same Python analysis and review services, so a
saved analysis, review workbook or complete evidence pack carries over between them.

## What you can do

- **Gather the evidence:** import PDF bills, Outlook PST/OST archives, EML/MSG
  emails and EDF account-history exports. Scanned PDF pages use local OCR. In the
  browser workspace, add a whole collection — files, folders and ZIPs together —
  over resumable uploads that verify the original bytes.
- **Understand the account:** follow balances, payments, readings and bill
  revisions, with missing information and possible billing problems highlighted.
- **Check and correct it:** inspect original pages, fix extracted values or exclude
  records, and carry your reasons into the next version of the pack. The browser
  workspace adds undo/redo over saved draft changes.
- **Prepare a complaint:** record disputed charges, reconcile overlapping claims
  and credits, and produce a focused complaint draft with supporting originals.
- **Keep using Excel:** download the editable workbook, make corrections in its
  review tables, and regenerate the pack from the amended file.
- **Choose your outputs:** an Excel workbook for review, plus HTML, PDF and Word
  reports for reading and sharing, with verified source copies.
- **Share it on your network:** host the browser workspace for someone else to use
  from their own browser, with private per-user workspaces and owner/editor/viewer
  sharing.

Processing happens on your computer or the machine hosting the browser workspace;
no EDF login or cloud service is needed. The app was built for a personal EDF
dispute and understands the EDF document layouts covered by its parsers. Check
findings against the originals: a flagged charge or proposed reduction is not a
confirmed entitlement to a refund.

## Get the app

### Download a desktop build

Open [Releases](https://github.com/volster/edf-bill-fetcher/releases) and download
the zip for your computer from the latest release. No GitHub sign-in is needed.

| Your computer | What to open after extracting the download |
| --- | --- |
| Windows | `EDF_Evidence_Collector.exe` |
| Mac with Apple silicon | `EDF_Evidence_Collector.app` — follow the [first-launch instructions](docs/MACOS.md) |
| Linux | `EDF_Evidence_Collector` |

These builds include the OCR engine and English language data. You do not need
Python. The Mac build is ad-hoc signed and needs a one-time **Open Anyway**
approval; it is not Apple-notarized. Prebuilt downloads are desktop-only; use
Docker or a source checkout for the browser workspace (below).

For a newer build than the latest release, [run from source](#run-from-source)
below.

### Docker quick start (browser workspace)

Install **Git** and **Docker with Docker Compose**. Docker Desktop includes
Compose on Windows and macOS. Then run:

```console
git clone --branch how-its-going https://github.com/volster/edf-bill-fetcher.git
cd edf-bill-fetcher
docker compose up --build -d
```

Open **<http://127.0.0.1:8000>** and sign in with **`admin` / `admin`**. If
something else on your machine already uses port 8000, Compose automatically
publishes on the next free one instead (up to 8020) — check with
`docker compose port app 8000`, or set `EDF_WEB_PORT` in a `.env` file to pin
an exact port. The first screen asks you to choose your own account credentials before opening
any evidence. There is no minimum password length. Complete setup locally before
enabling network access. Existing installations keep their existing accounts.

Docker starts **PostgreSQL 17** automatically alongside the app. Account setup,
sharing and daily use happen in the browser; no account-creation command is
required. Later launches only need `docker compose up -d`.

The image includes the compiled browser interface, Python dependencies, Outlook
readers and Tesseract with English OCR data. The first build downloads and
installs these dependencies; the host does not need Python or Node.

Useful commands:

```console
docker compose logs -f app
docker compose stop
docker compose up -d
```

Evidence files live in the **`evidence-data` volume**; accounts, memberships,
run metadata and saved drafts live in PostgreSQL's **`database-data` volume**.
Replacing containers preserves these volumes. Back up both before updates;
`docker compose down --volumes` removes both. See the
[database and backup guide](docs/WEB_ADMINISTRATION.md#backup-and-restore).

**Prebuilt image, no clone required:** from each tagged release onward, a
multi-arch image is also published to GHCR. It bundles its own PostgreSQL
internally when no external database is configured, so a single `docker run`
is a fully self-contained install — no Compose, no separate database
container:

```console
docker run -d -p 8000:8000 -v edf-data:/data ghcr.io/volster/edf-bill-fetcher:latest
```

Compose (above) still runs PostgreSQL as its own container instead — point
it at an existing PostgreSQL server, back it up independently, or share it
across multiple app instances.

### Run from source

Install Git and either Conda or **64-bit Python 3.11**, then clone the working branch:

```console
git clone --branch how-its-going https://github.com/volster/edf-bill-fetcher.git
cd edf-bill-fetcher
```

**With Conda:** open a Conda-enabled terminal (such as an Anaconda or Miniforge
prompt) and run:

```console
python bootstrap.py run --install-system
```

**Without Conda:** use `py -3.11 bootstrap.py run --install-system` on Windows,
or `python3.11 bootstrap.py run --install-system` on macOS/Debian/Ubuntu.

The bootstrapper first looks for Conda. If found, it reuses the named
`edf-bill-fetcher` environment or creates it with Python 3.11. Otherwise, it
reuses or creates `.venv` in the checkout. It then installs the app, checks native
capabilities including OCR, and launches it. It does not install the app into
Conda's `base` environment. Native package installation may request administrator
access.

Use `--conda-env NAME` for an existing project environment with another name, or
`--venv .venv` to explicitly select venv. **`--check` only checks** the selected
existing environment. See the [setup and build guide](docs/BUILDING.md) for
platform prerequisites and troubleshooting.

After setup, activate the selected environment and use `python main.py` or
`edf-collector` normally. With the default Conda environment:

```console
conda activate edf-bill-fetcher
python main.py
```

With venv, activation is optional: run `.\.venv\Scripts\python.exe main.py` on
Windows or `.venv/bin/python main.py` on macOS/Linux.

**Prefer a manual install?** In your chosen Python 3.11–3.12 environment:

```console
python -m pip install -c .github/ci-constraints.txt -e ".[msg]"
python main.py --doctor
python main.py
```

Install the [native prerequisites](docs/BUILDING.md#native-prerequisites) first.
Pip installs the Python libraries, including Qt and PDF readers, but does not
install Tesseract or its English data. The bootstrapper automates environment
setup and checks; it is not required to launch the app.

#### Adding the browser workspace to a source checkout

The browser workspace needs the `web` extra and a one-time frontend build. Install
**Node 24** alongside the Python 3.11–3.12 environment above, then from that
activated environment:

```console
python -m pip install -c .github/ci-constraints.txt -e ".[web,msg]"
npm ci --prefix frontend
npm run build --prefix frontend
edf-web --data web-data
```

Open the address printed in the terminal (also `http://127.0.0.1:8000` by
default), and sign in with `admin` / `admin` on a new installation to complete
account setup. Later launches only need `edf-web --data web-data` from the
same environment. `python main.py --web` accepts the same server options.

Set `EDF_DATABASE_URL` to connect a source installation to PostgreSQL. Without
it, the app keeps a local SQLite database with the same account, workspace and
review features. Existing SQLite catalogues upgrade automatically. See
[database configuration and upgrades](docs/WEB_ADMINISTRATION.md#database-configuration).

Node is needed to build the frontend, rather than for subsequent launches.

### Let someone else use it on your network

Only the host machine needs the app and processing dependencies. Another person
opens its address in a browser and signs in.

**With Docker:** create a `.env` file beside `compose.yaml` containing:

```dotenv
EDF_WEB_BIND_ADDRESS=0.0.0.0
EDF_WEB_PORT=8000
```

Run `docker compose up -d` again to apply the settings.

**From source:** start the server with:

```console
edf-web --data web-data --host 0.0.0.0 --port 8000
```

On the other computer, open the host's LAN address, for example
**`http://192.168.1.20:8000`**. Use your host's actual address and allow the chosen
port through its firewall. `127.0.0.1` always refers to the computer you are using.

Accounts have private workspaces. A server administrator creates accounts in
**User administration**; owners share workspaces with existing accounts from
**Workspaces & sharing**, choosing **Owner**, **Editor** or **Viewer** access.
Users switch between their own and shared workspaces in the sidebar. Server
administrator status does not grant access to other users' evidence. See
[accounts and permissions](docs/WEB_ADMINISTRATION.md#accounts-and-workspace-permissions).
The [hosting guide](docs/WEB_UI.md) covers configured server folders, read-only
Docker mounts, HTTPS proxies and secure cookies.

## Supported evidence

| Source | What the app looks for |
| --- | --- |
| PDF bills and credit notes | Older EDF layouts, T-series and newer KI/KCR layouts; invoice dates, periods, charges, balances, readings and tariff information where present. |
| Merged and scanned PDFs | Separate invoice records with original page references; local English OCR for pages lacking useful text. |
| PST/OST archives | Relevant email bodies and supported PDF attachments, with archive occurrence information. |
| EML/MSG files | Individual email messages and supported attachments; MSG support is included by the bootstrapper. |
| MyAccount history | HTM/HTML exports and supported printed PDF histories of charges, payments and balances. |
| EDF SAP exports | Supported contract-history, meter-reading and financial-transaction PDF dumps, with reconciliation against invoice evidence. |
| ZIPs and folder trees (browser workspace) | Automatic inspection of their contents, preserving source and archive-member provenance. |
| Saved analyses and review workbooks | Explicit import or regeneration through their own workflows. |

Sources can be combined. Duplicate handling uses account/meter identity and
supporting document or transaction relationships; matching dates and amounts
alone do not prove a duplicate. Source occurrences remain available for review.
Unreadable messages, unsupported layouts and incomplete extraction are reported
as gaps rather than assumed to contain no relevant evidence. In the browser
workspace, unknown files stay visible in the inventory; previous output folders
are skipped, and ZIPs containing `result.json` need an explicit import choice so
their reports are not counted as new bills.

## Your first evidence pack

**In the desktop app:**

1. Open **Build evidence pack** and choose your PDF folder, email sources or
   account-history file. You can combine sources in one run.
2. Choose where to save it. Keep **Include original source files** selected so
   the pack can link records back to the evidence. Use **Report settings…** if
   you also want HTML, PDF or Word reports.
3. Click **Create evidence pack**. When it finishes, read any review notes and
   open the workbook's **Start here** sheet for the overview and priorities.
4. Check flagged records against their originals in **Review evidence**, or
   edit the workbook's **Review & Corrections** sheet. Create a reviewed pack
   to apply your changes and regenerate the outputs.

Keep the whole output folder together, including `result.json` and
`evidence_files/`. Each desktop run gets a new folder, so earlier packs remain
available. The [user guide](docs/USER_GUIDE.md) walks through both review routes.

Every control has a tooltip, and **Help** in the menu bar (or <kbd>F1</kbd>)
opens these same guides inside the app, so you can check them without a
network connection.

**In the browser workspace:**

1. Sign in, select the workspace you want to use, and open **Build a pack**. Give the pack a name. Owners and editors can create packs; viewers can read and download them.
2. Leave **All evidence · detect automatically** selected. Choose files or ZIPs,
   or switch **Upload selection** to a folder and its subfolders. Click
   **Upload and add**; repeat for any other sources.
3. Choose **Inspect everything**. Review the inventory, including unsupported
   files and anything needing an explicit import choice. Acknowledge unprocessed
   files before continuing with the recognised originals.
4. Choose analysis settings and report formats as needed, then click
   **Create evidence pack**. Progress continues on the server if you leave the
   page; reopen the run from **Runs & evidence**.
5. Check the run status and review notes. Open a record beside its original PDF,
   correct or exclude it with a reason, and choose **Apply to draft**.
6. Use **Preview changes**, then **Create reviewed pack** to publish a new
   version. Download the complete pack from **Outputs**.

Applying an edit saves a draft. The accepted totals stay pinned until you preview
or publish your changes. Earlier runs remain available, and stale edits from
another tab are rejected. If an upload is interrupted, select the same originals
and choose **Resume pending upload** in the same browser tab. Changed or
incomplete selections are rejected. Current limits include **100,000 files per
upload collection** and **64 GiB per uploaded file**; ZIP expansion has separate
size and nesting limits. See the
[upload and archive guide](docs/WEB_UI.md#add-everything-then-inspect) for details.

## Review, correct and regenerate

| In the app (desktop or browser) | In Excel |
| --- | --- |
| Open a run in **Review evidence** / **Runs & evidence** and compare a record with its original page. | Open the main workbook and follow **Start here** and **Workbook guide**. |
| Choose **Edit selected record**, correct fields or exclude the record, and record a reason. | Edit pale green inputs in **Review & Corrections**, keeping row IDs and reference fields intact. |
| Use **Preview changes**, then **Create reviewed pack**. | Save the amended workbook, select it in **Generate reports** (desktop) or **Regenerate amended Excel workbook** (browser), and create a new pack. |

Both routes retain original observations and record your changes. Editing an
Excel summary or Word report alone does not update the saved analysis. Opening
an old `result.json` preserves its accepted calculations; re-extract the originals
to apply parser improvements. See the [full review workflow](docs/USER_GUIDE.md).

For a disputed rebill, use **Bill revisions** to inspect replacements and credits,
then **Dispute ledger → Reconcile claims…** to consolidate your proposed challenge.
Individual revised invoices can repeat the same demand. The app keeps requested
reductions separate from observed account balances and withholds a combined claim
while overlaps or credit allocations remain unresolved. The
[claim guide](docs/REBILLING_LEDGER.md) explains the review fields and complaint draft.

## What you get

Each extraction pack includes a workbook and saved analysis. Selected reports and
source copies sit alongside them:

| Output | Use it for |
| --- | --- |
| Main Excel workbook | Overview, review priorities, editable corrections, evidence, payment/readings analysis and dispute schedules. |
| HTML / PDF / Word reports | Reading or sharing selected findings, timelines, methodology and evidence references. HTML works offline. |
| `result.json` | Reopening the accepted analysis with its settings, valuation date, source identities and calculations. |
| `run.json` | Checking completion, review requirements, failures and the artifacts produced. |
| `evidence_files/`, manifest and Word index | Following records to saved originals, including original filenames, page ranges and hashes where available. |
| Optional complaint folder and ZIP | A focused draft in three formats, reference claim schedule and relevant verified source files, generated during claim review. |

The workbook also includes conditional SAP reconciliation and analytical views
for billing anomalies, tariff comparisons, back-billing, data quality and
forecasts. Some require enough compatible observations; missing evidence stays
explicit. The [output guide](docs/OUTPUTS.md) explains the sheets and financial
meanings in detail.

Source copies are linked rather than embedded in Excel. Keep the whole pack and
any earlier packs it references. Excluding a record is **not PDF redaction**:
shared PDFs remain whole and saved analysis retains the original observations.

For the browser workspace: for SQLite, stop the server and back up the entire
`web-data` directory; for PostgreSQL, back up the database and the evidence
directory together — see the
[backup procedure](docs/WEB_ADMINISTRATION.md#backup-and-restore). Queued jobs
and applied drafts persist across restarts. A running job becomes interrupted
and needs a fresh run; reconnecting to progress does not resume midway through
a PST scan.

## Automation and development

The command line can extract evidence, render saved analyses, import corrected
workbooks and compare record exports. For example, from your active environment:

```console
python main.py --extract --pdf-dir "bills" --output "evidence.xlsx"
python main.py --html-report -i "path/to/run/result.json" -o "report.html"
python main.py --review-workbook -i "amended.xlsx" -o "reviewed-packs"
python main.py --web --data web-data
```

Use the actual saved-result path printed after extraction. See the
[CLI guide](docs/CLI.md) for source options, output locations and help commands.

`python bootstrap.py develop` adds tests, lint/type checks and packaging tools to
the selected environment. `python bootstrap.py build` creates an executable for
the current OS; `python build_all.py` requests all three native builds through
GitHub. See [building](docs/BUILDING.md) and [development](docs/DEVELOPMENT.md).

The browser workspace's frontend uses React, TypeScript and Vite; FastAPI serves
it and calls the same shared Python application services as the desktop and CLI.
PostgreSQL stores server metadata in Docker; source installations can also use
local SQLite. Files hold the evidence, and separate worker processes handle
queued jobs. See [web development and checks](docs/WEB_UI.md#develop-and-verify)
for setup, generated API contracts, browser tests and the development server.

CI covers Python 3.11–3.12 on Windows, macOS and Linux for the desktop/CLI suite,
browser workflows in Chromium, Firefox and WebKit for the frontend, and Docker
builds for amd64 and arm64; it retains the 95% overall and 100%
protected-contract coverage gates. Build/check results belong to the revision
shown in GitHub Actions and **About this build**.

## Where to go next

| I want to… | Guide |
| --- | --- |
| Correct records in the app or Excel | [Using and reviewing evidence](docs/USER_GUIDE.md) |
| Host or use the browser workspace | [Browser workspace and hosting](docs/WEB_UI.md) |
| Manage accounts, workspaces and databases | [Accounts, workspaces and databases](docs/WEB_ADMINISTRATION.md) |
| Understand the workbook, reports and saved files | [Understanding your outputs](docs/OUTPUTS.md) |
| Review rebills, credits and a proposed complaint | [Rebilling and claim review](docs/REBILLING_LEDGER.md) |
| Fix a startup, extraction or import problem | [Troubleshooting](docs/TROUBLESHOOTING.md) |
| Automate extraction or report generation | [Command-line usage](docs/CLI.md) |
| Work on the code | [Development guide](docs/DEVELOPMENT.md) |

The [documentation index](docs/README.md) also covers architecture, testing,
builds and historical review notes. See the [changelog](CHANGELOG.md) for changes.

Found a bug? Include your OS, **About this build** information and the exact
error in a [GitHub issue](https://github.com/volster/edf-bill-fetcher/issues).
Use a synthetic or redacted example; bills, workbooks and saved analyses can
contain personal and financial information.

[MIT licence](LICENSE).
