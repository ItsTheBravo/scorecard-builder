# Scorecard builder

[![Check the code](https://github.com/ItsTheBravo/scorecard-builder/actions/workflows/check.yml/badge.svg)](https://github.com/ItsTheBravo/scorecard-builder/actions/workflows/check.yml) [![Runs from a clean clone](https://github.com/ItsTheBravo/scorecard-builder/actions/workflows/run-from-clone.yml/badge.svg)](https://github.com/ItsTheBravo/scorecard-builder/actions/workflows/run-from-clone.yml)

A scheduled Python build that produces a client's weekly retail scorecards (two PowerPoint decks and PDFs), checks every
figure against the source, and reports the result. This is an anonymised copy of a real work project: client, retailer,
brand and vendor names are placeholders (brands are BRANDA to BRANDD; PFS is the previous field-visit system), there is
no data, and every workspace and dataset ID has been removed. It is a code
sample, not a runnable demo: the build also needs the scorecard app (see the `streamlit-scorecard` repo) and the client's data
sources beside it.

![Monday build with release-blocking checks](docs/architecture.svg)

## Problem

The weekly scorecards were a client deliverable built by hand every Monday: refresh the dashboard, copy last week's two
decks, type new values into 84 charts, rewrite the week-on-week callouts, export PDFs and send them for sign-off. That
took about 16 hours a week (timed). When the client's field-data system changed, the old Power BI models stopped
updating and the hand-built decks went out late.

## Approach

- **Orchestrator** (`build_scorecards.py`): waits for the dashboard's data refresh, builds the week's decks, runs the
  checks, publishes only if they pass, builds period decks when a period closes, and writes a summary of every check.
  Options include `--dry-run`, `--week`, `--email-only`, and `--install-task` for the Monday schedule.
- **Roll-forward decks** (`weekly_deck_update.py`, `period_deck_update.py`): last week's deck is rolled forward: earlier
  weeks stay as sent, last week is restated and this week is added. Editable PowerPoints with real charts, not images.
- **Checks that block publishing** (`data_checks.py`, `audit_weekly_deck.py`, `check_sources.py`): each deck figure is
  compared with the Power BI dashboard for this week and last, and any difference stops publication. Pages are also
  compared with last week's PDF, every source must have refreshed, and a failed source marks the deck as a draft rather
  than leaving a blank page.
- **Resilience**: retries for transient server errors, silent token renewal, a pre-run check that names any data model
  that has moved or changed shape, and email that is optional so an Outlook outage can't stop a build.
- **Setup kit** (`kit_setup/`): sets up another PC (Python, packages, sign-in, Windows scheduled tasks) and runs a
  preflight check, so the build isn't tied to one laptop.

## Result

- In production since October 2026 for the client's weekly scorecards: 8 weekly cycles built by the pipeline to
  mid-December 2026 (6 to the end of November, then W49 and W50), plus automated period packs.
- Hands-on time fell from about 16 hours a week (timed) to about a minute of review. Machine time (about 23 to 33
  minutes, unattended) and development time are not counted.
- Every Monday the build checks 80 of 80 distribution figures in each of the two decks against the dashboard; both
  matched on every published run.
- Against the data team's own rebuild at the system switch, the rules matched 699 of 699, 1,083 of 1,083 and 1,101 of
  1,101 store results.

## How to run it

You need Git and Python 3.14 (the package versions in `kit_setup/requirements.txt` were pinned on 3.14).

**Windows (PowerShell)**
```powershell
git clone https://github.com/ItsTheBravo/scorecard-builder.git
cd scorecard-builder
py -3.14 -m venv .venv
.\.venv\Scripts\Activate.ps1
python -m pip install -r kit_setup/requirements.txt
python -m compileall -q .
```
If PowerShell blocks `Activate.ps1`, skip it and type `.venv\Scripts\python` in place of `python`.

This is Windows-only: it drives PowerPoint through `pywin32`, which has no macOS build. From a clean clone, the packages install and every script compiles; the build itself (`build_scorecards.py`) stops at once without a `scorecard_settings.toml`. A real run needs the client's Power BI workspace, a SQL source, the app code beside this folder and that settings file (not included); set `PBI_*` IDs and paths for your own environment. The `run-from-clone` workflow runs these steps on Windows whenever this section or the requirements change.

[RUNBOOK.md](RUNBOOK.md) is the one page for whoever runs it: owner, schedule, inputs, what to do when it fails, how to
rerun it safely and who to tell.

## Guardrails

- A failed or stale source blocks publishing; nothing fills a gap with a guess.
- No credentials in code: sign-in is interactive MSAL with a per-user token cache that is never committed.
- Data, outputs, logs and per-PC settings are excluded by `.gitignore`.

## What this proves

- End-to-end ownership of a reporting automation: requirements, a rules engine, release-blocking checks, scheduling, failure handling and a runbook.
- A build that stops rather than publishes a wrong figure: each Monday it checks 80 of 80 distribution figures in each deck against the dashboard, and any difference stops publication.
- A measured result: about 16 hours a week of hands-on work down to about a minute of review (timed), in production since October 2026.

Built with GitHub Copilot and Claude Code as pair programmers; the rules, checks and verification are mine.
