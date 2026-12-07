# Runbook: weekly scorecard build

One page for whoever runs the build: what it needs, what a normal week looks like, what to do when it fails, how to
rerun it safely and who to tell. Roles only; the live copy of this runbook, with names and paths, is the build's SOP.

| Item | Detail |
|---|---|
| Owner | The Retail Insights & Data Analyst who built it. Backup: the Data & Insights Lead, who runs it from the setup kit on their own PC while the owner is away |
| Schedule | Windows task "Client scorecards build", Mondays 07:30 (or when the PC is next on). It waits up to 6 hours for that morning's dashboard refresh, then builds. The decks go to the client on Tuesday, after review |
| Inputs | The dashboard's Power BI model, refreshed by the morning data pull; the field-visit app's SQL database (read only); last week's two decks, which are rolled forward; `scorecard_settings.toml` (week, period and choices); the week's activation photos |
| Outputs | Two decks, each PowerPoint and PDF, in the team site's weekly folder; at a period's end, the period decks too; a summary email with the PDFs to the owner and the Data & Insights Lead; `logs\build_log.txt` and `logs\W<nn>_summary.txt` |
| Checks that block publishing | Every distribution figure in both decks against the dashboard, for this week and last (`data_checks.py`); each page against last week's PDF (`audit_weekly_deck.py`); every source refreshed and every model the right shape (`check_sources.py`). A failed source marks the deck as a draft; it never publishes a blank page |
| Run log | `logs\build_log.txt` (every step); `logs\W<nn>_<step>.txt` (a step's full output); `logs\W<nn>_summary.txt` (the week's checks, readable without the email) |

## A normal week

1. Monday 07:30 the task starts, waits for the dashboard refresh, builds both decks, runs the checks and exports the PDFs.
2. About 30 minutes after the refresh, the summary email arrives with the PDFs and every check's result.
3. The owner reads the summary and opens the decks (about a minute when every check passed).
4. Tuesday: the decks go to the weekly scorecard list.

## When it fails

| What you see | Likely cause | What to do |
|---|---|---|
| The email says "not built" and names a step | That step failed; nothing was published | Open `logs\W<nn>_<step>.txt`, fix the cause, then rebuild: `py build_scorecards.py --week <nn>` |
| "Waiting for the dashboard failed" | The morning data pull didn't refresh the dashboard (it needs the network connection) | Run the data pull again (20 to 70 minutes), then start the task again: `Start-ScheduledTask -TaskName 'Client scorecards build'`. It waits for the refresh and builds as on a normal Monday |
| A figure check failed | A deck figure differs from the dashboard | Don't publish. The summary names the figure. Fix the data or the rule, never the check, then rebuild that week |
| A source check failed, or the deck is marked draft | A source didn't refresh, or a model moved or changed shape | Don't send a draft. Wait for the source or fix the model reference named in the summary, then rebuild |
| No email, but `logs\W<nn>_summary.txt` exists | Outlook was unavailable; email is optional, so the build carried on | Read the summary in the logs; send it when Outlook is back: `py build_scorecards.py --email-only <nn>` |
| "another build is running" | A build holds `logs\build.lock` on this or another PC | Let it finish; one build runs at a time |
| Nothing ran at all | The PC was off or the task is missing | Run it now (`py build_scorecards.py --now`, or the kit's "run now"); reinstall the task with `--install-task` |

## Rerun it

- `py build_scorecards.py --week <nn>`: rebuilds that week and replaces its files, so a rerun is safe and never
  duplicates a deck.
- `--dry-run`: builds and checks in the staging folder only; nothing is published (`--email` sends the summary too).
- `--email-only <nn>`: sends a published week's summary and PDFs again, without rebuilding.
- `--skip-period`: rebuilds a period's last week without rebuilding the period decks.

## Who to tell

| When | Who | How |
|---|---|---|
| The build or a check fails on Monday | The owner and the Data & Insights Lead already get the summary. Nobody else, if the decks still go out on Tuesday | The summary email; the owner fixes and rebuilds |
| The decks will miss the usual Tuesday send | The weekly scorecard list: the client's contacts and regional sales managers, with agency managers in copy | Email the expected time; when the decks go, apologise for the delay |
| A wrong figure went out | The same list | Send the corrected decks and say what changed |
| The owner is away | The Data & Insights Lead runs the build from the setup kit | The kit's hand-over notes and this runbook |
