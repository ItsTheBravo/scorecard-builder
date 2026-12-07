"""Open the product owner's distribution dashboard in Power BI Desktop (if it isn't open) and refresh its data, so the deck
figures come from this week's data: the same as clicking Refresh on the Home ribbon (nothing is saved to the project).

The refresh is Desktop's own (its Refresh button, through UI Automation), not a TMSL command to the engine: on 19 October
2026 two TMSL refreshes ran the Power Query in the engine's own containers, without Desktop's data-load settings (3
simultaneous evaluations at 6 GB), took 68-85 minutes against Desktop's ~15, and their data was never committed (every
Power Query table kept its previous refresh time). Desktop's Refresh commits properly.

Usage: py -3 desktop_refresh.py            open if needed, refresh, then print the latest dates per table
       py -3 desktop_refresh.py --no-refresh
"""
from __future__ import annotations

import json
import subprocess
import sys
import tempfile
import time
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent))
from scorecard_config import TOOLS  # noqa: E402

sys.path.insert(0, str(TOOLS))
from reconcile_with_streamlit import ADOMD, PBIP, PROJECT_ROOT, dax  # noqa: E402

PBIP_PATH = PROJECT_ROOT / PBIP


def port_or_none() -> int | None:
    script = (
        f"$d = Get-CimInstance Win32_Process -Filter \"Name='PBIDesktop.exe'\" | Where-Object {{ $_.CommandLine -like '*{PBIP}*' }} | Select-Object -First 1;"
        "if (-not $d) { exit 2 };"
        "$m = Get-CimInstance Win32_Process -Filter \"Name='msmdsrv.exe'\" | Where-Object { $_.ParentProcessId -eq $d.ProcessId } | Select-Object -First 1;"
        "if (-not $m) { exit 3 };"
        "(Get-NetTCPConnection -OwningProcess $m.ProcessId -State Listen -ErrorAction SilentlyContinue | Select-Object -First 1).LocalPort"
    )
    result = subprocess.run(["powershell", "-NoProfile", "-Command", script], capture_output=True, text=True)
    text = result.stdout.strip()
    return int(text.splitlines()[-1]) if result.returncode == 0 and text else None


def desktop_window(pid: int, wait: int = 60) -> tuple[str, str | None]:
    """Desktop's window title, and the text of its "Issues were found" dialog when it shows one. That dialog means the
    project's definition didn't load (29 October 2026: a partition changed to or from a DAX table, and an M syntax
    error): the window is then "Untitled" and the engine still answers, but with the model in the cache, not the project's."""
    import threading

    from pywinauto import Desktop

    found: dict[str, str] = {}

    def look() -> None:
        for window in Desktop(backend="uia").windows(process=pid):
            found.setdefault("title", window.window_text())
            for dialog in [window] + window.descendants(control_type="Window"):
                if dialog.window_text() == "Issues were found":
                    texts = [text.window_text() for text in dialog.descendants(control_type="Text")]
                    found["issue"] = next((t for t in texts if "problem" in t.lower()), " ".join(texts))

    thread = threading.Thread(target=look, daemon=True)  # UI Automation can hang while Desktop is busy
    thread.start()
    thread.join(wait)
    return found.get("title", ""), found.get("issue")


def open_dashboard(timeout: int = 900) -> int:
    port = port_or_none()
    if port is None:
        print(f"Opening {PBIP_PATH.name} in Power BI Desktop ...", flush=True)
        subprocess.run(["powershell", "-NoProfile", "-Command", f"Start-Process -FilePath '{PBIP_PATH}'"], check=True)
    started = time.time()
    while time.time() - started < timeout:
        port = port_or_none()
        if port:
            try:
                dax(port, "EVALUATE ROW ( \"ok\", 1 )")
                loaded = not dax(port, "EVALUATE SELECTCOLUMNS ( INFO.TABLES (), \"T\", [Name] )").empty
            except Exception:  # model still loading
                loaded = False
            if loaded:
                title, issue = desktop_window(desktop_pid())
                if issue:
                    raise SystemExit(f"Desktop couldn't load the project's definition (close the dialog and the window, fix, reopen): {issue}")
                if PBIP_PATH.stem in title:
                    return port
        time.sleep(10)
    raise SystemExit("Power BI Desktop didn't finish opening the dashboard in time.")


def execute(port: int, tmsl: str, timeout: int = 3600) -> None:
    with tempfile.TemporaryDirectory() as folder:
        path = Path(folder) / "cmd.json"
        path.write_text(tmsl, encoding="utf-8")
        script = (
            f"Add-Type -Path {ADOMD};"
            f"$c = New-Object Microsoft.AnalysisServices.AdomdClient.AdomdConnection('Data Source=localhost:{port}'); $c.Open();"
            f"$cmd = $c.CreateCommand(); $cmd.CommandTimeout = {timeout};"
            f"$cmd.CommandText = Get-Content '{path}' -Raw; [void]$cmd.ExecuteNonQuery(); $c.Close()"
        )
        result = subprocess.run(["powershell", "-NoProfile", "-Command", script], capture_output=True, text=True)
        if result.returncode != 0:
            raise RuntimeError(result.stderr.strip()[-1500:])


def desktop_pid() -> int:
    script = (f"(Get-CimInstance Win32_Process -Filter \"Name='PBIDesktop.exe'\" | Where-Object {{ $_.CommandLine -like '*{PBIP}*' }}"
              " | Select-Object -First 1).ProcessId")
    return int(subprocess.run(["powershell", "-NoProfile", "-Command", script], capture_output=True, text=True).stdout.strip())


def refreshed_times(port: int) -> list[str]:
    """Each Power Query table's last refresh time (Desktop sets it when the table's new data is committed)."""
    frame = dax(port, "EVALUATE SELECTCOLUMNS ( FILTER ( INFO.PARTITIONS (), [Type] = 4 ), \"R\", [RefreshedTime] )")
    return list(frame.iloc[:, 0])


def refresh(port: int, timeout: int = 7200) -> None:
    """Desktop's own Refresh (Home ribbon), then wait until every Power Query table has been committed since (a table
    left out of report refresh would never update, so stop once the count has been steady for five minutes)."""
    from datetime import datetime, timezone

    from pywinauto import Application

    button = None
    for _ in range(36):  # the model answers queries before Desktop has drawn its window and ribbon: wait up to 6 minutes
        try:
            window = Application(backend="uia").connect(process=desktop_pid(), timeout=30).top_window()
            button = next((b for b in window.descendants(control_type="Button")
                           if b.window_text().strip() == "Refresh" and b.parent().element_info.automation_id == "refreshQueriesSplit"), None)
            if button is not None and button.is_enabled():
                break
        except Exception:  # the window is still being created (UI Automation can't read it yet)
            button = None
        time.sleep(10)
    if button is None:
        raise SystemExit("Desktop's Refresh button didn't appear: check the window for a dialog.")
    clicked = datetime.now(timezone.utc).replace(tzinfo=None)
    started = time.time()
    button.invoke()
    print("Refresh clicked; waiting for every table to be committed ...", flush=True)
    counts: list[int] = []
    while time.time() - started < timeout:
        time.sleep(30)
        try:
            times = [datetime.strptime(t, "%m/%d/%Y %H:%M:%S") for t in refreshed_times(port)]
        except Exception:  # the engine is busy committing
            continue
        counts.append(sum(t >= clicked for t in times))
        if counts[-1] == len(times) or (counts[-1] > 0 and counts[-10:] == [counts[-1]] * 10):
            print(f"Refreshed in {time.time() - started:.0f}s ({counts[-1]} of {len(times)} tables)", flush=True)
            return
    raise SystemExit("Desktop's refresh didn't finish in time: check the window for a sign-in or error dialog.")


def latest(port: int) -> None:
    stats = dax(port, "EVALUATE COLUMNSTATISTICS ()")
    stats.columns = [c.strip("[]") for c in stats.columns]
    dates = stats[stats["Column Name"].str.contains("Date", case=False)
                  & ~stats["Table Name"].str.contains("Calendar|LocalDate|DateTable", case=False)]
    print(dates[["Table Name", "Column Name", "Min", "Max"]].to_string(index=False))
    parts = dax(port, "EVALUATE SELECTCOLUMNS ( INFO.PARTITIONS (), \"Refreshed\", [RefreshedTime] )")
    print("partitions refreshed:", parts.iloc[:, 0].min(), "to", parts.iloc[:, 0].max())


def main() -> int:
    port = open_dashboard()
    print("Desktop port", port, flush=True)
    if "--no-refresh" not in sys.argv:
        refresh(port)
    latest(port)
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
