# FP&A Automation

A desktop app (ttkbootstrap) that automates the monthly FP&A workflow:

- **Monthly Forecast**: creates the month's Excel forecast workbooks, fills them from Tableau,
  validates them against the individual Tableau workbooks, and publishes them to the shared
  OneDrive folders. Steps 2-4 run per category, or for one workbook on the **One workbook** tab.
- **Actuals Validation**: compares OPEX, Direct Cost, Revenue, Below the Line and SAC actuals
  between Tableau and the financial statements. Each report starts with an Executive Summary.
- **Initial Budget Setup**: builds the budget workbooks.
- **Update Workbook Filters**: sets Forecast Start and Forecast Type in Tableau workbooks and,
  if chosen, publishes them to Tableau Server - one workbook, or several picked by category.

## Setup

```powershell
python -m venv .venv
.venv\Scripts\activate
pip install -r requirements.txt
```

The Tableau automation needs Windows with Tableau Desktop installed. Publishing to Tableau
Server uses `tableauserverclient` (in `requirements.txt`).

Copy `settings.example.json` to `settings.json` and set the shared-drive folders.

## Publishing

### Excel workbooks to OneDrive (Monthly Forecast, Step 4)

Publish copies each category's Excel workbooks from the Forecast Output Folder into their
department folder under **FY27 Forecast Workbooks** (Stacy Brown-Johnson's OneDrive >
Forecast > FY26 Forecast > Working Forecasts). The workbook-to-folder list is
`EXCEL_FOLDERS` in `automations/forecast/onedrive_publish.py`.

- A file with the same name is replaced. Earlier months of the same workbook (for example
  `_Nov Forecast.xlsx` when publishing `_Dec`) are moved to that folder's ARCHIVE folder.
  A later month (in the July-June year) is never archived.
- It does not need Step 3 to pass and does not sign in to Tableau.
- One-time setup per person: open the FY27 Forecast Workbooks folder in OneDrive on the web,
  choose **Add shortcut to My files**, and wait for it to sync. The app finds the shortcut
  (for example `OneDrive - Aliv\Stacy Brown-Johnson's files - FY27 Forecast Workbooks`).
  `forecast_workbooks_folder` in `settings.json` overrides the search.

### Tableau workbooks to Tableau Server (Update Workbook Filters)

The app saves the `.twb` with the new Forecast Start / Forecast Type and publishes it over
the workbook already on `http://10.160.39.21` (same project and name; the server keeps the
previous version in its revision history). It finds that workbook from the server ID saved in
the `.twb` (`<repository-location>`), so a file must have been published from Tableau Desktop
at least once. A file without one is reported and left unchanged.

**Everyone signs in as themselves - never share a token or password.** Publishing runs
with the permissions of the person signed in, and the server records who published.

- **User name and password (default):** the app asks each time. Use the same sign-in as
  the Tableau Server website (the server uses Active Directory, so include the domain, for
  example `NEWCOMOBILE\moncloud`). The user name is remembered; the password is not saved.
- **Personal access token (optional, no password prompt):** on http://10.160.39.21 go to
  *My Account Settings > Personal Access Tokens* and create one. Then, on your own PC only:

  ```powershell
  [Environment]::SetEnvironmentVariable('TABLEAU_PAT_NAME', 'FPA_Automation', 'User')
  [Environment]::SetEnvironmentVariable('TABLEAU_PAT_SECRET', (Read-Host 'Token secret' -AsSecureString | ConvertFrom-SecureString -AsPlainText), 'User')
  ```

  Open a new terminal (or restart the .exe) afterwards. Tokens expire when unused for a while;
  if the app says the token is invalid, create a new one, or remove both variables to go back
  to the password prompt.

Sign-in happens before any file is changed: if it fails, the workbook is left as it was.
Logs are in the app's log folder under `Workbook Updates`.

### Reading tabs from Tableau Server (Monthly Forecast, Steps 2 and 3)

On the Monthly Forecast page, **Read tabs from** chooses where Steps 2 and 3
get the Tableau tabs:

- **Tableau Desktop** (the original way, and the fallback when the server is
  down): each `.twb` is opened in Tableau Desktop and its tab copied.
- **Tableau Server**: the period is set in the `.twb` as before, the file is
  published over its server workbook, and the tab is downloaded from the
  server. Tableau Desktop is not opened. A file is published only when it
  changed since the app last published it (or someone else published that
  workbook since), so running a step twice publishes nothing the second time.
  Each person signs in as themselves, once while the app is open.

A workbook must be linked to its server workbook (published once, see above),
and its tabs must not be hidden: hidden tabs are not on the server.

## Run the app

```powershell
python main.py
```

## Tests

```powershell
pip install -r requirements-dev.txt
python -m pytest
```

`tests/manual/` holds older check scripts that need real workbooks and Tableau; pytest skips them.

## Building the .exe for colleagues

Run `build_exe.bat` on Windows. See [docs/DEPLOYMENT.md](docs/DEPLOYMENT.md) for what colleagues need,
how to release a version, settings, and where the log file is.

## Project layout

| Path | Contents |
| --- | --- |
| `app.py`, `main.py`, `config.py` | App shell |
| `ui/` | One view per sidebar page |
| `automations/` | Business logic for `forecast`, `actuals` and `budget_setup` |
| `shared/` | Settings, logging and helpers shared across automations |
| `scripts/` | Command-line tools you run by hand (see below) |
| `tests/` | Automated tests (`tests/manual/`: scripts needing real data) |
| `docs/` | Deployment guide |

## Command-line scripts

Run these from the project root as modules so the `automations` package can be found:

```powershell
python -m scripts.run_opex_complete --help
python -m scripts.fill_individual_opex --help
python -m scripts.run_revenue_integration --help
python -m scripts.revenue_preflight --help
python -m scripts.revenue_live_capture_test --help
python -m scripts.inspect_direct_cost_individuals --help
```
