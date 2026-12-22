# Vaarst Construction Equipment Productivity Platform

Integrated **Volvo ECR235EL + Hydrema 912FS** Streamlit application for the Vaarst sewer project, 17 September–5 November 2026.

## Run on your Windows computer

1. Unzip the package.
2. Open `Vaarst_Integrated_Productivity_Website` (the folder containing `app.py`).
3. Double-click `START_VAARST_WEBSITE.bat`. It installs missing requirements and runs Streamlit.
4. If the browser does not open automatically, visit http://localhost:8501.

Or manually use Command Prompt in that folder:

```cmd
python -m pip install -r requirements.txt
python -m streamlit run app.py
```

## Website pages

- **Home:** Case-study background, study period, equipment.
- **Volvo:** Upload Volvo Excel, choose whole study or date range, enter survey-measured excavation length; review states, durations, actual/operational/total linear productivity, daily charts, Excel report.
- **Hydrema:** Upload telemetry Excel/CSV and KML/KMZ, enter UAV volume; choose whole study, one date or custom range. Cycle count + whole-dataset state tabs, productivity charts, and Excel exports.

Input files and analysis configurations are retained while navigating among the pages **within the same active Streamlit browser session**. A browser refresh or server restart may still reset inputs.

### Finalized state-duration logic (both machines)

Each original reading is classified from the relevant engine inputs. For pairs of consecutive readings *on the same calendar date*:
- Gap ≤120 seconds, same state: count entire time in that state.
- Gap ≤120 seconds, different valid states: assume transition at midpoint, allocate half to each.
- Gap >120 seconds: allocate whole gap to **Machine Off (Assumed)**, i.e. unknown IoT coverage, not confirmed engine shutdown.
- Overnight gaps: ignored. Inconsistent readings: Uncertain.

Volvo recorded states: Engine Off (RPM0/load0), Idle (RPM 1–1200, load 1–15%), Working (RPM>1200, load≥12%), or Uncertain. Volvo linear productivity: actual=distance/Working, operational=distance/(Working+Idle+Engine Off), total=distance/(Working+Idle+Engine Off+Machine Off+Uncertain).

Hydrema recorded states: Engine Off (RPM0/speed0), Stationary (RPM>0/speed0), Working (RPM>0/speed>0), otherwise Uncertain. Hydrema full-dataset utilization = classified operational time ÷ scheduled hours. Defaults: **28 scheduled days × 7 h/day**, with the 30-minute break excluded; user can adjust the day count and hours. VAT and NVAT cards and VAT ratio are hidden. Hydrema cycle-tab analysis continues using its own GPS start/return rules and duration categories.

### Important cycle verification distinction

The independently detected GPS cycles can differ from the previously audited 188-cycle register (previous candidate run: 178). An uploaded verified cycle CSV is **optional**, used to reproduce audited results. If no audit is supplied, the site shows clearly labeled **automatic candidates**, not falsely verified cycles. The bundled reference register is enabled for local demo only and should not be published with private research data without approval.

## Publish after local testing

Push `app.py`, `pages/`, `volvo_core.py`, `hydrema_core.py`, and `requirements.txt` to GitHub with the **same directory structure**. Deploy to Streamlit Community Cloud using `app.py` as the entry point.

**Privacy:** The ZIP includes the reference study dataset for convenient local testing. Before pushing to a public GitHub repository, remove `hydrema_data/vaarst_telemetry.xlsx` and any other restricted research data; keep reference mode optional. The app can run with user-uploaded data alone.


## Hydrema audit workbook import fix
- A Hydrema Excel audit workbook containing `All Hydrema - Detailed` and `Cycle Register` is now supported directly. The website recognizes the `Latitude` and `Longitude` columns and imports the embedded audited register when present.
- The 188 cycles imported from an audit workbook are **audited reference events**, not newly detected GPS cycles. Uploaded raw telemetry without a register continues to use the independent candidate detector, currently yielding 178 candidates on the original study dataset.
- IMPORTANT: The uploaded audit workbook `/Hydrema_Final_Cycle_Audit_WITH_All_Hydrema(2).xlsx` has 188 cycles totalling 88,671 seconds (mean ~7.86 min), whereas the earlier `Hydrema_Recalculated_Cycle_Events_GPS_Verified.csv` has 188 cycles totalling 123,197 seconds (mean ~10.92 min). 25 duration records differ. The app preserves the source register rather than imposing either figure. Reconcile this before reporting a definitive average.


## Hydrema cycle source consistency fix (Dec 2026)

The uploaded XLSX **Cycle Register** sheet is authoritative when present. Its rows are matched to timestamps from the same uploaded file, and the dashboard displays the cycle-source label, total/matched rows, elapsed duration, and a 12-character SHA-256 identifier of the uploaded file. A separately uploaded audited CSV is used only when the uploaded workbook lacks a Cycle Register. The bundled CSV is permitted only with the explicit demo mode and no user uploads. Otherwise, new raw data uses the independent GPS candidate detector, clearly labeled as unverified.

When the actual input bytes or cycle source change, the previous analyzed-results state is invalidated. Reuploading the same bytes yields the same analysis. The 188-cycle final audit workbook was tested externally (not bundled to avoid publishing private research data): 188 of 188 boundaries matched, total elapsed cycle time 24h 37m 51s, mean 7m 52s, cycle Working 11h 46m 28s (midpoint rule).
