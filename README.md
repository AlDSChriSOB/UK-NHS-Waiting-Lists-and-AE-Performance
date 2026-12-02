# NHS Elective Backlog and A&E Pressure

How is the England waiting list changing, and which reporting trusts show both high elective and emergency pressure?

Open `index.html` to review results and download the CSV tables. Run `python run.py --test` with Python 3.10+ for the included offline snapshot. To regenerate from official release files, install openpyxl and use `python run.py --refresh --test`. The snapshot holds derived aggregate fields only; raw provider workbooks are not distributed.

## Scope
England only. RTT pathways are not unique people. September 2026 provider join by ODS organisation code, restricted to trust codes and Type 1 unbooked A&E. No causal bottleneck attribution. Forecasts are conditional on a revised historical source vintage, not real-time publication-time forecasts. Models selected from 2022–2024 error for each horizon and evaluated on 2025–September 2026 targets. An 80% historical residual band is an empirical baseline, not guaranteed coverage.

## Sources
- [Official publication](https://www.england.nhs.uk/statistics/statistical-work-areas/rtt-waiting-times/rtt-data-2026-27/)
 - [NHS England A&E publication](https://www.england.nhs.uk/statistics/statistical-work-areas/ae-waiting-times-and-activity/ae-attendances-and-emergency-admissions-2026-27/)
