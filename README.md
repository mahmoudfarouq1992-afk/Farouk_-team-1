# Farouk Team Dashboard

> **Private repository.** This project contains real team names, sales and visit figures. Keep the repository private. Never commit Excel inputs, credentials, cookies or tokens. Do not enable GitHub Pages: it would make the data public.

Team follow-up dashboard (Summary, Sales, Performance, Products, Monthly, Service, Notes, Daily) plus the manager day-plan tools.

## Layout

| path | contents |
| --- | --- |
| `src/` | React + TypeScript dashboard. Data is embedded in `data.ts`, `data2.ts`, `visits.ts`, `svc.ts`, `rc.ts`, `coach.ts`, `daily.ts`. |
| `scripts/` | `build_manager_plan.py` and `render_plan_screenshot.py` (see `scripts/README.md`). |
| `docs/` | Data organization, report formats and presentation rules. |

## Run the dashboard

Needs Node.js 18 or newer.

```bash
npm install
npm run dev      # open the local URL it prints
npm run build    # static build in dist/
```

This is a standalone Vite build. The original snapshot ran inside the Instinct runtime (`@instinct/files`); that wrapper was removed and the app renders on its own.

## Update the data

Replace the exported objects in the `src/*.ts` data files with fresh CRM / sales pulls, then rebuild.

## Manager plan scripts

```bash
pip install -r scripts/requirements.txt   # LibreOffice and pdftoppm are also needed for the screenshot
python3 scripts/build_manager_plan.py 2026-12-08 /tmp/manager-plan.xlsx
python3 scripts/render_plan_screenshot.py /tmp/manager-plan.xlsx /tmp/manager-plan.png
```

`plan-sheet.xlsx` and `manager-sheet-template.xlsx` go next to the scripts and are git-ignored.
