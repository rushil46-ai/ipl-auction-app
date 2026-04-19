# IPL Auction Command Center

Browser-only React app for your 11auction-style IPL fantasy mid-season auction.

## What it does

- Uploads your `.xlsx` auction workbook in the browser
- Parses team sheets and the **Unsold Players** sheet
- Hard-wires your released RP9 players:
  - Nehal Wadhera
  - Rahul Tripathi
  - Prashant Veer
- Encodes the scoring and transfer rules you shared
- Recommends the next 2 release candidates for RP9
- Ranks live pickup targets with:
  - projected remaining points
  - fair bid
  - aggressive bid
  - hard stop
- Gives live auction advice from current player + bid + number of active teams
- Runs a simplified Monte Carlo to estimate winner thresholds and title odds

## Local development (optional)

```bash
npm install
npm run dev
```

## Deploy on Vercel

1. Create a new GitHub repo and upload this folder.
2. In Vercel, click **Add New Project** and import the repo.
3. Vercel detects Vite automatically.
4. Build command: `npm run build`
5. Output directory: `dist`
6. Deploy.

## Deploy on Replit

1. Create a new Replit app.
2. Import this folder or upload the zip contents.
3. Replit will install dependencies from `package.json`.
4. Run the app.
5. Click **Publish** to get a browser URL.

## Key assumptions in this version

- Team purse is inferred from a 100 Cr starting budget minus prices in each team sheet.
- The top 11 scorers rule is acknowledged but not yet applied at the match-by-match level.
- Projections are a strong heuristic layer, not ball-by-ball forecasts.
- The title model is useful for ranking plans, but not yet a full schedule-and-venue engine.

## Best next upgrades

- exact match-by-match remaining fixtures
- venue and pitch difficulty engine
- player role security tables
- fielding-position priors
- opponent bidding model by franchise owner
- deeper strategy simulation for all-in vs spread portfolios
