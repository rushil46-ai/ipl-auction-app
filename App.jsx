import React, { useMemo, useState } from 'react';
import * as XLSX from 'xlsx';

const RULES = {
  batting: { run: 1, four: 1, six: 2, duck: -2, bonus30: 4, bonus50: 4, bonus100: 8 },
  strikeRateBands: [
    { min: -Infinity, max: 49.99, points: -6 },
    { min: 50, max: 59.99, points: -4 },
    { min: 60, max: 69.99, points: -2 },
    { min: 70, max: 130, points: 0 },
    { min: 130.01, max: 150, points: 2 },
    { min: 150.01, max: 170, points: 4 },
    { min: 170.01, max: Infinity, points: 6 },
  ],
  bowling: { dotBall: 1, maiden: 12, wicket: 20, wide: -1, noBall: -2, bonus3w: 4, bonus4w: 8, bonus5w: 16 },
  economyBands: [
    { min: -Infinity, max: 4.99, points: 6 },
    { min: 5, max: 5.99, points: 4 },
    { min: 6, max: 7, points: 2 },
    { min: 7.01, max: 10, points: 0 },
    { min: 10.01, max: 11, points: -2 },
    { min: 11.01, max: 12, points: -4 },
    { min: 12.01, max: Infinity, points: -6 },
  ],
  fielding: { catch: 8, bonus3Catches: 4, runOut: 6, stumping: 6 },
  transfer: { refundPct: 0.5, maxReleases: 5, cutoffMatch: 36, startNewScoringMatch: 37 }
};

const DEFAULT_RELEASED = ['Nehal Wadhera', 'Rahul Tripathi', 'Prashant Veer'];
const DEFAULT_TEAM = 'RP9';

function n(value) {
  if (typeof value === 'number') return value;
  if (value == null || value === '') return 0;
  const cleaned = String(value).replace(/[^0-9.-]/g, '');
  const num = parseFloat(cleaned);
  return Number.isFinite(num) ? num : 0;
}

function key(value) {
  return String(value || '').trim().toLowerCase();
}

function findColumn(columns, patterns) {
  const norm = columns.map((c) => ({ raw: c, norm: key(c) }));
  for (const p of patterns) {
    const hit = norm.find((c) => c.norm === key(p));
    if (hit) return hit.raw;
  }
  for (const p of patterns) {
    const hit = norm.find((c) => c.norm.includes(key(p)));
    if (hit) return hit.raw;
  }
  return null;
}

function percentile(values, p) {
  if (!values.length) return 0;
  const sorted = [...values].sort((a, b) => a - b);
  const idx = Math.min(sorted.length - 1, Math.max(0, Math.floor((p / 100) * (sorted.length - 1))));
  return sorted[idx];
}

function normal(mean = 0, std = 1) {
  let u = 0;
  let v = 0;
  while (u === 0) u = Math.random();
  while (v === 0) v = Math.random();
  const z = Math.sqrt(-2 * Math.log(u)) * Math.cos(2 * Math.PI * v);
  return mean + z * std;
}

function getStrikeRatePts(sr) {
  return RULES.strikeRateBands.find((b) => sr >= b.min && sr <= b.max)?.points || 0;
}

function getEconomyPts(econ) {
  return RULES.economyBands.find((b) => econ >= b.min && econ <= b.max)?.points || 0;
}

function parseWorkbook(workbook) {
  const out = { teams: [], rosters: {}, unsold: [], sheets: workbook.SheetNames };
  const rowsBySheet = Object.fromEntries(workbook.SheetNames.map((name) => [name, XLSX.utils.sheet_to_json(workbook.Sheets[name], { defval: '' })]));

  const teamSheets = workbook.SheetNames.filter((name) => key(name) !== 'unsold players' && key(name) !== 'awards');
  for (const sheet of teamSheets) {
    const rows = rowsBySheet[sheet];
    if (!rows.length) continue;
    const cols = Object.keys(rows[0]);
    const playerCol = findColumn(cols, ['player', 'player name', 'name']);
    const roleCol = findColumn(cols, ['role']);
    const teamCol = findColumn(cols, ['team']);
    const priceCol = findColumn(cols, ['price (₹l)', 'price', 'bought for']);
    const pointsCol = findColumn(cols, ['points']);
    out.rosters[sheet] = rows.filter((r) => String(r[playerCol] || '').trim()).map((r) => ({
      owner: sheet,
      player: String(r[playerCol] || '').trim(),
      role: String(r[roleCol] || '').trim(),
      iplTeam: String(r[teamCol] || '').trim(),
      buyPriceL: n(r[priceCol]),
      currentPoints: n(r[pointsCol]),
    }));
    const purseSpent = out.rosters[sheet].reduce((sum, p) => sum + p.buyPriceL, 0);
    const purseLeft = Math.max(0, 10000 - purseSpent) / 100;
    const currentPoints = out.rosters[sheet].reduce((sum, p) => sum + p.currentPoints, 0);
    out.teams.push({ owner: sheet, purseCr: purseLeft, currentPoints, squadSize: out.rosters[sheet].length });
  }

  const unsoldSheetName = workbook.SheetNames.find((name) => key(name).includes('unsold'));
  if (unsoldSheetName) {
    const rows = rowsBySheet[unsoldSheetName];
    const cols = rows[0] ? Object.keys(rows[0]) : [];
    const playerCol = findColumn(cols, ['player']);
    const roleCol = findColumn(cols, ['role']);
    const teamCol = findColumn(cols, ['team']);
    const baseCol = findColumn(cols, ['base price']);
    out.unsold = rows.filter((r) => String(r[playerCol] || '').trim()).map((r) => ({
      player: String(r[playerCol] || '').trim(),
      role: String(r[roleCol] || '').trim(),
      iplTeam: String(r[teamCol] || '').trim(),
      basePriceCr: n(r[baseCol]) / 100,
    }));
  }

  return out;
}

function roleTag(role) {
  const v = key(role);
  if (v.includes('wicket')) return 'wk';
  if (v.includes('all')) return 'ar';
  if (v.includes('bowl')) return 'bowl';
  return 'bat';
}

function defaultAssumptions(player) {
  const tag = roleTag(player.role);
  return {
    matchesLeft: 6,
    runsPerMatch: tag === 'bat' ? 25 : tag === 'wk' ? 24 : tag === 'ar' ? 18 : 7,
    foursPerMatch: tag === 'bowl' ? 0.4 : 2.5,
    sixesPerMatch: tag === 'bowl' ? 0.1 : 1.1,
    wicketsPerMatch: tag === 'bowl' ? 1.15 : tag === 'ar' ? 0.8 : 0.12,
    dotBallsPerMatch: tag === 'bowl' ? 7 : tag === 'ar' ? 4 : 0,
    catchesPerMatch: tag === 'wk' ? 0.55 : 0.32,
    stumpingsPerMatch: tag === 'wk' ? 0.18 : 0,
    runoutsPerMatch: 0.05,
    maidensPerMatch: tag === 'bowl' ? 0.05 : 0.02,
    widesPerMatch: tag === 'bowl' ? 0.35 : 0.1,
    noBallsPerMatch: tag === 'bowl' ? 0.05 : 0.01,
    innings30Plus: tag === 'bat' || tag === 'wk' ? 2.1 : 1.1,
    innings50Plus: tag === 'bat' || tag === 'wk' ? 1 : 0.45,
    innings100Plus: 0.05,
    ducks: 0.2,
    threeWHauls: tag === 'bowl' ? 0.8 : tag === 'ar' ? 0.4 : 0.05,
    fourWHauls: tag === 'bowl' ? 0.22 : tag === 'ar' ? 0.1 : 0.02,
    fiveWHauls: tag === 'bowl' ? 0.03 : 0.01,
    threeCatchGames: 0.06,
    battingInnings: tag === 'bowl' ? 2 : 5,
    bowlingInnings: tag === 'bat' || tag === 'wk' ? 1 : 5,
    strikeRate: tag === 'bat' || tag === 'wk' ? 142 : 132,
    economy: tag === 'bowl' ? 8.2 : tag === 'ar' ? 8.4 : 9.8,
    roleSecurity: 0.9,
    venueFactor: 1,
    trendFactor: 1,
    fieldFactor: 1,
  };
}

function projectPoints(player, custom) {
  const a = { ...defaultAssumptions(player), ...custom };
  const matches = n(a.matchesLeft);
  const batting =
    matches * n(a.runsPerMatch) * RULES.batting.run +
    matches * n(a.foursPerMatch) * RULES.batting.four +
    matches * n(a.sixesPerMatch) * RULES.batting.six +
    n(a.innings30Plus) * RULES.batting.bonus30 +
    n(a.innings50Plus) * RULES.batting.bonus50 +
    n(a.innings100Plus) * RULES.batting.bonus100 +
    n(a.ducks) * RULES.batting.duck +
    n(a.battingInnings) * getStrikeRatePts(n(a.strikeRate));

  const bowling =
    matches * n(a.wicketsPerMatch) * RULES.bowling.wicket +
    matches * n(a.dotBallsPerMatch) * RULES.bowling.dotBall +
    matches * n(a.maidensPerMatch) * RULES.bowling.maiden +
    matches * n(a.widesPerMatch) * RULES.bowling.wide +
    matches * n(a.noBallsPerMatch) * RULES.bowling.noBall +
    n(a.threeWHauls) * RULES.bowling.bonus3w +
    n(a.fourWHauls) * RULES.bowling.bonus4w +
    n(a.fiveWHauls) * RULES.bowling.bonus5w +
    n(a.bowlingInnings) * getEconomyPts(n(a.economy));

  const fielding =
    matches * n(a.catchesPerMatch) * RULES.fielding.catch +
    matches * n(a.stumpingsPerMatch) * RULES.fielding.stumping +
    matches * n(a.runoutsPerMatch) * RULES.fielding.runOut +
    n(a.threeCatchGames) * RULES.fielding.bonus3Catches;

  return (batting + bowling + fielding) * n(a.roleSecurity) * n(a.venueFactor) * n(a.trendFactor) * n(a.fieldFactor);
}

function computeReleaseCandidates(roster, releasedSet) {
  return roster
    .filter((p) => !releasedSet.has(key(p.player)))
    .map((p) => {
      const replacement = roleTag(p.role) === 'bat' ? 140 : roleTag(p.role) === 'wk' ? 150 : roleTag(p.role) === 'ar' ? 170 : 155;
      const futureProjection = replacement + Math.max(0, 0.35 * p.currentPoints);
      const refundCr = (p.buyPriceL * RULES.transfer.refundPct) / 100;
      const retainScore = futureProjection - refundCr * 85;
      return { ...p, futureProjection, refundCr, retainScore };
    })
    .sort((a, b) => a.retainScore - b.retainScore);
}

function rankTargets(players, overrides) {
  return players.map((p) => {
    const projectedPoints = projectPoints(p, overrides[p.player]);
    const tag = roleTag(p.role);
    const roleScarcity = tag === 'ar' ? 1.1 : tag === 'wk' ? 1.05 : 1;
    const fairBid = Math.max(p.basePriceCr, +(projectedPoints / 110 * roleScarcity).toFixed(2));
    const aggressiveBid = +(fairBid * 1.12).toFixed(2);
    const hardStop = +(fairBid * 1.25).toFixed(2);
    const valueScore = projectedPoints - fairBid * 95;
    return { ...p, projectedPoints, fairBid, aggressiveBid, hardStop, valueScore };
  }).sort((a, b) => b.valueScore - a.valueScore);
}

function simulateWinnerThreshold(teams, myTeamName, myBoost, leaderBoost, trials = 3000) {
  const winners = [];
  const myWins = [];
  for (let i = 0; i < trials; i++) {
    const finals = teams.map((team) => {
      const boost = key(team.owner) === key(myTeamName)
        ? Math.max(0, normal(myBoost, Math.max(15, myBoost * 0.18)))
        : Math.max(0, normal(leaderBoost, Math.max(18, leaderBoost * 0.22)));
      return { owner: team.owner, final: team.currentPoints + boost };
    });
    finals.sort((a, b) => b.final - a.final);
    winners.push(finals[0].final);
    myWins.push(finals[0].owner === myTeamName ? 1 : 0);
  }
  return {
    medianWinner: percentile(winners, 50),
    p75Winner: percentile(winners, 75),
    p90Winner: percentile(winners, 90),
    titleOdds: myWins.reduce((a, b) => a + b, 0) / myWins.length,
  };
}

function simulateAuctionPlan({ myCurrent, fieldTeams, myTeamName, targets, budgetCr, trials = 2500 }) {
  const titleFlags = [];
  const gains = [];
  const spends = [];
  for (let i = 0; i < trials; i++) {
    let spent = 0;
    let gain = 0;
    for (const t of targets) {
      const marketPrice = Math.max(t.basePriceCr, normal(t.fairBid, Math.max(0.25, t.fairBid * 0.18)));
      const winProb = Math.max(0.05, Math.min(0.93, 0.68 + (t.hardStop - marketPrice) / Math.max(1.5, t.hardStop)));
      if (spent + marketPrice <= budgetCr && Math.random() < winProb) {
        spent += marketPrice;
        gain += Math.max(0, normal(t.projectedPoints, Math.max(12, t.projectedPoints * 0.2)));
      }
    }
    const sim = simulateWinnerThreshold(fieldTeams, myTeamName, gain, 185, 1);
    titleFlags.push(sim.titleOdds);
    gains.push(gain);
    spends.push(spent);
  }
  return {
    avgGain: gains.reduce((a, b) => a + b, 0) / gains.length,
    avgSpend: spends.reduce((a, b) => a + b, 0) / spends.length,
    titleOdds: titleFlags.reduce((a, b) => a + b, 0) / titleFlags.length,
  };
}

function money(value) {
  return `${value.toFixed(2)} Cr`;
}

function Section({ title, subtitle, children, right }) {
  return (
    <section className="panel">
      <div className="panel-head">
        <div>
          <h2>{title}</h2>
          {subtitle ? <p>{subtitle}</p> : null}
        </div>
        {right}
      </div>
      {children}
    </section>
  );
}

function Metric({ label, value, hint }) {
  return (
    <div className="metric">
      <div className="metric-label">{label}</div>
      <div className="metric-value">{value}</div>
      {hint ? <div className="metric-hint">{hint}</div> : null}
    </div>
  );
}

export default function App() {
  const [data, setData] = useState(null);
  const [myTeamName, setMyTeamName] = useState(DEFAULT_TEAM);
  const [releasedText, setReleasedText] = useState(DEFAULT_RELEASED.join('\n'));
  const [overrides, setOverrides] = useState({});
  const [auctionInput, setAuctionInput] = useState({ player: '', bid: 1, activeTeams: 3 });

  const releasedSet = useMemo(() => new Set(releasedText.split('\n').map((x) => key(x)).filter(Boolean)), [releasedText]);

  const handleUpload = async (event) => {
    const file = event.target.files?.[0];
    if (!file) return;
    const workbook = XLSX.read(await file.arrayBuffer(), { type: 'array' });
    const parsed = parseWorkbook(workbook);
    setData(parsed);
    if (parsed.teams.find((t) => key(t.owner) === key(DEFAULT_TEAM))) {
      setMyTeamName(DEFAULT_TEAM);
    } else if (parsed.teams[0]) {
      setMyTeamName(parsed.teams[0].owner);
    }
  };

  const teams = data?.teams || [];
  const roster = data?.rosters?.[myTeamName] || [];
  const myTeam = teams.find((t) => key(t.owner) === key(myTeamName));
  const leader = [...teams].sort((a, b) => b.currentPoints - a.currentPoints)[0];
  const releaseCandidates = useMemo(() => computeReleaseCandidates(roster, releasedSet), [roster, releasedSet]);
  const targets = useMemo(() => rankTargets(data?.unsold || [], overrides), [data, overrides]);

  const addedRefundCr = releaseCandidates.slice(0, 2).reduce((sum, p) => sum + p.refundCr, 0);
  const budgetCr = (myTeam?.purseCr || 0) + addedRefundCr;

  const titleModel = useMemo(() => {
    if (!teams.length || !myTeam) return null;
    const topTargets = targets.slice(0, 4);
    const plan = simulateAuctionPlan({
      myCurrent: myTeam.currentPoints,
      fieldTeams: teams,
      myTeamName,
      targets: topTargets,
      budgetCr,
      trials: 2200,
    });
    const threshold = simulateWinnerThreshold(teams, myTeamName, plan.avgGain, 185, 2200);
    return { ...plan, ...threshold };
  }, [teams, myTeam, myTeamName, targets, budgetCr]);

  const liveTarget = targets.find((t) => key(t.player) === key(auctionInput.player));
  const liveAdvice = useMemo(() => {
    if (!liveTarget) return null;
    const nextBid = n(auctionInput.bid) + 0.25;
    const teamsFactor = n(auctionInput.activeTeams) >= 4 ? 0.92 : n(auctionInput.activeTeams) === 3 ? 1 : 1.07;
    const cappedHardStop = +(liveTarget.hardStop * teamsFactor).toFixed(2);
    const recommendation = nextBid <= liveTarget.aggressiveBid ? 'BID' : nextBid <= cappedHardStop ? 'THINK' : 'PASS';
    return { nextBid, cappedHardStop, recommendation };
  }, [liveTarget, auctionInput]);

  const quickOverride = (player, field, value) => {
    setOverrides((prev) => ({
      ...prev,
      [player]: {
        ...(prev[player] || {}),
        [field]: Number(value),
      },
    }));
  };

  return (
    <div className="app-shell">
      <header className="hero">
        <div>
          <h1>IPL Auction Command Center</h1>
          <p>Browser-only app for RP9 release decisions, target ranking, bid caps, and Monte Carlo auction planning.</p>
        </div>
        <label className="upload-btn">
          <input type="file" accept=".xlsx,.xls" onChange={handleUpload} hidden />
          Upload workbook
        </label>
      </header>

      <div className="grid metrics-grid">
        <Metric label="My team" value={myTeamName} hint="Change below if needed" />
        <Metric label="Current points" value={myTeam ? myTeam.currentPoints.toFixed(0) : '—'} hint="From uploaded workbook" />
        <Metric label="Purse" value={myTeam ? money(myTeam.purseCr) : '—'} hint="Before extra releases" />
        <Metric label="Budget after 2 more releases" value={myTeam ? money(budgetCr) : '—'} hint="Includes 50% refunds" />
        <Metric label="Leader" value={leader?.owner || '—'} hint={leader ? `${leader.currentPoints.toFixed(0)} points` : 'Upload workbook'} />
        <Metric label="Projected title odds" value={titleModel ? `${(titleModel.titleOdds * 100).toFixed(1)}%` : '—'} hint="Prototype Monte Carlo" />
      </div>

      <div className="grid two-col">
        <Section title="Setup" subtitle="Core room settings already wired from your inputs.">
          <div className="form-grid">
            <label>
              My team
              <select value={myTeamName} onChange={(e) => setMyTeamName(e.target.value)}>
                {teams.map((t) => <option key={t.owner} value={t.owner}>{t.owner}</option>)}
              </select>
            </label>
            <label className="full-width">
              Already released players
              <textarea value={releasedText} onChange={(e) => setReleasedText(e.target.value)} rows={5} />
            </label>
          </div>
          <div className="rule-box">
            <strong>Locked rules</strong>
            <ul>
              <li>50% refund on releases</li>
              <li>Top 11 scorers count</li>
              <li>Old squad scores through Match 36</li>
              <li>New pickups score from Match 37</li>
              <li>Unsold Players sheet is the live pickup pool</li>
            </ul>
          </div>
        </Section>

        <Section title="Winner threshold" subtitle="Monte Carlo estimate of what it may take to win from here.">
          {titleModel ? (
            <div className="grid metrics-grid compact">
              <Metric label="Median winner score" value={titleModel.medianWinner.toFixed(0)} />
              <Metric label="75th percentile" value={titleModel.p75Winner.toFixed(0)} />
              <Metric label="90th percentile" value={titleModel.p90Winner.toFixed(0)} />
              <Metric label="Avg points gained by plan" value={titleModel.avgGain.toFixed(0)} />
              <Metric label="Avg spend by plan" value={money(titleModel.avgSpend)} />
            </div>
          ) : <p className="muted">Upload the workbook to compute title thresholds.</p>}
        </Section>
      </div>

      <div className="grid two-col">
        <Section title="RP9 release candidates" subtitle="The two lowest retain scores are the default additional release candidates.">
          <div className="table-wrap">
            <table>
              <thead>
                <tr>
                  <th>Player</th>
                  <th>Role</th>
                  <th>Buy</th>
                  <th>Refund</th>
                  <th>Future proj</th>
                  <th>Retain score</th>
                  <th></th>
                </tr>
              </thead>
              <tbody>
                {releaseCandidates.map((p, idx) => (
                  <tr key={p.player}>
                    <td>{p.player}</td>
                    <td>{p.role}</td>
                    <td>{money(p.buyPriceL / 100)}</td>
                    <td>{money(p.refundCr)}</td>
                    <td>{p.futureProjection.toFixed(0)}</td>
                    <td>{p.retainScore.toFixed(1)}</td>
                    <td>{idx < 2 ? <span className="pill danger">Release</span> : <span className="pill">Hold</span>}</td>
                  </tr>
                ))}
              </tbody>
            </table>
          </div>
        </Section>

        <Section title="Target board" subtitle="Ranked from the live unsold pool using scoring rules plus projection assumptions.">
          <div className="table-wrap tall">
            <table>
              <thead>
                <tr>
                  <th>Player</th>
                  <th>Role</th>
                  <th>Base</th>
                  <th>Proj pts</th>
                  <th>Fair</th>
                  <th>Agg</th>
                  <th>Stop</th>
                </tr>
              </thead>
              <tbody>
                {targets.slice(0, 20).map((t) => (
                  <tr key={t.player}>
                    <td>
                      <div>{t.player}</div>
                      <small>{t.iplTeam}</small>
                    </td>
                    <td>{t.role}</td>
                    <td>{money(t.basePriceCr)}</td>
                    <td>{t.projectedPoints.toFixed(0)}</td>
                    <td>{money(t.fairBid)}</td>
                    <td>{money(t.aggressiveBid)}</td>
                    <td>{money(t.hardStop)}</td>
                  </tr>
                ))}
              </tbody>
            </table>
          </div>
        </Section>
      </div>

      <div className="grid two-col">
        <Section title="Quick overrides" subtitle="Use for key targets when you know the real role security, fixtures, or form better than the default model.">
          {targets.slice(0, 8).map((t) => (
            <div className="override-row" key={t.player}>
              <div className="override-player">{t.player}</div>
              <label>
                Matches left
                <input type="number" step="1" defaultValue={defaultAssumptions(t).matchesLeft} onBlur={(e) => quickOverride(t.player, 'matchesLeft', e.target.value)} />
              </label>
              <label>
                Role security
                <input type="number" step="0.01" defaultValue={defaultAssumptions(t).roleSecurity} onBlur={(e) => quickOverride(t.player, 'roleSecurity', e.target.value)} />
              </label>
              <label>
                Trend factor
                <input type="number" step="0.01" defaultValue={1} onBlur={(e) => quickOverride(t.player, 'trendFactor', e.target.value)} />
              </label>
              <label>
                Venue factor
                <input type="number" step="0.01" defaultValue={1} onBlur={(e) => quickOverride(t.player, 'venueFactor', e.target.value)} />
              </label>
            </div>
          ))}
        </Section>

        <Section title="Auction mode" subtitle="Enter the current player and live bid to get an actionable recommendation.">
          <div className="form-grid auction-box">
            <label>
              Current player
              <input value={auctionInput.player} onChange={(e) => setAuctionInput((s) => ({ ...s, player: e.target.value }))} placeholder="Type exact player name" />
            </label>
            <label>
              Current bid
              <input type="number" step="0.25" value={auctionInput.bid} onChange={(e) => setAuctionInput((s) => ({ ...s, bid: e.target.value }))} />
            </label>
            <label>
              Active teams still bidding
              <input type="number" step="1" value={auctionInput.activeTeams} onChange={(e) => setAuctionInput((s) => ({ ...s, activeTeams: e.target.value }))} />
            </label>
          </div>
          {liveTarget && liveAdvice ? (
            <div className="decision-box">
              <div className={`decision ${liveAdvice.recommendation.toLowerCase()}`}>{liveAdvice.recommendation}</div>
              <p><strong>{liveTarget.player}</strong> projects for {liveTarget.projectedPoints.toFixed(0)} points.</p>
              <p>Fair bid: {money(liveTarget.fairBid)} | Aggressive: {money(liveTarget.aggressiveBid)} | Hard stop: {money(liveAdvice.cappedHardStop)}</p>
              <p>Next bid is {money(liveAdvice.nextBid)}. Bid freely up to aggressive; only stretch to hard stop when fallback options are weak.</p>
            </div>
          ) : <p className="muted">Type a player name from the target board to activate auction advice.</p>}
        </Section>
      </div>
    </div>
  );
}
