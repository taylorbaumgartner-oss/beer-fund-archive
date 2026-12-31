/* The Beer Fund — Static FFPL-Style Archive Frontend (Vanilla ES6) */

const state = {
  data: null,
  ownerById: {},
  view: "overview",
  seasonYear: null,
  seasonSubtab: "standings",
  selectedOwnerId: null,
  ownersFilter: "all", // all | active
  h2hFilter: "all", // all | active
  analyticsFilter: "all", // all | active
  draftsFilter: "all", // all | active
  draftsSubtab: "insights", // insights | explorer
  ownersSort: { key: "championships", dir: "desc" },
  draftFilter: { year: "", owner: "", pos: "", round: "", query: "" },
  txFilter: { owner: "", type: "" },
  raceSelectionByYear: {}, // yearStr -> Set(owner_id)
};

const RACE_PALETTE = [
  "#f5c45e", // amber
  "#34d399", // emerald
  "#60a5fa", // sky
  "#f87171", // coral
  "#c084fc", // violet
  "#22d3ee", // cyan
  "#fb923c", // orange
  "#f472b6", // pink
  "#a3e635", // lime
  "#818cf8", // indigo
  "#2dd4bf", // teal
  "#fbbf24", // gold
  "#e879f9", // fuchsia
  "#94a3b8", // slate
];

// ---------------------------------------------------------------------------
// Formatting & Escaping Helpers
// ---------------------------------------------------------------------------

function esc(str) {
  if (str === null || str === undefined) return "";
  return String(str)
    .replace(/&/g, "&amp;")
    .replace(/</g, "&lt;")
    .replace(/>/g, "&gt;")
    .replace(/"/g, "&quot;")
    .replace(/'/g, "&#39;");
}

function fmtMoney(val, showSign = false) {
  if (val === null || val === undefined || Number.isNaN(Number(val))) return "—";
  const n = Number(val);
  const abs = Math.abs(n).toLocaleString("en-US", { maximumFractionDigits: 0 });
  if (n < 0) return `-$${abs}`;
  if (showSign && n > 0) return `+$${abs}`;
  return `$${abs}`;
}

function fmtPct(val) {
  if (val === null || val === undefined) return "—";
  return `${Math.round(Number(val) * 100)}%`;
}

function fmtDec(val, digits = 2) {
  if (val === null || val === undefined) return "—";
  return Number(val).toFixed(digits);
}

function ordinal(n) {
  if (n === null || n === undefined) return "—";
  const s = ["th", "st", "nd", "rd"];
  const v = n % 100;
  return n + (s[(v - 20) % 10] || s[v] || s[0]);
}

function ownerShort(name) {
  if (!name) return "?";
  if (name.includes("/")) return name.split("/").map((p) => p[0]).join("/");
  return name.length <= 5 ? name : name.slice(0, 4);
}

function platformBadge(platform) {
  if (platform === "sleeper") return `<span class="badge badge-sleeper">Sleeper</span>`;
  if (platform === "yahoo") return `<span class="badge badge-yahoo">Yahoo HTML</span>`;
  return `<span class="badge badge-excel">Excel Summary</span>`;
}

function coverageBadge(cov) {
  if (cov === "full") return `<span class="badge badge-sleeper">Weeks 1–14 + Playoffs</span>`;
  if (cov === "playoffs_only") return `<span class="badge badge-yahoo">Playoffs Only</span>`;
  return `<span class="badge badge-muted">Finishes Only</span>`;
}

function posBadge(pos) {
  if (!pos) return "";
  const clean = String(pos).toUpperCase().replace(/[^A-Z]/g, "");
  return `<span class="pos-badge pos-${esc(clean)}">${esc(pos)}</span>`;
}

// ---------------------------------------------------------------------------
// Boot & Routing
// ---------------------------------------------------------------------------

async function init() {
  try {
    const res = await fetch("./league_data.json", { cache: "no-cache" });
    if (!res.ok) throw new Error(`HTTP ${res.status} loading league_data.json`);
    state.data = await res.json();
    for (const o of state.data.owners) {
      state.ownerById[o.owner_id] = o;
    }
    state.seasonYear = String(state.data.meta.current_season || Math.max(...state.data.meta.years_covered));

    populateHeader();
    bindGlobalEvents();
    parseHashAndRender();
    window.addEventListener("hashchange", parseHashAndRender);
  } catch (err) {
    document.getElementById("app-root").innerHTML = `
      <div class="card">
        <div class="notice notice-warn">
          <strong>Could not load league_data.json:</strong> ${esc(err.message)}.
          Serve this folder over HTTP (e.g. GitHub Pages or <code>python -m http.server</code>).
        </div>
      </div>`;
  }
}

function populateHeader() {
  const { meta, owners, financials_summary } = state.data;
  document.getElementById("kpi-seasons").textContent = meta.years_covered.length;
  document.getElementById("kpi-owners").textContent = owners.length;
  document.getElementById("kpi-pot").textContent = fmtMoney(financials_summary.total_top3_paid);

  const curSzn = state.data.seasons[String(meta.current_season)];
  if (curSzn && curSzn.status !== "complete") {
    const pill = document.getElementById("kpi-live-pill");
    pill.hidden = false;
    document.getElementById("kpi-live-text").textContent = `${meta.current_season} Postseason`;
    pill.style.cursor = "pointer";
    pill.addEventListener("click", () => navigate(`#season/${meta.current_season}/bracket`));
  }

  const yrFirst = meta.years_covered[0];
  const yrLast = meta.years_covered[meta.years_covered.length - 1];
  const spanEl = document.getElementById("footer-span");
  if (spanEl) {
    spanEl.textContent = `${meta.years_covered.length} Seasons (${yrFirst}–${yrLast})`;
  }
}

function openProvenanceModal() {
  const { meta } = state.data;
  const fullYrs = meta.years_covered.filter((y) => meta.data_coverage[String(y)]?.matchup_coverage === "full");
  const poYrs = meta.years_covered.filter((y) => meta.data_coverage[String(y)]?.matchup_coverage === "playoffs_only");
  const noneYrs = meta.years_covered.filter((y) => meta.data_coverage[String(y)]?.matchup_coverage === "none");

  document.getElementById("modal-eyebrow").textContent = "ARCHIVE METADATA & SOURCES";
  document.getElementById("modal-title").textContent = "Data Provenance & Coverage";
  document.getElementById("modal-body").innerHTML = `
    <div class="table-wrap">
      <table class="data-table">
        <tbody>
          <tr><th style="width:190px">Master Workbook</th><td class="mono">${esc(meta.sources.excel_file)}</td></tr>
          <tr><th>Yahoo HTML Seasons</th><td class="mono" style="white-space:normal">${esc(meta.sources.yahoo_html_years.join(", "))}</td></tr>
          <tr><th>Sleeper Seasons</th><td class="mono" style="white-space:normal">${esc(meta.sources.sleeper_years.join(", "))}</td></tr>
          <tr><th>Full Weekly Matchups</th><td class="mono" style="white-space:normal">${fullYrs.length} seasons (${esc(fullYrs.join(", "))})</td></tr>
          <tr><th>Playoffs / Home Only</th><td class="mono" style="white-space:normal">${poYrs.length} seasons (${esc(poYrs.join(", "))})</td></tr>
          <tr><th>Excel Summary Only</th><td class="mono" style="white-space:normal">${noneYrs.length} season (${esc(noneYrs.join(", "))})</td></tr>
          <tr><th>Generated At (UTC)</th><td class="mono">${esc(meta.generated_at)}</td></tr>
        </tbody>
      </table>
    </div>
  `;
  document.getElementById("modal-backdrop").hidden = false;
}

function bindGlobalEvents() {
  document.getElementById("brand-home").addEventListener("click", () => navigate("#overview"));
  const provBtn = document.getElementById("footer-provenance-btn");
  if (provBtn) provBtn.addEventListener("click", openProvenanceModal);

  document.querySelectorAll(".nav-btn").forEach((btn) => {
    btn.addEventListener("click", () => {
      const v = btn.dataset.view;
      if (v === "season") {
        navigate(`#season/${state.seasonYear}/${state.seasonSubtab}`);
      } else if (v === "drafts") {
        navigate(`#drafts/${state.draftsSubtab}`);
      } else {
        navigate(`#${v}`);
      }
    });
  });

  const backdrop = document.getElementById("modal-backdrop");
  document.getElementById("modal-close").addEventListener("click", closeModal);
  backdrop.addEventListener("click", (e) => {
    if (e.target === backdrop) closeModal();
  });
  document.addEventListener("keydown", (e) => {
    if (e.key === "Escape") closeModal();
  });
}

function navigate(hash) {
  if (window.location.hash === hash) {
    parseHashAndRender();
  } else {
    window.location.hash = hash;
  }
}

function parseHashAndRender() {
  const raw = (window.location.hash || "#overview").replace(/^#/, "");
  const parts = raw.split("/").filter(Boolean);
  const head = parts[0] || "overview";

  if (head === "season") {
    state.view = "season";
    if (parts[1] && state.data.seasons[parts[1]]) state.seasonYear = parts[1];
    state.seasonSubtab = parts[2] || "standings";
  } else if (head === "drafts") {
    state.view = "drafts";
    state.draftsSubtab = parts[1] === "explorer" ? "explorer" : "insights";
  } else if (head === "owner" && parts[1] && state.ownerById[parts[1]]) {
    state.view = "owner";
    state.selectedOwnerId = parts[1];
  } else if (["overview", "owners", "h2h", "records", "financials"].includes(head)) {
    state.view = head;
  } else {
    state.view = "overview";
  }

  document.querySelectorAll(".nav-btn").forEach((btn) => {
    const active = btn.dataset.view === state.view || (state.view === "owner" && btn.dataset.view === "owners");
    btn.classList.toggle("active", active);
  });

  render();
  window.scrollTo({ top: 0, behavior: "instant" });
}

function render() {
  const root = document.getElementById("app-root");
  switch (state.view) {
    case "overview":
      root.innerHTML = renderOverview();
      break;
    case "owners":
      root.innerHTML = renderOwners();
      break;
    case "owner":
      root.innerHTML = renderOwnerProfile(state.selectedOwnerId);
      break;
    case "season":
      root.innerHTML = renderSeason(state.seasonYear);
      break;
    case "drafts":
      root.innerHTML = renderDraftsHub();
      break;
    case "h2h":
      root.innerHTML = renderH2H();
      break;
    case "records":
      root.innerHTML = renderRecords();
      break;
    case "financials":
      root.innerHTML = renderFinancials();
      break;
  }
  attachViewListeners();
}

// ---------------------------------------------------------------------------
// 1. OVERVIEW VIEW (Champions Wall + 25-Year Finish Matrix)
// ---------------------------------------------------------------------------

function renderOverview() {
  const { meta, owners, seasons } = state.data;
  const yearsDesc = [...meta.years_covered].reverse();
  const yearsAsc = [...meta.years_covered];

  // Live 2026 Postseason Callout
  const curSzn = seasons[String(meta.current_season)];
  let liveBanner = "";
  if (curSzn && curSzn.status !== "complete") {
    const champGame = (curSzn.playoff_bracket || []).find((g) => g.bracket_type === "winners" && g.place_game === 1);
    const matchupTxt = champGame && champGame.team1 && champGame.team2
      ? `Championship Week ${champGame.week}: <strong>${esc(champGame.team1.owner_name)}</strong> (${esc(champGame.team1.team_name)}) vs. <strong>${esc(champGame.team2.owner_name)}</strong> (${esc(champGame.team2.team_name)})`
      : `Postseason in progress`;
    liveBanner = `
      <div class="notice notice-live">
        <div>
          <strong>${meta.current_season} Season Live (${esc(curSzn.status.replace("_", " "))}):</strong> ${matchupTxt}
          &nbsp;&bull;&nbsp; <a href="#season/${meta.current_season}/matrix">View Weeks 1–14 + Playoffs Matrix &rarr;</a>
        </div>
      </div>`;
  }

  // Trophy Leaders Summary Strip
  const topChamps = owners.filter((o) => o.career.championships > 0);
  const champChips = topChamps
    .map(
      (o) => `
      <button class="kpi-pill clickable-link" data-nav="#owner/${o.owner_id}">
        <span class="kpi-val">${o.career.championships}&#x1F3C6;</span>
        <span>${esc(o.name)}</span>
        <span class="muted mono" style="font-size:11px">(${o.career.championship_years.join(", ")})</span>
      </button>`
    )
    .join("");

  // Champions Timeline Cards
  const champCards = yearsDesc
    .map((yr) => {
      const s = seasons[String(yr)];
      const isLive = s.status !== "complete";
      const cov = s.matchup_coverage;
      const dotCls = cov === "full" ? "dot-full" : cov === "playoffs_only" ? "dot-po" : "dot-none";
      if (isLive) {
        const cg = (s.playoff_bracket || []).find((g) => g.bracket_type === "winners" && g.place_game === 1);
        return `
          <div class="champ-card live-card" data-nav="#season/${yr}/matrix">
            <div class="champ-top">
              <span class="champ-year">${yr}</span>
              <span class="badge badge-sleeper">LIVE WK 17</span>
            </div>
            <div class="champ-theme">${s.theme ? esc(s.theme) : `<span class="muted">No theme set</span>`}</div>
            <div class="champ-winner">${cg ? `${esc(cg.team1?.owner_name)} vs. ${esc(cg.team2?.owner_name)}` : "Postseason"}</div>
            <div class="champ-team">Championship Pending</div>
            <div class="champ-runner">Full Weeks 1–14 + Playoffs</div>
          </div>`;
      }
      return `
        <div class="champ-card" data-nav="#season/${yr}/standings">
          <div class="champ-top">
            <span class="champ-year">${yr}</span>
            <span style="display:flex;align-items:center;gap:5px">
              <span class="yp-dot ${dotCls}" title="${cov}"></span>
              <span class="champ-theme">${s.theme ? esc(s.theme) : `<span class="muted">No theme set</span>`}</span>
            </span>
          </div>
          <div class="champ-winner">&#x1F3C6; ${esc(s.champion?.owner_name || "—")}</div>
          <div class="champ-team">${esc(s.champion?.team_name || "")}</div>
          <div class="champ-runner">
            2nd: ${esc(s.runner_up?.owner_name || "—")} &bull; 3rd: ${esc(s.third_place?.owner_name || "—")}
            ${s.shit_king ? `<br/><span style="color:#e5dc7a">Shit King: ${esc(s.shit_king.owner_name)}</span>` : ""}
          </div>
        </div>`;
    })
    .join("");

  // 25-Year Finish Matrix
  const matrixHeaders = yearsAsc
    .map((yr) => {
      const s = seasons[String(yr)];
      return `<th><a href="#season/${yr}/standings" title="${esc(s.theme || "")}">${String(yr).slice(2)}</a></th>`;
    })
    .join("");

  const matrixRows = owners
    .map((o) => {
      const cells = yearsAsc
        .map((yr) => {
          const s = seasons[String(yr)];
          const row = s.standings.find((r) => r.owner_id === o.owner_id);
          if (!row) return `<td class="muted">&middot;</td>`;
          const rk = row.final_rank;
          if (rk === null) {
            return `<td><span class="rk-cell rk-po" title="${yr} Live (Seed #${row.reg_season_rank})">S${row.reg_season_rank}</span></td>`;
          }
          let cls = "rk-mid";
          if (rk === 1) cls = "rk-1";
          else if (rk === 2) cls = "rk-2";
          else if (rk === 3) cls = "rk-3";
          else if ((row.shit_king_penalty || 0) > 0) cls = "rk-sk";
          else if (rk === s.num_teams) cls = "rk-last";
          else if (row.made_playoffs) cls = "rk-po";
          return `<td><span class="rk-cell ${cls}" title="${esc(o.name)} (${yr}): ${ordinal(rk)} — ${esc(row.team_name)}">${rk}</span></td>`;
        })
        .join("");
      return `
        <tr>
          <td class="sticky-col">
            <button class="clickable-link" data-nav="#owner/${o.owner_id}">${esc(o.name)}</button>
            ${o.active ? "" : `<span class="muted" style="font-size:10px"> (ret)</span>`}
          </td>
          ${cells}
          <td class="mono">${o.career.championships || "—"}</td>
          <td class="mono">${fmtDec(o.career.avg_finish, 2)}</td>
          <td class="mono">${fmtMoney(o.career.total_net_prizes)}</td>
        </tr>`;
    })
    .join("");

  const fullYears = meta.years_covered.filter((y) => seasons[String(y)].matchup_coverage === "full");
  const poYears = meta.years_covered.filter((y) => seasons[String(y)].matchup_coverage === "playoffs_only");
  const noneYears = meta.years_covered.filter((y) => seasons[String(y)].matchup_coverage === "none");
  const rangeLabel = (arr) => (!arr.length ? "" : arr.length === 1 ? `${arr[0]}` : `${arr[0]}–${String(arr[arr.length - 1]).slice(2)}`);

  return `
    ${liveBanner}

    <div class="card">
      <div class="card-title">
        <span>All-Time Championship Roll</span>
        <span class="muted" style="font-weight:500;text-transform:none;letter-spacing:0">Completed Seasons (2002–2025)</span>
      </div>
      <div style="display:flex;gap:8px;flex-wrap:wrap">${champChips}</div>
    </div>

    <div class="card">
      <div class="card-title">
        <span>Season-by-Season Champions (2002–2026)</span>
        <span class="muted" style="font-size:11px;font-weight:500;text-transform:none;letter-spacing:0;display:flex;gap:12px;align-items:center;flex-wrap:wrap">
          <span><span class="yp-dot dot-full" style="display:inline-block;margin-right:4px"></span>Full Weeks 1–14 + Playoffs (${rangeLabel(fullYears)})</span>
          <span><span class="yp-dot dot-po" style="display:inline-block;margin-right:4px"></span>Yahoo Playoffs+Draft (${rangeLabel(poYears)})</span>
          <span><span class="yp-dot dot-none" style="display:inline-block;margin-right:4px"></span>Excel Finishes (${rangeLabel(noneYears)})</span>
        </span>
      </div>
      <div class="champs-grid">${champCards}</div>
    </div>

    <div class="card">
      <div class="card-title">
        <span>25-Year Finish Matrix</span>
        <span style="display:flex;gap:8px;flex-wrap:wrap;font-size:11px;font-weight:500;text-transform:none;letter-spacing:0">
          <span class="rk-cell rk-1">1st</span>
          <span class="rk-cell rk-2">2nd</span>
          <span class="rk-cell rk-3">3rd</span>
          <span class="rk-cell rk-po">Playoffs</span>
          <span class="rk-cell rk-last">Last</span>
          <span class="rk-cell rk-sk">Shit King</span>
        </span>
      </div>
      <div class="table-wrap">
        <table class="data-table matrix-table">
          <thead>
            <tr>
              <th class="sticky-col">Owner</th>
              ${matrixHeaders}
              <th>&#x1F3C6;</th>
              <th>Avg</th>
              <th>Net $</th>
            </tr>
          </thead>
          <tbody>${matrixRows}</tbody>
        </table>
      </div>
    </div>
  `;
}

// ---------------------------------------------------------------------------
// 2. FRANCHISES / ALL-TIME STANDINGS VIEW
// ---------------------------------------------------------------------------

function renderOwners() {
  const { owners } = state.data;
  const filtered = state.ownersFilter === "active" ? owners.filter((o) => o.active) : [...owners];
  const { key, dir } = state.ownersSort;

  const getVal = (o, k) => {
    const c = o.career;
    switch (k) {
      case "name": return o.name.toLowerCase();
      case "seasons": return c.seasons;
      case "championships": return c.championships;
      case "podium_finishes": return c.podium_finishes;
      case "playoff_appearances": return c.playoff_appearances;
      case "playoff_pct": return c.playoff_pct;
      case "avg_finish": return c.avg_finish ?? 999;
      case "last_places": return c.last_places;
      case "win_pct": return c.known_record.win_pct ?? -1;
      case "total_fees": return c.total_fees;
      case "total_net_prizes": return c.total_net_prizes;
      case "net_top3_profit": return c.net_top3_profit;
      default: return c.championships;
    }
  };

  filtered.sort((a, b) => {
    const va = getVal(a, key);
    const vb = getVal(b, key);
    if (va < vb) return dir === "asc" ? -1 : 1;
    if (va > vb) return dir === "asc" ? 1 : -1;
    return b.career.total_net_prizes - a.career.total_net_prizes;
  });

  const th = (k, label, align = "text-right") => {
    const active = state.ownersSort.key === k;
    const arrow = active ? (state.ownersSort.dir === "asc" ? " ▲" : " ▼") : "";
    return `<th class="sortable ${align} ${active ? "sort-active" : ""}" data-sort="${k}">${label}${arrow}</th>`;
  };

  const rowsHtml = filtered
    .map((o, idx) => {
      const c = o.career;
      const kr = c.known_record;
      const recStr = kr.seasons_with_record ? `${kr.wins}-${kr.losses}${kr.ties ? "-" + kr.ties : ""}` : "—";
      const h2hStr = kr.seasons_with_record ? `${kr.h2h_wins}-${kr.h2h_losses}` : "—";
      return `
        <tr>
          <td class="mono muted">${idx + 1}</td>
          <td class="sticky-col">
            <button class="clickable-link" data-nav="#owner/${o.owner_id}">${esc(o.name)}</button>
            ${o.active ? `<span class="badge badge-excel" style="margin-left:5px;font-size:9.5px">Active</span>` : ""}
          </td>
          <td class="dim">${esc(o.current_team_name)}</td>
          <td class="mono text-right">${c.seasons}</td>
          <td class="mono text-right" style="color:${c.championships ? "var(--amber-bright)" : "var(--text-muted)"};font-weight:700">${c.championships}</td>
          <td class="mono text-right">${c.runner_ups}</td>
          <td class="mono text-right">${c.third_places}</td>
          <td class="mono text-right">${c.podium_finishes} <span class="muted">(${fmtPct(c.podium_pct)})</span></td>
          <td class="mono text-right">${c.playoff_appearances} <span class="muted">(${fmtPct(c.playoff_pct)})</span></td>
          <td class="mono text-right">${fmtDec(c.avg_finish, 2)}</td>
          <td class="mono text-right">${c.best_finish ?? "—"} / ${c.worst_finish ?? "—"}</td>
          <td class="mono text-right">${c.last_places}</td>
          <td class="mono text-right" title="Known W-L across ${kr.seasons_with_record} seasons with records (H2H: ${h2hStr})">${recStr}</td>
          <td class="mono text-right">${fmtMoney(c.total_fees)}</td>
          <td class="mono text-right" style="color:var(--amber-bright);font-weight:600">${fmtMoney(c.total_net_prizes)}</td>
          <td class="mono text-right" style="color:${c.net_top3_profit >= 0 ? "var(--win)" : "var(--loss)"}">${fmtMoney(c.net_top3_profit, true)}</td>
        </tr>`;
    })
    .join("");

  return `
    <div class="section-header">
      <div>
        <h2 class="section-title">All-Time Franchise Leaderboard</h2>
        <p class="section-sub">Career totals across completed seasons (2002–2025). Click any owner for full franchise history, team names, and H2H splits.</p>
      </div>
      <div class="toggle-group">
        <button class="toggle-btn ${state.ownersFilter === "all" ? "active" : ""}" data-owner-filter="all">All Owners (${owners.length})</button>
        <button class="toggle-btn ${state.ownersFilter === "active" ? "active" : ""}" data-owner-filter="active">Active (${owners.filter((o) => o.active).length})</button>
      </div>
    </div>

    <div class="table-wrap">
      <table class="data-table">
        <thead>
          <tr>
            <th>#</th>
            <th class="sticky-col sortable ${state.ownersSort.key === "name" ? "sort-active" : ""}" data-sort="name">Owner</th>
            <th>Latest Team Name</th>
            ${th("seasons", "Szn")}
            ${th("championships", "Titles")}
            <th class="text-right">2nd</th>
            <th class="text-right">3rd</th>
            ${th("podium_finishes", "Podium")}
            ${th("playoff_appearances", "Playoffs")}
            ${th("avg_finish", "Avg Fin")}
            <th class="text-right">Best/Worst</th>
            ${th("last_places", "Last")}
            ${th("win_pct", "Known W-L")}
            ${th("total_fees", "Fees")}
            ${th("total_net_prizes", "Net Prizes")}
            ${th("net_top3_profit", "Top-3 Net")}
          </tr>
        </thead>
        <tbody>${rowsHtml}</tbody>
      </table>
    </div>
    <p class="muted" style="font-size:12px;margin-top:8px">
      Note: <em>Known W-L</em> reflects seasons with archived regular-season records (Yahoo 2020–2023 final-week teams + Sleeper 2024–2026 including league-median games).
      <em>Net Prizes</em> equals Top-3 payouts minus Shit King penalties (weekly high-score bonuses are not tracked per owner in Excel).
    </p>
  `;
}

// ---------------------------------------------------------------------------
// 2b. OWNER PROFILE VIEW
// ---------------------------------------------------------------------------

function renderOwnerProfile(oid) {
  const o = state.ownerById[oid];
  if (!o) return `<div class="card">Owner not found.</div>`;
  const c = o.career;
  const { seasons, head_to_head } = state.data;

  // Build SVG finish trajectory sparkline
  const points = [];
  for (const yr of o.seasons_played) {
    const s = seasons[String(yr)];
    const row = s.standings.find((r) => r.owner_id === oid);
    if (row && row.final_rank !== null) {
      points.push({ yr, rk: row.final_rank, max: s.num_teams || 12 });
    }
  }
  let svgSpark = "";
  if (points.length >= 2) {
    const W = 760, H = 135, padL = 32, padR = 16, padT = 16, padB = 26;
    const xStep = (W - padL - padR) / (points.length - 1);
    const yFor = (rk) => padT + ((rk - 1) / 11) * (H - padT - padB);
    const poly = points.map((p, i) => `${(padL + i * xStep).toFixed(1)},${yFor(p.rk).toFixed(1)}`).join(" ");
    const dots = points
      .map((p, i) => {
        const cx = (padL + i * xStep).toFixed(1);
        const cy = yFor(p.rk).toFixed(1);
        const fill = p.rk === 1 ? "#f5c45e" : p.rk <= 3 ? "#86efac" : p.rk >= p.max ? "#f87171" : "#60a5fa";
        return `<circle cx="${cx}" cy="${cy}" r="${p.rk === 1 ? 5 : 3.5}" fill="${fill}"><title>${p.yr}: ${ordinal(p.rk)}</title></circle>
                <text x="${cx}" y="${H - 6}" text-anchor="middle" fill="#7c8aa1" font-size="9" font-family="IBM Plex Mono">${String(p.yr).slice(2)}</text>`;
      })
      .join("");
    svgSpark = `
      <div class="card">
        <div class="card-title"><span>Career Finish Trajectory (1st at Top)</span></div>
        <div style="overflow-x:auto">
          <svg viewBox="0 0 ${W} ${H}" style="width:100%;max-width:${W}px;height:auto;display:block">
            <line x1="${padL}" y1="${yFor(1)}" x2="${W - padR}" y2="${yFor(1)}" stroke="rgba(229,169,60,0.3)" stroke-dasharray="3,3" />
            <line x1="${padL}" y1="${yFor(6)}" x2="${W - padR}" y2="${yFor(6)}" stroke="rgba(74,141,248,0.25)" stroke-dasharray="3,3" />
            <line x1="${padL}" y1="${yFor(12)}" x2="${W - padR}" y2="${yFor(12)}" stroke="rgba(224,83,93,0.25)" stroke-dasharray="3,3" />
            <text x="4" y="${yFor(1) + 3}" fill="#e5a93c" font-size="9" font-family="IBM Plex Mono">1st</text>
            <text x="4" y="${yFor(6) + 3}" fill="#60a5fa" font-size="9" font-family="IBM Plex Mono">6th</text>
            <text x="4" y="${yFor(12) + 3}" fill="#e0535d" font-size="9" font-family="IBM Plex Mono">12th</text>
            <polyline fill="none" stroke="#4a8df8" stroke-width="2" points="${poly}" />
            ${dots}
          </svg>
        </div>
      </div>`;
  }

  // Season-by-season log
  const sznRows = [...o.seasons_played]
    .reverse()
    .map((yr) => {
      const s = seasons[String(yr)];
      const r = s.standings.find((x) => x.owner_id === oid);
      const rec = r.wins !== null ? `${r.wins}-${r.losses}${r.ties ? "-" + r.ties : ""}` : "—";
      const h2h = r.h2h_wins !== null && s.league_median_scoring ? `${r.h2h_wins}-${r.h2h_losses}` : "—";
      return `
        <tr>
          <td class="mono"><a href="#season/${yr}/standings">${yr}</a></td>
          <td class="dim">${s.theme ? esc(s.theme) : `<span class="muted">—</span>`}</td>
          <td>${platformBadge(s.platform)}</td>
          <td>${esc(r.team_name)}</td>
          <td class="mono text-right" style="font-weight:700">${r.final_rank ? ordinal(r.final_rank) : `Live (#${r.reg_season_rank})`}</td>
          <td class="text-center">${r.made_playoffs ? `<span class="badge badge-sleeper">Yes</span>` : `<span class="muted">No</span>`}</td>
          <td class="mono text-right">${rec}</td>
          <td class="mono text-right">${h2h}</td>
          <td class="mono text-right">${r.points_for !== null ? fmtDec(r.points_for) : "—"}</td>
          <td class="mono text-right">${r.payout_net !== null ? fmtMoney(r.payout_net, true) : "—"}</td>
        </tr>`;
    })
    .join("");

  // Personal H2H splits
  const oppMap = head_to_head[oid] || {};
  const oppRows = Object.entries(oppMap)
    .sort((a, b) => (b[1].wins - b[1].losses) - (a[1].wins - a[1].losses))
    .map(([oppId, rec]) => {
      const opp = state.ownerById[oppId];
      const diff = rec.wins - rec.losses;
      return `
        <tr>
          <td><button class="clickable-link" data-nav="#owner/${oppId}">${esc(opp?.name || oppId)}</button></td>
          <td class="mono text-right" style="color:${diff > 0 ? "var(--win)" : diff < 0 ? "var(--loss)" : "var(--text-dim)"};font-weight:600">${rec.wins}-${rec.losses}${rec.ties ? "-" + rec.ties : ""}</td>
          <td class="mono text-right">${rec.playoff_wins}-${rec.playoff_losses}</td>
          <td class="mono text-right">${fmtDec(rec.points_for, 1)}</td>
          <td class="mono text-right">${fmtDec(rec.points_against, 1)}</td>
          <td class="mono text-right muted">${rec.last_meeting_year || "—"}</td>
        </tr>`;
    })
    .join("");

  return `
    <div class="section-header">
      <div>
        <div style="margin-bottom:4px"><a href="#owners">&larr; All Franchises</a></div>
        <h2 class="section-title">${esc(o.name)} ${o.co_owner ? `<span class="dim" style="font-size:15px">(co-owner: ${esc(o.co_owner)})</span>` : ""}</h2>
        <p class="section-sub">
          Current Team: <strong>${esc(o.current_team_name)}</strong> &bull;
          Active ${o.first_season}–${o.last_season} &bull;
          ${o.active ? `<span class="badge badge-excel">Active Franchise</span>` : `<span class="badge badge-muted">Retired Franchise</span>`}
        </p>
      </div>
    </div>

    <div class="kpi-grid">
      <div class="stat-tile"><div class="st-lbl">Championships</div><div class="st-val" style="color:var(--amber-bright)">${c.championships}</div><div class="st-sub">${c.championship_years.join(", ") || "None yet"}</div></div>
      <div class="stat-tile"><div class="st-lbl">Playoffs</div><div class="st-val">${c.playoff_appearances}/${c.seasons}</div><div class="st-sub">${fmtPct(c.playoff_pct)} &bull; Max streak: ${c.longest_playoff_streak}</div></div>
      <div class="stat-tile"><div class="st-lbl">Avg Finish</div><div class="st-val">${fmtDec(c.avg_finish, 2)}</div><div class="st-sub">Best: ${ordinal(c.best_finish)} &bull; Worst: ${ordinal(c.worst_finish)}</div></div>
      <div class="stat-tile"><div class="st-lbl">Net Top-3 Prizes</div><div class="st-val" style="color:var(--amber-bright)">${fmtMoney(c.total_net_prizes)}</div><div class="st-sub">Fees: ${fmtMoney(c.total_fees)}${c.total_shit_king_penalties ? ` • Shit King: -${fmtMoney(c.total_shit_king_penalties)}` : ""}</div></div>
      <div class="stat-tile"><div class="st-lbl">Podium Rate</div><div class="st-val">${fmtPct(c.podium_pct)}</div><div class="st-sub">${c.championships} 1st • ${c.runner_ups} 2nd • ${c.third_places} 3rd</div></div>
    </div>

    ${svgSpark}

    <div class="two-col">
      <div class="card">
        <div class="card-title"><span>Season-by-Season Log</span></div>
        <div class="table-wrap">
          <table class="data-table">
            <thead>
              <tr>
                <th>Year</th><th>Theme</th><th>Source</th><th>Team</th>
                <th class="text-right">Finish</th><th class="text-center">PO</th>
                <th class="text-right">W-L</th><th class="text-right">H2H</th>
                <th class="text-right">PF</th><th class="text-right">Payout</th>
              </tr>
            </thead>
            <tbody>${sznRows}</tbody>
          </table>
        </div>
      </div>

      <div class="card">
        <div class="card-title"><span>Head-to-Head vs. League</span><span class="muted" style="font-size:11px;font-weight:400;text-transform:none">Archived matchups (${Math.min(...state.data.meta.years_covered.filter((y) => state.data.meta.data_coverage[String(y)]?.has_matchups))}–${state.data.meta.current_season})</span></div>
        ${oppRows ? `
        <div class="table-wrap">
          <table class="data-table">
            <thead>
              <tr>
                <th>Opponent</th><th class="text-right">W-L</th><th class="text-right">Playoffs</th>
                <th class="text-right">PF</th><th class="text-right">PA</th><th class="text-right">Last</th>
              </tr>
            </thead>
            <tbody>${oppRows}</tbody>
          </table>
        </div>` : `<p class="muted">No archived head-to-head matchup data for this owner yet (2002–2019 matchups not yet archived; H2H will expand as earlier seasons are added).</p>`}
      </div>
    </div>
    ${renderOwnerDraftFavoritesCard(oid)}
  `;
}

function renderOwnerDraftFavoritesCard(oid) {
  const od = state.data.draft_insights?.by_owner?.[oid];
  if (!od || !od.favorite_players?.length) return "";
  const favRows = od.favorite_players
    .slice(0, 6)
    .map((p) => {
      const meta = p.avg_auction_cost !== null
        ? `Avg ${fmtMoney(p.avg_auction_cost)} (max ${fmtMoney(p.max_auction_cost)})`
        : (p.best_snake_pick ? `Best pick #${p.best_snake_pick}` : "");
      return `
        <tr>
          <td><strong>${esc(p.player_name)}</strong> ${posBadge(p.position)}</td>
          <td class="mono text-right" style="color:var(--amber-bright);font-weight:700">${p.count}&times;</td>
          <td class="mono dim">${esc(p.years.join(", "))}</td>
          <td class="mono text-right muted">${meta}</td>
        </tr>`;
    })
    .join("");

  const maxBidTxt = od.auction_summary?.max_bid
    ? `Top Auction Bid: <strong>${esc(od.auction_summary.max_bid.player_name)}</strong> (${fmtMoney(od.auction_summary.max_bid.cost)}, ${od.auction_summary.max_bid.year})`
    : "";

  return `
    <div class="card">
      <div class="card-title">
        <span>Favorite / Most-Drafted Players (${od.drafts_count} Drafts Archived)</span>
        <span class="muted" style="font-size:11.5px;font-weight:500;text-transform:none;letter-spacing:0">${maxBidTxt}</span>
      </div>
      <div class="table-wrap">
        <table class="data-table">
          <thead><tr><th>Player</th><th class="text-right">Times Drafted</th><th>Years</th><th class="text-right">Price / Pick</th></tr></thead>
          <tbody>${favRows}</tbody>
        </table>
      </div>
    </div>`;
}

// ---------------------------------------------------------------------------
// 3. SEASON EXPLORER VIEW
// ---------------------------------------------------------------------------

function renderSeason(yearStr) {
  const { meta, seasons } = state.data;
  const s = seasons[yearStr];
  if (!s) return `<div class="card">Season ${esc(yearStr)} not found.</div>`;

  // Year picker strip
  const yearPills = [...meta.years_covered]
    .reverse()
    .map((yr) => {
      const sz = seasons[String(yr)];
      const dot = sz.matchup_coverage === "full" ? "dot-full" : sz.matchup_coverage === "playoffs_only" ? "dot-po" : "dot-none";
      return `
        <button class="year-pill ${String(yr) === yearStr ? "active" : ""}" data-nav="#season/${yr}/${state.seasonSubtab}">
          <span class="yp-yr">${yr}</span>
          <span class="yp-sub">${sz.theme ? esc(sz.theme) : "—"}</span>
          <span class="yp-dot ${dot}"></span>
        </button>`;
    })
    .join("");

  // Coverage honesty banner
  let coverageNotice = "";
  if (s.platform === "yahoo" && s.matchup_coverage === "full") {
    coverageNotice = `
      <div class="notice notice-info">
        <div>
          <strong>Yahoo Full Season Archive (${s.year}):</strong> All ${s.regular_season_weeks_available.length} regular-season weeks (6 matchups/week) and Playoff Weeks ${s.playoff_weeks_available.join("–")} are verified from Yahoo HTML, with actual &amp; projected scores, full 9-game bracket, auction draft, Record Book, and Week ${s.featured_box_score?.week || 17} starter box score.
        </div>
      </div>`;
  } else if (s.matchup_coverage === "playoffs_only") {
    coverageNotice = `
      <div class="notice notice-info">
        <div>
          <strong>Yahoo HTML Snapshot (${s.year}):</strong> Includes final standings, complete 9-game playoff bracket, 204-pick auction draft, recent transactions, featured Week ${s.featured_box_score?.week || 17} box score, and Record Book.
          <strong>Regular-season Weeks 1–14 matchup scores are not present in the saved Yahoo HTML</strong> and are intentionally left blank rather than fabricated.
        </div>
      </div>`;
  } else if (s.matchup_coverage === "none") {
    coverageNotice = `
      <div class="notice notice-warn">
        <div>
          <strong>Excel Historical Summary Only (${s.year}):</strong> Final finishes, playoff qualifiers, and financials are verified from the master workbook. Weekly matchup scores, drafts, and brackets are not yet archived for this season.
        </div>
      </div>`;
  } else if (s.status !== "complete") {
    coverageNotice = `
      <div class="notice notice-live">
        <div>
          <strong>${s.year} Postseason In Progress:</strong> Regular-season Weeks 1–14 and Playoff Weeks 15–16 are complete. Week 17 Championship &amp; placement matchups are scheduled.
        </div>
      </div>`;
  }

  if (s.override_note) {
    coverageNotice = `
      <div class="notice notice-warn">
        <div>
          <strong>Canonical Standings Override (${s.year}):</strong> ${esc(s.override_note)}
        </div>
      </div>` + coverageNotice;
  }

  // Financials line
  const fin = s.financials || {};
  const finSummary = fin.entry_fee !== null
    ? `Fee: <strong>${fmtMoney(fin.entry_fee)}</strong> &bull; 1st: <strong>${fmtMoney(fin.payouts?.first)}</strong> &bull; 2nd: <strong>${fmtMoney(fin.payouts?.second)}</strong> &bull; 3rd: <strong>${fmtMoney(fin.payouts?.third)}</strong>${fin.weekly_prize ? ` &bull; Weekly: <strong>${fmtMoney(fin.weekly_prize)}</strong>` : ""}${fin.shit_king_penalty ? ` &bull; Shit King: <strong>${fmtMoney(fin.shit_king_penalty)}</strong>` : ""}`
    : `<span class="muted">Financials not yet entered in summary workbook for ${s.year}.</span>`;

  // Sub-tabs
  const tabs = [
    { id: "standings", label: "Standings" },
    { id: "matrix", label: s.matchup_coverage === "full" ? "Weeks 1–14 + Playoffs Matrix" : "Weekly Matrix & Matchups" },
    { id: "bracket", label: `Playoff Bracket${s.playoff_bracket.length ? ` (${s.playoff_bracket.length})` : ""}` },
    { id: "draft", label: `Draft Board${s.draft ? ` (${s.draft.total_picks})` : ""}` },
    { id: "transactions", label: `Transactions${s.transactions.length ? ` (${s.transactions.length})` : ""}` },
  ];
  if (s.recordbook && s.recordbook.length) {
    tabs.push({ id: "recordbook", label: "Yahoo Record Book" });
  }
  if (!tabs.some((t) => t.id === state.seasonSubtab)) {
    state.seasonSubtab = "standings";
  }

  const subtabHtml = tabs
    .map(
      (t) => `<button class="subtab-btn ${state.seasonSubtab === t.id ? "active" : ""}" data-nav="#season/${yearStr}/${t.id}">${t.label}</button>`
    )
    .join("");

  let bodyHtml = "";
  switch (state.seasonSubtab) {
    case "standings": bodyHtml = renderSeasonStandings(s); break;
    case "matrix": bodyHtml = renderSeasonWeeklyMatrix(s); break;
    case "bracket": bodyHtml = renderSeasonBracket(s); break;
    case "draft": bodyHtml = renderSeasonDraft(s); break;
    case "transactions": bodyHtml = renderSeasonTransactions(s); break;
    case "recordbook": bodyHtml = renderSeasonRecordbook(s); break;
  }

  return `
    <div class="year-grid">${yearPills}</div>

    <div class="season-hero">
      <div>
        <div style="display:flex;align-items:center;gap:8px;flex-wrap:wrap;margin-bottom:6px">
          ${platformBadge(s.platform)}
          ${coverageBadge(s.matchup_coverage)}
          ${s.draft_type ? `<span class="badge badge-muted">${esc(s.draft_type.toUpperCase())} Draft</span>` : ""}
          ${s.league_median_scoring ? `<span class="badge badge-muted">League Median Scoring</span>` : ""}
        </div>
        <h2 class="section-title" style="font-size:28px">${s.year} &mdash; ${esc(s.league_name)}</h2>
        <p class="section-sub">
          ${s.num_teams} Teams &bull; ${s.playoff_teams} Playoff Spots &bull; ${
            s.theme
              ? `Theme: <strong>${esc(s.theme)}</strong>${s.theme_note ? ` <span class="muted" style="cursor:help" title="${esc(s.theme_note)}">&#9432;</span>` : ""}`
              : `<span class="muted">No theme set</span>`
          }
        </p>
        <p style="margin:10px 0 0;font-size:12.5px;color:var(--text-dim)">${finSummary}</p>
      </div>

      <div class="podium-row">
        <div class="podium-box p1">
          <div class="podium-lbl">&#x1F3C6; Champion</div>
          <div class="podium-owner">${s.champion ? `<button class="clickable-link" data-nav="#owner/${s.champion.owner_id}">${esc(s.champion.owner_name)}</button>` : (s.status !== "complete" ? "TBD (Wk 17)" : "—")}</div>
          <div class="podium-team">${esc(s.champion?.team_name || "")}</div>
        </div>
        <div class="podium-box p2">
          <div class="podium-lbl">2nd Place</div>
          <div class="podium-owner">${s.runner_up ? `<button class="clickable-link" data-nav="#owner/${s.runner_up.owner_id}">${esc(s.runner_up.owner_name)}</button>` : "—"}</div>
          <div class="podium-team">${esc(s.runner_up?.team_name || "")}</div>
        </div>
        <div class="podium-box p3">
          <div class="podium-lbl">3rd Place</div>
          <div class="podium-owner">${s.third_place ? `<button class="clickable-link" data-nav="#owner/${s.third_place.owner_id}">${esc(s.third_place.owner_name)}</button>` : "—"}</div>
          <div class="podium-team">${esc(s.third_place?.team_name || "")}</div>
        </div>
        ${s.shit_king ? `
        <div class="podium-box psk">
          <div class="podium-lbl" style="color:#e5dc7a">Shit King (-${fmtMoney(s.shit_king.penalty)})</div>
          <div class="podium-owner"><button class="clickable-link" data-nav="#owner/${s.shit_king.owner_id}">${esc(s.shit_king.owner_name)}</button></div>
          <div class="podium-team">${esc(s.shit_king.team_name)}</div>
        </div>` : ""}
      </div>
    </div>

    ${coverageNotice}

    <div class="subtabs">${subtabHtml}</div>

    ${bodyHtml}
  `;
}

function renderSeasonStandings(s) {
  const hasPts = s.standings.some((r) => r.points_for !== null);
  const hasMaxPf = s.standings.some((r) => r.max_points_for !== null);
  const hasRec = s.standings.some((r) => r.wins !== null);
  const hasMissingRec = hasRec && s.standings.some((r) => r.wins === null);
  const hasMoves = s.standings.some((r) => r.moves !== null);
  const hasMedian = s.league_median_scoring;
  const maxPfUnavailableTip = "Max PF (optimal lineup points) is unavailable in Yahoo exports";

  const rows = s.standings
    .map((r) => {
      const rk = r.final_rank;
      let rkCls = "rk-mid";
      if (rk === 1) rkCls = "rk-1";
      else if (rk === 2) rkCls = "rk-2";
      else if (rk === 3) rkCls = "rk-3";
      else if ((r.shit_king_penalty || 0) > 0) rkCls = "rk-sk";
      else if (rk === s.num_teams) rkCls = "rk-last";
      else if (r.made_playoffs) rkCls = "rk-po";

      const wl = r.wins !== null ? `${r.wins}-${r.losses}${r.ties ? "-" + r.ties : ""}` : "—";
      const wlTip = r.wins === null && s.platform === "yahoo"
        ? ` title="Regular-season W-L not present in saved Yahoo HTML (team did not play in final week's scoreboard)"`
        : "";
      const h2h = r.h2h_wins !== null ? `${r.h2h_wins}-${r.h2h_losses}${r.h2h_ties ? "-" + r.h2h_ties : ""}` : "—";
      const med = r.median_wins !== null ? `${r.median_wins}-${r.median_losses}` : "—";
      const maxPfTip = r.max_points_for === null && s.platform === "yahoo" ? ` title="${maxPfUnavailableTip}"` : "";

      return `
        <tr>
          <td class="mono"><span class="rk-cell ${rkCls}">${rk ?? "—"}</span></td>
          <td class="mono muted">${r.reg_season_rank ? `#${r.reg_season_rank}` : "—"}</td>
          <td class="sticky-col">
            <button class="clickable-link" data-nav="#owner/${r.owner_id}">${esc(r.owner_name)}</button>
            ${r.co_owner ? `<span class="muted" style="font-size:11px"> + ${esc(r.co_owner)}</span>` : ""}
          </td>
          <td class="dim">${esc(r.team_name)}</td>
          <td class="text-center">${r.made_playoffs ? `<span class="badge badge-sleeper">Playoffs</span>` : `<span class="muted">—</span>`}</td>
          ${hasRec ? `<td class="mono text-right${r.wins === null ? " muted" : ""}"${wlTip}>${wl}</td>` : ""}
          ${hasMedian ? `<td class="mono text-right dim">${h2h}</td><td class="mono text-right dim">${med}</td>` : ""}
          ${hasPts ? `
            <td class="mono text-right" style="font-weight:600">${fmtDec(r.points_for)}</td>
            <td class="mono text-right dim">${fmtDec(r.points_against)}</td>
            <td class="mono text-right muted"${maxPfTip}>${r.max_points_for !== null ? fmtDec(r.max_points_for) : "—"}</td>
            <td class="mono text-right">${r.weekly_high_scores ?? "—"}</td>
          ` : ""}
          ${hasMoves ? `
            <td class="mono text-right">${r.moves ?? "—"}</td>
            <td class="mono text-right">${r.trades ?? "—"}</td>
            <td class="mono text-right">${r.waiver_budget_remaining !== null ? fmtMoney(r.waiver_budget_remaining) : "—"}</td>
          ` : ""}
          <td class="mono text-right" style="color:${(r.payout_net || 0) > 0 ? "var(--amber-bright)" : (r.payout_net || 0) < 0 ? "#e5dc7a" : "var(--text-muted)"};font-weight:${r.payout_net ? 700 : 400}">
            ${r.payout_net !== null ? fmtMoney(r.payout_net, true) : "—"}
          </td>
        </tr>`;
    })
    .join("");

  const footnotes = [];
  if (hasPts && !hasMaxPf && s.platform === "yahoo") {
    footnotes.push("Max PF (optimal lineup points) is unavailable in Yahoo exports.");
  }
  if (hasMissingRec && s.platform === "yahoo") {
    footnotes.push("Teams showing — for Record finished in the penultimate week and did not appear in the final week's saved Yahoo scoreboard.");
  }

  return `
    <div class="table-wrap">
      <table class="data-table">
        <thead>
          <tr>
            <th>Fin</th>
            <th>Seed</th>
            <th class="sticky-col">Owner</th>
            <th>Team Name</th>
            <th class="text-center">Playoffs</th>
            ${hasRec ? `<th class="text-right">Record</th>` : ""}
            ${hasMedian ? `<th class="text-right">H2H</th><th class="text-right">Median</th>` : ""}
            ${hasPts ? `<th class="text-right">PF</th><th class="text-right">PA</th><th class="text-right"${!hasMaxPf && s.platform === "yahoo" ? ` title="${maxPfUnavailableTip}" style="cursor:help"` : ""}>Max PF${!hasMaxPf && s.platform === "yahoo" ? " &#9432;" : ""}</th><th class="text-right">Wk Hi</th>` : ""}
            ${hasMoves ? `<th class="text-right">Moves</th><th class="text-right">Trades</th><th class="text-right">FAAB Left</th>` : ""}
            <th class="text-right">Net Payout</th>
          </tr>
        </thead>
        <tbody>${rows}</tbody>
      </table>
    </div>
    ${footnotes.length ? `<p class="muted" style="font-size:12px;margin-top:8px">${footnotes.join(" ")}</p>` : ""}
    ${renderCumulativePointsRaceCard(s)}
  `;
}

function computeCumulativePointsRace(s) {
  if (!s || s.matchup_coverage !== "full" || !s.matchups_by_week) return null;

  const regWeeks = Object.keys(s.matchups_by_week)
    .map((w) => Number(w))
    .filter((wk) => {
      const games = s.matchups_by_week[String(wk)] || [];
      return games.some((g) => !g.is_playoff && g.played);
    })
    .sort((a, b) => a - b);

  if (regWeeks.length < 2) return null;

  const standingMap = {};
  for (const r of s.standings || []) {
    standingMap[r.owner_id] = r;
  }

  const weeklyScores = {}; // owner_id -> { wk -> pts }
  const ownerNames = {};

  for (const wk of regWeeks) {
    const games = s.matchups_by_week[String(wk)] || [];
    for (const g of games) {
      if (g.is_playoff || !g.played) continue;
      for (const side of [g.team1, g.team2]) {
        if (!side || !side.owner_id) continue;
        if (!weeklyScores[side.owner_id]) weeklyScores[side.owner_id] = {};
        weeklyScores[side.owner_id][wk] = Number(side.points) || 0;
        if (!ownerNames[side.owner_id]) {
          ownerNames[side.owner_id] = standingMap[side.owner_id]?.owner_name || side.owner_name || side.owner_id;
        }
      }
    }
  }

  const ownerIds = Object.keys(weeklyScores);
  if (!ownerIds.length) return null;

  const series = ownerIds.map((oid) => {
    let cum = 0;
    const points = regWeeks.map((wk) => {
      const wkPts = weeklyScores[oid][wk] ?? 0;
      cum = Math.round((cum + wkPts) * 100) / 100;
      return { week: wk, wkPts, cumPts: cum };
    });
    const st = standingMap[oid];
    return {
      owner_id: oid,
      owner_name: ownerNames[oid],
      team_name: st?.team_name || "",
      final_rank: st?.final_rank ?? null,
      points,
      totalPts: cum,
      color: "#94a3b8",
    };
  });

  series.sort((a, b) => b.totalPts - a.totalPts || a.owner_name.localeCompare(b.owner_name));
  series.forEach((entry, idx) => {
    entry.rankByPts = idx + 1;
    entry.color = RACE_PALETTE[idx % RACE_PALETTE.length];
  });

  return { weeks: regWeeks, series };
}

function getRaceSelection(yearStr, race) {
  const validIds = new Set(race.series.map((x) => x.owner_id));
  if (!state.raceSelectionByYear[yearStr]) {
    state.raceSelectionByYear[yearStr] = new Set(race.series.slice(0, 3).map((x) => x.owner_id));
  } else {
    // Ensure stored IDs belong to this season
    const cleaned = new Set([...state.raceSelectionByYear[yearStr]].filter((id) => validIds.has(id)));
    state.raceSelectionByYear[yearStr] = cleaned;
  }
  return state.raceSelectionByYear[yearStr];
}

function renderPointsRaceInner(s, race) {
  const yearStr = String(s.year);
  const selected = getRaceSelection(yearStr, race);
  const activeSeries = race.series.filter((x) => selected.has(x.owner_id));
  const weeks = race.weeks;

  const W = 880, H = 340;
  const padL = 56, padR = 128, padT = 20, padB = 34;
  const plotW = W - padL - padR;
  const plotH = H - padT - padB;

  const maxSource = activeSeries.length ? activeSeries : race.series;
  const rawMax = Math.max(...maxSource.map((x) => x.totalPts), 200);
  const yStep = rawMax > 2200 ? 500 : rawMax > 1400 ? 400 : rawMax > 800 ? 250 : 200;
  const maxY = Math.ceil((rawMax * 1.05) / yStep) * yStep;

  const xForIdx = (i) => padL + (weeks.length > 1 ? (i / (weeks.length - 1)) * plotW : plotW / 2);
  const yForVal = (v) => padT + plotH - (v / Math.max(1, maxY)) * plotH;

  // Y gridlines & ticks
  const yTicks = [];
  for (let v = 0; v <= maxY; v += yStep) {
    const y = yForVal(v);
    yTicks.push(`
      <line x1="${padL}" y1="${y.toFixed(1)}" x2="${W - padR}" y2="${y.toFixed(1)}" stroke="rgba(148,163,184,0.13)" stroke-width="1" />
      <text x="${padL - 8}" y="${(y + 3.5).toFixed(1)}" text-anchor="end" fill="#8b99b0" font-size="10.5" font-family="IBM Plex Mono, monospace">${v.toLocaleString("en-US")}</text>
    `);
  }

  // X gridlines & week labels
  const xTicks = weeks.map((wk, i) => {
    const x = xForIdx(i);
    return `
      <line x1="${x.toFixed(1)}" y1="${padT}" x2="${x.toFixed(1)}" y2="${H - padB}" stroke="rgba(148,163,184,0.07)" stroke-width="1" />
      <text x="${x.toFixed(1)}" y="${H - padB + 17}" text-anchor="middle" fill="#8b99b0" font-size="10.5" font-family="IBM Plex Mono, monospace">W${wk}</text>
    `;
  });

  // Compute collision-free right-side end labels for active series
  const endLabels = activeSeries
    .map((entry) => {
      const last = entry.points[entry.points.length - 1];
      return {
        entry,
        y: yForVal(last.cumPts),
        rawY: yForVal(last.cumPts),
      };
    })
    .sort((a, b) => a.y - b.y);

  const minLabelGap = 15;
  for (let pass = 0; pass < 4; pass++) {
    for (let i = 1; i < endLabels.length; i++) {
      if (endLabels[i].y - endLabels[i - 1].y < minLabelGap) {
        const push = (minLabelGap - (endLabels[i].y - endLabels[i - 1].y)) / 2;
        endLabels[i - 1].y -= push;
        endLabels[i].y += push;
      }
    }
    for (const lbl of endLabels) {
      lbl.y = Math.max(padT + 6, Math.min(H - padB - 4, lbl.y));
    }
  }

  const labelYById = {};
  for (const lbl of endLabels) labelYById[lbl.entry.owner_id] = lbl.y;

  // Render lines bottom-to-top so #1 leader draws cleanly on top
  const drawOrder = [...activeSeries].reverse();
  const linesSvg = drawOrder
    .map((entry) => {
      const ptsStr = entry.points
        .map((pt, i) => `${xForIdx(i).toFixed(1)},${yForVal(pt.cumPts).toFixed(1)}`)
        .join(" ");
      const lastX = xForIdx(entry.points.length - 1);
      const lastRawY = yForVal(entry.totalPts);
      const lblY = labelYById[entry.owner_id] ?? lastRawY;
      const shortName = entry.owner_name.length > 13 ? entry.owner_name.slice(0, 12) + "…" : entry.owner_name;

      const dots = entry.points
        .map((pt, i) => {
          const cx = xForIdx(i);
          const cy = yForVal(pt.cumPts);
          const nativeTip = `${entry.owner_name} • Week ${pt.week}: ${fmtDec(pt.wkPts)} pts (Cumulative: ${pt.cumPts.toLocaleString("en-US", { minimumFractionDigits: 2, maximumFractionDigits: 2 })})`;
          return `
            <g class="race-pt-group" tabindex="0"
               data-race-owner="${esc(entry.owner_name)}"
               data-race-color="${entry.color}"
               data-race-wk="${pt.week}"
               data-race-pts="${fmtDec(pt.wkPts)}"
               data-race-cum="${pt.cumPts.toLocaleString("en-US", { minimumFractionDigits: 2, maximumFractionDigits: 2 })}">
              <title>${esc(nativeTip)}</title>
              <circle class="race-hit" cx="${cx.toFixed(1)}" cy="${cy.toFixed(1)}" r="10" fill="transparent" />
              <circle class="race-dot" cx="${cx.toFixed(1)}" cy="${cy.toFixed(1)}" r="3.6" fill="${entry.color}" stroke="#0c1017" stroke-width="1.5" />
            </g>`;
        })
        .join("");

      return `
        <g class="race-series">
          <polyline fill="none" stroke="${entry.color}" stroke-width="2.5" stroke-linecap="round" stroke-linejoin="round" stroke-opacity="0.92" points="${ptsStr}" />
          ${dots}
          <line x1="${(lastX + 5).toFixed(1)}" y1="${lastRawY.toFixed(1)}" x2="${(lastX + 11).toFixed(1)}" y2="${lblY.toFixed(1)}" stroke="${entry.color}" stroke-opacity="0.45" stroke-width="1" />
          <text x="${(lastX + 14).toFixed(1)}" y="${(lblY + 3.5).toFixed(1)}" fill="${entry.color}" font-size="10.5" font-family="Inter, sans-serif" font-weight="600">${esc(shortName)} <tspan fill="#9aa7bd" font-family="IBM Plex Mono, monospace" font-weight="500">${Math.round(entry.totalPts).toLocaleString("en-US")}</tspan></text>
        </g>`;
    })
    .join("");

  const emptyHint = !activeSeries.length
    ? `<text x="${padL + plotW / 2}" y="${padT + plotH / 2}" text-anchor="middle" fill="#6c7a91" font-size="13" font-family="Inter, sans-serif">Click any owner pill below to plot their weekly scoring pace</text>`
    : "";

  const pillsHtml = race.series
    .map((entry) => {
      const isActive = selected.has(entry.owner_id);
      return `
        <button type="button"
                class="race-pill ${isActive ? "active" : ""}"
                data-race-toggle="${esc(entry.owner_id)}"
                aria-pressed="${isActive ? "true" : "false"}"
                style="--pill-color:${entry.color}"
                title="${esc(entry.owner_name)} (${esc(entry.team_name)}) — #${entry.rankByPts} regular-season PF: ${fmtDec(entry.totalPts)}">
          <span class="race-pill-dot" aria-hidden="true"></span>
          <span class="race-pill-name">${esc(entry.owner_name)}</span>
          <span class="race-pill-pts mono">${Math.round(entry.totalPts).toLocaleString("en-US")}</span>
        </button>`;
    })
    .join("");

  return `
    <div class="race-chart-wrap" id="race-chart-wrap">
      <svg class="chart-svg race-svg" viewBox="0 0 ${W} ${H}" role="img" aria-label="${s.year} Cumulative Regular-Season Points Race">
        ${yTicks.join("")}
        ${xTicks.join("")}
        <line x1="${padL}" y1="${H - padB}" x2="${W - padR}" y2="${H - padB}" stroke="#36455d" stroke-width="1.2" />
        <line x1="${padL}" y1="${padT}" x2="${padL}" y2="${H - padB}" stroke="#36455d" stroke-width="1.2" />
        ${linesSvg}
        ${emptyHint}
      </svg>
      <div class="race-tooltip" id="race-tooltip" hidden></div>
    </div>
    <div class="race-legend" role="group" aria-label="Toggle owners on Cumulative Points Race chart">
      ${pillsHtml}
    </div>`;
}

function renderCumulativePointsRaceCard(s) {
  const race = computeCumulativePointsRace(s);
  if (!race) return "";

  const firstWk = race.weeks[0];
  const lastWk = race.weeks[race.weeks.length - 1];

  return `
    <div class="card points-race-card" id="points-race-card" data-race-year="${s.year}">
      <div class="card-title">
        <span>Cumulative Points Race (Weeks ${firstWk}–${lastWk})</span>
        <div class="race-controls">
          <span class="muted" style="font-size:11px;font-weight:500;text-transform:none;letter-spacing:0">Click pills to compare</span>
          <div class="toggle-group">
            <button type="button" class="toggle-btn" data-race-preset="top3">Top 3</button>
            <button type="button" class="toggle-btn" data-race-preset="all">All (${race.series.length})</button>
          </div>
        </div>
      </div>
      <div id="points-race-body">
        ${renderPointsRaceInner(s, race)}
      </div>
    </div>`;
}

function bindPointsRaceListeners() {
  const card = document.getElementById("points-race-card");
  if (!card) return;

  const yearStr = card.dataset.raceYear;
  const s = state.data?.seasons?.[yearStr];
  const race = computeCumulativePointsRace(s);
  if (!race) return;

  const rerenderBody = () => {
    const body = document.getElementById("points-race-body");
    if (!body) return;
    body.innerHTML = renderPointsRaceInner(s, race);
    syncPresetButtons();
    wireBodyEvents();
  };

  const syncPresetButtons = () => {
    const sel = getRaceSelection(yearStr, race);
    const top3Ids = race.series.slice(0, 3).map((x) => x.owner_id);
    const isTop3 = sel.size === top3Ids.length && top3Ids.every((id) => sel.has(id));
    const isAll = sel.size === race.series.length;
    card.querySelectorAll("[data-race-preset]").forEach((btn) => {
      const p = btn.dataset.racePreset;
      btn.classList.toggle("active", (p === "top3" && isTop3) || (p === "all" && isAll));
    });
  };

  const wireBodyEvents = () => {
    const body = document.getElementById("points-race-body");
    if (!body) return;

    body.querySelectorAll("[data-race-toggle]").forEach((btn) => {
      btn.addEventListener("click", () => {
        const oid = btn.dataset.raceToggle;
        const sel = getRaceSelection(yearStr, race);
        if (sel.has(oid)) sel.delete(oid);
        else sel.add(oid);
        rerenderBody();
      });
    });

    const wrap = body.querySelector("#race-chart-wrap");
    const tip = body.querySelector("#race-tooltip");
    if (!wrap || !tip) return;

    const showTip = (el, clientX, clientY) => {
      const owner = el.dataset.raceOwner;
      const color = el.dataset.raceColor;
      const wk = el.dataset.raceWk;
      const pts = el.dataset.racePts;
      const cum = el.dataset.raceCum;
      tip.innerHTML = `
        <div class="rt-head"><span class="rt-dot" style="background:${color}"></span><strong>${esc(owner)}</strong> <span class="muted">• Week ${esc(wk)}</span></div>
        <div class="rt-row"><span class="muted">Weekly Score</span><span class="mono">${esc(pts)}</span></div>
        <div class="rt-row"><span class="muted">Cumulative</span><span class="mono" style="color:var(--amber-bright);font-weight:700">${esc(cum)}</span></div>`;
      tip.hidden = false;

      const wrapRect = wrap.getBoundingClientRect();
      const tipW = tip.offsetWidth || 170;
      const tipH = tip.offsetHeight || 66;
      const ptRect = el.getBoundingClientRect();
      const anchorX = (clientX != null ? clientX : ptRect.left + ptRect.width / 2) - wrapRect.left;
      const anchorY = (clientY != null ? clientY : ptRect.top) - wrapRect.top;

      let left = anchorX + 12;
      if (left + tipW > wrapRect.width - 6) left = anchorX - tipW - 12;
      left = Math.max(6, Math.min(wrapRect.width - tipW - 6, left));

      let top = anchorY - tipH - 10;
      if (top < 6) top = anchorY + 14;
      top = Math.max(6, Math.min(wrapRect.height - tipH - 6, top));

      tip.style.left = `${Math.round(left)}px`;
      tip.style.top = `${Math.round(top)}px`;
    };

    const hideTip = () => {
      tip.hidden = true;
    };

    body.querySelectorAll(".race-pt-group").forEach((pt) => {
      pt.addEventListener("mouseenter", (e) => showTip(pt, e.clientX, e.clientY));
      pt.addEventListener("mousemove", (e) => showTip(pt, e.clientX, e.clientY));
      pt.addEventListener("focus", () => showTip(pt, null, null));
      pt.addEventListener("click", (e) => {
        e.stopPropagation();
        showTip(pt, e.clientX || null, e.clientY || null);
      });
      pt.addEventListener("mouseleave", hideTip);
      pt.addEventListener("blur", hideTip);
    });

    wrap.addEventListener("mouseleave", hideTip);
    wrap.addEventListener("click", hideTip);
  };

  card.querySelectorAll("[data-race-preset]").forEach((btn) => {
    btn.addEventListener("click", () => {
      const p = btn.dataset.racePreset;
      if (p === "top3") {
        state.raceSelectionByYear[yearStr] = new Set(race.series.slice(0, 3).map((x) => x.owner_id));
      } else if (p === "all") {
        state.raceSelectionByYear[yearStr] = new Set(race.series.map((x) => x.owner_id));
      }
      rerenderBody();
    });
  });

  syncPresetButtons();
  wireBodyEvents();
}

function renderSeasonWeeklyMatrix(s) {
  if (s.matchup_coverage === "none") {
    return `
      <div class="card">
        <div class="card-title"><span>Weekly Matchup Matrix Unavailable (${s.year})</span></div>
        <p class="dim" style="margin:0">
          The ${s.year} season is currently backed only by the Excel historical standings workbook.
          No regular-season (Weeks 1–14) or playoff weekly matchup scores are archived for ${s.year} yet — nothing has been fabricated.
        </p>
      </div>`;
  }

  const weeks = Object.keys(s.matchups_by_week)
    .map((w) => Number(w))
    .sort((a, b) => a - b);

  const poStart = s.settings?.playoff_week_start || s.playoff_weeks_available?.[0] || (s.year === 2020 ? 14 : 15);
  const firstPoIdx = weeks.findIndex((w) => w >= poStart);

  // Build quick lookup: owner_id -> week -> { pts, oppId, oppPts, res, isHigh, game, isPlayoff, played }
  const grid = {};
  for (const r of s.standings) grid[r.owner_id] = {};

  for (const wk of weeks) {
    const games = s.matchups_by_week[String(wk)] || [];
    let maxPts = -1;
    for (const g of games) {
      if (g.played) {
        if (g.team1.points > maxPts) maxPts = g.team1.points;
        if (g.team2.points > maxPts) maxPts = g.team2.points;
      }
    }
    for (const g of games) {
      const pairs = [
        [g.team1, g.team2],
        [g.team2, g.team1],
      ];
      for (const [me, opp] of pairs) {
        if (!me.owner_id) continue;
        if (!grid[me.owner_id]) grid[me.owner_id] = {};
        let res = "sched";
        if (g.played) {
          if (me.points > opp.points) res = "win";
          else if (me.points < opp.points) res = "loss";
          else res = "tie";
        }
        grid[me.owner_id][wk] = {
          pts: me.points,
          oppId: opp.owner_id,
          oppName: opp.owner_name,
          oppPts: opp.points,
          res,
          played: g.played,
          isPlayoff: g.is_playoff,
          isHigh: g.played && !g.is_playoff && maxPts > 0 && me.points === maxPts,
          matchupId: g.matchup_id,
        };
      }
    }
  }

  const headCols = weeks
    .map((wk, idx) => {
      const isPo = wk >= poStart;
      const cls = idx === firstPoIdx ? "po-col" : "";
      return `<th class="${cls}" style="${isPo ? "color:var(--amber-bright)" : ""}">${isPo ? `P${wk}` : `W${wk}`}</th>`;
    })
    .join("");

  const bodyRows = s.standings
    .map((r) => {
      const oCells = weeks
        .map((wk, idx) => {
          const tdCls = idx === firstPoIdx ? "po-col" : "";
          const cell = (grid[r.owner_id] || {})[wk];
          if (!cell) {
            return `<td class="${tdCls}"><div class="wk-cell wk-bye">—</div></td>`;
          }
          const oppTag = ownerShort(cell.oppName);
          if (!cell.played) {
            return `
              <td class="${tdCls}">
                <div class="wk-cell wk-sched" data-box-year="${s.year}" data-box-week="${wk}" data-box-mid="${cell.matchupId}" title="Scheduled vs ${esc(cell.oppName)}">
                  <span>TBD</span>
                  <span class="wk-opp">vs ${esc(oppTag)}</span>
                </div>
              </td>`;
          }
          const cls = cell.res === "win" ? "wk-win" : cell.res === "loss" ? "wk-loss" : "wk-tie";
          return `
            <td class="${tdCls}">
              <div class="wk-cell ${cls} ${cell.isHigh ? "wk-hi" : ""}" data-box-year="${s.year}" data-box-week="${wk}" data-box-mid="${cell.matchupId}" title="Week ${wk} vs ${esc(cell.oppName)}: ${fmtDec(cell.pts)} – ${fmtDec(cell.oppPts)}${cell.isHigh ? " (Weekly High!)" : ""}">
                <span>${fmtDec(cell.pts, 1)}${cell.isHigh ? "★" : ""}</span>
                <span class="wk-opp">vs ${esc(oppTag)}</span>
              </div>
            </td>`;
        })
        .join("");

      return `
        <tr>
          <td class="sticky-col">
            <button class="clickable-link" data-nav="#owner/${r.owner_id}">${esc(r.owner_name)}</button>
            <div class="muted" style="font-size:10.5px">${r.final_rank ? ordinal(r.final_rank) : `Seed #${r.reg_season_rank}`} &bull; ${esc(r.team_name)}</div>
          </td>
          ${oCells}
          <td class="mono" style="font-weight:600">${r.points_for !== null ? fmtDec(r.points_for, 1) : "—"}</td>
        </tr>`;
    })
    .join("");

  // Optional Yahoo Featured Box Score Card
  let featuredBoxHtml = "";
  if (s.featured_box_score && s.featured_box_score.team1) {
    const b = s.featured_box_score;
    const renderRosterTbl = (team) => {
      if (!team) return `<div class="muted">Bye / No Opponent</div>`;
      const stRows = (team.starters || [])
        .map((p) => `<tr><td class="mono muted">${esc(p.slot)}</td><td>${esc(p.player_name)} ${posBadge(p.position)}</td><td class="mono text-right dim">${fmtDec(p.projected)}</td><td class="mono text-right" style="font-weight:600">${fmtDec(p.points)}</td></tr>`)
        .join("");
      return `
        <div>
          <div style="display:flex;justify-content:space-between;align-items:baseline;margin-bottom:6px">
            <strong>${esc(team.owner_name || team.team_name)} <span class="dim" style="font-weight:400">(${esc(team.team_name)})</span></strong>
            <span class="mono" style="font-size:16px;font-weight:700;color:var(--amber-bright)">${fmtDec(team.points)}</span>
          </div>
          <div class="table-wrap">
            <table class="data-table">
              <thead><tr><th>Slot</th><th>Player</th><th class="text-right">Proj</th><th class="text-right">Pts</th></tr></thead>
              <tbody>${stRows}</tbody>
            </table>
          </div>
        </div>`;
    };
    featuredBoxHtml = `
      <div class="card" style="margin-top:16px">
        <div class="card-title">
          <span>Archived Yahoo Final-Week Box Score (Week ${b.week || "?"}${b.week_dates ? `: ${esc(b.week_dates)}` : ""})</span>
        </div>
        <div class="box-score-grid">
          ${renderRosterTbl(b.team1)}
          ${renderRosterTbl(b.team2)}
        </div>
      </div>`;
  }

  return `
    <div class="card">
      <div class="card-title">
        <span>${s.matchup_coverage === "full" ? `Weeks 1–${poStart - 1} Regular Season + Playoffs Matrix` : `Available Playoff Matchups Matrix (Weeks ${weeks.join(", ")})`}</span>
        <span class="muted" style="font-size:11px;font-weight:500;text-transform:none;letter-spacing:0">
          ${s.matchup_coverage === "full"
            ? (s.platform === "sleeper"
                ? "Click any cell to open full starter box score • ★ = Regular-season weekly high"
                : "Click any cell for matchup details & projections • ★ = Regular-season weekly high")
            : "Weeks 1–14 not present in Yahoo HTML snapshot"}
        </span>
      </div>
      <div class="table-wrap">
        <table class="data-table weekly-matrix">
          <thead>
            <tr>
              <th class="sticky-col">Owner / Team</th>
              ${headCols}
              <th>Reg PF</th>
            </tr>
          </thead>
          <tbody>${bodyRows}</tbody>
        </table>
      </div>
    </div>
    ${featuredBoxHtml}
  `;
}

function renderSeasonBracket(s) {
  if (!s.playoff_bracket || !s.playoff_bracket.length) {
    return `<div class="card"><p class="dim" style="margin:0">No playoff bracket archived for ${s.year}.</p></div>`;
  }

  const renderGroup = (games, heading) => {
    if (!games.length) return "";
    const rounds = [...new Set(games.map((g) => g.round || 1))].sort((a, b) => a - b);
    const cols = rounds
      .map((rn) => {
        const rGames = games.filter((g) => (g.round || 1) === rn);
        const wk = rGames[0]?.week;
        const cards = rGames
          .map((g) => {
            const renderSide = (side) => {
              if (!side) return `<div class="bracket-side"><span class="muted">Bye</span><span class="bs-score">—</span></div>`;
              const isW = g.winner_owner_id && side.owner_id === g.winner_owner_id;
              return `
                <div class="bracket-side ${isW ? "is-winner" : ""}">
                  <div class="bs-left">
                    ${side.seed ? `<span class="bs-seed">#${side.seed}</span>` : ""}
                    <span class="bs-name" title="${esc(side.team_name)}">
                      <strong>${esc(side.owner_name || side.team_name)}</strong>
                      <span class="muted" style="font-size:11px"> ${esc(side.team_name)}</span>
                    </span>
                  </div>
                  <span class="bs-score">${g.is_bye ? "BYE" : side.score !== null && side.score !== undefined ? fmtDec(side.score) : "TBD"}</span>
                </div>`;
            };
            return `
              <div class="bracket-game">
                <div class="bracket-game-hdr">
                  <span>${esc(g.round_label || `Round ${rn}`)}</span>
                  <span>${g.week ? `Week ${g.week}` : ""}</span>
                </div>
                ${renderSide(g.team1)}
                ${g.is_bye ? "" : renderSide(g.team2)}
              </div>`;
          })
          .join("");
        return `<div><h4 class="bracket-col-title">Round ${rn}${wk ? ` &bull; Week ${wk}` : ""}</h4>${cards}</div>`;
      })
      .join("");

    return `
      <div class="card">
        <div class="card-title"><span>${heading}</span></div>
        <div class="bracket-grid">${cols}</div>
      </div>`;
  };

  const winners = s.playoff_bracket.filter((g) => g.bracket_type === "winners");
  const losers = s.playoff_bracket.filter((g) => g.bracket_type === "losers");
  const nonAuthBanner = s.playoff_seeding_authoritative === false
    ? `<div class="notice notice-warn"><div><strong>Non-Authoritative Yahoo Bracket (${s.year}):</strong> ${esc(s.override_note || "Excel standings supersede Yahoo's playoff bracket and seeding for this season.")}</div></div>`
    : "";
  return nonAuthBanner + renderGroup(winners, "Championship Bracket") + renderGroup(losers, "Toilet Bowl / Consolation Bracket");
}

function renderSeasonDraft(s) {
  if (!s.draft || !s.draft.picks.length) {
    return `<div class="card"><p class="dim" style="margin:0">No draft results archived for ${s.year}.</p></div>`;
  }

  const isAuction = s.draft.type === "auction";
  const ownerOpts = s.standings
    .map((r) => `<option value="${r.owner_id}" ${state.draftFilter.owner === r.owner_id ? "selected" : ""}>${esc(r.owner_name)}</option>`)
    .join("");
  const positions = [...new Set(s.draft.picks.map((p) => p.position).filter(Boolean))].sort();
  const posOpts = positions
    .map((p) => `<option value="${p}" ${state.draftFilter.pos === p ? "selected" : ""}>${esc(p)}</option>`)
    .join("");
  const rounds = [...new Set(s.draft.picks.map((p) => p.round).filter(Boolean))].sort((a, b) => a - b);
  const roundOpts = rounds
    .map((rd) => `<option value="${rd}" ${String(state.draftFilter.round) === String(rd) ? "selected" : ""}>Round ${rd}</option>`)
    .join("");

  const q = state.draftFilter.query.trim().toLowerCase();
  const filtered = s.draft.picks.filter((pk) => {
    if (state.draftFilter.owner && pk.owner_id !== state.draftFilter.owner) return false;
    if (state.draftFilter.pos && pk.position !== state.draftFilter.pos) return false;
    if (state.draftFilter.round && String(pk.round) !== String(state.draftFilter.round)) return false;
    if (q && !`${pk.player_name} ${pk.owner_name} ${pk.team_name} ${pk.nfl_team || ""}`.toLowerCase().includes(q)) return false;
    return true;
  });

  const rows = filtered
    .map(
      (pk) => `
      <tr>
        <td class="mono muted">${pk.pick}</td>
        <td class="mono dim">R${pk.round ?? "—"}</td>
        <td><strong>${esc(pk.player_name)}</strong> ${pk.is_keeper ? `<span class="badge badge-gold" style="font-size:9.5px">Keeper</span>` : ""}</td>
        <td>${posBadge(pk.position)}</td>
        <td class="mono dim">${esc(pk.nfl_team || "—")}</td>
        ${isAuction ? `<td class="mono text-right" style="color:var(--amber-bright);font-weight:600">${fmtMoney(pk.cost)}</td>` : ""}
        <td><button class="clickable-link" data-nav="#owner/${pk.owner_id}">${esc(pk.owner_name || "—")}</button></td>
        <td class="dim">${esc(pk.team_name || "")}</td>
      </tr>`
    )
    .join("");

  return `
    <div class="card">
      <div class="card-title">
        <span>${s.year} ${isAuction ? "Auction" : "Snake"} Draft Board</span>
        <span class="muted mono" style="font-size:12px">${filtered.length} / ${s.draft.total_picks} picks</span>
      </div>
      <div class="controls-row">
        <input class="input" id="draft-search" placeholder="Search player, NFL team…" value="${esc(state.draftFilter.query)}" />
        <select class="select" id="draft-owner"><option value="">All Owners</option>${ownerOpts}</select>
        <select class="select" id="draft-pos"><option value="">All Positions</option>${posOpts}</select>
        <select class="select" id="draft-round"><option value="">All Rounds</option>${roundOpts}</select>
      </div>
      <div class="table-wrap">
        <table class="data-table">
          <thead>
            <tr>
              <th>Pick</th><th>Rd</th><th>Player</th><th>Pos</th><th>NFL</th>
              ${isAuction ? `<th class="text-right">Cost</th>` : ""}
              <th>Owner</th><th>Team</th>
            </tr>
          </thead>
          <tbody>${rows}</tbody>
        </table>
      </div>
    </div>
  `;
}

function renderSeasonTransactions(s) {
  if (!s.transactions || !s.transactions.length) {
    return `<div class="card"><p class="dim" style="margin:0">No transactions archived for ${s.year}.</p></div>`;
  }

  const ownerOpts = s.standings
    .map((r) => `<option value="${r.owner_id}" ${state.txFilter.owner === r.owner_id ? "selected" : ""}>${esc(r.owner_name)}</option>`)
    .join("");
  const types = [...new Set(s.transactions.map((t) => t.type).filter(Boolean))].sort();
  const typeOpts = types
    .map((t) => `<option value="${t}" ${state.txFilter.type === t ? "selected" : ""}>${esc(t.replace("_", " ").toUpperCase())}</option>`)
    .join("");

  const filtered = s.transactions.filter((tx) => {
    if (state.txFilter.type && tx.type !== state.txFilter.type) return false;
    if (state.txFilter.owner && !(tx.teams || []).some((t) => t.owner_id === state.txFilter.owner)) return false;
    return true;
  });

  const rows = filtered
    .slice(0, 250)
    .map((tx) => {
      const when = tx.week ? `Wk ${tx.week}` : esc(tx.date_str || "—");
      const teamNames = (tx.teams || [])
        .map((t) => {
          const oname = state.ownerById[t.owner_id]?.name || t.team_name;
          return `<button class="clickable-link" data-nav="#owner/${t.owner_id}">${esc(oname)}</button>`;
        })
        .join(" &harr; ");
      const adds = (tx.adds || [])
        .map((a) => `<span class="tx-pill-add">+ ${esc(a.player_name)}</span> ${posBadge(a.position)}${tx.type === "trade" && a.to_owner_id ? ` <span class="muted">(&rarr;${esc(state.ownerById[a.to_owner_id]?.name || "")})</span>` : ""}`)
        .join("<br/>");
      const drops = (tx.drops || [])
        .map((d) => `<span class="tx-pill-drop">&minus; ${esc(d.player_name)}</span> ${posBadge(d.position)}`)
        .join("<br/>");
      const typeCls = tx.type === "trade" ? "badge-gold" : tx.type === "waiver" ? "badge-sleeper" : "badge-muted";
      return `
        <tr>
          <td class="mono dim">${when}</td>
          <td><span class="badge ${typeCls}">${esc(tx.type.replace("_", "/"))}</span>${tx.faab_bid ? ` <span class="mono" style="color:var(--amber-bright);font-size:11px">$${tx.faab_bid}</span>` : ""}</td>
          <td>${teamNames}</td>
          <td>${adds || "<span class='muted'>—</span>"}</td>
          <td>${tx.type === "trade" ? "<span class='muted'>See swapped players</span>" : (drops || "<span class='muted'>—</span>")}</td>
        </tr>`;
    })
    .join("");

  return `
    <div class="card">
      <div class="card-title">
        <span>${s.year} Transactions ${s.platform === "yahoo" ? "(Most Recent 25 from Yahoo HTML)" : ""}</span>
        <span class="muted mono" style="font-size:12px">${filtered.length} shown</span>
      </div>
      <div class="controls-row">
        <select class="select" id="tx-owner"><option value="">All Owners</option>${ownerOpts}</select>
        <select class="select" id="tx-type"><option value="">All Types</option>${typeOpts}</select>
      </div>
      <div class="table-wrap">
        <table class="data-table">
          <thead><tr><th>When</th><th>Type</th><th>Owner(s)</th><th>Added / Received</th><th>Dropped</th></tr></thead>
          <tbody>${rows}</tbody>
        </table>
      </div>
    </div>
  `;
}

function renderSeasonRecordbook(s) {
  const cards = (s.recordbook || [])
    .map((cat) => {
      const rows = cat.entries
        .map(
          (e) => `
          <tr>
            <td>${esc(e.record)} ${e.scope === "all_time" ? `<span class="badge badge-gold" style="font-size:9.5px">All-Time</span>` : ""}</td>
            <td class="dim">${esc(e.holder)}</td>
            <td class="mono text-right" style="font-weight:700;color:var(--amber-bright)">${esc(e.value)}</td>
          </tr>`
        )
        .join("");
      return `
        <div class="card" style="margin-bottom:0">
          <div class="card-title"><span>${esc(cat.category)}</span><span class="muted">${esc(cat.metric)}</span></div>
          <div class="table-wrap">
            <table class="data-table">
              <thead><tr><th>Record</th><th>Holder</th><th class="text-right">${esc(cat.metric)}</th></tr></thead>
              <tbody>${rows}</tbody>
            </table>
          </div>
        </div>`;
    })
    .join("");

  return `<div class="two-col">${cards}</div>`;
}

// ---------------------------------------------------------------------------
// 4. HEAD-TO-HEAD MATRIX VIEW
// ---------------------------------------------------------------------------

function renderH2H() {
  const { owners, head_to_head, meta } = state.data;
  const allParticipants = owners.filter((o) => head_to_head[o.owner_id] && Object.keys(head_to_head[o.owner_id]).length > 0);
  const activeParticipants = allParticipants.filter((o) => o.active);
  const participants = state.h2hFilter === "active" ? activeParticipants : allParticipants;

  const hdrs = participants
    .map((o) => `<th title="${esc(o.name)}">${esc(ownerShort(o.name))}</th>`)
    .join("");

  const rows = participants
    .map((o1) => {
      let totW = 0, totL = 0, totT = 0;
      const cells = participants
        .map((o2) => {
          if (o1.owner_id === o2.owner_id) return `<td class="h2h-self">&times;</td>`;
          const rec = (head_to_head[o1.owner_id] || {})[o2.owner_id];
          if (!rec) return `<td class="muted">&middot;</td>`;
          totW += rec.wins; totL += rec.losses; totT += rec.ties;
          const cls = rec.wins > rec.losses ? "h2h-pos" : rec.wins < rec.losses ? "h2h-neg" : "h2h-even";
          const tip = `${o1.name} vs ${o2.name}: ${rec.wins}-${rec.losses}${rec.ties ? "-" + rec.ties : ""} (PF ${fmtDec(rec.points_for, 1)} – PA ${fmtDec(rec.points_against, 1)}, Playoffs ${rec.playoff_wins}-${rec.playoff_losses})`;
          return `<td class="${cls}" title="${esc(tip)}">${rec.wins}-${rec.losses}${rec.ties ? `-${rec.ties}` : ""}</td>`;
        })
        .join("");

      return `
        <tr>
          <td class="sticky-col">
            <button class="clickable-link" data-nav="#owner/${o1.owner_id}">${esc(o1.name)}</button>
            ${o1.active ? "" : `<span class="muted" style="font-size:10px"> (ret)</span>`}
          </td>
          ${cells}
          <td class="mono" style="font-weight:700">${totW}-${totL}${totT ? `-${totT}` : ""}</td>
        </tr>`;
    })
    .join("");

  const fullCovYrs = meta.years_covered.filter((y) => meta.data_coverage[String(y)]?.matchup_coverage === "full");
  const poCovYrs = meta.years_covered.filter((y) => meta.data_coverage[String(y)]?.matchup_coverage === "playoffs_only");
  const noneCovYrs = meta.years_covered.filter((y) => meta.data_coverage[String(y)]?.matchup_coverage === "none");
  const coveredYrs = [...poCovYrs, ...fullCovYrs].sort((a, b) => a - b);
  const covRange = coveredYrs.length ? `${coveredYrs[0]}–${coveredYrs[coveredYrs.length - 1]}` : "";
  const noneRange = noneCovYrs.length ? `${noneCovYrs[0]}–${noneCovYrs[noneCovYrs.length - 1]}` : "";

  return `
    <div class="section-header">
      <div>
        <h2 class="section-title">Head-to-Head Matchup Matrix (${covRange})</h2>
        <p class="section-sub">Row owner's W-L record against column opponent across archived head-to-head matchups (${covRange}).</p>
      </div>
      <div class="toggle-group">
        <button class="toggle-btn ${state.h2hFilter === "all" ? "active" : ""}" data-h2h-filter="all">All Owners (${allParticipants.length})</button>
        <button class="toggle-btn ${state.h2hFilter === "active" ? "active" : ""}" data-h2h-filter="active">Active (${activeParticipants.length})</button>
      </div>
    </div>

    <div class="notice notice-info">
      <div>
        <strong>Coverage (${covRange}):</strong> Computed strictly from real archived matchups — Full Weeks 1–14 + Playoffs for <strong>${fullCovYrs.join(", ")}</strong> (excluding Sleeper league-median bonus games) plus playoff/final-week matchups for <strong>${poCovYrs.join(", ")}</strong>.
        ${noneRange ? ` Earlier seasons (<strong>${noneRange}</strong>) and inactive pre-${coveredYrs[0]} owners will expand automatically as historical matchup data is added.` : ""}
        Hover any cell for PF/PA and playoff split.
      </div>
    </div>

    <div class="table-wrap">
      <table class="data-table h2h-table">
        <thead>
          <tr>
            <th class="sticky-col">Owner</th>
            ${hdrs}
            <th>Total</th>
          </tr>
        </thead>
        <tbody>${rows}</tbody>
      </table>
    </div>
  `;
}

// ---------------------------------------------------------------------------
// 4b. DRAFTS HUB (Insights & Favorite Players + Filterable All-Time Pick Explorer)
// ---------------------------------------------------------------------------

function renderDraftsHub() {
  const di = state.data.draft_insights;
  if (!di) return `<div class="card">No draft data available.</div>`;

  const subtabs = `
    <div class="subtabs">
      <button class="subtab-btn ${state.draftsSubtab === "insights" ? "active" : ""}" data-nav="#drafts/insights">Insights &amp; Favorite Players</button>
      <button class="subtab-btn ${state.draftsSubtab === "explorer" ? "active" : ""}" data-nav="#drafts/explorer">Full Pick Explorer (${di.meta.total_picks.toLocaleString()} Picks)</button>
    </div>`;

  const body = state.draftsSubtab === "explorer" ? renderAllTimeDraftExplorer() : renderDraftInsightsView();

  return `
    <div class="section-header">
      <div>
        <h2 class="section-title">Draft History &amp; Insights (${di.meta.years_covered[0]}–${di.meta.years_covered[di.meta.years_covered.length - 1]})</h2>
        <p class="section-sub">
          ${di.meta.auction_years.length} Yahoo Auction Drafts (${di.meta.auction_years[0]}–${di.meta.auction_years[di.meta.auction_years.length - 1]}) &bull;
          ${di.meta.snake_years.length} Sleeper Snake Drafts (${di.meta.snake_years[0]}–${di.meta.snake_years[di.meta.snake_years.length - 1]}) &bull;
          ${di.meta.total_picks.toLocaleString()} total picks archived.
        </p>
      </div>
    </div>
    ${subtabs}
    ${body}
  `;
}

function renderDraftInsightsView() {
  const { draft_insights: di, owners } = state.data;
  const allDraftOwners = owners.filter((o) => di.by_owner[o.owner_id]);
  const activeDraftOwners = allDraftOwners.filter((o) => o.active);
  const shownOwners = state.draftsFilter === "active" ? activeDraftOwners : allDraftOwners;

  // Auction positional spend share bars
  const posOrder = ["RB", "WR", "QB", "TE", "DEF", "K"];
  const aucPosBars = posOrder
    .filter((p) => di.league.auction_pos_spend_share[p] !== undefined)
    .map((p) => {
      const pct = di.league.auction_pos_spend_share[p] * 100;
      return `
        <div class="pos-bar-row">
          ${posBadge(p)}
          <div class="bar-track" style="flex:1;width:auto;height:10px"><div class="bar-fill" style="width:${Math.min(100, pct * 2).toFixed(1)}%"></div></div>
          <span class="mono" style="min-width:44px;text-align:right">${pct.toFixed(1)}%</span>
        </div>`;
    })
    .join("");

  // Snake Round 1 position breakdown
  const r1Entries = Object.entries(di.league.snake_first_round_pos_counts || {});
  const r1Total = r1Entries.reduce((acc, [, v]) => acc + v, 0) || 1;
  const snakeR1Bars = r1Entries
    .map(([p, cnt]) => {
      const pct = (cnt / r1Total) * 100;
      return `
        <div class="pos-bar-row">
          ${posBadge(p)}
          <div class="bar-track" style="flex:1;width:auto;height:10px"><div class="bar-fill" style="width:${pct.toFixed(1)}%;background:linear-gradient(90deg,#4a8df8,#7cb1ff)"></div></div>
          <span class="mono" style="min-width:68px;text-align:right">${cnt} (${pct.toFixed(0)}%)</span>
        </div>`;
    })
    .join("");

  // Per-owner Favorite Players cards
  const ownerCards = shownOwners
    .map((o) => {
      const od = di.by_owner[o.owner_id];
      const favs = (od.favorite_players || [])
        .slice(0, 5)
        .map((p) => {
          const detail = p.avg_auction_cost !== null
            ? `avg $${Math.round(p.avg_auction_cost)}`
            : (p.best_snake_pick ? `best #${p.best_snake_pick}` : "");
          return `
            <div class="fav-player-row">
              <span>${posBadge(p.position)} <strong>${esc(p.player_name)}</strong></span>
              <span class="mono" style="font-size:11.5px;color:var(--amber-bright)">${p.count}&times; <span class="muted">${detail}</span></span>
            </div>`;
        })
        .join("");

      const eraParts = [];
      if (od.auction_summary) {
        const mb = od.auction_summary.max_bid;
        const rbPct = Math.round((od.auction_summary.spend_pct_by_pos.RB || 0) * 100);
        const wrPct = Math.round((od.auction_summary.spend_pct_by_pos.WR || 0) * 100);
        const qbPct = Math.round((od.auction_summary.spend_pct_by_pos.QB || 0) * 100);
        eraParts.push(`Auction (${od.auction_drafts}): RB ${rbPct}% • WR ${wrPct}% • QB ${qbPct}%${mb ? ` • Top: ${esc(mb.player_name)} ($${mb.cost}, ${mb.year})` : ""}`);
      }
      if (od.snake_summary?.first_round_picks?.length) {
        const r1s = od.snake_summary.first_round_picks.map((x) => `${x.year}: ${x.player_name} (#${x.pick})`).join(" • ");
        eraParts.push(`Snake R1 (${od.snake_drafts}): ${esc(r1s)}`);
      }

      return `
        <div class="owner-draft-card">
          <div style="display:flex;justify-content:space-between;align-items:center">
            <button class="clickable-link" style="font-size:15px" data-nav="#owner/${o.owner_id}">${esc(o.name)}</button>
            <span class="mono muted" style="font-size:11px">${od.drafts_count} drafts &bull; ${od.total_picks} picks</span>
          </div>
          <div>${favs}</div>
          <div class="muted" style="font-size:11px;line-height:1.4;margin-top:auto">${eraParts.join("<br/>")}</div>
        </div>`;
    })
    .join("");

  // Most expensive auction bids
  const maxBidRows = di.league.most_expensive_auction_picks
    .slice(0, 12)
    .map(
      (x, i) => `
      <tr>
        <td class="mono muted">${i + 1}</td>
        <td><strong>${esc(x.player_name)}</strong> ${posBadge(x.position)}</td>
        <td class="mono"><a href="#season/${x.year}/draft">${x.year}</a></td>
        <td><button class="clickable-link" data-nav="#owner/${x.owner_id}">${esc(x.owner_name)}</button></td>
        <td class="mono text-right" style="color:var(--amber-bright);font-weight:700">${fmtMoney(x.cost)}</td>
      </tr>`
    )
    .join("");

  // Most drafted players leaguewide
  const mostDraftedRows = di.league.most_drafted_players
    .slice(0, 12)
    .map(
      (x, i) => `
      <tr>
        <td class="mono muted">${i + 1}</td>
        <td><strong>${esc(x.player_name)}</strong> ${posBadge(x.position)}</td>
        <td class="mono text-right" style="color:var(--amber-bright);font-weight:700">${x.seasons_drafted}</td>
        <td class="mono dim">${esc(x.years_span)}</td>
        <td>${x.top_owner_name ? `<button class="clickable-link" data-nav="#owner/${x.top_owner_id}">${esc(x.top_owner_name)}</button> <span class="mono muted">(${x.top_owner_count}&times;)</span>` : "—"}</td>
      </tr>`
    )
    .join("");

  return `
    <div class="two-col" style="margin-bottom:18px">
      <div class="card" style="margin-bottom:0">
        <div class="card-title"><span>Auction Era Spend by Position (${di.meta.auction_years[0]}–${di.meta.auction_years[di.meta.auction_years.length - 1]})</span><span class="badge badge-yahoo">14 Auction Drafts</span></div>
        ${aucPosBars}
      </div>
      <div class="card" style="margin-bottom:0">
        <div class="card-title"><span>Snake Era Round-1 Picks (${di.meta.snake_years[0]}–${di.meta.snake_years[di.meta.snake_years.length - 1]})</span><span class="badge badge-sleeper">Superflex Snake</span></div>
        ${snakeR1Bars}
        <p class="muted" style="font-size:11.5px;margin:10px 0 0">Sleeper Superflex format shifted Round 1 heavily toward QBs compared to Yahoo's 1-QB Auction era.</p>
      </div>
    </div>

    <div class="card">
      <div class="card-title">
        <span>Per-Owner Favorite / Most-Drafted Players</span>
        <div class="toggle-group">
          <button class="toggle-btn ${state.draftsFilter === "all" ? "active" : ""}" data-drafts-filter="all">All (${allDraftOwners.length})</button>
          <button class="toggle-btn ${state.draftsFilter === "active" ? "active" : ""}" data-drafts-filter="active">Active (${activeDraftOwners.length})</button>
        </div>
      </div>
      <div class="owner-draft-grid">${ownerCards}</div>
    </div>

    <div class="two-col">
      <div class="card" style="margin-bottom:0">
        <div class="card-title"><span>Most Expensive Auction Picks (${di.meta.auction_years[0]}–${di.meta.auction_years[di.meta.auction_years.length - 1]})</span></div>
        <div class="table-wrap">
          <table class="data-table">
            <thead><tr><th>#</th><th>Player</th><th>Year</th><th>Owner</th><th class="text-right">Cost</th></tr></thead>
            <tbody>${maxBidRows}</tbody>
          </table>
        </div>
      </div>

      <div class="card" style="margin-bottom:0">
        <div class="card-title"><span>Most-Drafted Players All-Time (${di.meta.years_covered[0]}–${di.meta.years_covered[di.meta.years_covered.length - 1]})</span></div>
        <div class="table-wrap">
          <table class="data-table">
            <thead><tr><th>#</th><th>Player</th><th class="text-right">Seasons</th><th>Span</th><th>Top Drafter</th></tr></thead>
            <tbody>${mostDraftedRows}</tbody>
          </table>
        </div>
      </div>
    </div>
  `;
}

function renderAllTimeDraftExplorer() {
  const { draft_insights: di, seasons, owners } = state.data;
  const allPicks = [];
  for (const yr of [...di.meta.years_covered].reverse()) {
    const dr = seasons[String(yr)].draft;
    if (!dr) continue;
    for (const pk of dr.picks) {
      allPicks.push({ ...pk, year: yr, draft_type: dr.type });
    }
  }

  const yrOpts = [...di.meta.years_covered]
    .reverse()
    .map((yr) => `<option value="${yr}" ${String(state.draftFilter.year) === String(yr) ? "selected" : ""}>${yr} (${seasons[String(yr)].draft.type})</option>`)
    .join("");
  const ownerOpts = owners
    .filter((o) => di.by_owner[o.owner_id])
    .map((o) => `<option value="${o.owner_id}" ${state.draftFilter.owner === o.owner_id ? "selected" : ""}>${esc(o.name)}</option>`)
    .join("");
  const posOpts = ["QB", "RB", "WR", "TE", "K", "DEF"]
    .map((p) => `<option value="${p}" ${state.draftFilter.pos === p ? "selected" : ""}>${p}</option>`)
    .join("");
  const roundOpts = Array.from({ length: 18 }, (_, i) => i + 1)
    .map((r) => `<option value="${r}" ${String(state.draftFilter.round) === String(r) ? "selected" : ""}>Round ${r}</option>`)
    .join("");

  const q = state.draftFilter.query.trim().toLowerCase();
  const filtered = allPicks.filter((pk) => {
    if (state.draftFilter.year && String(pk.year) !== String(state.draftFilter.year)) return false;
    if (state.draftFilter.owner && pk.owner_id !== state.draftFilter.owner) return false;
    if (state.draftFilter.pos && pk.position !== state.draftFilter.pos) return false;
    if (state.draftFilter.round && String(pk.round) !== String(state.draftFilter.round)) return false;
    if (q && !`${pk.player_name} ${pk.owner_name} ${pk.team_name} ${pk.nfl_team || ""}`.toLowerCase().includes(q)) return false;
    return true;
  });

  const maxShow = 300;
  const rows = filtered
    .slice(0, maxShow)
    .map(
      (pk) => `
      <tr>
        <td class="mono"><a href="#season/${pk.year}/draft">${pk.year}</a></td>
        <td><span class="badge ${pk.draft_type === "auction" ? "badge-yahoo" : "badge-sleeper"}" style="font-size:10px">${pk.draft_type}</span></td>
        <td class="mono muted">#${pk.pick}</td>
        <td class="mono dim">R${pk.round ?? "—"}</td>
        <td><strong>${esc(pk.player_name)}</strong></td>
        <td>${posBadge(pk.position)}</td>
        <td class="mono dim">${esc(pk.nfl_team || "—")}</td>
        <td class="mono text-right" style="color:${pk.cost !== null ? "var(--amber-bright)" : "var(--text-muted)"};font-weight:${pk.cost !== null ? 600 : 400}">${pk.cost !== null ? fmtMoney(pk.cost) : "—"}</td>
        <td><button class="clickable-link" data-nav="#owner/${pk.owner_id}">${esc(pk.owner_name || "—")}</button></td>
      </tr>`
    )
    .join("");

  return `
    <div class="card">
      <div class="card-title">
        <span>Filterable All-Time Draft Pick Explorer</span>
        <span class="muted mono" style="font-size:12px">${filtered.length.toLocaleString()} matching${filtered.length > maxShow ? ` (showing first ${maxShow})` : ""}</span>
      </div>
      <div class="controls-row">
        <input class="input" id="draft-search" placeholder="Search player, owner, NFL team…" value="${esc(state.draftFilter.query)}" />
        <select class="select" id="draft-year"><option value="">All Seasons</option>${yrOpts}</select>
        <select class="select" id="draft-owner"><option value="">All Owners</option>${ownerOpts}</select>
        <select class="select" id="draft-pos"><option value="">All Positions</option>${posOpts}</select>
        <select class="select" id="draft-round"><option value="">All Rounds</option>${roundOpts}</select>
      </div>
      <div class="table-wrap">
        <table class="data-table">
          <thead>
            <tr><th>Year</th><th>Era</th><th>Pick</th><th>Rd</th><th>Player</th><th>Pos</th><th>NFL</th><th class="text-right">Auction $</th><th>Owner</th></tr>
          </thead>
          <tbody>${rows || `<tr><td colspan="9" class="muted text-center">No matching draft picks.</td></tr>`}</tbody>
        </table>
      </div>
    </div>
  `;
}

// ---------------------------------------------------------------------------
// 5. RECORD BOOK / HALL OF FAME & ANALYTICS VIEW
// ---------------------------------------------------------------------------

function renderLuckIndexSvg(list) {
  if (!list.length) return `<p class="muted">No analytics data available.</p>`;
  const sorted = [...list].sort((a, b) => b.luck_index - a.luck_index);
  const maxAbs = Math.max(4, ...sorted.map((x) => Math.abs(x.luck_index)));
  const rowH = 26;
  const padT = 26, padB = 18, padL = 116, padR = 54;
  const W = 560;
  const H = padT + sorted.length * rowH + padB;
  const plotW = W - padL - padR;
  const zeroX = padL + plotW / 2;
  const scale = (plotW / 2 - 14) / maxAbs;

  const bars = sorted
    .map((o, idx) => {
      const y = padT + idx * rowH;
      const val = o.luck_index;
      const bw = Math.abs(val) * scale;
      const x = val >= 0 ? zeroX : zeroX - bw;
      const fill = val >= 0 ? "#27b376" : "#e0535d";
      const lblX = val >= 0 ? zeroX + bw + 5 : zeroX - bw - 5;
      const anchor = val >= 0 ? "start" : "end";
      const sign = val > 0 ? "+" : "";
      const tip = `${o.owner_name}: ${sign}${val.toFixed(2)} Luck Index (${o.actual_h2h_wins}-${o.actual_h2h_losses} actual H2H vs ${o.expected_wins.toFixed(1)} all-play expected across ${o.full_seasons} seasons / ${o.reg_games} games)`;
      return `
        <g>
          <title>${esc(tip)}</title>
          <text x="${padL - 8}" y="${y + 16}" text-anchor="end" fill="#d3dce9" font-size="11.5" font-family="Inter, sans-serif" font-weight="600">${esc(o.owner_name)}</text>
          <rect x="${x.toFixed(1)}" y="${y + 4}" width="${Math.max(1.5, bw).toFixed(1)}" height="16" rx="3" fill="${fill}" fill-opacity="0.82" />
          <text x="${lblX.toFixed(1)}" y="${y + 16}" text-anchor="${anchor}" fill="${val >= 0 ? "#7ef0bb" : "#f8a2a8"}" font-size="11" font-family="IBM Plex Mono, monospace" font-weight="600">${sign}${val.toFixed(1)}</text>
        </g>`;
    })
    .join("");

  return `
    <div class="chart-box">
      <svg class="chart-svg" viewBox="0 0 ${W} ${H}">
        <text x="${zeroX - 10}" y="14" text-anchor="end" fill="#f8a2a8" font-size="10" font-family="Inter, sans-serif" font-weight="700">&larr; UNLUCKY</text>
        <text x="${zeroX + 10}" y="14" text-anchor="start" fill="#7ef0bb" font-size="10" font-family="Inter, sans-serif" font-weight="700">LUCKY &rarr;</text>
        <line x1="${zeroX}" y1="${padT - 4}" x2="${zeroX}" y2="${H - padB}" stroke="#475569" stroke-width="1.2" stroke-dasharray="3,3" />
        ${bars}
      </svg>
    </div>`;
}

function renderWinPctVsPpgSvg(list, meta) {
  if (!list.length) return `<p class="muted">No analytics data available.</p>`;
  const W = 560, H = 400, padL = 52, padR = 26, padT = 26, padB = 44;
  const ppgs = list.map((x) => x.career_ppg);
  const wpcts = list.map((x) => x.h2h_win_pct * 100);
  const minX = Math.floor((Math.min(...ppgs) - 4) / 5) * 5;
  const maxX = Math.ceil((Math.max(...ppgs) + 4) / 5) * 5;
  const minY = Math.max(0, Math.floor((Math.min(...wpcts) - 5) / 5) * 5);
  const maxY = Math.min(100, Math.ceil((Math.max(...wpcts) + 5) / 5) * 5);
  const xFor = (v) => padL + ((v - minX) / Math.max(1, maxX - minX)) * (W - padL - padR);
  const yFor = (v) => H - padB - ((v - minY) / Math.max(1, maxY - minY)) * (H - padT - padB);

  const avgX = xFor(meta.league_avg_ppg);
  const avgY = yFor(50);

  // Axis ticks
  const xTicks = [];
  for (let v = minX; v <= maxX; v += 10) {
    const x = xFor(v);
    xTicks.push(`<line x1="${x}" y1="${padT}" x2="${x}" y2="${H - padB}" stroke="rgba(148,163,184,0.12)" />
                 <text x="${x}" y="${H - padB + 16}" text-anchor="middle" fill="#8b99b0" font-size="10" font-family="IBM Plex Mono">${v}</text>`);
  }
  const yTicks = [];
  for (let v = minY; v <= maxY; v += 10) {
    const y = yFor(v);
    yTicks.push(`<line x1="${padL}" y1="${y}" x2="${W - padR}" y2="${y}" stroke="rgba(148,163,184,0.12)" />
                 <text x="${padL - 8}" y="${y + 3}" text-anchor="end" fill="#8b99b0" font-size="10" font-family="IBM Plex Mono">${v}%</text>`);
  }

  const maxSzn = Math.max(...list.map((x) => x.full_seasons), 1);
  const bubbles = list
    .map((o) => {
      const cx = xFor(o.career_ppg);
      const cy = yFor(o.h2h_win_pct * 100);
      const r = 6 + (o.full_seasons / maxSzn) * 11;
      const fill = o.luck_index >= 1.5 ? "#27b376" : o.luck_index <= -1.5 ? "#e0535d" : "#e5a93c";
      const sign = o.luck_index > 0 ? "+" : "";
      const tip = `${o.owner_name}: ${o.career_ppg.toFixed(1)} PPG • ${(o.h2h_win_pct * 100).toFixed(1)}% H2H Win% (${o.actual_h2h_wins}-${o.actual_h2h_losses}) • ${o.full_seasons} full seasons • Luck ${sign}${o.luck_index.toFixed(1)}`;
      return `
        <g>
          <title>${esc(tip)}</title>
          <circle cx="${cx.toFixed(1)}" cy="${cy.toFixed(1)}" r="${r.toFixed(1)}" fill="${fill}" fill-opacity="0.32" stroke="${fill}" stroke-width="1.8" />
          <text x="${cx.toFixed(1)}" y="${(cy - r - 3).toFixed(1)}" text-anchor="middle" fill="#e8edf5" font-size="10.5" font-family="Inter, sans-serif" font-weight="600">${esc(o.owner_name)}</text>
        </g>`;
    })
    .join("");

  return `
    <div class="chart-box">
      <svg class="chart-svg" viewBox="0 0 ${W} ${H}">
        ${xTicks.join("")}
        ${yTicks.join("")}
        <line x1="${avgX.toFixed(1)}" y1="${padT}" x2="${avgX.toFixed(1)}" y2="${H - padB}" stroke="rgba(229,169,60,0.45)" stroke-dasharray="4,4" />
        <line x1="${padL}" y1="${avgY.toFixed(1)}" x2="${W - padR}" y2="${avgY.toFixed(1)}" stroke="rgba(229,169,60,0.45)" stroke-dasharray="4,4" />
        <text x="${W - padR - 4}" y="${padT + 12}" text-anchor="end" fill="#7ef0bb" font-size="9.5" font-family="Inter, sans-serif" opacity="0.8">POWERHOUSES</text>
        <text x="${padL + 6}" y="${padT + 12}" text-anchor="start" fill="#f5c45e" font-size="9.5" font-family="Inter, sans-serif" opacity="0.8">LUCKY WINNERS</text>
        <text x="${W - padR - 4}" y="${H - padB - 6}" text-anchor="end" fill="#f8a2a8" font-size="9.5" font-family="Inter, sans-serif" opacity="0.8">HIGH-SCORING UNLUCKY</text>
        <text x="${padL + 6}" y="${H - padB - 6}" text-anchor="start" fill="#8b99b0" font-size="9.5" font-family="Inter, sans-serif" opacity="0.8">REBUILDING</text>
        <text x="${(padL + W - padR) / 2}" y="${H - 8}" text-anchor="middle" fill="#9aa7bd" font-size="11" font-family="Inter, sans-serif">Career Regular-Season PPG (League Avg: ${meta.league_avg_ppg})</text>
        <text x="14" y="${(padT + H - padB) / 2}" text-anchor="middle" fill="#9aa7bd" font-size="11" font-family="Inter, sans-serif" transform="rotate(-90 14 ${(padT + H - padB) / 2})">H2H Win %</text>
        ${bubbles}
      </svg>
    </div>`;
}

function renderRecords() {
  const { records, analytics } = state.data;

  const allAnalyticOwners = analytics?.owners || [];
  const activeAnalyticOwners = allAnalyticOwners.filter((o) => o.active);
  const shownAnalyticOwners = state.analyticsFilter === "active" ? activeAnalyticOwners : allAnalyticOwners;
  const anYrs = analytics?.meta?.years_covered || [];
  const anRange = anYrs.length ? `${anYrs[0]}–${anYrs[anYrs.length - 1]}` : "";

  const gameTable = (list, label, valueCol, valFn) => {
    const rows = list
      .slice(0, 10)
      .map((x, i) => {
        const matchupTitle = x.loser_name
          ? `${x.winner_name} def. ${x.loser_name} (${x.year} Week ${x.week})`
          : `${x.owner_name} vs ${x.opponent_name} (${x.year} Week ${x.week})`;
        return `
        <tr>
          <td class="mono muted">${i + 1}</td>
          <td class="wrap-col" title="${esc(matchupTitle)}"><strong>${esc(x.owner_name || x.winner_name)}</strong>${x.loser_name ? ` <span class="muted">def.</span> ${esc(x.loser_name)}` : ` <span class="muted">vs ${esc(x.opponent_name)}</span>`}</td>
          <td class="mono dim"><a href="#season/${x.year}/matrix">${x.year} W${x.week}</a>${x.is_playoff ? ` <span class="badge badge-gold" style="font-size:9px">PO</span>` : ""}</td>
          <td class="mono text-right" style="font-weight:700;color:var(--amber-bright)">${valFn(x)}</td>
        </tr>`;
      })
      .join("");
    return `
      <div class="card" style="margin-bottom:0">
        <div class="card-title"><span>${label}</span></div>
        <div class="table-wrap">
          <table class="data-table record-table">
            <thead><tr><th style="width:34px">#</th><th class="wrap-col">Matchup / Owner</th><th>When</th><th class="text-right">${valueCol}</th></tr></thead>
            <tbody>${rows}</tbody>
          </table>
        </div>
      </div>`;
  };

  const b2bHtml = (records.back_to_back_champions || [])
    .map((b) => `<span class="badge badge-gold" style="font-size:12px;padding:4px 10px">&#x1F3C6;&#x1F3C6; ${esc(b.owner_name)} (${b.years[0]}–${b.years[1]})</span>`)
    .join(" ");

  const pfRows = (records.highest_scoring_seasons || [])
    .slice(0, 10)
    .map(
      (x, i) => `
      <tr>
        <td class="mono muted">${i + 1}</td>
        <td class="wrap-col" title="${esc(x.owner_name)} — ${esc(x.team_name)} (${x.year})">
          <button class="clickable-link" data-nav="#owner/${x.owner_id}">${esc(x.owner_name)}</button>
          <span class="muted trunc-team"> (${esc(x.team_name)})</span>
        </td>
        <td class="mono"><a href="#season/${x.year}/standings">${x.year}</a></td>
        <td class="mono text-right">${x.wins}-${x.losses}</td>
        <td class="mono text-right">${x.final_rank ? ordinal(x.final_rank) : "Live"}</td>
        <td class="mono text-right" style="color:var(--amber-bright);font-weight:700">${fmtDec(x.points_for)}</td>
      </tr>`
    )
    .join("");

  const yahooRbRows = (records.yahoo_all_time_recordbook || [])
    .flatMap((cat) =>
      cat.entries.map((e) => {
        const catFull = `${cat.category} (${e.record})`;
        return `
        <tr>
          <td class="wrap-col" title="${esc(catFull)}"><strong>${esc(cat.category)}</strong> <span class="dim">(${esc(e.record)})</span></td>
          <td class="wrap-col dim" title="${esc(e.holder)}">${esc(e.holder)}</td>
          <td class="mono text-right" style="color:var(--amber-bright);font-weight:700">${esc(e.value)}</td>
        </tr>`;
      })
    )
    .join("");

  return `
    <div class="section-header">
      <div>
        <h2 class="section-title">Record Book &amp; League Analytics</h2>
        <p class="section-sub">Luck Index, Win % vs. Career PPG (${anRange} full weekly matchups), all-time scoring records, and Yahoo Record Book (2006–2023).</p>
      </div>
      <div class="toggle-group">
        <button class="toggle-btn ${state.analyticsFilter === "all" ? "active" : ""}" data-analytics-filter="all">All Owners (${allAnalyticOwners.length})</button>
        <button class="toggle-btn ${state.analyticsFilter === "active" ? "active" : ""}" data-analytics-filter="active">Active (${activeAnalyticOwners.length})</button>
      </div>
    </div>

    <div class="two-col" style="margin-bottom:18px">
      <div class="card" style="margin-bottom:0">
        <div class="card-title">
          <span>Luck Index (Actual H2H Wins &minus; All-Play Expected)</span>
          <span class="muted mono" style="font-size:11px">${anRange} (${analytics?.meta?.total_regular_weeks || 0} wks)</span>
        </div>
        ${renderLuckIndexSvg(shownAnalyticOwners)}
      </div>

      <div class="card" style="margin-bottom:0">
        <div class="card-title">
          <span>H2H Win % vs. Career PPG (Bubble Size = Seasons)</span>
          <span class="muted mono" style="font-size:11px">${anRange}</span>
        </div>
        ${renderWinPctVsPpgSvg(shownAnalyticOwners, analytics?.meta || { league_avg_ppg: 120 })}
      </div>
    </div>

    <div class="card">
      <div class="card-title"><span>Back-to-Back Champions</span></div>
      <div style="display:flex;gap:10px;flex-wrap:wrap">${b2bHtml || "<span class='muted'>None</span>"}</div>
    </div>

    <div class="two-col" style="margin-bottom:18px">
      ${gameTable(records.single_game_highs, "Single-Week High Scores (Archived Games)", "Points", (x) => fmtDec(x.points))}
      ${gameTable(records.single_game_lows, "Single-Week Low Scores (Archived Games)", "Points", (x) => fmtDec(x.points))}
      ${gameTable(records.biggest_blowouts, "Biggest Blowouts (Archived Games)", "Margin", (x) => `+${fmtDec(x.margin)}`)}
      ${gameTable(records.closest_games, "Closest Finishes (Archived Games)", "Margin", (x) => fmtDec(x.margin))}
    </div>

    <div class="card">
      <div class="card-title"><span>Highest-Scoring Regular Seasons (Full-Schedule Years)</span></div>
      <div class="table-wrap">
        <table class="data-table record-table">
          <thead><tr><th style="width:36px">#</th><th class="wrap-col">Owner / Team</th><th>Year</th><th class="text-right">Record</th><th class="text-right">Fin</th><th class="text-right">PF</th></tr></thead>
          <tbody>${pfRows}</tbody>
        </table>
      </div>
    </div>

    <div class="card" style="margin-bottom:0">
      <div class="card-title"><span>Yahoo All-Time Record Book (2006–2023)</span></div>
      <div class="table-wrap">
        <table class="data-table record-table">
          <thead><tr><th class="wrap-col" style="width:36%">Category</th><th class="wrap-col" style="width:52%">Record Holder</th><th class="text-right" style="width:12%">Value</th></tr></thead>
          <tbody>${yahooRbRows}</tbody>
        </table>
      </div>
    </div>
  `;
}

// ---------------------------------------------------------------------------
// 6. FINANCIALS VIEW
// ---------------------------------------------------------------------------

function openWeeklyPrizesModal(yearStr) {
  const wp = state.data.financials_summary?.weekly_prizes;
  const entry = wp?.by_year?.find((x) => String(x.year) === String(yearStr));
  if (!entry || !entry.weeks?.length) return;

  document.getElementById("modal-eyebrow").textContent = `WEEKLY HIGH-SCORE PAYOUTS • ${yearStr}`;
  document.getElementById("modal-title").textContent = `${yearStr} Weekly Winners (${entry.weekly_prize ? fmtMoney(entry.weekly_prize) + "/wk" : "Payout Pending"})`;

  const rows = entry.weeks
    .map((w) => {
      const names = w.winners.map((x) => `<strong>${esc(x.owner_name)}</strong> <span class="muted">(${esc(x.team_name)})</span>`).join(" &amp; ");
      const amt = w.winners[0]?.payout !== null && w.winners[0]?.payout !== undefined ? fmtMoney(w.winners[0].payout) : "Pending";
      return `
        <tr>
          <td class="mono">Week ${w.week}</td>
          <td>${names}${w.is_tie ? ` <span class="badge badge-gold" style="font-size:9.5px">Split Tie</span>` : ""}</td>
          <td class="mono text-right" style="font-weight:600">${fmtDec(w.score)}</td>
          <td class="mono text-right" style="color:var(--amber-bright);font-weight:700">${amt}</td>
        </tr>`;
    })
    .join("");

  document.getElementById("modal-body").innerHTML = `
    <p class="muted" style="margin:0 0 10px;font-size:12px">${esc(wp.tie_policy)}</p>
    <div class="table-wrap">
      <table class="data-table">
        <thead><tr><th>Week</th><th>Winner(s)</th><th class="text-right">Score</th><th class="text-right">Payout</th></tr></thead>
        <tbody>${rows}</tbody>
      </table>
    </div>`;
  document.getElementById("modal-backdrop").hidden = false;
}

function renderFinancials() {
  const { financials_summary, owners } = state.data;
  const wp = financials_summary.weekly_prizes || {};
  const maxPrize = Math.max(...owners.map((o) => o.career.total_net_prizes), 1);

  const overallProfitTip = "Known Total (Excel Top-3 Net + 2010–2025 Weekly Prizes) minus Fees Paid. Weekly prizes exclude 2002–2009 (no weekly matchup data archived) and 2026 (pending).";

  const ownerMoneyRows = [...owners]
    .sort((a, b) => b.career.total_net_prizes - a.career.total_net_prizes)
    .map((o) => {
      const c = o.career;
      const pct = Math.max(0, Math.min(100, (c.total_net_prizes / maxPrize) * 100));
      const wkWon = c.weekly_prizes_won || 0;
      const knownTotal = c.total_net_prizes + wkWon;
      const overallProfit = Math.round((knownTotal - c.total_fees) * 100) / 100;
      return `
        <tr>
          <td><button class="clickable-link" data-nav="#owner/${o.owner_id}">${esc(o.name)}</button></td>
          <td class="mono text-right">${c.seasons}</td>
          <td class="mono text-right">${fmtMoney(c.total_fees)}</td>
          <td class="mono text-right">${fmtMoney(c.total_top3_prizes)}</td>
          <td class="mono text-right" style="color:${c.total_shit_king_penalties ? "#e5dc7a" : "var(--text-muted)"}">${c.total_shit_king_penalties ? `-${fmtMoney(c.total_shit_king_penalties)}` : "—"}</td>
          <td class="mono text-right" style="color:var(--amber-bright);font-weight:700">${fmtMoney(c.total_net_prizes)}</td>
          <td><div class="bar-track"><div class="bar-fill" style="width:${pct.toFixed(1)}%"></div></div></td>
          <td class="mono text-right" style="color:#7ef0bb" title="${c.weekly_prizes_count || 0} weekly high scores (2010–2025)">${wkWon ? fmtMoney(wkWon) : "—"}</td>
          <td class="mono text-right" style="font-weight:600">${fmtMoney(knownTotal)}</td>
          <td class="mono text-right" style="color:${overallProfit >= 0 ? "var(--win)" : "var(--loss)"};font-weight:600" title="${esc(overallProfitTip)}">${fmtMoney(overallProfit, true)}</td>
        </tr>`;
    })
    .join("");

  const wpOwnerRows = (wp.by_owner || [])
    .map(
      (x, idx) => `
      <tr>
        <td class="mono muted">${idx + 1}</td>
        <td><button class="clickable-link" data-nav="#owner/${x.owner_id}">${esc(x.owner_name)}</button></td>
        <td class="mono text-right">${x.weeks_won}</td>
        <td class="mono text-right muted">${x.tie_weeks}</td>
        <td class="mono text-right muted">${x.years_with_win}</td>
        <td class="mono text-right" style="color:#7ef0bb;font-weight:700">${fmtMoney(x.total_payout)}</td>
      </tr>`
    )
    .join("");

  const wpYearRows = [...(wp.by_year || [])]
    .reverse()
    .map((x) => {
      if (x.status === "computed") {
        return `
          <tr>
            <td class="mono"><a href="#season/${x.year}/matrix">${x.year}</a></td>
            <td><span class="badge badge-excel">Computed</span></td>
            <td class="mono text-right">${x.weeks_computed} wks</td>
            <td class="mono text-right">${fmtMoney(x.weekly_prize)}/wk</td>
            <td class="mono text-right" style="color:#7ef0bb;font-weight:700">${fmtMoney(x.total_weekly_paid)}</td>
            <td class="text-right"><button class="provenance-btn" data-wp-year="${x.year}">View Weeks</button></td>
          </tr>`;
      }
      if (x.status === "payout_pending") {
        return `
          <tr>
            <td class="mono"><a href="#season/${x.year}/matrix">${x.year}</a></td>
            <td><span class="badge badge-sleeper">Payout Pending</span></td>
            <td class="mono text-right">${x.weeks_computed} wks</td>
            <td class="mono text-right muted">TBD</td>
            <td class="mono text-right muted">N/A (2026 workbook pending)</td>
            <td class="text-right"><button class="provenance-btn" data-wp-year="${x.year}">View Winners</button></td>
          </tr>`;
      }
      return `
        <tr>
          <td class="mono"><a href="#season/${x.year}/standings">${x.year}</a></td>
          <td><span class="badge badge-muted">Not Computed</span></td>
          <td class="mono text-right muted">—</td>
          <td class="mono text-right muted">${x.weekly_prize ? fmtMoney(x.weekly_prize) + "/wk" : "—"}</td>
          <td class="mono text-right muted">N/A (no regular-season matchups)</td>
          <td class="text-right muted">—</td>
        </tr>`;
    })
    .join("");

  const yearRows = [...financials_summary.by_year]
    .reverse()
    .map(
      (x) => `
      <tr>
        <td class="mono"><a href="#season/${x.year}/standings">${x.year}</a></td>
        <td class="dim">${x.theme ? esc(x.theme) : `<span class="muted">—</span>`}</td>
        <td class="mono text-right">${x.num_teams}</td>
        <td class="mono text-right">${fmtMoney(x.entry_fee)}</td>
        <td class="mono text-right" style="color:var(--amber-bright)">${fmtMoney(x.first)}</td>
        <td class="mono text-right">${fmtMoney(x.second)}</td>
        <td class="mono text-right">${fmtMoney(x.third)}</td>
        <td class="mono text-right">${fmtMoney(x.weekly_prize)}</td>
        <td class="mono text-right">${x.shit_king_penalty ? fmtMoney(x.shit_king_penalty) : "—"}</td>
        <td class="mono text-right" style="font-weight:600">${fmtMoney(x.total_prize_pool)}</td>
      </tr>`
    )
    .join("");

  const wpYrRange = wp.computed_years?.length
    ? `${wp.computed_years[0]}–${wp.computed_years[wp.computed_years.length - 1]}`
    : "—";

  return `
    <div class="section-header">
      <div>
        <h2 class="section-title">League Financials &amp; Prize Ledger</h2>
        <p class="section-sub">Authoritative Excel Top-3 payouts &amp; Shit King penalties (2002–2025) plus computed regular-season Weekly High-Score Prizes (${wpYrRange}).</p>
      </div>
    </div>

    <div class="kpi-grid">
      <div class="stat-tile"><div class="st-lbl">Total Fees Collected</div><div class="st-val">${fmtMoney(financials_summary.total_fees_collected)}</div><div class="st-sub">2002–2025 (24 seasons)</div></div>
      <div class="stat-tile"><div class="st-lbl">Total Top-3 Payouts</div><div class="st-val" style="color:var(--amber-bright)">${fmtMoney(financials_summary.total_top3_paid)}</div><div class="st-sub">1st / 2nd / 3rd (Excel canonical)</div></div>
      <div class="stat-tile"><div class="st-lbl">Weekly Prizes Computed</div><div class="st-val" style="color:#7ef0bb">${fmtMoney(wp.total_weekly_paid_computed || 0)}</div><div class="st-sub">${wpYrRange} (${wp.computed_years?.length || 0} full seasons • ${wp.total_tie_weeks || 0} ties)</div></div>
      <div class="stat-tile"><div class="st-lbl">Shit King Penalties</div><div class="st-val" style="color:#e5dc7a">${fmtMoney(financials_summary.total_shit_king_penalties || 0)}</div><div class="st-sub">Added to 1st-place pot (2025+)</div></div>
      <div class="stat-tile"><div class="st-lbl">Current Buy-In</div><div class="st-val">$150</div><div class="st-sub">$950 / $400 / $150 + $25/wk</div></div>
    </div>

    <div class="card">
      <div class="card-title"><span>Owner Lifetime Prize Ledger</span><span class="muted" style="font-size:11px;font-weight:500;text-transform:none;letter-spacing:0">Top-3 Net reconciles 100% with Excel • Weekly $ covers ${wpYrRange} only</span></div>
      <div class="table-wrap">
        <table class="data-table">
          <thead>
            <tr>
              <th>Owner</th><th class="text-right">Szn</th><th class="text-right">Fees Paid</th>
              <th class="text-right">Top-3 Won</th><th class="text-right">Shit King</th>
              <th class="text-right">Top-3 Net</th><th>Share</th>
              <th class="text-right">Weekly (${wpYrRange})</th>
              <th class="text-right">Known Total</th>
              <th class="text-right" title="${esc(overallProfitTip)}" style="cursor:help">Overall Profit &#9432;</th>
            </tr>
          </thead>
          <tbody>${ownerMoneyRows}</tbody>
        </table>
      </div>
      <p class="muted" style="font-size:12px;margin:8px 0 0">
        Overall Profit = Known Total (Excel Top-3 Net + ${wpYrRange} computed Weekly Prizes) minus Fees Paid. Weekly prizes exclude 2002–2009 (no weekly matchup data archived) and 2026 (pending).
      </p>
    </div>

    <div class="two-col" style="margin-bottom:18px">
      <div class="card" style="margin-bottom:0">
        <div class="card-title"><span>Weekly High-Score Leaderboard (${wpYrRange})</span></div>
        <p class="muted" style="font-size:12px;margin:0 0 10px">${esc(wp.tie_policy || "")} (${wp.total_tie_weeks || 0} ties occurred in ${wpYrRange}. 2002–2009 and 2026 are excluded from dollar totals.)</p>
        <div class="table-wrap">
          <table class="data-table">
            <thead><tr><th>#</th><th>Owner</th><th class="text-right">Weeks Won</th><th class="text-right">Ties</th><th class="text-right">Seasons</th><th class="text-right">Weekly $</th></tr></thead>
            <tbody>${wpOwnerRows}</tbody>
          </table>
        </div>
      </div>

      <div class="card" style="margin-bottom:0">
        <div class="card-title"><span>Weekly Prize Coverage by Season (2002–2026)</span></div>
        <div class="table-wrap" style="max-height:460px;overflow-y:auto">
          <table class="data-table">
            <thead><tr><th>Year</th><th>Status</th><th class="text-right">Weeks</th><th class="text-right">Rate</th><th class="text-right">Weekly Paid</th><th class="text-right">Detail</th></tr></thead>
            <tbody>${wpYearRows}</tbody>
          </table>
        </div>
      </div>
    </div>

    <div class="card">
      <div class="card-title"><span>Annual Prize Pool Structure (2002–2025)</span></div>
      <div class="table-wrap">
        <table class="data-table">
          <thead>
            <tr>
              <th>Year</th><th>Theme</th><th class="text-right">Teams</th><th class="text-right">Buy-In</th>
              <th class="text-right">1st</th><th class="text-right">2nd</th><th class="text-right">3rd</th>
              <th class="text-right">Weekly</th><th class="text-right">Shit King</th><th class="text-right">Total Pool</th>
            </tr>
          </thead>
          <tbody>${yearRows}</tbody>
        </table>
      </div>
    </div>
  `;
}

// ---------------------------------------------------------------------------
// Matchup Box Score Modal
// ---------------------------------------------------------------------------

function openMatchupModal(yearStr, week, matchupId) {
  const s = state.data.seasons[yearStr];
  if (!s) return;
  const games = s.matchups_by_week[String(week)] || [];
  const g = games.find((x) => String(x.matchup_id) === String(matchupId));
  if (!g) return;

  document.getElementById("modal-eyebrow").textContent = `${yearStr} • Week ${week}${g.is_playoff ? (g.round_label ? ` (${g.round_label})` : " (Playoffs)") : ""}`;
  document.getElementById("modal-title").textContent = `${g.team1.owner_name} vs. ${g.team2.owner_name}`;

  // If Yahoo featured box score matches this week & pairing, surface its full starter lineups!
  const fbox = s.featured_box_score;
  const matchFeatured =
    fbox &&
    String(fbox.week) === String(week) &&
    fbox.team1 &&
    fbox.team2 &&
    new Set([fbox.team1.owner_id, fbox.team2.owner_id]).has(g.team1.owner_id) &&
    new Set([fbox.team1.owner_id, fbox.team2.owner_id]).has(g.team2.owner_id);

  const getStartersFor = (t) => {
    if (t.starters && t.starters.length) return t.starters;
    if (matchFeatured) {
      if (fbox.team1.owner_id === t.owner_id) return fbox.team1.starters || [];
      if (fbox.team2.owner_id === t.owner_id) return fbox.team2.starters || [];
    }
    return [];
  };

  const renderSide = (t, isWinner) => {
    const starters = getStartersFor(t);
    const projNote = t.projected_points !== undefined && t.projected_points !== null
      ? `<div class="muted mono" style="font-size:11.5px;margin-bottom:8px">Projected: ${fmtDec(t.projected_points)} (${t.points >= t.projected_points ? "+" : ""}${fmtDec(t.points - t.projected_points)} vs proj)</div>`
      : "";
    const tbl = starters.length
      ? `<div class="table-wrap">
           <table class="data-table">
             <thead><tr><th>Player</th><th>Pos</th><th class="text-right">Pts</th></tr></thead>
             <tbody>
               ${starters
                 .map((p) => `<tr><td>${esc(p.player_name)} <span class="muted">${esc(p.nfl_team || "")}</span></td><td>${posBadge(p.position)}</td><td class="mono text-right" style="font-weight:600">${fmtDec(p.points)}</td></tr>`)
                 .join("")}
             </tbody>
           </table>
         </div>`
      : `<p class="muted" style="font-size:12px">Starter lineup breakdown not archived for this week.</p>`;

    return `
      <div>
        <div style="display:flex;justify-content:space-between;align-items:baseline;margin-bottom:6px;padding-bottom:6px;border-bottom:1px solid var(--border)">
          <div>
            <strong style="font-size:15px">${esc(t.owner_name)}</strong> ${isWinner ? `<span class="badge badge-excel">WIN</span>` : ""}
            <div class="dim" style="font-size:12px">${esc(t.team_name)}</div>
          </div>
          <div class="mono" style="font-size:22px;font-weight:700;color:${isWinner ? "var(--win)" : "var(--text)"}">${g.played ? fmtDec(t.points) : "TBD"}</div>
        </div>
        ${projNote}
        ${tbl}
      </div>`;
  };

  document.getElementById("modal-body").innerHTML = `
    <div class="box-score-grid">
      ${renderSide(g.team1, g.winner_owner_id && g.winner_owner_id === g.team1.owner_id)}
      ${renderSide(g.team2, g.winner_owner_id && g.winner_owner_id === g.team2.owner_id)}
    </div>
  `;
  document.getElementById("modal-backdrop").hidden = false;
}

function closeModal() {
  document.getElementById("modal-backdrop").hidden = true;
}

// ---------------------------------------------------------------------------
// Dynamic Event Binding After Render
// ---------------------------------------------------------------------------

function attachViewListeners() {
  document.querySelectorAll("[data-nav]").forEach((el) => {
    el.addEventListener("click", () => navigate(el.dataset.nav));
  });

  document.querySelectorAll("[data-owner-filter]").forEach((btn) => {
    btn.addEventListener("click", () => {
      state.ownersFilter = btn.dataset.ownerFilter;
      render();
    });
  });

  document.querySelectorAll("[data-h2h-filter]").forEach((btn) => {
    btn.addEventListener("click", () => {
      state.h2hFilter = btn.dataset.h2hFilter;
      render();
    });
  });

  document.querySelectorAll("[data-analytics-filter]").forEach((btn) => {
    btn.addEventListener("click", () => {
      state.analyticsFilter = btn.dataset.analyticsFilter;
      render();
    });
  });

  document.querySelectorAll("[data-drafts-filter]").forEach((btn) => {
    btn.addEventListener("click", () => {
      state.draftsFilter = btn.dataset.draftsFilter;
      render();
    });
  });

  document.querySelectorAll("[data-wp-year]").forEach((btn) => {
    btn.addEventListener("click", () => openWeeklyPrizesModal(btn.dataset.wpYear));
  });

  document.querySelectorAll("th[data-sort]").forEach((th) => {
    th.addEventListener("click", () => {
      const k = th.dataset.sort;
      if (state.ownersSort.key === k) {
        state.ownersSort.dir = state.ownersSort.dir === "desc" ? "asc" : "desc";
      } else {
        state.ownersSort = { key: k, dir: k === "avg_finish" || k === "name" ? "asc" : "desc" };
      }
      render();
    });
  });

  document.querySelectorAll("[data-box-year]").forEach((el) => {
    el.addEventListener("click", () => {
      openMatchupModal(el.dataset.boxYear, el.dataset.boxWeek, el.dataset.boxMid);
    });
  });

  const dSearch = document.getElementById("draft-search");
  const dYear = document.getElementById("draft-year");
  const dOwner = document.getElementById("draft-owner");
  const dPos = document.getElementById("draft-pos");
  const dRound = document.getElementById("draft-round");
  if (dSearch) {
    dSearch.addEventListener("input", (e) => {
      state.draftFilter.query = e.target.value;
      render();
      const el = document.getElementById("draft-search");
      if (el) { el.focus(); el.setSelectionRange(el.value.length, el.value.length); }
    });
  }
  if (dYear) dYear.addEventListener("change", (e) => { state.draftFilter.year = e.target.value; render(); });
  if (dOwner) dOwner.addEventListener("change", (e) => { state.draftFilter.owner = e.target.value; render(); });
  if (dPos) dPos.addEventListener("change", (e) => { state.draftFilter.pos = e.target.value; render(); });
  if (dRound) dRound.addEventListener("change", (e) => { state.draftFilter.round = e.target.value; render(); });

  const txOwner = document.getElementById("tx-owner");
  const txType = document.getElementById("tx-type");
  if (txOwner) txOwner.addEventListener("change", (e) => { state.txFilter.owner = e.target.value; render(); });
  if (txType) txType.addEventListener("change", (e) => { state.txFilter.type = e.target.value; render(); });

  bindPointsRaceListeners();
}

document.addEventListener("DOMContentLoaded", init);
