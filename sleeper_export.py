from __future__ import annotations

import json
import time
from pathlib import Path
from typing import Any

import requests

BASE = "https://api.sleeper.app/v1"
START_LEAGUE_ID = "1389378002034393088"
OUT_DIR = Path("data/sleeper")


def get_json(url: str) -> Any:
    resp = requests.get(url, timeout=30)
    resp.raise_for_status()
    return resp.json()


def fetch_nfl_players() -> None:
    """Cache the NFL player ID -> name/pos/team lookup once locally (~5 MB)."""
    out = OUT_DIR / "players_nfl.json"
    if out.exists():
        print("players_nfl.json already cached, skipping.")
        return
    print("Downloading NFL players map...")
    players = get_json(f"{BASE}/players/nfl")
    out.write_text(json.dumps(players), encoding="utf-8")
    print(f"Saved {len(players):,} players -> {out}")


def export_league(league_id: str) -> dict[str, Any]:
    league = get_json(f"{BASE}/league/{league_id}")
    season = league.get("season", "unknown")
    print(f"Exporting Sleeper season {season} (league_id={league_id})...")

    users = get_json(f"{BASE}/league/{league_id}/users")
    rosters = get_json(f"{BASE}/league/{league_id}/rosters")
    winners_bracket = get_json(f"{BASE}/league/{league_id}/winners_bracket")
    losers_bracket = get_json(f"{BASE}/league/{league_id}/losers_bracket")

    drafts = get_json(f"{BASE}/league/{league_id}/drafts")
    draft_picks = {}
    for d in drafts:
        did = d["draft_id"]
        draft_picks[did] = get_json(f"{BASE}/draft/{did}/picks")

    matchups_by_week = {}
    transactions_by_week = {}
    for wk in range(1, 19):
        matchups_by_week[str(wk)] = get_json(f"{BASE}/league/{league_id}/matchups/{wk}")
        transactions_by_week[str(wk)] = get_json(f"{BASE}/league/{league_id}/transactions/{wk}")
        time.sleep(0.1)

    payload = {
        "season": int(season) if str(season).isdigit() else season,
        "league_id": league_id,
        "league": league,
        "users": users,
        "rosters": rosters,
        "winners_bracket": winners_bracket,
        "losers_bracket": losers_bracket,
        "drafts": drafts,
        "draft_picks": draft_picks,
        "matchups_by_week": matchups_by_week,
        "transactions_by_week": transactions_by_week,
    }

    out_path = OUT_DIR / f"{season}.json"
    out_path.write_text(json.dumps(payload, indent=2), encoding="utf-8")
    print(f"Saved -> {out_path}")
    return league


def main() -> None:
    OUT_DIR.mkdir(parents=True, exist_ok=True)
    fetch_nfl_players()

    league_id = START_LEAGUE_ID
    seen = set()
    while league_id and league_id not in seen:
        seen.add(league_id)
        league = export_league(league_id)
        # Automatically walk backward if there is a previous Sleeper season
        prev_id = league.get("previous_league_id")
        league_id = str(prev_id) if prev_id and str(prev_id) != "0" else ""

    print(f"Done. Sleeper exports saved to {OUT_DIR.resolve()}")


if __name__ == "__main__":
    main()
