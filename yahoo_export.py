from __future__ import annotations

import json
import os
from pathlib import Path
from typing import Any

from yfpy.query import YahooFantasySportsQuery

OUT_DIR = Path("data/yahoo")
ENV_DIR = Path(".")

# Replace or supplement with your actual per-season Yahoo league IDs if `renew`
# chains break across platform/format resets (2002-2024).
KNOWN_LEAGUE_IDS: dict[int, str] = {
    2024: "1093181",
}


def serialize_yfpy(obj: Any) -> Any:
    if hasattr(obj, "serialized"):
        return obj.serialized()
    if isinstance(obj, list):
        return [serialize_yfpy(x) for x in obj]
    if isinstance(obj, dict):
        return {k: serialize_yfpy(v) for k, v in obj.items()}
    return obj


def build_query(game_id: str, league_id: str) -> YahooFantasySportsQuery:
    return YahooFantasySportsQuery(
        league_id=league_id,
        game_code="nfl",
        game_id=game_id,
        offline=False,
        all_output_as_json_str=False,
        yahoo_consumer_key=os.environ["YAHOO_CONSUMER_KEY"],
        yahoo_consumer_secret=os.environ["YAHOO_CONSUMER_SECRET"],
        env_file_location=ENV_DIR,
    )


def get_nfl_game_keys(seed_league_id: str) -> dict[int, str]:
    """Return {season_year: game_key} for NFL games available to the account."""
    boot = YahooFantasySportsQuery(
        league_id=seed_league_id,
        game_code="nfl",
        offline=False,
        yahoo_consumer_key=os.environ["YAHOO_CONSUMER_KEY"],
        yahoo_consumer_secret=os.environ["YAHOO_CONSUMER_SECRET"],
        env_file_location=ENV_DIR,
    )
    games = boot.get_all_yahoo_fantasy_game_keys()
    mapping: dict[int, str] = {}
    for g in games:
        code = getattr(g, "code", None)
        season = getattr(g, "season", None)
        game_key = getattr(g, "game_key", None)
        if code == "nfl" and season and game_key:
            mapping[int(season)] = str(game_key)
    return mapping


def safe_call(fn, *args, **kwargs):
    try:
        return serialize_yfpy(fn(*args, **kwargs))
    except Exception as exc:
        return {"_error": str(exc)}


def export_season(year: int, game_key: str, league_id: str) -> dict[str, Any]:
    q = build_query(game_key=game_key, league_id=league_id)

    info = safe_call(q.get_league_info)
    settings = safe_call(q.get_league_settings)
    standings = safe_call(q.get_league_standings)
    teams = safe_call(q.get_league_teams)
    draft_results = safe_call(q.get_league_draft_results)
    transactions = safe_call(q.get_league_transactions)

    num_weeks = 17
    if isinstance(settings, dict):
        num_weeks = int(settings.get("end_week") or 17)

    matchups_by_week: dict[str, Any] = {}
    for wk in range(1, num_weeks + 1):
        matchups_by_week[str(wk)] = safe_call(q.get_league_matchups_by_week, wk)

    payload = {
        "season": year,
        "game_key": game_key,
        "league_id": league_id,
        "info": info,
        "settings": settings,
        "standings": standings,
        "teams": teams,
        "draft_results": draft_results,
        "transactions": transactions,
        "matchups_by_week": matchups_by_week,
    }

    out_path = OUT_DIR / f"{year}.json"
    out_path.write_text(json.dumps(payload, indent=2), encoding="utf-8")
    return payload


def main() -> None:
    OUT_DIR.mkdir(parents=True, exist_ok=True)
    game_keys = get_nfl_game_keys(KNOWN_LEAGUE_IDS[2024])

    # Walk backward from 2024 using `renew` if present, else KNOWN_LEAGUE_IDS
    league_ids = dict(KNOWN_LEAGUE_IDS)
    for year in range(2024, 2001, -1):
        game_key = game_keys.get(year)
        league_id = league_ids.get(year)
        if not game_key or not league_id:
            print(f"[{year}] skipped (missing game_key={game_key}, league_id={league_id})")
            continue

        print(f"[{year}] exporting game_key={game_key}, league_id={league_id}...")
        payload = export_season(year, game_key, league_id)

        # Try to capture prior-year league_id from Yahoo's `renew` metadata
        info = payload.get("info") or {}
        renew = info.get("renew")
        if renew and "_" in str(renew) and (year - 1) not in league_ids:
            _, prev_league_id = str(renew).split("_", 1)
            league_ids[year - 1] = prev_league_id

    print(f"Done. Wrote files to {OUT_DIR.resolve()}")


if __name__ == "__main__":
    main()
