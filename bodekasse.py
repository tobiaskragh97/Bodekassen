"""
Premier League Bødekasse — Agentisk version
============================================
Kør: py bodekasse.py
GitHub Actions kører dette automatisk mandag og torsdag.
"""

import requests
import time
import json
import os
from openpyxl import load_workbook, Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from pathlib import Path
from datetime import date

# ── SETTINGS ────────────────────────────────────────────────────────────────
# Nøgler hentes KUN fra environment variables (GitHub Secrets)
API_KEY           = os.environ.get("FOOTBALL_DATA_KEY", "").strip()
ANTHROPIC_KEY     = os.environ.get("ANTHROPIC_KEY",     "").strip()
GITHUB_TOKEN      = os.environ.get("BODEKASSEN_GH_TOKEN", "").strip()
EMAIL_AFSENDER    = os.environ.get("EMAIL_AFSENDER",    "").strip()
EMAIL_MODTAGER    = os.environ.get("EMAIL_MODTAGER",    "").strip()
EMAIL_ADGANGSKODE = os.environ.get("EMAIL_PASSWORD",    "").strip()

SEASON      = 2026
OUTPUT_FILE = "bodekasse.xlsx"
CASHFLOW_FILE = "Cashflow.xlsx"
GITHUB_REPO   = "tobiaskragh97/Bodekassen"
GITHUB_BRANCH = "main"

TEAMS_CONFIG = {
    "efterår": {
        "Arsenal FC":                   {"ejer": "Frande",  "ranking": "Top-10"},
        "Manchester City FC":           {"ejer": "Ole",     "ranking": "Top-10"},
        "Manchester United FC":         {"ejer": "Gulle",   "ranking": "Top-10"},
        "Aston Villa FC":               {"ejer": "Kragh",   "ranking": "Top-10"},
        "Liverpool FC":                 {"ejer": "Linde",   "ranking": "Top-10"},
        "AFC Bournemouth":              {"ejer": "Flø",     "ranking": "Top-10"},
        "Brighton & Hove Albion FC":    {"ejer": "Iver",    "ranking": "Top-10"},
        "Brentford FC":                 {"ejer": "Rob",     "ranking": "Top-10"},
        "Chelsea FC":                   {"ejer": "Strøm",   "ranking": "Top-10"},
        "Fulham FC":                    {"ejer": "Flø",     "ranking": "Bund-10"},
        "Newcastle United FC":          {"ejer": "Linde",   "ranking": "Bund-10"},
        "Everton FC":                   {"ejer": "Frande",  "ranking": "Bund-10"},
        "Leeds United FC":              {"ejer": "Gulle",   "ranking": "Bund-10"},
        "Crystal Palace FC":            {"ejer": "Rob",     "ranking": "Bund-10"},
        "Nottingham Forest FC":         {"ejer": "Kragh",   "ranking": "Bund-10"},
        "Tottenham Hotspur FC":         {"ejer": "Strøm",   "ranking": "Bund-10"},
        "Coventry City FC":             {"ejer": "Iver",    "ranking": "Bund-10"},
        "Ipswich Town FC":              {"ejer": "Ole",     "ranking": "Bund-10"},
    },
    "forår": {
        "Crystal Palace FC":            {"ejer": "Flø",     "ranking": "Top-10"},
        "Liverpool FC":                 {"ejer": "Iver",    "ranking": "Top-10"},
        "Chelsea FC":                   {"ejer": "Gulle",   "ranking": "Top-10"},
        "Arsenal FC":                   {"ejer": "Linde",   "ranking": "Top-10"},
        "Brighton & Hove Albion FC":    {"ejer": "Rob",     "ranking": "Top-10"},
        "Manchester United FC":         {"ejer": "Strøm",   "ranking": "Top-10"},
        "Manchester City FC":           {"ejer": "Kragh",   "ranking": "Top-10"},
        "Aston Villa FC":               {"ejer": "Ole",     "ranking": "Top-10"},
        "Sunderland AFC":               {"ejer": "Frande",  "ranking": "Top-10"},
        "Brentford FC":                 {"ejer": "Flø",     "ranking": "Bund-10"},
        "Newcastle United FC":          {"ejer": "Iver",    "ranking": "Bund-10"},
        "Nottingham Forest FC":         {"ejer": "Gulle",   "ranking": "Bund-10"},
        "Burnley FC":                   {"ejer": "Linde",   "ranking": "Bund-10"},
        "Tottenham Hotspur FC":         {"ejer": "Rob",     "ranking": "Bund-10"},
        "Wolverhampton Wanderers FC":   {"ejer": "Strøm",   "ranking": "Bund-10"},
        "Fulham FC":                    {"ejer": "Kragh",   "ranking": "Bund-10"},
        "Leeds United FC":              {"ejer": "Ole",     "ranking": "Bund-10"},
        "AFC Bournemouth":              {"ejer": "Frande",  "ranking": "Bund-10"},
    },
}

# Bøderegler
FINE_0_1_PTS    = 100
FINE_2_3_PTS    = 50
FINE_4_PTS      = 0
FINE_RED_CARD   = 25
FINE_MISSED_PEN = 25
FINE_BIG_LOSS   = 25
FINE_FIXED      = 25

# ── SÆSON-LOGIK ─────────────────────────────────────────────────────────────

EFTERAAR_ROUNDS = range(1, 20)
FORAAR_ROUNDS   = range(20, 39)

def get_halvdel(matchday):
    return "efterår" if matchday in EFTERAAR_ROUNDS else "forår"

def get_season_label(matchday):
    return f"Efterår {SEASON}" if matchday in EFTERAAR_ROUNDS else f"Forår {SEASON + 1}"

def get_active_teams(matchday):
    halvdel = get_halvdel(matchday)
    teams = TEAMS_CONFIG.get(halvdel, {})
    if not teams:
        raise ValueError(f"Ingen hold konfigureret for '{halvdel}'.")
    return teams

# ── FOOTBALL-DATA.ORG API ────────────────────────────────────────────────────

FD_BASE    = "https://api.football-data.org/v4"
FD_HEADERS = {"X-Auth-Token": API_KEY}

def fd_get(endpoint, params=None, retries=3):
    headers = {"X-Auth-Token": os.environ.get("FOOTBALL_DATA_KEY", "").strip()}
    for attempt in range(retries):
        r = requests.get(f"{FD_BASE}{endpoint}", headers=headers, params=params, timeout=10)
        if r.status_code == 429:
            wait = 65
            print(f"  Rate limit nået — venter {wait}s...")
            time.sleep(wait)
            continue
        r.raise_for_status()
        return r.json()
    raise Exception(f"API fejl efter {retries} forsøg")

def fetch_matches(matchday):
    data = fd_get("/competitions/PL/matches", {"matchday": matchday})
    return data.get("matches", [])

def fetch_standings():
    data = fd_get("/competitions/PL/standings", {})
    table = data.get("standings", [{}])[0].get("table", [])
    return [{"position": t["position"], "team": t["team"]["name"]} for t in table]

def fetch_all_team_names():
    data = fd_get("/competitions/PL/teams", {})
    return sorted(t["name"] for t in data.get("teams", []))

# ── PREMIER LEAGUE OFFICIAL API (røde kort) ──────────────────────────────────

PL_SDP_BASE = "https://sdp-prem-prod.premier-league-prod.pulselive.com/api/v2"
PL_COMPETITION_ID = 8  # Premier League

def fetch_pl_commentary_missed_pens(match_id, team1_id, team2_id):
    """
    Henter commentary for en kamp og tæller brændte straffe pr. hold.
    Returnerer dict: {team_id: antal_brændte_straffe}
    Brændte straffe har type="post" og kommentar der starter med "Penalty missed!"
    """
    url = f"{PL_SDP_BASE}/matches/{match_id}/commentary"
    headers = {
        "User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36",
        "Origin": "https://www.premierleague.com",
        "Referer": "https://www.premierleague.com/",
    }
    missed = {str(team1_id): 0, str(team2_id): 0}
    next_token = None

    for _ in range(10):  # Max 10 sider = 1000 kommentarer
        params = {"_limit": 100, "lang": "en"}
        if next_token:
            params["_next"] = next_token

        try:
            r = requests.get(url, params=params, headers=headers, timeout=10)
            r.raise_for_status()
            data = r.json()
        except Exception as e:
            print(f"    Commentary fejl for kamp {match_id}: {e}")
            break

        for entry in data.get("data", []):
            comment = entry.get("comment", "")
            team1 = str(entry.get("team1", ""))
            entry_type = entry.get("type", "")
            # Brændt straffe: ramt stolpen, reddet af keeper, eller direkte forbi
            is_missed_pen = (
                (entry_type == "post" and comment.startswith("Penalty missed!")) or
                (entry_type == "penalty saved" and comment.startswith("Penalty saved")) or
                (entry_type == "penalty missed")
            )
            if is_missed_pen:
                if team1 in missed:
                    missed[team1] += 1
                    print(f"    ⚽ Brændt straffe fundet i kamp {match_id}: {comment[:60]}")

        next_token = data.get("pagination", {}).get("_next")
        if not next_token:
            break

    return missed


def fetch_pl_match_events(matchday):
    """
    Henter kampdata fra Premier League's officielle API.
    Returnerer dict: {holdnavn_lower: {"redCards": n, "missedPenalties": n}}
    Røde kort hentes direkte fra match-objektet.
    Brændte straffe hentes via commentary-endpointet.
    """
    url = f"{PL_SDP_BASE}/matches"
    params = {
        "competition": PL_COMPETITION_ID,
        "season": SEASON,
        "matchweek": matchday,
        "_limit": 100,
    }
    headers = {
        "User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36",
        "Origin": "https://www.premierleague.com",
        "Referer": "https://www.premierleague.com/",
    }
    try:
        r = requests.get(url, params=params, headers=headers, timeout=10)
        r.raise_for_status()
        data = r.json().get("data", [])
        events = {}
        for match in data:
            match_id = match.get("matchId") or match.get("id")
            home = match.get("homeTeam", {})
            away = match.get("awayTeam", {})
            home_id = str(home.get("id", ""))
            away_id = str(away.get("id", ""))
            home_name = home.get("name", "").lower()
            away_name = away.get("name", "").lower()

            if not home_name or not away_name:
                continue

            # Røde kort direkte fra match-objektet
            events[home_name] = {
                "redCards": home.get("redCards", 0) or 0,
                "missedPenalties": 0,
            }
            events[away_name] = {
                "redCards": away.get("redCards", 0) or 0,
                "missedPenalties": 0,
            }

            # Brændte straffe via commentary
            if match_id:
                missed = fetch_pl_commentary_missed_pens(match_id, home_id, away_id)
                events[home_name]["missedPenalties"] = missed.get(home_id, 0)
                events[away_name]["missedPenalties"] = missed.get(away_id, 0)

        return events
    except Exception as e:
        print(f"  PL API fejl: {e}")
        return {}

# Mapping fra football-data.org navne til PL API navne (lowercase)
PL_NAME_MAP = {
    "arsenal fc":                   "arsenal",
    "manchester city fc":           "manchester city",
    "manchester united fc":         "manchester united",
    "aston villa fc":               "aston villa",
    "liverpool fc":                 "liverpool",
    "afc bournemouth":              "bournemouth",
    "brighton & hove albion fc":    "brighton and hove albion",
    "brentford fc":                 "brentford",
    "chelsea fc":                   "chelsea",
    "fulham fc":                    "fulham",
    "newcastle united fc":          "newcastle united",
    "everton fc":                   "everton",
    "leeds united fc":              "leeds united",
    "crystal palace fc":            "crystal palace",
    "nottingham forest fc":         "nottingham forest",
    "tottenham hotspur fc":         "tottenham hotspur",
    "coventry city fc":             "coventry city",
    "ipswich town fc":              "ipswich town",
    "sunderland afc":               "sunderland",
    "burnley fc":                   "burnley",
    "wolverhampton wanderers fc":   "wolverhampton wanderers",
    "hull city fc":                 "hull city",
}

# ── CLAUDE API ────────────────────────────────────────────────────────────────

def ask_claude(prompt, context="", tools=None, max_tokens=1000):
    """Kalder Claude API og returnerer svaret. Understøtter tool_use."""
    headers = {
        "x-api-key": ANTHROPIC_KEY,
        "anthropic-version": "2023-06-01",
        "content-type": "application/json",
    }
    payload = {
        "model": "claude-sonnet-4-6",
        "max_tokens": max_tokens,
        "messages": [{"role": "user", "content": f"{context}\n\n{prompt}".strip()}],
    }
    if tools:
        payload["tools"] = tools

    r = requests.post("https://api.anthropic.com/v1/messages", headers=headers, json=payload, timeout=60)
    r.raise_for_status()
    return r.json()

# ── CLAUDE WEB SEARCH FOR RØDE KORT OG BRÆNDTE STRAFFE ───────────────────────

def get_bookings_from_claude_search(team_name, matchday, matches):
    """
    Bruger Claude med web_search tool til at finde røde kort og
    brændte straffe for et givent hold i en PL-runde.

    Returnerer (red_cards, missed_pens) som integers.
    """
    if not ANTHROPIC_KEY:
        return 0, 0

    # Find holdets kamp i denne runde for at give Claude bedre kontekst
    team_match_info = ""
    for m in matches:
        home = m.get("homeTeam", {}).get("name", "")
        away = m.get("awayTeam", {}).get("name", "")
        if team_name == home or team_name == away:
            ft = m.get("score", {}).get("fullTime", {})
            h_goals = ft.get("home", "?")
            a_goals = ft.get("away", "?")
            match_date = m.get("utcDate", "")[:10] if m.get("utcDate") else ""
            team_match_info = f"{home} {h_goals}-{a_goals} {away} ({match_date})"
            break

    # Kortere holdnavn til søgning (fjern FC/AFC)
    search_name = team_name.replace(" FC", "").replace(" AFC", "").strip()

    prompt = f"""Search for the Premier League match report for {search_name} in Gameweek {matchday} of the 2026/27 season (started August 2026).

Match: {team_match_info if team_match_info else f"{search_name} Premier League gameweek {matchday} 2026-27"}

Search for: "{search_name} red card Premier League gameweek {matchday} 2026-27"

Then search the match report and count:
- How many red cards did {search_name} receive in this match? (look for red card icons, dismissals, sent off)
- How many penalties did {search_name} miss in this match?

Return ONLY this JSON object, nothing else:
{{"red_cards": <integer>, "missed_penalties": <integer>, "details": "<what you found>"}}

Important: return your best estimate based on what you find. If you find a red card in the match, count it. Do not return 0 just because you are uncertain — make your best judgment."""

    tools = [
        {
            "name": "web_search",
            "description": "Search the web for Premier League match events",
            "input_schema": {
                "type": "object",
                "properties": {
                    "query": {
                        "type": "string",
                        "description": "The search query"
                    }
                },
                "required": ["query"]
            }
        }
    ]

    try:
        response = ask_claude(prompt, tools=tools, max_tokens=2000)

        # Håndter tool_use loop
        messages = [{"role": "user", "content": f"{prompt}"}]

        # Hvis Claude vil bruge web_search, kør agentic loop
        max_iterations = 5
        iteration = 0

        while iteration < max_iterations:
            iteration += 1

            # Check om vi har et svar med tool_use
            content_blocks = response.get("content", [])
            stop_reason = response.get("stop_reason", "")

            if stop_reason == "tool_use":
                # Find alle tool_use blokke
                tool_uses = [b for b in content_blocks if b.get("type") == "tool_use"]

                if not tool_uses:
                    break

                # Kør web search for hver forespørgsel
                tool_results = []
                for tool_use in tool_uses:
                    tool_id = tool_use.get("id")
                    tool_input = tool_use.get("input", {})
                    query = tool_input.get("query", "")

                    # Udfør web søgning via requests til søgemaskine
                    search_result = perform_web_search(query)
                    tool_results.append({
                        "type": "tool_result",
                        "tool_use_id": tool_id,
                        "content": search_result
                    })

                # Send tool resultater tilbage til Claude
                headers_claude = {
                    "x-api-key": ANTHROPIC_KEY,
                    "anthropic-version": "2023-06-01",
                    "content-type": "application/json",
                }

                # Byg fuld besked-historik
                messages.append({"role": "assistant", "content": content_blocks})
                messages.append({"role": "user", "content": tool_results})

                payload = {
                    "model": "claude-sonnet-4-6",
                    "max_tokens": 2000,
                    "tools": tools,
                    "messages": messages,
                }
                r = requests.post("https://api.anthropic.com/v1/messages",
                                  headers=headers_claude, json=payload, timeout=60)
                r.raise_for_status()
                response = r.json()

            elif stop_reason == "end_turn":
                # Claude har givet et endeligt svar
                text_blocks = [b for b in content_blocks if b.get("type") == "text"]
                if text_blocks:
                    text = text_blocks[0].get("text", "")
                    # Parse JSON fra svaret
                    result = parse_bookings_json(text)
                    if result:
                        rc, mp = result.get("red_cards", 0), result.get("missed_penalties", 0)
                        details = result.get("details", "")
                        print(f"      🔍 {search_name}: {rc} røde kort, {mp} brændte straffe — {details}")
                        return max(0, int(rc)), max(0, int(mp))
                break
            else:
                break

        return 0, 0

    except Exception as e:
        print(f"    Claude søgning fejl for {team_name}: {e}")
        return 0, 0


def perform_web_search(query):
    """
    Udfører en web-søgning via DuckDuckGo Instant Answer API (gratis, ingen nøgle).
    Returnerer tekst med søgeresultater til Claude.
    """
    try:
        # DuckDuckGo HTML søgning
        search_url = "https://html.duckduckgo.com/html/"
        headers = {
            "User-Agent": "Mozilla/5.0 (compatible; PL-Bodekasse/1.0)",
        }
        params = {"q": query, "kl": "en-gb"}
        r = requests.post(search_url, data=params, headers=headers, timeout=10)

        if r.status_code != 200:
            return f"Søgning fejlede (HTTP {r.status_code})"

        # Udtræk tekst fra HTML (simpel ekstraktion)
        from html.parser import HTMLParser

        class ResultParser(HTMLParser):
            def __init__(self):
                super().__init__()
                self.results = []
                self.current_text = []
                self.in_result = False
                self.depth = 0

            def handle_starttag(self, tag, attrs):
                attrs_dict = dict(attrs)
                cls = attrs_dict.get("class", "")
                if "result__snippet" in cls or "result__title" in cls or "result__a" in cls:
                    self.in_result = True
                    self.current_text = []

            def handle_endtag(self, tag):
                if self.in_result and tag in ("a", "span", "div"):
                    text = " ".join(self.current_text).strip()
                    if text and len(text) > 10:
                        self.results.append(text)
                    self.in_result = False

            def handle_data(self, data):
                if self.in_result:
                    self.current_text.append(data.strip())

        parser = ResultParser()
        parser.feed(r.text[:50000])  # Begræns til første 50KB

        snippets = parser.results[:10]  # Tag max 10 resultater

        if snippets:
            return f"Søgeresultater for '{query}':\n" + "\n".join(f"- {s}" for s in snippets)
        else:
            # Fallback: udtræk al tekst
            import re
            text = re.sub(r'<[^>]+>', ' ', r.text[:20000])
            text = re.sub(r'\s+', ' ', text).strip()
            return f"Søgeresultater for '{query}':\n{text[:2000]}"

    except Exception as e:
        return f"Søgning fejlede: {e}"


def parse_bookings_json(text):
    """Parser JSON fra Claudes svar om røde kort og straffe."""
    import re
    # Prøv direkte JSON parse
    try:
        # Find JSON objekt i teksten
        match = re.search(r'\{[^{}]*"red_cards"[^{}]*\}', text, re.DOTALL)
        if match:
            return json.loads(match.group())
    except Exception:
        pass

    # Prøv at parse hele teksten
    try:
        return json.loads(text.strip())
    except Exception:
        pass

    # Manuel ekstraktion som fallback
    rc_match = re.search(r'"red_cards":\s*(\d+)', text)
    mp_match = re.search(r'"missed_penalties":\s*(\d+)', text)
    if rc_match and mp_match:
        return {
            "red_cards": int(rc_match.group(1)),
            "missed_penalties": int(mp_match.group(1)),
        }

    return None


# ── BEREGNING ────────────────────────────────────────────────────────────────

def points_fine(pts):
    if pts <= 1:   return FINE_0_1_PTS
    elif pts <= 3: return FINE_2_3_PTS
    return FINE_4_PTS

def process_team(team_name, matches, matchday, pl_events):
    team_matches = [m for m in matches
                    if m["homeTeam"]["name"] == team_name
                    or m["awayTeam"]["name"] == team_name]

    if not team_matches:
        print(f"  ADVARSEL: Ingen kampe fundet for '{team_name}'.")

    total_pts = 0
    big_losses = 0
    goals_for = 0
    goals_against = 0

    for m in team_matches:
        is_home   = m["homeTeam"]["name"] == team_name
        ft        = m["score"]["fullTime"]
        my_goals  = ft["home"] if is_home else ft["away"]
        opp_goals = ft["away"] if is_home else ft["home"]

        if my_goals is None:
            continue

        if opp_goals is not None:
            if my_goals > opp_goals:
                total_pts += 3
            elif my_goals == opp_goals:
                total_pts += 1

        goals_for     += my_goals
        goals_against += (opp_goals or 0)

        if opp_goals is not None and (opp_goals - my_goals) >= 5:
            big_losses += 1

    # Hent røde kort fra PL's officielle API (pre-fetched i pl_events)
    pl_name = PL_NAME_MAP.get(team_name.lower(), team_name.replace(" FC","").replace(" AFC","").lower())
    pl_data = pl_events.get(pl_name, {})
    red_cards  = pl_data.get("redCards", 0)
    missed_pens = pl_data.get("missedPenalties", 0)
    if red_cards > 0 or missed_pens > 0:
        print(f"      ⚽ {team_name}: {red_cards} røde kort, {missed_pens} brændte straffe")

    return {
        "point":           total_pts,
        "rødt_kort":       red_cards,
        "brændt_straffe":  missed_pens,
        "5_måls_nederlag": big_losses,
        "mål_for":         goals_for,
        "mål_imod":        goals_against,
    }

# ── CLAUDE AGENT ─────────────────────────────────────────────────────────────

def generate_mail_summary(runder_info, standings_context=""):
    """Claude genererer en naturlig mail-opsummering."""
    prompt = f"""Du er assistent for en Premier League bødekasse blandt venner.
Skriv en kort, venlig og lidt humoristisk opsummering af denne uges runder på dansk.
Fremhæv hvem der betalte mest og om der var særlige hændelser (røde kort, store tab osv.).

Rundedata:
{json.dumps(runder_info, ensure_ascii=False, indent=2)}

Skriv KUN HTML til en email body (ingen html/body tags) — max 150 ord. Vær konkret og personlig."""
    try:
        response = ask_claude(prompt, max_tokens=1000)
        content = response.get("content", [])
        for block in content:
            if block.get("type") == "text":
                return block["text"]
        return ""
    except Exception as e:
        print(f"  Claude mail-summary fejl: {e}")
        return ""

def generate_predictions(matchday, matches, teams_config, standings):
    """Claude genererer predictions og optakt til næste runde."""
    næste_runde = matchday + 1
    halvdel = get_halvdel(næste_runde)
    mine_hold = list(teams_config.get(halvdel, {}).keys())

    kampe_info = []
    for m in matches:
        home = m["homeTeam"]["name"]
        away = m["awayTeam"]["name"]
        kampe_info.append(f"{home} vs {away}")

    prompt = f"""Du er ekspert i Premier League og kender til bødekassen.
Lav en kort og engagerende kampoptakt til runde {næste_runde} på dansk.

Vores hold i denne halvdel: {', '.join(mine_hold)}
Kommende kampe: {', '.join(kampe_info[:10])}
Aktuel stilling (top 5): {json.dumps(standings[:5], ensure_ascii=False)}

Inkluder:
1. Hvilke af vores hold er i størst risiko for stor bøde (0-1 point)?
2. Hold øje med (formsvage hold, svære modstandere)
3. En kort prediction på hvem der betaler mest denne runde

Skriv i HTML format (ingen html/body tags), max 200 ord. Vær konkret og underholdende."""
    try:
        response = ask_claude(prompt, max_tokens=1000)
        content = response.get("content", [])
        for block in content:
            if block.get("type") == "text":
                return block["text"]
        return "<p>Predictions ikke tilgængelige denne runde.</p>"
    except Exception as e:
        print(f"  Claude predictions fejl: {e}")
        return "<p>Predictions ikke tilgængelige denne runde.</p>"

def check_and_update_foraar_teams(last_completed_round):
    """
    Agentisk: Når runde 19 er færdig, henter Claude stillingen og
    foreslår forårsholdene baseret på top/bund-10.
    """
    if last_completed_round != 19:
        return

    print("\n  🤖 Agent: Runde 19 færdig — opdaterer forårshold...")
    standings = fetch_standings()

    top10_teams  = [t["team"] for t in standings[:10]]
    bund10_teams = [t["team"] for t in standings[10:]]

    prompt = f"""Bødekassens hold skal opdateres til foråret (runde 20-38).
Baseret på den aktuelle PL-stilling skal hvert hold i efterårskonfigurationen
tildeles et nyt hold — enten fra top-10 eller bund-10.

Nuværende efterårs-ejere og hold:
{json.dumps(TEAMS_CONFIG['efterår'], ensure_ascii=False, indent=2)}

Aktuel top-10: {top10_teams}
Aktuel bund-10: {bund10_teams}

Returner KUN en JSON-struktur i samme format som TEAMS_CONFIG['efterår'],
hvor hver ejer har fået tildelt et nyt hold fra enten top-10 eller bund-10.
Fordel holdene jævnt — 9 ejere, 9 top-10 hold og 9 bund-10 hold.
Returner kun JSON, ingen forklaring."""

    try:
        response = ask_claude(prompt, max_tokens=1500)
        content = response.get("content", [])
        raw = ""
        for block in content:
            if block.get("type") == "text":
                raw = block["text"]
                break
        # Rens JSON fra Claudes svar
        clean = raw.strip()
        if "```" in clean:
            clean = clean.split("```")[1].replace("json", "").strip()
        new_config = json.loads(clean)
        TEAMS_CONFIG["forår"] = new_config
        print("  🤖 Agent: Forårshold opdateret automatisk ✓")
        print(f"  Nye hold: {list(new_config.keys())}")
    except Exception as e:
        print(f"  🤖 Agent: Kunne ikke opdatere forårshold automatisk: {e}")
        print("  Manuel opdatering af TEAMS_CONFIG['forår'] påkrævet.")

# ── EXCEL ────────────────────────────────────────────────────────────────────

COLS = ["Navn", "Sæson", "Top-10", "Bund-10", "Spillerunde",
        "Point", "Rødt kort", "Brændt straffe", "5-måls nederlag",
        "Mål for", "Mål imod",
        "Gebyr", "Point bøde", "Rødt kort bøde", "Straffe brændt bøde", "Nederlag 5-mål bøde",
        "Andre bøder", "Total"]
COL_WIDTHS = [12, 14, 22, 22, 12, 7, 11, 16, 16, 9, 10, 8, 10, 14, 18, 18, 12, 10]
HEADER_FILL  = PatternFill("solid", fgColor="1F3864")
HEADER_FONT  = Font(bold=True, color="FFFFFF", name="Arial", size=10)
DATA_FONT    = Font(name="Arial", size=10)
ALT_FILL     = PatternFill("solid", fgColor="EBF0F8")
BORDER_STYLE = Border(bottom=Side(style="thin", color="D0D0D0"), right=Side(style="thin", color="D0D0D0"))

def write_excel(rows, path):
    if Path(path).exists():
        wb = load_workbook(path)
        ws = wb.active
    else:
        wb = Workbook(); ws = wb.active; ws.title = "Bødekasse"
        for col, (name, width) in enumerate(zip(COLS, COL_WIDTHS), 1):
            c = ws.cell(row=1, column=col, value=name)
            c.font = HEADER_FONT; c.fill = HEADER_FILL
            c.alignment = Alignment(horizontal="center")
            ws.column_dimensions[c.column_letter].width = width
        ws.freeze_panes = "A2"

    next_row = ws.max_row + 1
    for i, row in enumerate(rows):
        fill = ALT_FILL if (next_row + i) % 2 == 0 else None
        for col, val in enumerate(row, 1):
            c = ws.cell(row=next_row + i, column=col, value=val)
            c.font = DATA_FONT; c.border = BORDER_STYLE
            c.alignment = Alignment(horizontal="center" if col > 1 else "left")
            if fill: c.fill = fill

    total_col = len(COLS)
    for row in ws.iter_rows(min_row=2, max_row=ws.max_row, min_col=total_col, max_col=total_col):
        for c in row:
            if isinstance(c.value, (int, float)) and c.value > 0:
                c.font = Font(name="Arial", size=10, bold=True, color="C00000")
    wb.save(path)

# ── GITHUB ────────────────────────────────────────────────────────────────────

def upload_to_github(filepath, filename):
    import base64
    with open(filepath, "rb") as f:
        b64 = base64.b64encode(f.read()).decode()
    headers = {"Authorization": f"token {GITHUB_TOKEN}", "Accept": "application/vnd.github+json"}
    url = f"https://api.github.com/repos/{GITHUB_REPO}/contents/{filename}"
    r = requests.get(url, headers=headers)
    sha = r.json().get("sha") if r.status_code == 200 else None
    payload = {"message": f"Opdater {filename}", "content": b64, "branch": GITHUB_BRANCH}
    if sha: payload["sha"] = sha
    r = requests.put(url, headers=headers, json=payload)
    print(f"  GitHub: {filename} {'uploadet ✓' if r.status_code in (200,201) else f'fejl ({r.status_code})'}")

def upload_predictions_to_github(html_content):
    import base64
    full_html = f"""<!DOCTYPE html>
<html lang="da">
<head>
<meta charset="UTF-8">
<meta name="viewport" content="width=device-width, initial-scale=1.0">
<title>Kampoptakt — Bødekassen</title>
<style>
  body {{ font-family: Arial, sans-serif; max-width: 800px; margin: 40px auto; padding: 0 20px; color: #222; }}
  h2 {{ color: #1F3864; }}
  .updated {{ color: #888; font-size: 12px; margin-bottom: 20px; }}
  a {{ color: #1F3864; }}
</style>
</head>
<body>
<h2>⚽ Kampoptakt & Predictions</h2>
<p class="updated">Sidst opdateret: {date.today().strftime('%d/%m/%Y')}</p>
{html_content}
<p><a href="index.html">← Tilbage til oversigt</a></p>
</body>
</html>"""

    b64 = base64.b64encode(full_html.encode()).decode()
    headers = {"Authorization": f"token {GITHUB_TOKEN}", "Accept": "application/vnd.github+json"}
    url = f"https://api.github.com/repos/{GITHUB_REPO}/contents/predictions.html"
    r = requests.get(url, headers=headers)
    sha = r.json().get("sha") if r.status_code == 200 else None
    payload = {"message": "Opdater predictions", "content": b64, "branch": GITHUB_BRANCH}
    if sha: payload["sha"] = sha
    r = requests.put(url, headers=headers, json=payload)
    print(f"  GitHub: predictions.html {'uploadet ✓' if r.status_code in (200,201) else f'fejl ({r.status_code})'}")

# ── CASHFLOW ─────────────────────────────────────────────────────────────────

def get_sæson_nummer(season_label):
    order = ["Efterår 2022","Forår 2023","Efterår 2023","Forår 2024",
             "Efterår 2024","Forår 2025","Efterår 2025","Forår 2026",
             "Efterår 2026","Forår 2027","Efterår 2027","Forår 2028"]
    return order.index(season_label) + 1 if season_label in order else 99

def download_cashflow():
    import base64
    headers = {"Authorization": f"token {GITHUB_TOKEN}"}
    url = f"https://api.github.com/repos/{GITHUB_REPO}/contents/{CASHFLOW_FILE}"
    r = requests.get(url, headers=headers)
    if r.status_code != 200:
        print(f"  Advarsel: kunne ikke hente {CASHFLOW_FILE} ({r.status_code})")
        return
    with open(CASHFLOW_FILE, "wb") as f:
        f.write(base64.b64decode(r.json()["content"]))

def download_bodekasse():
    """Henter bodekasse.xlsx fra GitHub inden kørsel."""
    import base64
    headers = {"Authorization": f"token {GITHUB_TOKEN}"}
    url = f"https://api.github.com/repos/{GITHUB_REPO}/contents/{OUTPUT_FILE}"
    r = requests.get(url, headers=headers)
    if r.status_code != 200:
        print(f"  Advarsel: kunne ikke hente {OUTPUT_FILE} ({r.status_code})")
        return
    with open(OUTPUT_FILE, "wb") as f:
        f.write(base64.b64decode(r.json()["content"]))
    print(f"  {OUTPUT_FILE} hentet fra GitHub ✓")

def cashflow_has_round(matchday, season_label):
    if not Path(CASHFLOW_FILE).exists(): return False
    wb = load_workbook(CASHFLOW_FILE, read_only=True); ws = wb.active
    sæson_nr = get_sæson_nummer(season_label)
    for row in ws.iter_rows(min_row=2, values_only=True):
        if row[1] and f"Runde {matchday}" in str(row[1]) and row[4] == sæson_nr:
            wb.close(); return True
    wb.close(); return False

def update_cashflow(matchday, season_label, total_beløb):
    if not Path(CASHFLOW_FILE).exists():
        print(f"  Advarsel: {CASHFLOW_FILE} ikke fundet."); return
    if cashflow_has_round(matchday, season_label):
        print(f"  Cashflow: Runde {matchday} allerede registreret."); return
    wb = load_workbook(CASHFLOW_FILE); ws = wb.active
    next_row = ws.max_row + 1
    dato_celle = ws.cell(row=next_row, column=1, value=date.today())
    dato_celle.number_format = "M/D/YYYY"
    ws.cell(row=next_row, column=2, value=f"Indtægt: Runde {matchday}")
    ws.cell(row=next_row, column=3, value="PL Bødekasse")
    beløb_celle = ws.cell(row=next_row, column=4, value=float(total_beløb))
    for r in ws.iter_rows(min_row=2, max_row=ws.max_row-1, min_col=4, max_col=4):
        for c in r:
            if c.number_format and "kr" in str(c.number_format):
                beløb_celle.number_format = c.number_format; break
    ws.cell(row=next_row, column=5, value=get_sæson_nummer(season_label))
    wb.save(CASHFLOW_FILE)
    print(f"  Cashflow: Runde {matchday} tilføjet ({total_beløb:.0f} kr.) ✓")

# ── EMAIL ─────────────────────────────────────────────────────────────────────

def get_season_totals():
    """Læser sæson-totaler per person fra bodekasse.xlsx, sorteret højeste først."""
    if not Path(OUTPUT_FILE).exists():
        return []
    wb = load_workbook(OUTPUT_FILE, read_only=True)
    ws = wb.active
    aktuelle_labels = {f"Efterår {SEASON}", f"Forår {SEASON + 1}"}
    totals = {}
    for row in ws.iter_rows(min_row=2, values_only=True):
        if row[1] in aktuelle_labels:
            navn = row[0]
            bøde = row[17] if row[17] else 0  # Kolonne 18 = Total
            if navn:
                totals[navn] = totals.get(navn, 0) + (float(bøde) if bøde else 0)
    wb.close()
    return sorted(totals.items(), key=lambda x: x[1], reverse=True)

def send_mail(runder_info, claude_summary=""):
    import smtplib
    from email.mime.text import MIMEText
    from email.mime.multipart import MIMEMultipart

    antal = len(runder_info)
    emne = f"⚽ Bødekassen — {antal} ny{'e' if antal > 1 else ''} runde{'r' if antal > 1 else ''} hentet"

    tabel_linjer = []
    for info in runder_info:
        tabel_linjer.append(f"<h3>{info['label']} — {info['total']} kr. samlet</h3>")
        tabel_linjer.append("<table style='border-collapse:collapse;font-family:Arial;font-size:14px;'>")
        tabel_linjer.append("<tr style='background:#1F3864;color:white;'>"
                            "<th style='padding:8px 14px;text-align:left;'>Navn</th>"
                            "<th style='padding:8px 14px;text-align:right;'>Bøde</th></tr>")
        for i, (navn, bøde) in enumerate(info["rækker"]):
            bg = "#EBF0F8" if i % 2 == 0 else "white"
            tabel_linjer.append(f"<tr style='background:{bg};'>"
                                f"<td style='padding:7px 14px;'><strong>{navn}</strong></td>"
                                f"<td style='padding:7px 14px;text-align:right;color:#C00000;'><strong>{bøde} kr.</strong></td></tr>")
        tabel_linjer.append("</table><br>")

    # Sæson-total tabel
    season_totals = get_season_totals()
    sæson_tabel = ""
    if season_totals:
        sæson_label = f"Efterår {SEASON}"
        sæson_tabel = f"<h3>🏆 {sæson_label} — Sæson samlet</h3>"
        sæson_tabel += "<table style='border-collapse:collapse;font-family:Arial;font-size:14px;'>"
        sæson_tabel += ("<tr style='background:#1F3864;color:white;'>"
                        "<th style='padding:8px 14px;text-align:left;'>Navn</th>"
                        "<th style='padding:8px 14px;text-align:right;'>Total</th></tr>")
        for i, (navn, total) in enumerate(season_totals):
            bg = "#EBF0F8" if i % 2 == 0 else "white"
            sæson_tabel += (f"<tr style='background:{bg};'>"
                            f"<td style='padding:7px 14px;'><strong>{navn}</strong></td>"
                            f"<td style='padding:7px 14px;text-align:right;color:#C00000;'>"
                            f"<strong>{total:,.0f} kr.</strong></td></tr>".replace(",", "."))
        sæson_tabel += "</table><br>"

    html = f"""
    <html><body style='font-family:Arial;color:#222;max-width:600px;'>
    <div style='background:#1F3864;padding:16px 24px;border-radius:8px;margin-bottom:20px;'>
      <h2 style='color:white;margin:0;'>⚽ Premier League Bødekassen</h2>
    </div>
    {claude_summary}
    {"".join(tabel_linjer)}
    {sæson_tabel}
    <p style='color:#888;font-size:12px;'>
      <a href='https://tobiaskragh97.github.io/Bodekassen' style='color:#1F3864;'>
        Se fuld oversigt →
      </a> &nbsp;|&nbsp;
      <a href='https://tobiaskragh97.github.io/Bodekassen/predictions.html' style='color:#1F3864;'>
        Kampoptakt næste runde →
      </a>
    </p>
    </body></html>"""

    modtagere = [m.strip() for m in EMAIL_MODTAGER.split(",") if m.strip()]

    msg = MIMEMultipart("alternative")
    msg["Subject"] = emne
    msg["From"]    = EMAIL_AFSENDER
    msg["To"]      = ", ".join(modtagere)
    msg.attach(MIMEText(html, "html"))

    try:
        with smtplib.SMTP_SSL("smtp.gmail.com", 465) as server:
            server.login(EMAIL_AFSENDER, EMAIL_ADGANGSKODE)
            server.sendmail(EMAIL_AFSENDER, modtagere, msg.as_string())
        print(f"  Mail sendt til {len(modtagere)} modtager(e) ✓")
    except Exception as e:
        print(f"  Mail fejlede: {e}")

# ── MAIN ─────────────────────────────────────────────────────────────────────

def get_processed_rounds(path):
    if not Path(path).exists(): return set()
    wb = load_workbook(path, read_only=True); ws = wb.active
    rounds = set()
    aktuelle_labels = {f"Efterår {SEASON}", f"Forår {SEASON + 1}"}
    for row in ws.iter_rows(min_row=2, values_only=True):
        if row[1] in aktuelle_labels and row[4]:
            try: rounds.add(int(str(row[4]).replace("Runde ", "")))
            except ValueError: pass
    wb.close()
    return rounds

def round_is_complete(matchday):
    matches = fetch_matches(matchday)
    if not matches: return False
    return all(m["status"] == "FINISHED" for m in matches)

def process_matchday(matchday):
    from collections import defaultdict
    my_teams   = get_active_teams(matchday)
    season_lbl = get_season_label(matchday)
    matches    = fetch_matches(matchday)

    # Hent røde kort fra PL's officielle API én gang for hele runden
    print(f"  Henter kampevents fra Premier League API...")
    pl_events = fetch_pl_match_events(matchday)

    print(f"  Behandler {len(my_teams)} hold...")
    team_results = {}
    for team_name, meta in my_teams.items():
        result = process_team(team_name, matches, matchday, pl_events)
        result["ejer"]    = meta["ejer"]
        result["ranking"] = meta["ranking"]
        team_results[team_name] = result

    ejer_data = defaultdict(lambda: {
        "hold": [], "ranking": [], "point": 0,
        "rødt_kort": 0, "brændt_straffe": 0, "5_måls_nederlag": 0,
        "mål_for": 0, "mål_imod": 0,
    })
    for team_name, r in team_results.items():
        e = r["ejer"]
        ejer_data[e]["hold"].append(team_name)
        ejer_data[e]["ranking"].append(r["ranking"])
        for key in ["point","rødt_kort","brændt_straffe","5_måls_nederlag","mål_for","mål_imod"]:
            ejer_data[e][key] += r[key]

    rows = []
    for ejer, d in sorted(ejer_data.items()):
        top10  = " / ".join(t for t, rk in zip(d["hold"], d["ranking"]) if rk == "Top-10")
        bund10 = " / ".join(t for t, rk in zip(d["hold"], d["ranking"]) if rk == "Bund-10")
        gebyr  = FINE_FIXED
        pt_fine = points_fine(d["point"])
        rc_fine = d["rødt_kort"]       * FINE_RED_CARD
        mp_fine = d["brændt_straffe"]  * FINE_MISSED_PEN
        bl_fine = d["5_måls_nederlag"] * FINE_BIG_LOSS
        andre   = 0
        total   = max(gebyr, gebyr + pt_fine + rc_fine + mp_fine + bl_fine)
        rows.append([ejer, season_lbl, top10, bund10, f"Runde {matchday}",
                     d["point"], d["rødt_kort"], d["brændt_straffe"], d["5_måls_nederlag"],
                     d["mål_for"], d["mål_imod"],
                     gebyr, pt_fine, rc_fine, mp_fine, bl_fine, andre, total])
        print(f"    {ejer}: {d['point']} point → {total} kr.")

    runde_total = sum(r[17] for r in rows)
    write_excel(rows, OUTPUT_FILE)
    print(f"  Runde {matchday} gemt ({runde_total} kr. samlet).")
    update_cashflow(matchday, season_lbl, runde_total)

    mail_rækker = sorted([(r[0], r[17]) for r in rows], key=lambda x: x[1], reverse=True)
    return {
        "label": f"{season_lbl} — Runde {matchday}",
        "total": runde_total,
        "rækker": mail_rækker,
        "matchday": matchday,
        "matches": matches,
    }

def main():
    import sys

    if "--holdnavne" in sys.argv:
        print("Henter holdnavne...\n")
        for n in fetch_all_team_names():
            print(f"  {n}")
        return

    print(f"# Hent seneste Excel-filer fra GitHub inden kørsel")
    print(f"Bødekassen — sæson {SEASON}/{SEASON+1}")
    print("Henter Cashflow fra GitHub...")
    download_cashflow()
    print("Henter bodekasse.xlsx fra GitHub...")
    download_bodekasse()

    done = get_processed_rounds(OUTPUT_FILE)
    new_rounds = [r for r in range(1, 39) if r not in done]

    if not new_rounds:
        print("Ingen nye runder at hente — alt er opdateret.")
        current_matchday = max(done) if done else 1
        print(f"\n🤖 Agent: Genererer predictions for runde {current_matchday + 1}...")
        try:
            next_matches = fetch_matches(current_matchday + 1)
            standings = fetch_standings()
            predictions_html = generate_predictions(current_matchday, next_matches, TEAMS_CONFIG, standings)
            upload_predictions_to_github(predictions_html)
        except Exception as e:
            print(f"  Predictions fejl: {e}")
        return

    processed = 0
    runder_info = []
    last_completed = None

    for matchday in new_rounds:
        halvdel = get_halvdel(matchday)
        print(f"Runde {matchday} ({halvdel}): tjekker...")
        if round_is_complete(matchday):
            print(f"  Alle kampe færdige — henter data...")
            info = process_matchday(matchday)
            if info:
                runder_info.append(info)
                last_completed = matchday
            processed += 1
        else:
            print(f"  Ikke færdig endnu — springer over.\n")

    if processed == 0:
        print("\nIngen nye færdige runder fundet.")
        return

    if last_completed:
        check_and_update_foraar_teams(last_completed)

    print(f"\nFærdig. {processed} ny(e) runde(r) tilføjet.")
    print("\nUploader til GitHub...")
    upload_to_github(OUTPUT_FILE, OUTPUT_FILE)
    upload_to_github(CASHFLOW_FILE, CASHFLOW_FILE)

    print("\n🤖 Agent: Genererer mail-opsummering...")
    runder_til_claude = [
        {"label": r["label"], "total": r["total"], "rækker": r["rækker"]}
        for r in runder_info
    ]
    claude_summary = generate_mail_summary(runder_til_claude)

    print("🤖 Agent: Genererer predictions for næste runde...")
    try:
        next_matchday = last_completed + 1
        if next_matchday <= 38:
            next_matches = fetch_matches(next_matchday)
            standings = fetch_standings()
            predictions_html = generate_predictions(last_completed, next_matches, TEAMS_CONFIG, standings)
            upload_predictions_to_github(predictions_html)
    except Exception as e:
        print(f"  Predictions fejl: {e}")

    print("\nSender mail...")
    send_mail(runder_info, claude_summary)
    print(f"  Se resultater på: https://tobiaskragh97.github.io/Bodekassen")

if __name__ == "__main__":
    main()
