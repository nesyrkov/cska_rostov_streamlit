from __future__ import annotations

from pathlib import Path
import re

import duckdb
import pandas as pd
import plotly.express as px
import plotly.graph_objects as go
import streamlit as st


BASE_DIR = Path(__file__).resolve().parent
DATA_DIR = BASE_DIR / "data"
MATCHES_FILE = DATA_DIR / "Matches.xlsx"
PLAYERS_FILE = DATA_DIR / "Players.xlsx"
RESULT_FILE = DATA_DIR / "Result.xlsx"
SHOOT_MAP_DIR = BASE_DIR / "Shoot_map"

CSKA = "ЦСКА"
ROSTOV = "Ростов Дон"


st.set_page_config(
    page_title="ЦСКА vs Ростов | Streamlit + DuckDB",
    page_icon="⚽",
    layout="wide",
)


CSS = """
<style>
:root {
    --cska-red: #D50032;
    --cska-blue: #0033A0;
    --rostov-yellow: #FFD200;
    --rostov-black: #111111;
    --card-bg: #171B24;
}

.block-container {
    padding-top: 1.5rem;
    padding-bottom: 2rem;
}

.main-title {
    border-radius: 24px;
    padding: 28px 24px;
    margin-bottom: 18px;
    color: #fff;
    background:
        radial-gradient(circle at 8% 15%, rgba(255,210,0,.75), transparent 22%),
        radial-gradient(circle at 92% 25%, rgba(213,0,50,.70), transparent 24%),
        linear-gradient(110deg, #0033A0 0%, #D50032 40%, #FFD200 72%, #111111 100%);
    box-shadow: 0 20px 50px rgba(0,0,0,.40);
}

.main-title h1 {
    font-size: 44px;
    line-height: 1.05;
    margin: 0 0 8px 0;
    font-weight: 950;
    letter-spacing: -0.03em;
}

.main-title p {
    font-size: 16px;
    margin: 0;
    opacity: .92;
}

.score-card {
    border-radius: 22px;
    padding: 18px;
    background: var(--card-bg);
    border: 1px solid rgba(255,255,255,.08);
    box-shadow: 0 12px 28px rgba(0,0,0,.28);
}

.cska-card {
    border-left: 8px solid var(--cska-red);
    background: linear-gradient(135deg, rgba(213,0,50,.92), rgba(0,51,160,.92));
}

.rostov-card {
    border-left: 8px solid var(--rostov-yellow);
    background: linear-gradient(135deg, rgba(255,210,0,.95), rgba(17,17,17,.92));
    color: white;
}

.neutral-card {
    border-left: 8px solid rgba(255,255,255,.35);
}

.card-title {
    font-size: 13px;
    opacity: .78;
    text-transform: uppercase;
    letter-spacing: .06em;
    margin-bottom: 4px;
}

.card-value {
    font-size: 32px;
    font-weight: 900;
    line-height: 1.1;
}

.small-note {
    opacity: .72;
    font-size: 13px;
}

[data-testid="stMetricValue"] {
    font-weight: 900;
}
</style>
"""

st.markdown(CSS, unsafe_allow_html=True)


@st.cache_data(show_spinner="Загружаю Excel-файлы...")
def read_excel_data() -> dict[str, pd.DataFrame]:
    """Read all project files from /data. Designed for Streamlit Community Cloud."""
    missing = [str(p.relative_to(BASE_DIR)) for p in [MATCHES_FILE, PLAYERS_FILE, RESULT_FILE] if not p.exists()]
    if missing:
        raise FileNotFoundError("Не найдены файлы: " + ", ".join(missing))

    matches = pd.read_excel(MATCHES_FILE, sheet_name=0, engine="openpyxl")
    players = pd.read_excel(PLAYERS_FILE, sheet_name="Лист1", engine="openpyxl")
    officials = pd.read_excel(PLAYERS_FILE, sheet_name="Лист2", engine="openpyxl")

    result_xls = pd.ExcelFile(RESULT_FILE, engine="openpyxl")
    player_stats = pd.read_excel(result_xls, sheet_name="A")
    goalkeeper_stats = pd.read_excel(result_xls, sheet_name="B")
    aggregate_players = pd.read_excel(result_xls, sheet_name="AggregateStatisticsPlayers")

    # In the source workbook the goalkeeper aggregate sheet is intentionally supported
    # with both spellings: AggregateStatisicsGoalkeepers / AggregateStatisticsGoalkeepers.
    gk_sheet = next(
        s for s in result_xls.sheet_names
        if s.lower().replace("statistics", "statisics") == "aggregatestatisicsgoalkeepers".lower()
    )
    aggregate_goalkeepers = pd.read_excel(result_xls, sheet_name=gk_sheet)

    tables = {
        "matches": clean_matches(matches),
        "players": clean_base_table(players),
        "officials": clean_base_table(officials),
        "player_stats": clean_base_table(player_stats),
        "goalkeeper_stats": clean_base_table(goalkeeper_stats),
        "aggregate_players": clean_base_table(aggregate_players),
        "aggregate_goalkeepers": clean_base_table(aggregate_goalkeepers),
    }

    tables["players"] = normalize_team_column(tables["players"])
    tables["officials"] = normalize_team_column(tables["officials"])
    tables["players"]["player_key"] = tables["players"]["Players"].map(normalize_name)
    tables["players"]["No_num"] = pd.to_numeric(tables["players"].get("No"), errors="coerce")
    tables["players_lookup"] = make_players_lookup(tables["players"])

    # The updated Result.xlsx already contains Team in sheets A and B.
    # Use Team from the workbook as the primary source for player affiliation
    # at the moment of each match. The old side_number logic is kept only
    # as a fallback if Team is absent or empty.
    tables["player_stats"] = prepare_individual_stats(
        tables["player_stats"], tables["matches"], name_col="Players"
    )
    tables["player_stats"] = tables["player_stats"][tables["player_stats"]["Players"].notna()].copy()
    tables["player_stats"]["player_key"] = tables["player_stats"]["Players"].map(normalize_name)

    tables["goalkeeper_stats"] = prepare_individual_stats(
        tables["goalkeeper_stats"], tables["matches"], name_col="goalkeeper"
    )
    tables["goalkeeper_stats"] = tables["goalkeeper_stats"][tables["goalkeeper_stats"]["goalkeeper"].notna()].copy()
    tables["goalkeeper_stats"]["player_key"] = tables["goalkeeper_stats"]["goalkeeper"].map(normalize_name)

    tables["aggregate_players"] = add_team_from_match_order(
        tables["aggregate_players"], tables["matches"]
    )
    tables["aggregate_goalkeepers"] = add_team_from_match_order(
        tables["aggregate_goalkeepers"], tables["matches"]
    )

    tables["player_stats_enriched"] = enrich_player_stats(tables)
    tables["goalkeeper_stats_enriched"] = enrich_goalkeeper_stats(tables)

    return tables


def clean_base_table(df: pd.DataFrame) -> pd.DataFrame:
    df = df.copy()
    df.columns = [str(c).strip() for c in df.columns]
    if "ID_match" in df.columns:
        df["ID_match"] = pd.to_numeric(df["ID_match"], errors="coerce").astype("Int64")
    return df


def clean_matches(df: pd.DataFrame) -> pd.DataFrame:
    df = clean_base_table(df)
    for col in ["Home_Team", "Away_Team"]:
        if col in df.columns:
            df[col] = df[col].map(normalize_team_name)
    if " Score" in df.columns:
        df = df.rename(columns={" Score": "Score"})
    if "Date" in df.columns:
        df["Date"] = pd.to_datetime(df["Date"], errors="coerce")
        df["Date_text"] = df["Date"].dt.strftime("%d.%m.%Y %H:%M")
    if "Score" in df.columns:
        goals = df["Score"].astype(str).str.extract(r"(?P<Home_Goals>\d+)\s*:\s*(?P<Away_Goals>\d+)")
        df["Home_Goals"] = pd.to_numeric(goals["Home_Goals"], errors="coerce")
        df["Away_Goals"] = pd.to_numeric(goals["Away_Goals"], errors="coerce")
    for col in ["Number_of_Goals", "Capacity", "Attendance_Rate"]:
        if col in df.columns:
            df[col] = pd.to_numeric(df[col], errors="coerce")
    if "Arena" in df.columns:
        df["Arena"] = df["Arena"].astype(str).str.strip()
        df["Arena_City"] = df["Arena"].map(arena_city)
        df["Arena_short"] = df["Arena"].map(short_arena_name)
    if "Referees" in df.columns:
        df["Referees"] = df["Referees"].map(normalize_referee_pair)
    df["Winner"] = df.apply(match_winner, axis=1)
    return df


def normalize_name(value) -> str:
    if pd.isna(value):
        return ""
    text = str(value).lower().replace("ё", "е")
    text = re.sub(r"[^а-яa-z0-9 ]+", " ", text)
    text = re.sub(r"\s+", " ", text).strip()
    return text


def normalize_team_name(value):
    """Normalize team labels coming from Matches, Players and Result workbooks."""
    if pd.isna(value):
        return pd.NA
    text = str(value).strip()
    lower = text.lower().replace("ё", "е")
    if "цска" in lower:
        return CSKA
    if "ростов" in lower:
        return ROSTOV
    return text if text else pd.NA


def normalize_team_column(df: pd.DataFrame) -> pd.DataFrame:
    out = df.copy()
    if "Team" in out.columns:
        out["Team"] = out["Team"].map(normalize_team_name)
    return out


def match_winner(row: pd.Series) -> str:
    result = str(row.get("Result", ""))
    if CSKA.lower() in result.lower():
        return CSKA
    if "ростов" in result.lower():
        return ROSTOV
    home_goals = row.get("Home_Goals")
    away_goals = row.get("Away_Goals")
    if pd.notna(home_goals) and pd.notna(away_goals):
        if home_goals > away_goals:
            return str(row.get("Home_Team", ""))
        if away_goals > home_goals:
            return str(row.get("Away_Team", ""))
    return "Ничья"


def make_players_lookup(players: pd.DataFrame) -> pd.DataFrame:
    """One roster row per player/team for safer joins after team is already known."""
    cols = [
        c for c in ["player_key", "Team", "Position", "Citizenship", "Height", "Age", "No", "No_num"]
        if c in players.columns
    ]
    lookup = players[cols].dropna(subset=["player_key", "Team"]).copy()
    return lookup.drop_duplicates(subset=["player_key", "Team"], keep="first")


def attach_match_context_and_team(df: pd.DataFrame, matches: pd.DataFrame) -> pd.DataFrame:
    """Attach match columns and preserve Team from Result.xlsx when it exists.

    In the updated Result.xlsx the individual player and goalkeeper sheets already
    contain Team. That value is the source of truth for which club the player
    represented in a specific match. side_number is only a fallback for old files.
    """
    if "ID_match" not in df.columns:
        return normalize_team_column(df)

    out = normalize_team_column(df)
    match_cols = [
        "ID_match", "Date", "Date_text", "Season", "Tournament", "Stage",
        "Home_Team", "Away_Team", "Score", "Winner",
    ]
    match_cols = [c for c in match_cols if c in matches.columns]
    out = out.merge(matches[match_cols], on="ID_match", how="left")

    if "Team" not in out.columns:
        out["Team"] = pd.NA

    if "side_number" in out.columns:
        side = pd.to_numeric(out["side_number"], errors="coerce")
        missing_team = out["Team"].isna() | (out["Team"].astype(str).str.strip() == "")

        home_mask = missing_team & side.eq(1)
        away_mask = missing_team & side.eq(2)

        if "Home_Team" in out.columns:
            out.loc[home_mask, "Team"] = out.loc[home_mask, "Home_Team"].map(normalize_team_name)
        if "Away_Team" in out.columns:
            out.loc[away_mask, "Team"] = out.loc[away_mask, "Away_Team"].map(normalize_team_name)

    out["Team"] = out["Team"].map(normalize_team_name).fillna("Не определено")
    return out


def prepare_individual_stats(df: pd.DataFrame, matches: pd.DataFrame, name_col: str) -> pd.DataFrame:
    """Prepare sheets A/B from Result.xlsx. Prefer explicit Team, fallback to old row order."""
    out = clean_base_table(df)

    if "Team" in out.columns and out["Team"].notna().any():
        return attach_match_context_and_team(out, matches)

    # Backward compatibility for older files without Team in sheet A.
    if name_col in out.columns:
        return add_team_from_blank_separator(out, matches, name_col=name_col)

    return attach_match_context_and_team(out, matches)


def add_team_from_blank_separator(df: pd.DataFrame, matches: pd.DataFrame, name_col: str) -> pd.DataFrame:
    """Assign team by row blocks: before blank separator = home, after separator = away."""
    if "ID_match" not in df.columns or name_col not in df.columns:
        return df
    out = df.copy()
    out["side_number"] = pd.NA

    for _, group in out.groupby("ID_match", sort=False):
        side = 1
        for idx, row in group.iterrows():
            if pd.isna(row.get(name_col)):
                out.at[idx, "side_number"] = pd.NA
                side = 2
            else:
                out.at[idx, "side_number"] = side

    out["side_number"] = pd.to_numeric(out["side_number"], errors="coerce").astype("Int64")
    return attach_match_context_and_team(out, matches)


def roster_candidates(players: pd.DataFrame, name: str, number) -> set[str]:
    key = normalize_name(name)
    no = pd.to_numeric(number, errors="coerce")
    if not key or pd.isna(no):
        return set()
    mask = (players["player_key"] == key) & (players["No_num"] == float(no))
    return set(players.loc[mask, "Team"].dropna().astype(str).tolist())


def add_team_to_goalkeepers(df: pd.DataFrame, matches: pd.DataFrame, players: pd.DataFrame) -> pd.DataFrame:
    """Infer home/away goalkeeper blocks for each match using roster name+number candidates."""
    if "ID_match" not in df.columns:
        return df
    out = df.copy()
    out["side_number"] = pd.NA
    match_lookup = matches.set_index("ID_match")

    for match_id, group in out.groupby("ID_match", sort=False):
        if pd.isna(match_id) or match_id not in match_lookup.index:
            continue
        home = str(match_lookup.loc[match_id, "Home_Team"])
        away = str(match_lookup.loc[match_id, "Away_Team"])
        indices = list(group.index)
        n = len(indices)
        if n == 0:
            continue

        candidates = [
            roster_candidates(players, out.at[idx, "goalkeeper"], out.at[idx, "no"])
            for idx in indices
        ]

        if n == 1:
            best_split = 1
        else:
            best_score = -1
            best_split = max(1, n // 2)
            for split in range(1, n):
                score = 0.0
                for pos, teams in enumerate(candidates):
                    assigned = home if pos < split else away
                    if assigned in teams:
                        score += 1.0
                    elif not teams:
                        score += 0.05
                if score > best_score:
                    best_score = score
                    best_split = split

        for pos, idx in enumerate(indices):
            out.at[idx, "side_number"] = 1 if pos < best_split else 2

    out["side_number"] = pd.to_numeric(out["side_number"], errors="coerce").astype("Int64")
    return attach_match_context_and_team(out, matches)


def add_team_from_match_order(df: pd.DataFrame, matches: pd.DataFrame) -> pd.DataFrame:
    """Aggregate sheets have one row per team per ID_match. Row 1 = home team, row 2 = away team."""
    if "ID_match" not in df.columns:
        return df
    out = df.copy()
    out["side_number"] = out.groupby("ID_match").cumcount() + 1
    out = out.merge(
        matches[["ID_match", "Date", "Season", "Tournament", "Stage", "Home_Team", "Away_Team", "Score", "Winner"]],
        on="ID_match",
        how="left",
    )
    out["Team"] = out.apply(
        lambda r: r["Home_Team"] if r["side_number"] == 1 else r["Away_Team"], axis=1
    )
    return out


def split_goal_attempt(value) -> tuple[float | None, float | None]:
    if pd.isna(value):
        return None, None
    text = str(value).strip().replace(",", ".")
    match = re.match(r"^(\d+(?:\.\d+)?)\s*/\s*(\d+(?:\.\d+)?)$", text)
    if not match:
        return None, None
    return float(match.group(1)), float(match.group(2))


def add_goal_columns(df: pd.DataFrame, source_col: str = "Goals", prefix: str = "goals") -> pd.DataFrame:
    out = df.copy()
    if source_col in out.columns:
        pairs = out[source_col].map(split_goal_attempt)
        out[f"{prefix}_made"] = pairs.map(lambda x: x[0])
        out[f"{prefix}_attempts"] = pairs.map(lambda x: x[1])
        out[f"{prefix}_pct_calc"] = out.apply(
            lambda r: round(r[f"{prefix}_made"] / r[f"{prefix}_attempts"] * 100, 1)
            if pd.notna(r[f"{prefix}_made"]) and pd.notna(r[f"{prefix}_attempts"]) and r[f"{prefix}_attempts"]
            else None,
            axis=1,
        )
    return out


def enrich_player_stats(tables: dict[str, pd.DataFrame]) -> pd.DataFrame:
    con = duckdb.connect(database=":memory:")
    con.register("player_stats", tables["player_stats"])
    con.register("players_lookup", tables["players_lookup"])
    df = con.execute(
        """
        SELECT
            ps.*,
            p.Position,
            p.Citizenship,
            p.Height,
            p.Age
        FROM player_stats ps
        LEFT JOIN players_lookup p
            ON ps.player_key = p.player_key AND ps.Team = p.Team
        """
    ).df()
    df = add_goal_columns(df, source_col="Goals", prefix="goals")
    return df


def enrich_goalkeeper_stats(tables: dict[str, pd.DataFrame]) -> pd.DataFrame:
    con = duckdb.connect(database=":memory:")
    con.register("goalkeeper_stats", tables["goalkeeper_stats"])
    con.register("players_lookup", tables["players_lookup"])
    df = con.execute(
        """
        SELECT
            gs.*,
            p.Position,
            p.Citizenship,
            p.Height,
            p.Age
        FROM goalkeeper_stats gs
        LEFT JOIN players_lookup p
            ON gs.player_key = p.player_key AND gs.Team = p.Team
        """
    ).df()
    df = add_goal_columns(df, source_col="total", prefix="saves")
    return df


def team_card_class(team: str) -> str:
    text = str(team).lower()
    if "цска" in text:
        return "cska-card"
    if "ростов" in text:
        return "rostov-card"
    return "neutral-card"


def render_card(title: str, value: str, subtitle: str = "", card_class: str = "neutral-card") -> None:
    st.markdown(
        f"""
        <div class="score-card {card_class}">
            <div class="card-title">{title}</div>
            <div class="card-value">{value}</div>
            <div class="small-note">{subtitle}</div>
        </div>
        """,
        unsafe_allow_html=True,
    )


def normalize_referee_pair(value) -> str:
    if pd.isna(value):
        return "Не указано"
    text = re.sub(r"\s+", " ", str(value)).strip()
    text = re.sub(r"\s*,\s*", ", ", text)
    return text if text else "Не указано"


def arena_city(value) -> str:
    text = str(value).lower()
    if "ростов" in text:
        return "Ростов-на-Дону"
    if "москва" in text:
        return "Москва"
    return "Нейтральная арена"


def short_arena_name(value) -> str:
    text = str(value).strip()
    if "," in text:
        return text.split(",", 1)[1].strip()
    return text


def default_home_arenas(matches: pd.DataFrame) -> list[str]:
    if "Arena" not in matches.columns:
        return []
    source = matches.copy()
    if "Arena_City" not in source.columns:
        source["Arena_City"] = source["Arena"].map(arena_city)
    home = source[source["Arena_City"].isin(["Москва", "Ростов-на-Дону"])]
    if home.empty:
        home = source
    counts = home["Arena"].dropna().astype(str).value_counts()
    return counts.head(4).index.tolist()


def build_referee_rating(matches: pd.DataFrame) -> pd.DataFrame:
    if "Referees" not in matches.columns:
        return pd.DataFrame()

    source = matches.dropna(subset=["Referees"]).copy()
    if source.empty:
        return pd.DataFrame()

    source["referee_score"] = source["Winner"].map({ROSTOV: 1, CSKA: -1}).fillna(0).astype(int)
    rating = (
        source.groupby("Referees", as_index=False)
        .agg(
            Rating=("referee_score", "sum"),
            Matches=("ID_match", "count"),
            Rostov_wins=("Winner", lambda s: int((s == ROSTOV).sum())),
            CSKA_wins=("Winner", lambda s: int((s == CSKA).sum())),
            Draws=("Winner", lambda s: int((s == "Ничья").sum())),
        )
        .sort_values(["Rating", "Rostov_wins", "CSKA_wins", "Matches"], ascending=[False, False, True, False])
        .reset_index(drop=True)
    )
    rating["Rating_per_match"] = (rating["Rating"] / rating["Matches"]).round(2)
    rating["Direction"] = rating["Rating"].map(
        lambda x: "Ростов +" if x > 0 else ("ЦСКА -" if x < 0 else "Баланс")
    )
    return rating


def display_attendance_chart(matches: pd.DataFrame) -> None:
    st.markdown("### Посещаемость по аренам")

    required = {"Arena", "Attendance_Rate"}
    if not required.issubset(matches.columns):
        st.info("В Matches.xlsx нужны колонки Arena и Attendance_Rate для графика посещаемости.")
        return

    source = matches.copy()
    source["Attendance_Rate"] = pd.to_numeric(source["Attendance_Rate"], errors="coerce")
    source = source.dropna(subset=["Arena", "Attendance_Rate"])

    if source.empty:
        st.info("Нет данных посещаемости по выбранным фильтрам.")
        return

    source["Arena_City"] = source.get("Arena_City", source["Arena"].map(arena_city))
    source["Arena_short"] = source.get("Arena_short", source["Arena"].map(short_arena_name))

    arenas = sorted(source["Arena"].dropna().astype(str).unique())
    default_arenas = [arena for arena in default_home_arenas(source) if arena in arenas]
    if not default_arenas:
        default_arenas = arenas[:4]

    selected_arenas = st.multiselect(
        "Арены для гистограммы",
        arenas,
        default=default_arenas,
        key="matches_attendance_arenas",
    )
    if selected_arenas:
        source = source[source["Arena"].isin(selected_arenas)]

    grouped = (
        source.groupby(["Arena", "Arena_short", "Arena_City"], as_index=False)
        .agg(
            avg_attendance=("Attendance_Rate", "mean"),
            matches=("ID_match", "count"),
            avg_capacity=("Capacity", "mean") if "Capacity" in source.columns else ("Attendance_Rate", "size"),
        )
        .sort_values("avg_attendance", ascending=False)
    )

    grouped["avg_attendance"] = grouped["avg_attendance"].round(0).astype(int)
    if "avg_capacity" in grouped.columns:
        grouped["avg_capacity"] = grouped["avg_capacity"].round(0).astype(int)

    colors = grouped["Arena_City"].map(
        {"Ростов-на-Дону": "#FFD200", "Москва": "#D50032", "Нейтральная арена": "#777777"}
    ).fillna("#777777")

    fig = go.Figure(
        data=[
            go.Bar(
                x=grouped["Arena_short"],
                y=grouped["avg_attendance"],
                marker_color=colors,
                text=grouped["avg_attendance"].map(lambda x: f"{x:,}".replace(",", " ")),
                textposition="outside",
                hovertemplate=(
                    "<b>%{customdata[0]}</b><br>"
                    "Средняя посещаемость: %{y:.0f}<br>"
                    "Матчей: %{customdata[1]}<br>"
                    "Средняя вместимость: %{customdata[2]:.0f}<extra></extra>"
                ),
                customdata=grouped[["Arena", "matches", "avg_capacity"]],
            )
        ]
    )
    fig.update_layout(
        title="Средняя посещаемость Attendance_Rate по 4 основным аренам",
        xaxis_title="Арена",
        yaxis_title="Средняя посещаемость, чел.",
        bargap=0.28,
        height=460,
        margin=dict(t=70, b=110),
    )
    fig.update_xaxes(tickangle=-18)
    st.plotly_chart(fig, use_container_width=True)

    st.dataframe(
        grouped.rename(
            columns={
                "Arena": "Арена",
                "Arena_City": "Город",
                "avg_attendance": "Средняя посещаемость",
                "matches": "Матчей",
                "avg_capacity": "Средняя вместимость",
            }
        )[["Арена", "Город", "Средняя посещаемость", "Матчей", "Средняя вместимость"]],
        use_container_width=True,
        hide_index=True,
    )


def display_referee_rating(matches: pd.DataFrame) -> None:
    st.markdown("### Рейтинг пар судей")
    st.caption("Формула рейтинга: победа Ростова = +1, победа ЦСКА = -1, ничья = 0. Сортировка: от наиболее ростовского значения к наиболее цэсковскому.")

    rating = build_referee_rating(matches)
    if rating.empty:
        st.info("Нет данных по парам судей в выбранной выборке.")
        return

    min_matches = st.slider(
        "Минимум матчей для рейтинга",
        min_value=1,
        max_value=max(1, int(rating["Matches"].max())),
        value=1,
        key="matches_referee_min_matches",
    )
    rating = rating[rating["Matches"] >= min_matches].copy()
    if rating.empty:
        st.info("После фильтра по количеству матчей пар судей не осталось.")
        return

    colors = rating["Rating"].map(lambda x: "#FFD200" if x > 0 else ("#D50032" if x < 0 else "#777777"))
    chart = rating.iloc[::-1].copy()
    chart_colors = colors.iloc[::-1]

    fig = go.Figure(
        data=[
            go.Bar(
                x=chart["Rating"],
                y=chart["Referees"],
                orientation="h",
                marker_color=chart_colors,
                text=chart["Rating"],
                textposition="outside",
                hovertemplate=(
                    "<b>%{y}</b><br>"
                    "Рейтинг: %{x}<br>"
                    "Матчей: %{customdata[0]}<br>"
                    "Победы Ростова: %{customdata[1]}<br>"
                    "Победы ЦСКА: %{customdata[2]}<extra></extra>"
                ),
                customdata=chart[["Matches", "Rostov_wins", "CSKA_wins"]],
            )
        ]
    )
    fig.add_vline(x=0, line_width=1, line_dash="dash", line_color="#AAAAAA")
    fig.update_layout(
        title="Пары судей: от удобных для Ростова к удобным для ЦСКА",
        xaxis_title="Рейтинг: Ростов +1 / ЦСКА -1",
        yaxis_title="Пара судей",
        height=max(420, 52 * len(chart)),
        margin=dict(l=260, r=40, t=70, b=60),
    )
    st.plotly_chart(fig, use_container_width=True)

    visible = rating.rename(
        columns={
            "Referees": "Пара судей",
            "Rating": "Рейтинг",
            "Rating_per_match": "Рейтинг за матч",
            "Matches": "Матчей",
            "Rostov_wins": "Побед Ростова",
            "CSKA_wins": "Побед ЦСКА",
            "Draws": "Ничьих",
            "Direction": "Направление",
        }
    )
    st.dataframe(
        visible[["Пара судей", "Рейтинг", "Рейтинг за матч", "Матчей", "Побед Ростова", "Побед ЦСКА", "Ничьих", "Направление"]],
        use_container_width=True,
        hide_index=True,
    )


def filter_by_sidebar(matches: pd.DataFrame) -> pd.DataFrame:
    st.sidebar.header("Фильтры")
    filtered = matches.copy()

    if "Season" in filtered.columns:
        seasons = sorted(filtered["Season"].dropna().astype(str).unique())
        selected = st.sidebar.multiselect("Сезон", seasons, default=seasons)
        filtered = filtered[filtered["Season"].astype(str).isin(selected)]

    if "Tournament" in filtered.columns:
        tournaments = sorted(filtered["Tournament"].dropna().astype(str).unique())
        selected = st.sidebar.multiselect("Турнир", tournaments, default=tournaments)
        filtered = filtered[filtered["Tournament"].astype(str).isin(selected)]

    winner_options = ["Все", CSKA, ROSTOV]
    winner = st.sidebar.radio("Победитель", winner_options, horizontal=False)
    if winner != "Все":
        filtered = filtered[filtered["Winner"] == winner]

    return filtered


def display_matches_tab(matches: pd.DataFrame, aggregate_players: pd.DataFrame) -> None:
    st.subheader("Матчи")

    if matches.empty:
        st.info("По выбранным фильтрам матчей не найдено.")
        return

    st.markdown("### Фильтры вкладки")
    match_view = matches.copy()

    f1, f2, f3 = st.columns(3)
    with f1:
        arena_options = sorted(match_view["Arena"].dropna().astype(str).unique()) if "Arena" in match_view.columns else []
        selected_arenas = st.multiselect(
            "Арены",
            arena_options,
            default=arena_options,
            key="matches_tab_arenas",
        )
        if selected_arenas:
            match_view = match_view[match_view["Arena"].astype(str).isin(selected_arenas)]

    with f2:
        referee_options = sorted(match_view["Referees"].dropna().astype(str).unique()) if "Referees" in match_view.columns else []
        selected_referees = st.multiselect(
            "Пары судей",
            referee_options,
            default=referee_options,
            key="matches_tab_referees",
        )
        if selected_referees:
            match_view = match_view[match_view["Referees"].astype(str).isin(selected_referees)]

    with f3:
        winner_options = ["Все"] + [x for x in [ROSTOV, CSKA, "Ничья"] if x in set(match_view["Winner"].dropna().astype(str))]
        selected_winner = st.selectbox("Победитель", winner_options, key="matches_tab_winner")
        if selected_winner != "Все":
            match_view = match_view[match_view["Winner"].astype(str) == selected_winner]

    if "Date" in match_view.columns and match_view["Date"].notna().any():
        min_date = match_view["Date"].min().date()
        max_date = match_view["Date"].max().date()
        date_range = st.date_input(
            "Период матчей",
            value=(min_date, max_date),
            min_value=min_date,
            max_value=max_date,
            key="matches_tab_date_range",
        )
        if isinstance(date_range, tuple) and len(date_range) == 2:
            start_date, end_date = date_range
            match_view = match_view[
                (match_view["Date"].dt.date >= start_date) &
                (match_view["Date"].dt.date <= end_date)
            ]

    if match_view.empty:
        st.info("После фильтров вкладки матчей не осталось.")
        return

    c1, c2, c3, c4, c5, c6 = st.columns(6)
    c1.metric("Матчей", len(match_view))
    c2.metric("Побед ЦСКА", int((match_view["Winner"] == CSKA).sum()))
    c3.metric("Побед Ростова", int((match_view["Winner"] == ROSTOV).sum()))
    c4.metric("Ничьих", int((match_view["Winner"] == "Ничья").sum()))
    c5.metric("Голов всего", int(match_view["Number_of_Goals"].fillna(0).sum()))
    avg_attendance = "-"
    if "Attendance_Rate" in match_view.columns and match_view["Attendance_Rate"].notna().any():
        avg_attendance = int(round(match_view["Attendance_Rate"].dropna().mean(), 0))
    c6.metric("Средняя посещаемость", avg_attendance)

    st.dataframe(
        match_view[[
            "ID_match", "Date_text", "Season", "Tournament", "Stage", "Home_Team",
            "Away_Team", "First_Half_Score", "Score", "Number_of_Goals", "Result",
            "Referees", "Attendance_Rate", "Capacity", "Arena"
        ]],
        use_container_width=True,
        hide_index=True,
    )

    display_attendance_chart(match_view)
    display_referee_rating(match_view)

    st.markdown("### Детализация выбранного матча")
    match_options = match_view.sort_values("Date", ascending=False).copy()
    match_options["label"] = match_options.apply(
        lambda r: f"#{int(r['ID_match'])} | {r.get('Date_text', '')} | {r['Home_Team']} {r['Score']} {r['Away_Team']}",
        axis=1,
    )
    selected_label = st.selectbox("Выберите матч", match_options["label"])
    selected_id = int(match_options.loc[match_options["label"] == selected_label, "ID_match"].iloc[0])
    selected_match = match_options[match_options["ID_match"] == selected_id].iloc[0]

    left, middle, right = st.columns([1, .75, 1])
    with left:
        render_card(
            "Хозяева",
            str(selected_match["Home_Team"]),
            f"Голы: {int(selected_match['Home_Goals']) if pd.notna(selected_match['Home_Goals']) else '-'}",
            team_card_class(selected_match["Home_Team"]),
        )
    with middle:
        render_card(
            "Счёт",
            str(selected_match["Score"]),
            f"1-й тайм: {selected_match.get('First_Half_Score', '-')}",
            "neutral-card",
        )
    with right:
        render_card(
            "Гости",
            str(selected_match["Away_Team"]),
            f"Голы: {int(selected_match['Away_Goals']) if pd.notna(selected_match['Away_Goals']) else '-'}",
            team_card_class(selected_match["Away_Team"]),
        )

    if "Referees" in selected_match.index or "Attendance_Rate" in selected_match.index:
        d1, d2, d3 = st.columns(3)
        d1.metric("Пара судей", str(selected_match.get("Referees", "-")))
        d2.metric("Посещаемость", int(selected_match["Attendance_Rate"]) if pd.notna(selected_match.get("Attendance_Rate")) else "-")
        d3.metric("Арена", str(selected_match.get("Arena_short", selected_match.get("Arena", "-"))))

    match_team_stats = aggregate_players[aggregate_players["ID_match"] == selected_id].copy()
    if not match_team_stats.empty:
        st.markdown("### Командная статистика по матчу")
        visible_cols = [
            c for c in ["Team", "Goals", "Percentage", "Assist", "Turnover", "Total_turnovers", "Steal/Interception", "2-minutes"]
            if c in match_team_stats.columns
        ]
        st.dataframe(match_team_stats[visible_cols], use_container_width=True, hide_index=True)
    else:
        st.info("Для выбранного матча нет агрегированной статистики игроков.")


def is_slash_stat_column(series: pd.Series) -> bool:
    sample = series.dropna().astype(str).str.strip().head(200)
    if sample.empty:
        return False
    pattern = r"^\d+(?:[\.,]\d+)?\s*/\s*\d+(?:[\.,]\d+)?$"
    return bool(sample.str.match(pattern).any())


def format_stat_number(value) -> str:
    if pd.isna(value):
        return ""
    value = float(value)
    if value.is_integer():
        return str(int(value))
    return str(round(value, 1))


def format_slash_sum(made: float, attempts: float) -> str:
    if not made and not attempts:
        return ""
    return f"{format_stat_number(made)}/{format_stat_number(attempts)}"


def build_player_summary_table(player_stats: pd.DataFrame) -> pd.DataFrame:
    """Aggregate field-player statistics by player and team.

    Columns with values like 3/5 are aggregated as sum(left)/sum(right),
    for example 3/5 + 2/4 = 5/9. Goalkeepers are excluded by Position.
    """
    if player_stats.empty or "Players" not in player_stats.columns:
        return pd.DataFrame()

    df = player_stats.copy()
    df = df[df["Players"].notna()].copy()

    if "Position" in df.columns:
        df = df[~df["Position"].astype(str).str.lower().str.contains("вратар", na=False)].copy()

    if df.empty:
        return pd.DataFrame()

    if "Team" not in df.columns:
        df["Team"] = "Не определено"
    df["Team"] = df["Team"].fillna("Не определено")

    excluded_cols = {
        "ID_match", "Date", "Date_text", "Season", "Tournament", "Stage", "Home_Team", "Away_Team",
        "Score", "Winner", "Players", "Team", "Position", "Citizenship", "Height", "Age", "player_key",
        "Player_number/Jersey_number", "No", "No_num", "Percentage", "Playing_time",
        "goals_made", "goals_attempts", "goals_pct_calc",
    }

    slash_cols = [
        col for col in df.columns
        if col not in excluded_cols and is_slash_stat_column(df[col])
    ]

    numeric_cols = []
    for col in df.select_dtypes(include="number").columns:
        if col in excluded_cols:
            continue
        if col.endswith("_made") or col.endswith("_attempts") or col.endswith("_pct_calc"):
            continue
        numeric_cols.append(col)

    rows: list[dict[str, object]] = []
    group_cols = ["Players", "Team"]

    for (player, team), group in df.groupby(group_cols, dropna=False, sort=False):
        row: dict[str, object] = {
            "Игрок": player,
            "Команда": team if pd.notna(team) else "Не определено",
            "Матчи": int(group["ID_match"].nunique()) if "ID_match" in group.columns else int(len(group)),
        }

        if "Position" in group.columns:
            position_values = group["Position"].dropna().astype(str)
            row["Амплуа"] = position_values.iloc[0] if not position_values.empty else ""

        goals_made_for_sort = 0.0
        goals_attempts_for_sort = 0.0

        for col in slash_cols:
            pairs = group[col].map(split_goal_attempt)
            made = sum(x[0] for x in pairs if x[0] is not None)
            attempts = sum(x[1] for x in pairs if x[1] is not None)
            row[col] = format_slash_sum(made, attempts)

            if col == "Goals":
                goals_made_for_sort = made
                goals_attempts_for_sort = attempts
                row["% голов"] = round(made / attempts * 100, 1) if attempts else ""

        for col in numeric_cols:
            values = pd.to_numeric(group[col], errors="coerce")
            total = values.sum(min_count=1)
            row[col] = format_stat_number(total) if pd.notna(total) else ""

        row["__goals_made"] = goals_made_for_sort
        row["__goals_attempts"] = goals_attempts_for_sort
        rows.append(row)

    summary = pd.DataFrame(rows)
    if summary.empty:
        return summary

    if "Амплуа" in summary.columns:
        base_cols = ["Игрок", "Команда", "Амплуа", "Матчи"]
    else:
        base_cols = ["Игрок", "Команда", "Матчи"]

    stat_cols = [
        c for c in summary.columns
        if c not in base_cols and not c.startswith("__")
    ]
    ordered_cols = base_cols + stat_cols + ["__goals_made", "__goals_attempts"]
    summary = summary[ordered_cols]
    summary = summary.sort_values(["__goals_made", "__goals_attempts", "Матчи"], ascending=[False, False, False])
    return summary.reset_index(drop=True)


def display_players_summary(player_stats: pd.DataFrame) -> None:
    st.markdown("### Сводная статистика полевых игроков")
    st.caption(
        "Вратари исключены. Показатели формата `голы/попытки` суммируются отдельно до и после слэша: "
        "например, `3/5 + 2/4 = 5/9`."
    )

    summary = build_player_summary_table(player_stats)
    if summary.empty:
        st.info("Нет данных по полевым игрокам для выбранной выборки матчей.")
        return

    c1, c2 = st.columns([2, 1])
    with c1:
        player_options = ["Все"] + sorted(summary["Игрок"].dropna().astype(str).unique().tolist())
        selected_player = st.selectbox("Игрок", player_options, key="players_summary_player")
    with c2:
        team_options = ["Все"] + sorted(summary["Команда"].dropna().astype(str).unique().tolist())
        selected_team = st.selectbox("Команда в статистике", team_options, key="players_summary_team")

    view = summary.copy()
    if selected_player != "Все":
        view = view[view["Игрок"].astype(str) == selected_player]
    if selected_team != "Все":
        view = view[view["Команда"].astype(str) == selected_team]

    m1, m2, m3 = st.columns(3)
    m1.metric("Игроков в таблице", view["Игрок"].nunique())
    m2.metric("Командо-записей", len(view))
    if "__goals_made" in view.columns:
        m3.metric("Голов", int(view["__goals_made"].fillna(0).sum()))

    display_cols = [c for c in view.columns if not c.startswith("__")]
    st.dataframe(view[display_cols], use_container_width=True, hide_index=True)


def first_non_empty_text(series: pd.Series) -> str:
    values = series.dropna().astype(str).str.strip()
    values = values[values != ""]
    return values.iloc[0] if not values.empty else ""


def build_goalkeeper_summary_table(goalkeeper_stats: pd.DataFrame) -> pd.DataFrame:
    """Aggregate goalkeeper statistics by goalkeeper and team.

    Columns with values like 9/27 are aggregated as sum(left)/sum(right),
    for example 9/27 + 4/10 = 13/37. Field players are not included because
    the source table is the goalkeeper statistics sheet.
    """
    if goalkeeper_stats.empty or "goalkeeper" not in goalkeeper_stats.columns:
        return pd.DataFrame()

    df = goalkeeper_stats.copy()
    df = df[df["goalkeeper"].notna()].copy()
    df = df[~df["goalkeeper"].astype(str).str.strip().str.lower().isin(["итого", "итого:", "total"])]

    if df.empty:
        return pd.DataFrame()

    if "Team" not in df.columns:
        df["Team"] = "Не определено"
    df["Team"] = df["Team"].fillna("Не определено")

    excluded_cols = {
        "ID_match", "Date", "Date_text", "Season", "Tournament", "Stage", "Home_Team", "Away_Team",
        "Score", "Winner", "goalkeeper", "Team", "player_key", "No_num", "no",
    }
    pct_cols = {c for c in df.columns if str(c).endswith("_pct") or str(c).endswith("_save_pct") or c == "save_pct"}

    slash_cols = [
        col for col in df.columns
        if col not in excluded_cols and col not in pct_cols and is_slash_stat_column(df[col])
    ]

    preferred_slash_order = [
        "total", "six_m", "wing", "close_range", "long_range", "seven_m", "counterattack", "one_on_one", "quick_start"
    ]
    slash_cols = [c for c in preferred_slash_order if c in slash_cols] + [c for c in slash_cols if c not in preferred_slash_order]

    pct_by_slash = {
        "total": "save_pct",
        "six_m": "six_m_save_pct",
        "wing": "wing_save_pct",
        "close_range": "close_range_save_pct",
        "long_range": "long_range_save_pct",
        "seven_m": "seven_m_save_pct",
    }

    rows: list[dict[str, object]] = []
    group_cols = ["goalkeeper", "Team"]

    for (goalkeeper, team), group in df.groupby(group_cols, dropna=False, sort=False):
        row: dict[str, object] = {
            "Вратарь": goalkeeper,
            "Команда": team if pd.notna(team) else "Не определено",
            "Матчи": int(group["ID_match"].nunique()) if "ID_match" in group.columns else int(len(group)),
        }

        if "no" in group.columns:
            row["№"] = first_non_empty_text(group["no"])

        total_saves_for_sort = 0.0
        total_shots_for_sort = 0.0

        for col in slash_cols:
            pairs = group[col].map(split_goal_attempt)
            made = sum(x[0] for x in pairs if x[0] is not None)
            attempts = sum(x[1] for x in pairs if x[1] is not None)
            row[col] = format_slash_sum(made, attempts)

            pct_col = pct_by_slash.get(col)
            if pct_col:
                row[pct_col] = round(made / attempts * 100, 1) if attempts else ""

            if col == "total":
                total_saves_for_sort = made
                total_shots_for_sort = attempts

        row["__saves"] = total_saves_for_sort
        row["__shots"] = total_shots_for_sort
        rows.append(row)

    summary = pd.DataFrame(rows)
    if summary.empty:
        return summary

    base_cols = ["Вратарь", "Команда"]
    if "№" in summary.columns:
        base_cols.append("№")
    base_cols.append("Матчи")

    ordered_stat_cols: list[str] = []
    for col in slash_cols:
        if col in summary.columns:
            ordered_stat_cols.append(col)
        pct_col = pct_by_slash.get(col)
        if pct_col in summary.columns:
            ordered_stat_cols.append(pct_col)

    other_cols = [c for c in summary.columns if c not in base_cols + ordered_stat_cols and not c.startswith("__")]
    summary = summary[base_cols + ordered_stat_cols + other_cols + ["__saves", "__shots"]]
    summary = summary.sort_values(["__saves", "__shots", "Матчи"], ascending=[False, False, False])
    return summary.reset_index(drop=True)


def display_goalkeepers_summary(goalkeeper_stats: pd.DataFrame) -> None:
    st.markdown("### Сводная статистика вратарей")
    st.caption(
        "Полевые игроки исключены. Показатели формата `сейвы/броски` суммируются отдельно до и после слэша: "
        "например, `9/27 + 4/10 = 13/37`. Проценты пересчитываются от итоговой дроби."
    )

    summary = build_goalkeeper_summary_table(goalkeeper_stats)
    if summary.empty:
        st.info("Нет данных по вратарям для выбранной выборки матчей.")
        return

    c1, c2 = st.columns([2, 1])
    with c1:
        goalkeeper_options = ["Все"] + sorted(summary["Вратарь"].dropna().astype(str).unique().tolist())
        selected_goalkeeper = st.selectbox("Вратарь", goalkeeper_options, key="goalkeepers_summary_player")
    with c2:
        team_options = ["Все"] + sorted(summary["Команда"].dropna().astype(str).unique().tolist())
        selected_team = st.selectbox("Команда в статистике", team_options, key="goalkeepers_summary_team")

    view = summary.copy()
    if selected_goalkeeper != "Все":
        view = view[view["Вратарь"].astype(str) == selected_goalkeeper]
    if selected_team != "Все":
        view = view[view["Команда"].astype(str) == selected_team]

    m1, m2, m3 = st.columns(3)
    m1.metric("Вратарей в таблице", view["Вратарь"].nunique())
    m2.metric("Командо-записей", len(view))
    if "__saves" in view.columns and "__shots" in view.columns:
        saves = int(view["__saves"].fillna(0).sum())
        shots = int(view["__shots"].fillna(0).sum())
        m3.metric("Сейвы/броски", f"{saves}/{shots}" if shots else "-")

    display_cols = [c for c in view.columns if not c.startswith("__")]
    st.dataframe(view[display_cols], use_container_width=True, hide_index=True)


def display_players_tab(players: pd.DataFrame, officials: pd.DataFrame, player_stats: pd.DataFrame, goalkeeper_stats: pd.DataFrame) -> None:
    st.subheader("Игроки и штаб")

    col1, col2, col3 = st.columns(3)
    with col1:
        team = st.selectbox("Команда", ["Все"] + sorted(players["Team"].dropna().unique().tolist()))
    with col2:
        position = st.selectbox("Амплуа", ["Все"] + sorted(players["Position"].dropna().unique().tolist()))
    with col3:
        search = st.text_input("Поиск игрока")

    filtered = players.copy()
    if team != "Все":
        filtered = filtered[filtered["Team"] == team]
    if position != "Все":
        filtered = filtered[filtered["Position"] == position]
    if search:
        filtered = filtered[filtered["Players"].astype(str).str.contains(search, case=False, na=False)]

    c1, c2, c3 = st.columns(3)
    c1.metric("Игроков", len(filtered))
    c2.metric("Вратарей", int((filtered["Position"].astype(str).str.lower() == "вратарь").sum()))
    if "Height" in filtered.columns:
        c3.metric("Средний рост", round(filtered["Height"].dropna().mean(), 1) if filtered["Height"].notna().any() else "-")

    st.dataframe(filtered.drop(columns=["player_key"], errors="ignore"), use_container_width=True, hide_index=True)

    display_players_summary(player_stats)
    display_goalkeepers_summary(goalkeeper_stats)

    with st.expander("Официальные лица"):
        st.dataframe(officials, use_container_width=True, hide_index=True)

def stats_filters(df: pd.DataFrame, key_prefix: str) -> pd.DataFrame:
    filtered = df.copy()
    c1, c2, c3 = st.columns(3)
    with c1:
        team = st.selectbox("Команда", ["Все"] + sorted(filtered["Team"].dropna().astype(str).unique()), key=f"{key_prefix}_team")
    with c2:
        seasons = ["Все"] + sorted(filtered["Season"].dropna().astype(str).unique())
        season = st.selectbox("Сезон", seasons, key=f"{key_prefix}_season")
    with c3:
        match_ids = ["Все"] + [str(int(x)) for x in sorted(filtered["ID_match"].dropna().unique())]
        match_id = st.selectbox("ID матча", match_ids, key=f"{key_prefix}_match")

    if team != "Все":
        filtered = filtered[filtered["Team"].astype(str) == team]
    if season != "Все":
        filtered = filtered[filtered["Season"].astype(str) == season]
    if match_id != "Все":
        filtered = filtered[filtered["ID_match"].astype("Int64") == int(match_id)]

    return filtered



def player_stats_chart_source(filtered: pd.DataFrame) -> pd.DataFrame:
    """Return field players only for charts on the player statistics tab."""
    df = filtered.copy()
    if "Position" in df.columns:
        df = df[~df["Position"].astype(str).str.lower().str.contains("вратар", na=False)].copy()
    return df


def numeric_stat(df: pd.DataFrame, col: str) -> pd.Series:
    """Safe numeric series for optional stat columns."""
    if col not in df.columns:
        return pd.Series(0, index=df.index, dtype="float64")
    return pd.to_numeric(df[col], errors="coerce").fillna(0)


def build_goals_assists_top(filtered: pd.DataFrame) -> pd.DataFrame:
    """Top field players by goals + assists for the selected filters."""
    df = player_stats_chart_source(filtered)
    if df.empty or "Players" not in df.columns:
        return pd.DataFrame()

    df = df.copy()
    if "Team" not in df.columns:
        df["Team"] = "Не определено"
    if "goals_made" not in df.columns:
        if "Goals" in df.columns:
            df["goals_made"] = df["Goals"].map(lambda x: split_goal_attempt(x)[0] or 0)
        else:
            df["goals_made"] = 0
    df["Assist"] = numeric_stat(df, "Assist")

    grouped = (
        df.groupby(["Players", "Team"], dropna=False, as_index=False)
        .agg(
            Голы=("goals_made", "sum"),
            Пасы=("Assist", "sum"),
            Матчи=("ID_match", "nunique") if "ID_match" in df.columns else ("Players", "size"),
        )
    )
    grouped["Гол+пас"] = grouped["Голы"].fillna(0) + grouped["Пасы"].fillna(0)
    grouped["Игрок"] = grouped["Players"].astype(str) + " · " + grouped["Team"].astype(str)
    return grouped.sort_values(["Гол+пас", "Голы", "Пасы", "Матчи"], ascending=False).head(15)


def build_defenders_top(filtered: pd.DataFrame) -> pd.DataFrame:
    """Top field players by blocks + interceptions for the selected filters."""
    df = player_stats_chart_source(filtered)
    if df.empty or "Players" not in df.columns:
        return pd.DataFrame()

    df = df.copy()
    if "Team" not in df.columns:
        df["Team"] = "Не определено"

    block_col = "Close-range_shot_(<9m).1"
    if block_col not in df.columns:
        block_candidates = [c for c in df.columns if str(c).endswith(".1") and "Close-range" in str(c)]
        block_col = block_candidates[0] if block_candidates else ""

    df["__blocks"] = numeric_stat(df, block_col) if block_col else 0
    df["__interceptions"] = numeric_stat(df, "Steal/Interception")

    grouped = (
        df.groupby(["Players", "Team"], dropna=False, as_index=False)
        .agg(
            Блоки=("__blocks", "sum"),
            Перехваты=("__interceptions", "sum"),
            Матчи=("ID_match", "nunique") if "ID_match" in df.columns else ("Players", "size"),
        )
    )
    grouped["Блок+перехват"] = grouped["Блоки"].fillna(0) + grouped["Перехваты"].fillna(0)
    grouped["Игрок"] = grouped["Players"].astype(str) + " · " + grouped["Team"].astype(str)
    return grouped.sort_values(["Блок+перехват", "Блоки", "Перехваты", "Матчи"], ascending=False).head(10)


def build_suspensions_top(filtered: pd.DataFrame) -> pd.DataFrame:
    """Top field players by average two-minute suspension time per match."""
    df = player_stats_chart_source(filtered)
    if df.empty or "Players" not in df.columns or "2-minutes" not in df.columns:
        return pd.DataFrame()

    df = df.copy()
    if "Team" not in df.columns:
        df["Team"] = "Не определено"

    df["__suspensions"] = numeric_stat(df, "2-minutes")
    df = df[df["__suspensions"] > 0].copy()
    if df.empty:
        return pd.DataFrame()

    grouped = (
        df.groupby(["Players", "Team"], dropna=False, as_index=False)
        .agg(
            Удаления=("__suspensions", "sum"),
            Матчи=("ID_match", "nunique") if "ID_match" in df.columns else ("Players", "size"),
        )
    )
    grouped["Минуты удалений"] = grouped["Удаления"].fillna(0) * 2
    grouped["Среднее время удалений за матч"] = grouped.apply(
        lambda r: round(r["Минуты удалений"] / r["Матчи"], 2) if r["Матчи"] else 0,
        axis=1,
    )
    grouped["Игрок"] = grouped["Players"].astype(str) + " · " + grouped["Team"].astype(str)
    return grouped.sort_values(
        ["Среднее время удалений за матч", "Минуты удалений", "Удаления", "Матчи"],
        ascending=False,
    ).head(10)


def team_palette_for_chart(team_value: object) -> tuple[str, str, str]:
    """Return first-stack color, second-stack color and outline color by team."""
    team = str(team_value).lower()

    if "ростов" in team or "rostov" in team:
        # Ростов: желтый + черный. Черный сегмент получает желтую обводку,
        # чтобы он был читаемым на темной теме Streamlit.
        return "#FFD200", "#111111", "#FFD200"

    if "цска" in team or "cska" in team:
        # ЦСКА: красный + синий.
        return "#D50032", "#0033A0", "#FFFFFF"

    return "#8A8A8A", "#4A4A4A", "#FFFFFF"


def metric_colors_by_team(data: pd.DataFrame, metric_index: int) -> tuple[list[str], list[str]]:
    """Build per-player bar colors. First metric uses team primary, second uses team secondary."""
    fill_colors: list[str] = []
    line_colors: list[str] = []

    team_values = data["Team"] if "Team" in data.columns else pd.Series("Не определено", index=data.index)
    for team in team_values:
        primary, secondary, outline = team_palette_for_chart(team)
        fill_colors.append(primary if metric_index == 0 else secondary)
        line_colors.append(outline)

    return fill_colors, line_colors


def render_stacked_player_chart(data: pd.DataFrame, x_col: str, y_cols: list[str], title: str, y_title: str) -> None:
    if data.empty:
        st.info("Нет данных для построения графика по выбранным фильтрам.")
        return

    fig = go.Figure()

    for metric_index, col in enumerate(y_cols):
        fill_colors, line_colors = metric_colors_by_team(data, metric_index)
        fig.add_trace(
            go.Bar(
                x=data[x_col],
                y=data[col],
                name=col,
                marker=dict(
                    color=fill_colors,
                    line=dict(color=line_colors, width=1.2),
                ),
                customdata=data[["Team"]] if "Team" in data.columns else None,
                hovertemplate=(
                    "%{x}<br>"
                    + ("Команда: %{customdata[0]}<br>" if "Team" in data.columns else "")
                    + f"{col}: %{{y}}<extra></extra>"
                ),
            )
        )

    fig.update_layout(
        title=title,
        barmode="stack",
        xaxis_title="Игрок · команда",
        yaxis_title=y_title,
        legend_title="Показатель",
        xaxis_tickangle=-35,
        margin=dict(l=10, r=10, t=70, b=135),
        annotations=[
            dict(
                text="Ростов: желтый/черный · ЦСКА: красный/синий",
                xref="paper",
                yref="paper",
                x=0,
                y=1.12,
                showarrow=False,
                align="left",
                font=dict(size=12),
            )
        ],
    )
    st.plotly_chart(fig, use_container_width=True)


def display_player_stats_tab(player_stats: pd.DataFrame) -> None:
    st.subheader("Статистика игроков")
    filtered = stats_filters(player_stats, "players")
    chart_source = player_stats_chart_source(filtered)

    c1, c2, c3, c4 = st.columns(4)
    c1.metric("Записей", len(filtered))
    c2.metric("Полевых игроков", chart_source["Players"].nunique() if "Players" in chart_source.columns else 0)
    c3.metric("Голы", int(chart_source["goals_made"].fillna(0).sum()) if "goals_made" in chart_source.columns else 0)
    c4.metric("Пасы", int(numeric_stat(chart_source, "Assist").sum()) if not chart_source.empty else 0)

    st.markdown("### Топ-15 по гол+пас")
    attack_top = build_goals_assists_top(filtered)
    render_stacked_player_chart(
        attack_top,
        x_col="Игрок",
        y_cols=["Голы", "Пасы"],
        title="Топ-15 полевых игроков по сумме гол+пас",
        y_title="Голы + пасы",
    )
    if not attack_top.empty:
        st.dataframe(
            attack_top[["Players", "Team", "Матчи", "Голы", "Пасы", "Гол+пас"]]
            .rename(columns={"Players": "Игрок", "Team": "Команда"}),
            use_container_width=True,
            hide_index=True,
        )

    st.markdown("### Топ-10 защитников по блок+перехваты")
    defense_top = build_defenders_top(filtered)
    render_stacked_player_chart(
        defense_top,
        x_col="Игрок",
        y_cols=["Блоки", "Перехваты"],
        title="Топ-10 полевых игроков по сумме блок+перехват",
        y_title="Блоки + перехваты",
    )
    if not defense_top.empty:
        st.dataframe(
            defense_top[["Players", "Team", "Матчи", "Блоки", "Перехваты", "Блок+перехват"]]
            .rename(columns={"Players": "Игрок", "Team": "Команда"}),
            use_container_width=True,
            hide_index=True,
        )

    st.markdown("### Топ-10 по среднему времени удалений")
    suspensions_top = build_suspensions_top(filtered)
    if suspensions_top.empty:
        st.info("Нет данных по удалениям для выбранных фильтров.")
    else:
        render_stacked_player_chart(
            suspensions_top,
            x_col="Игрок",
            y_cols=["Среднее время удалений за матч"],
            title="Топ-10 полевых игроков по среднему времени удалений за матч",
            y_title="Минуты удалений за матч",
        )
        st.dataframe(
            suspensions_top[["Players", "Team", "Матчи", "Удаления", "Минуты удалений", "Среднее время удалений за матч"]]
            .rename(columns={"Players": "Игрок", "Team": "Команда"}),
            use_container_width=True,
            hide_index=True,
        )

    visible_cols = [
        "ID_match", "Date_text", "Season", "Tournament", "Home_Team", "Away_Team", "Score",
        "Team", "Player_number/Jersey_number", "Players", "Position", "Goals", "Assist",
        "Steal/Interception", "Close-range_shot_(<9m).1", "Turnover", "Total_turnovers",
        "2-minutes", "Playing_time"
    ]
    visible_cols = [c for c in visible_cols if c in filtered.columns]
    with st.expander("Индивидуальные строки статистики игроков"):
        st.dataframe(filtered[visible_cols], use_container_width=True, hide_index=True)


def build_goalkeeper_save_rating(goalkeeper_stats: pd.DataFrame) -> pd.DataFrame:
    """Aggregate individual goalkeeper rows as saves/shots and recalculate save %."""
    if goalkeeper_stats.empty or "goalkeeper" not in goalkeeper_stats.columns or "total" not in goalkeeper_stats.columns:
        return pd.DataFrame()

    df = goalkeeper_stats.copy()
    df = df[df["goalkeeper"].notna()].copy()
    df = df[~df["goalkeeper"].astype(str).str.strip().str.lower().isin(["итого", "итого:", "total"])]
    if df.empty:
        return pd.DataFrame()

    if "Team" not in df.columns:
        df["Team"] = "Не определено"
    df["Team"] = df["Team"].fillna("Не определено")

    pairs = df["total"].map(split_goal_attempt)
    df["__saves"] = pairs.map(lambda x: x[0] if x[0] is not None else 0)
    df["__shots"] = pairs.map(lambda x: x[1] if x[1] is not None else 0)

    grouped = (
        df.groupby(["goalkeeper", "Team"], dropna=False, as_index=False)
        .agg(
            Матчи=("ID_match", "nunique") if "ID_match" in df.columns else ("goalkeeper", "size"),
            Отбитые=("__saves", "sum"),
            Броски=("__shots", "sum"),
        )
    )
    grouped["Сейвы/броски"] = grouped.apply(
        lambda r: f"{format_stat_number(r['Отбитые'])}/{format_stat_number(r['Броски'])}" if r["Броски"] else "",
        axis=1,
    )
    grouped["% сейвов"] = grouped.apply(
        lambda r: round(r["Отбитые"] / r["Броски"] * 100, 2) if r["Броски"] else None,
        axis=1,
    )
    grouped = grouped.rename(columns={"goalkeeper": "Вратарь", "Team": "Команда"})
    return grouped.sort_values(["% сейвов", "Броски", "Матчи"], ascending=[False, False, False]).reset_index(drop=True)


def display_goalkeeper_stats_tab(goalkeeper_stats: pd.DataFrame, aggregate_goalkeepers: pd.DataFrame) -> None:
    st.subheader("Статистика вратарей")
    filtered = stats_filters(goalkeeper_stats, "gk")

    rating_all = build_goalkeeper_save_rating(filtered)
    if rating_all.empty:
        st.info("Нет данных по индивидуальной статистике вратарей для выбранных фильтров.")
        return

    max_matches = int(rating_all["Матчи"].max()) if rating_all["Матчи"].notna().any() else 1
    min_matches = st.slider(
        "Минимальное количество матчей",
        min_value=1,
        max_value=max(1, max_matches),
        value=1,
        step=1,
    )
    rating = rating_all[rating_all["Матчи"] >= min_matches].copy()

    c1, c2, c3, c4 = st.columns(4)
    c1.metric("Записей", len(filtered))
    c2.metric("Вратарей", rating["Вратарь"].nunique())
    c3.metric("Отбитые/броски", f"{int(rating['Отбитые'].sum())}/{int(rating['Броски'].sum())}" if not rating.empty else "-")
    total_shots = rating["Броски"].sum() if not rating.empty else 0
    total_saves = rating["Отбитые"].sum() if not rating.empty else 0
    c4.metric("Общий % сейвов", f"{round(total_saves / total_shots * 100, 2)}%" if total_shots else "-")

    if rating.empty:
        st.info("После фильтра по минимальному количеству матчей данных не осталось.")
    else:
        chart_data = rating.head(15)
        fig = px.bar(
            chart_data,
            x="Вратарь",
            y="% сейвов",
            color="Команда",
            text="% сейвов",
            title="Рейтинг вратарей по проценту отбитых бросков",
            labels={"% сейвов": "% сейвов", "Вратарь": "Вратарь"},
            color_discrete_map={CSKA: "#D50032", ROSTOV: "#FFD200", "Не определено": "#777777"},
        )
        fig.update_traces(texttemplate="%{text:.2f}%", textposition="outside")
        fig.update_layout(xaxis_tickangle=-35, yaxis_ticksuffix="%", margin=dict(l=10, r=10, t=70, b=120))
        st.plotly_chart(fig, use_container_width=True)

        table_cols = ["Вратарь", "Команда", "Матчи", "Отбитые", "Броски", "Сейвы/броски", "% сейвов"]
        st.dataframe(rating[table_cols], use_container_width=True, hide_index=True)

    visible_cols = [
        "ID_match", "Date_text", "Season", "Tournament", "Home_Team", "Away_Team", "Score",
        "Team", "no", "goalkeeper", "total", "save_pct", "six_m", "six_m_save_pct",
        "wing", "wing_save_pct", "close_range", "close_range_save_pct", "long_range", "long_range_save_pct",
        "seven_m", "seven_m_save_pct"
    ]
    visible_cols = [c for c in visible_cols if c in filtered.columns]
    with st.expander("Индивидуальные строки статистики вратарей"):
        st.dataframe(filtered[visible_cols], use_container_width=True, hide_index=True)

    with st.expander("Командная агрегированная статистика голкиперов"):
        st.dataframe(aggregate_goalkeepers, use_container_width=True, hide_index=True)




def parse_playing_time_minutes(value) -> float:
    """Convert Playing_time to decimal minutes.

    Primary source format: ``XX+:YY``.
    The dashboard uses the formula requested for this dataset:

        minutes = XX + YY / 60

    where XX is the number before ``+`` and YY is the number after ``:``.
    Example: ``34+:30`` -> ``34 + 30 / 60 = 34.5`` minutes.

    ``XX:YY`` is accepted as a backward-compatible fallback.
    """
    if pd.isna(value):
        return 0.0

    text = str(value).strip().replace(",", ".")
    if not text or text.lower() in {"nan", "none", "nat", "-"}:
        return 0.0

    # Main format used in Playing_time: XX+:YY.
    match = re.fullmatch(
        r"\s*(?P<minutes>\d+(?:\.\d+)?)\s*\+\s*:\s*(?P<seconds>\d+(?:\.\d+)?)\s*",
        text,
    )
    if match:
        minutes = float(match.group("minutes"))
        seconds = float(match.group("seconds"))
        return max(0.0, minutes + seconds / 60.0)

    # Backward-compatible fallback for values stored as XX:YY.
    match = re.fullmatch(
        r"\s*(?P<minutes>\d+(?:\.\d+)?)\s*:\s*(?P<seconds>\d+(?:\.\d+)?)\s*",
        text,
    )
    if match:
        minutes = float(match.group("minutes"))
        seconds = float(match.group("seconds"))
        return max(0.0, minutes + seconds / 60.0)

    # Fallback for already numeric minute values.
    parsed = pd.to_numeric(text, errors="coerce")
    return max(0.0, float(parsed)) if pd.notna(parsed) else 0.0


def build_advanced_player_metrics(player_stats: pd.DataFrame) -> pd.DataFrame:
    """Build player efficiency and per-60 metrics from Playing_time.

    All time-normalized metrics use the same decimal-minute base calculated by
    :func:`parse_playing_time_minutes` from the Playing_time field.
    """
    df = player_stats_chart_source(player_stats)
    if df.empty or "Players" not in df.columns:
        return pd.DataFrame()

    df = df.copy()
    if "Team" not in df.columns:
        df["Team"] = "Не определено"
    df["Team"] = df["Team"].fillna("Не определено")

    if "goals_made" not in df.columns or "goals_attempts" not in df.columns:
        if "Goals" in df.columns:
            goal_pairs = df["Goals"].map(split_goal_attempt)
            if "goals_made" not in df.columns:
                df["goals_made"] = goal_pairs.map(lambda x: x[0] if x[0] is not None else 0.0)
            if "goals_attempts" not in df.columns:
                df["goals_attempts"] = goal_pairs.map(lambda x: x[1] if x[1] is not None else 0.0)
        else:
            df["goals_made"] = 0.0
            df["goals_attempts"] = 0.0

    df["__minutes"] = (
        df["Playing_time"].map(parse_playing_time_minutes)
        if "Playing_time" in df.columns
        else 0.0
    )
    df["__assists"] = numeric_stat(df, "Assist")
    turnover_col = "Turnover" if "Turnover" in df.columns else "Total_turnovers"
    df["__turnovers"] = numeric_stat(df, turnover_col) if turnover_col in df.columns else 0.0
    df["__steals"] = numeric_stat(df, "Steal/Interception")
    df["__suspensions"] = numeric_stat(df, "2-minutes")

    block_col = "Close-range_shot_(<9m).1"
    if block_col not in df.columns:
        candidates = [c for c in df.columns if str(c).endswith(".1") and "Close-range" in str(c)]
        block_col = candidates[0] if candidates else ""
    df["__blocks"] = numeric_stat(df, block_col) if block_col else 0.0

    grouped = (
        df.groupby(["Players", "Team"], dropna=False, as_index=False)
        .agg(
            Матчи=("ID_match", "nunique") if "ID_match" in df.columns else ("Players", "size"),
            Минуты=("__minutes", "sum"),
            Голы=("goals_made", "sum"),
            Броски=("goals_attempts", "sum"),
            Пасы=("__assists", "sum"),
            Потери=("__turnovers", "sum"),
            Перехваты=("__steals", "sum"),
            Блоки=("__blocks", "sum"),
            Удаления_2мин=("__suspensions", "sum"),
        )
        .rename(columns={"Players": "Игрок", "Team": "Команда"})
    )

    grouped["Защитные действия"] = grouped["Перехваты"] + grouped["Блоки"]
    grouped["Штрафные минуты"] = grouped["Удаления_2мин"] * 2.0
    grouped["Реализация, %"] = grouped.apply(
        lambda r: round(r["Голы"] / r["Броски"] * 100.0, 2) if r["Броски"] > 0 else None,
        axis=1,
    )

    # All rate statistics below use the same Playing_time-derived minutes.
    rate_specs = {
        "Goals / 60": "Голы",
        "Shots / 60": "Броски",
        "Assists / 60": "Пасы",
        "Turnovers / 60": "Потери",
        "Steals / 60": "Перехваты",
        "Blocks / 60": "Блоки",
        "Defensive Actions / 60": "Защитные действия",
        "2-min Suspensions / 60": "Удаления_2мин",
        "Penalty Minutes / 60": "Штрафные минуты",
    }
    for metric_name, source_col in rate_specs.items():
        grouped[metric_name] = grouped.apply(
            lambda r, source_col=source_col: (
                round(r[source_col] / r["Минуты"] * 60.0, 2)
                if r["Минуты"] > 0 else None
            ),
            axis=1,
        )

    grouped["Assist / Turnover"] = grouped.apply(
        lambda r: round(r["Пасы"] / r["Потери"], 2) if r["Потери"] > 0 else None,
        axis=1,
    )

    grouped["Минуты / матч"] = grouped.apply(
        lambda r: round(r["Минуты"] / r["Матчи"], 2) if r["Матчи"] > 0 else None,
        axis=1,
    )
    grouped["Минуты"] = grouped["Минуты"].round(2)
    numeric_totals = [
        "Голы", "Броски", "Пасы", "Потери", "Перехваты", "Блоки",
        "Защитные действия", "Удаления_2мин", "Штрафные минуты",
    ]
    for col in numeric_totals:
        if col in grouped.columns:
            grouped[col] = pd.to_numeric(grouped[col], errors="coerce").fillna(0)

    return grouped.sort_values(
        ["Goals / 60", "Assists / 60", "Defensive Actions / 60", "Минуты"],
        ascending=[False, False, False, False],
        na_position="last",
    ).reset_index(drop=True)

def split_score_pair(value) -> tuple[float | None, float | None]:
    """Parse a handball score such as 15:13 into two numeric values."""
    if pd.isna(value):
        return None, None
    match = re.search(r"(\d+)\s*[:\-]\s*(\d+)", str(value))
    if not match:
        return None, None
    return float(match.group(1)), float(match.group(2))


def build_advanced_team_metrics(matches: pd.DataFrame) -> pd.DataFrame:
    """Build second-half swing, comeback and lead-conversion metrics by team."""
    if matches.empty:
        return pd.DataFrame()

    rows: list[dict[str, object]] = []
    for _, match in matches.iterrows():
        home = normalize_team_name(match.get("Home_Team"))
        away = normalize_team_name(match.get("Away_Team"))
        if pd.isna(home) or pd.isna(away):
            continue

        home_ft = pd.to_numeric(match.get("Home_Goals"), errors="coerce")
        away_ft = pd.to_numeric(match.get("Away_Goals"), errors="coerce")
        if pd.isna(home_ft) or pd.isna(away_ft):
            parsed_home, parsed_away = split_score_pair(match.get("Score"))
            home_ft, away_ft = parsed_home, parsed_away

        home_ht, away_ht = split_score_pair(match.get("First_Half_Score"))
        if home_ft is None or away_ft is None or home_ht is None or away_ht is None:
            continue
        if pd.isna(home_ft) or pd.isna(away_ft):
            continue

        winner_raw = match.get("Winner")
        winner = "Ничья" if str(winner_raw).strip() == "Ничья" else normalize_team_name(winner_raw)
        for team, ft_for, ft_against, ht_for, ht_against in [
            (home, float(home_ft), float(away_ft), float(home_ht), float(away_ht)),
            (away, float(away_ft), float(home_ft), float(away_ht), float(home_ht)),
        ]:
            ht_margin = ht_for - ht_against
            final_margin = ft_for - ft_against
            rows.append(
                {
                    "Команда": team,
                    "Second Half Swing": final_margin - ht_margin,
                    "Trailing at HT": int(ht_margin < 0),
                    "Comeback Win": int(ht_margin < 0 and winner == team),
                    "Leading at HT": int(ht_margin > 0),
                    "Lead Converted": int(ht_margin > 0 and winner == team),
                }
            )

    if not rows:
        return pd.DataFrame()

    detail = pd.DataFrame(rows)
    grouped = (
        detail.groupby("Команда", as_index=False)
        .agg(
            Матчи=("Second Half Swing", "size"),
            **{
                "Avg Second Half Swing": ("Second Half Swing", "mean"),
                "Отставали к перерыву": ("Trailing at HT", "sum"),
                "Камбэк-победы": ("Comeback Win", "sum"),
                "Вели к перерыву": ("Leading at HT", "sum"),
                "Удержали лидерство": ("Lead Converted", "sum"),
            },
        )
    )
    grouped["Avg Second Half Swing"] = grouped["Avg Second Half Swing"].round(2)
    grouped["Comeback Rate, %"] = grouped.apply(
        lambda r: round(r["Камбэк-победы"] / r["Отставали к перерыву"] * 100.0, 1)
        if r["Отставали к перерыву"] > 0 else None,
        axis=1,
    )
    grouped["Lead Conversion Rate, %"] = grouped.apply(
        lambda r: round(r["Удержали лидерство"] / r["Вели к перерыву"] * 100.0, 1)
        if r["Вели к перерыву"] > 0 else None,
        axis=1,
    )
    return grouped.sort_values("Команда").reset_index(drop=True)


GK_ADVANCED_ZONES = ["six_m", "wing", "close_range", "long_range", "seven_m"]


def build_advanced_goalkeeper_metrics(goalkeeper_stats: pd.DataFrame) -> pd.DataFrame:
    """Calculate standardized save %, simple xS and saves above expected.

    The baseline save probability and the standard shot-mix weights are calculated
    from the currently filtered goalkeeper sample. xS/SAE use only zone-classified
    shots from the available columns in GK_ADVANCED_ZONES.
    """
    if goalkeeper_stats.empty or "goalkeeper" not in goalkeeper_stats.columns:
        return pd.DataFrame()

    df = goalkeeper_stats.copy()
    df = df[df["goalkeeper"].notna()].copy()
    df = df[~df["goalkeeper"].astype(str).str.strip().str.lower().isin(["итого", "итого:", "total"])]
    if df.empty:
        return pd.DataFrame()

    if "Team" not in df.columns:
        df["Team"] = "Не определено"
    df["Team"] = df["Team"].fillna("Не определено")

    available_zones = [zone for zone in GK_ADVANCED_ZONES if zone in df.columns]
    if not available_zones:
        return pd.DataFrame()

    for zone in available_zones:
        pairs = df[zone].map(split_goal_attempt)
        df[f"__{zone}_saves"] = pairs.map(lambda x: x[0] if x[0] is not None else 0.0)
        df[f"__{zone}_shots"] = pairs.map(lambda x: x[1] if x[1] is not None else 0.0)

    baseline_prob: dict[str, float] = {}
    zone_weights: dict[str, float] = {}
    total_zone_shots = 0.0
    for zone in available_zones:
        saves = float(df[f"__{zone}_saves"].sum())
        shots = float(df[f"__{zone}_shots"].sum())
        baseline_prob[zone] = saves / shots if shots > 0 else 0.0
        total_zone_shots += shots

    for zone in available_zones:
        shots = float(df[f"__{zone}_shots"].sum())
        zone_weights[zone] = shots / total_zone_shots if total_zone_shots > 0 else 0.0

    rows: list[dict[str, object]] = []
    for (goalkeeper, team), group in df.groupby(["goalkeeper", "Team"], dropna=False, sort=False):
        row: dict[str, object] = {
            "Вратарь": goalkeeper,
            "Команда": team,
            "Матчи": int(group["ID_match"].nunique()) if "ID_match" in group.columns else int(len(group)),
        }

        classified_saves = 0.0
        classified_shots = 0.0
        expected_saves = 0.0
        standardized_numerator = 0.0
        standardized_weight = 0.0

        for zone in available_zones:
            saves = float(group[f"__{zone}_saves"].sum())
            shots = float(group[f"__{zone}_shots"].sum())
            classified_saves += saves
            classified_shots += shots
            expected_saves += shots * baseline_prob[zone]

            if shots > 0 and zone_weights[zone] > 0:
                zone_save_pct = saves / shots
                standardized_numerator += zone_weights[zone] * zone_save_pct
                standardized_weight += zone_weights[zone]

        row["Классифицированные сейвы"] = classified_saves
        row["Классифицированные броски"] = classified_shots
        row["Standardized Save %, %"] = (
            round(standardized_numerator / standardized_weight * 100.0, 2)
            if standardized_weight > 0 else None
        )
        row["xS"] = round(expected_saves, 2) if classified_shots > 0 else None
        row["SAE"] = round(classified_saves - expected_saves, 2) if classified_shots > 0 else None
        rows.append(row)

    result = pd.DataFrame(rows)
    if result.empty:
        return result
    return result.sort_values(
        ["SAE", "Standardized Save %, %", "Классифицированные броски"],
        ascending=[False, False, False],
        na_position="last",
    ).reset_index(drop=True)


def _advanced_season_filter(
    df: pd.DataFrame,
    key: str,
    label: str = "Сезоны",
) -> pd.DataFrame:
    """Filter an advanced-metrics source by one or more seasons."""
    if df.empty or "Season" not in df.columns:
        return df.copy()

    seasons = sorted(df["Season"].dropna().astype(str).unique().tolist())
    if not seasons:
        return df.copy()

    selected = st.multiselect(label, seasons, default=seasons, key=key)
    if not selected:
        return df.iloc[0:0].copy()
    return df[df["Season"].astype(str).isin(selected)].copy()


def _entity_match_counts(df: pd.DataFrame, entity_col: str) -> pd.DataFrame:
    """Return match counts for an entity/team pair before advanced aggregation."""
    if df.empty or entity_col not in df.columns:
        return pd.DataFrame(columns=[entity_col, "Team", "Матчи"])

    source = df.copy()
    if "Team" not in source.columns:
        source["Team"] = "Не определено"
    source["Team"] = source["Team"].fillna("Не определено")

    group_cols = [entity_col, "Team"]
    if "ID_match" in source.columns:
        counts = (
            source.groupby(group_cols, dropna=False)["ID_match"]
            .nunique()
            .reset_index(name="Матчи")
        )
    else:
        counts = source.groupby(group_cols, dropna=False).size().reset_index(name="Матчи")
    return counts


def _filter_entities_by_min_matches(
    df: pd.DataFrame,
    entity_col: str,
    min_matches: int,
) -> pd.DataFrame:
    """Keep only entity/team pairs with at least min_matches in selected seasons."""
    counts = _entity_match_counts(df, entity_col)
    if counts.empty:
        return df.iloc[0:0].copy()

    eligible = counts[counts["Матчи"] >= min_matches][[entity_col, "Team"]]
    if eligible.empty:
        return df.iloc[0:0].copy()

    source = df.copy()
    if "Team" not in source.columns:
        source["Team"] = "Не определено"
    source["Team"] = source["Team"].fillna("Не определено")
    return source.merge(eligible, on=[entity_col, "Team"], how="inner")


def display_advanced_metrics_tab(
    matches: pd.DataFrame,
    player_stats: pd.DataFrame,
    goalkeeper_stats: pd.DataFrame,
) -> None:
    st.subheader("Advanced метрики")
    st.caption(
        "Каждый блок имеет собственные фильтры по сезонам и минимальному количеству матчей. "
        "Playing_time переводится в минуты из формата XX+:YY по формуле XX + YY / 60: "
        "например, 34+:30 = 34.5 минуты. "
        "Метрики xS/SAE — упрощённая зональная модель на данных самого дашборда, без ML."
    )

    # ------------------------------------------------------------------
    # Field players
    # ------------------------------------------------------------------
    st.markdown("### Полевые игроки")
    st.markdown(
        """
`Playing_time = XX+:YY` → **Минуты = XX + YY / 60**.  
Все показатели `/60` ниже рассчитываются на единой базе фактически сыгранных минут.

- **Goals / 60** = `Голы / Минуты × 60`
- **Shots / 60** = `Броски / Минуты × 60`
- **Assists / 60** = `Пасы / Минуты × 60`
- **Turnovers / 60** = `Потери / Минуты × 60`
- **Steals / 60** = `Перехваты / Минуты × 60`
- **Blocks / 60** = `Блоки / Минуты × 60`
- **Defensive Actions / 60** = `(Перехваты + Блоки) / Минуты × 60`
- **2-min Suspensions / 60** = `Удаления на 2 минуты / Минуты × 60`
- **Penalty Minutes / 60** = `Штрафные минуты / Минуты × 60`
        """
    )

    pf1, pf2 = st.columns(2)
    with pf1:
        player_source = _advanced_season_filter(
            player_stats,
            key="advanced_players_seasons",
            label="Сезоны — игроки",
        )

    player_counts = _entity_match_counts(player_source, "Players")
    player_max_matches = int(player_counts["Матчи"].max()) if not player_counts.empty else 1
    with pf2:
        player_min_matches = st.slider(
            "Минимум матчей — игроки",
            min_value=1,
            max_value=max(1, player_max_matches),
            value=1,
            step=1,
            key="advanced_players_min_matches",
        )

    player_source = _filter_entities_by_min_matches(
        player_source, "Players", player_min_matches
    )
    player_advanced = build_advanced_player_metrics(player_source)

    if player_advanced.empty:
        st.info("После фильтров недостаточно данных для advanced-метрик полевых игроков.")
    else:
        # First row: attacking/overall leaders.
        p1, p2, p3, p4 = st.columns(4)
        top_metric_specs = [
            ("Goals / 60", p1),
            ("Assists / 60", p2),
            ("Реализация, %", p3),
            ("Assist / Turnover", p4),
        ]
        for metric_name, container in top_metric_specs:
            valid = player_advanced.dropna(subset=[metric_name])
            if valid.empty:
                container.metric(metric_name, "—")
            else:
                leader = valid.sort_values(metric_name, ascending=False).iloc[0]
                suffix = "%" if metric_name == "Реализация, %" else ""
                container.metric(metric_name, f"{leader[metric_name]:.2f}{suffix}", str(leader["Игрок"]))

        # Second row: volume and defensive leaders normalized to 60 minutes.
        p5, p6, p7, p8 = st.columns(4)
        rate_metric_specs = [
            ("Shots / 60", p5),
            ("Steals / 60", p6),
            ("Blocks / 60", p7),
            ("Defensive Actions / 60", p8),
        ]
        for metric_name, container in rate_metric_specs:
            valid = player_advanced.dropna(subset=[metric_name])
            if valid.empty:
                container.metric(metric_name, "—")
            else:
                leader = valid.sort_values(metric_name, ascending=False).iloc[0]
                container.metric(metric_name, f"{leader[metric_name]:.2f}", str(leader["Игрок"]))

        st.markdown("#### Рейтинг игроков по показателю")
        rating_options = [
            "Goals / 60", "Shots / 60", "Assists / 60", "Turnovers / 60",
            "Steals / 60", "Blocks / 60", "Defensive Actions / 60",
            "2-min Suspensions / 60", "Penalty Minutes / 60",
            "Реализация, %", "Assist / Turnover", "Минуты / матч",
        ]
        rating_metric = st.selectbox(
            "Показатель рейтинга — игроки",
            rating_options,
            key="advanced_players_rating_metric",
        )
        lower_is_better = {
            "Turnovers / 60", "2-min Suspensions / 60", "Penalty Minutes / 60"
        }
        rating_view = player_advanced.dropna(subset=[rating_metric]).copy()
        if not rating_view.empty:
            rating_view = rating_view.sort_values(
                rating_metric,
                ascending=rating_metric in lower_is_better,
            ).head(15)
            rating_view["Игрок · команда"] = (
                rating_view["Игрок"].astype(str) + " · " + rating_view["Команда"].astype(str)
            )
            fig = px.bar(
                rating_view,
                x="Игрок · команда",
                y=rating_metric,
                color="Команда",
                text=rating_metric,
                title=f"Топ-15: {rating_metric}",
                color_discrete_map={CSKA: "#D50032", ROSTOV: "#FFD200", "Не определено": "#777777"},
            )
            fig.update_traces(texttemplate="%{text:.2f}", textposition="outside")
            fig.update_layout(xaxis_tickangle=-35, margin=dict(l=10, r=10, t=70, b=125))
            st.plotly_chart(fig, use_container_width=True)

        st.markdown("#### Все показатели игроков")
        player_cols = [
            "Игрок", "Команда", "Матчи", "Минуты", "Минуты / матч",
            "Голы", "Броски", "Реализация, %", "Пасы", "Потери",
            "Перехваты", "Блоки", "Защитные действия", "Удаления_2мин",
            "Штрафные минуты", "Goals / 60", "Shots / 60", "Assists / 60",
            "Turnovers / 60", "Steals / 60", "Blocks / 60",
            "Defensive Actions / 60", "2-min Suspensions / 60",
            "Penalty Minutes / 60", "Assist / Turnover",
        ]
        player_cols = [c for c in player_cols if c in player_advanced.columns]
        st.dataframe(player_advanced[player_cols], use_container_width=True, hide_index=True)

    # ------------------------------------------------------------------
    # Team metrics
    # ------------------------------------------------------------------
    st.divider()
    st.markdown("### Командные метрики по ходу матча")
    st.markdown(
        """
**5. Second Half Swing** = `Финальная разница голов − разница голов к перерыву`.  
Положительное значение означает, что команда улучшила разницу во втором тайме.

**6. Comeback Rate / Lead Conversion Rate**  
`Comeback Rate = победы после отставания к перерыву / матчи с отставанием к перерыву × 100%`  
`Lead Conversion Rate = победы после лидерства к перерыву / матчи с лидерством к перерыву × 100%`
        """
    )

    tf1, tf2 = st.columns(2)
    with tf1:
        team_source = _advanced_season_filter(
            matches,
            key="advanced_teams_seasons",
            label="Сезоны — команды",
        )

    team_pre_advanced = build_advanced_team_metrics(team_source)
    team_max_matches = (
        int(team_pre_advanced["Матчи"].max())
        if not team_pre_advanced.empty and "Матчи" in team_pre_advanced.columns
        else 1
    )
    with tf2:
        team_min_matches = st.slider(
            "Минимум матчей — команды",
            min_value=1,
            max_value=max(1, team_max_matches),
            value=1,
            step=1,
            key="advanced_teams_min_matches",
        )

    team_advanced = team_pre_advanced.copy()
    if not team_advanced.empty:
        team_advanced = team_advanced[team_advanced["Матчи"] >= team_min_matches].copy()

    if team_advanced.empty:
        st.info("После фильтров недостаточно данных по счёту первого тайма для командных advanced-метрик.")
    else:
        for _, row in team_advanced.iterrows():
            st.markdown(f"#### {row['Команда']}")
            t1, t2, t3 = st.columns(3)
            t1.metric("Avg Second Half Swing", f"{row['Avg Second Half Swing']:+.2f}")
            comeback = row["Comeback Rate, %"]
            lead = row["Lead Conversion Rate, %"]
            t2.metric(
                "Comeback Rate",
                f"{comeback:.1f}%" if pd.notna(comeback) else "—",
                f"{int(row['Камбэк-победы'])}/{int(row['Отставали к перерыву'])}",
            )
            t3.metric(
                "Lead Conversion Rate",
                f"{lead:.1f}%" if pd.notna(lead) else "—",
                f"{int(row['Удержали лидерство'])}/{int(row['Вели к перерыву'])}",
            )

        st.dataframe(team_advanced, use_container_width=True, hide_index=True)

    # ------------------------------------------------------------------
    # Goalkeepers
    # ------------------------------------------------------------------
    st.divider()
    st.markdown("### Вратари")
    st.markdown(
        """
**7. Standardized Save %** — процент сейвов, пересчитанный на общий для выбранной выборки микс зон бросков:  
`Σ(вес зоны × Save% вратаря в зоне)`, где `вес зоны = броски из зоны / все классифицированные броски`.

**8. Simple Expected Saves (xS) + Saves Above Expected (SAE)**  
`p(save, зона) = все сейвы из зоны / все броски из зоны`  
`xS = Σ(броски вратарю из зоны × p(save, зона))`  
`SAE = фактические сейвы − xS`
        """
    )

    gf1, gf2 = st.columns(2)
    with gf1:
        gk_source = _advanced_season_filter(
            goalkeeper_stats,
            key="advanced_gk_seasons",
            label="Сезоны — вратари",
        )

    gk_counts = _entity_match_counts(gk_source, "goalkeeper")
    gk_max_matches = int(gk_counts["Матчи"].max()) if not gk_counts.empty else 1
    with gf2:
        gk_min_matches = st.slider(
            "Минимум матчей — вратари",
            min_value=1,
            max_value=max(1, gk_max_matches),
            value=1,
            step=1,
            key="advanced_gk_min_matches",
        )

    # Filter raw rows first so xS baselines and zone weights are calculated only
    # from goalkeepers that passed the minimum-match threshold.
    gk_source = _filter_entities_by_min_matches(
        gk_source, "goalkeeper", gk_min_matches
    )
    gk_advanced = build_advanced_goalkeeper_metrics(gk_source)

    if gk_advanced.empty:
        st.info("После фильтров недостаточно зональных данных вратарей для Standardized Save %, xS и SAE.")
    else:
        g1, g2 = st.columns(2)
        std_valid = gk_advanced.dropna(subset=["Standardized Save %, %"])
        sae_valid = gk_advanced.dropna(subset=["SAE"])

        if std_valid.empty:
            g1.metric("Лучший Standardized Save %", "—")
        else:
            leader = std_valid.sort_values("Standardized Save %, %", ascending=False).iloc[0]
            g1.metric(
                "Лучший Standardized Save %",
                f"{leader['Standardized Save %, %']:.2f}%",
                str(leader["Вратарь"]),
            )

        if sae_valid.empty:
            g2.metric("Лучший SAE", "—")
        else:
            leader = sae_valid.sort_values("SAE", ascending=False).iloc[0]
            g2.metric("Лучший SAE", f"{leader['SAE']:+.2f}", str(leader["Вратарь"]))

        gk_cols = [
            "Вратарь", "Команда", "Матчи", "Классифицированные сейвы",
            "Классифицированные броски", "Standardized Save %, %", "xS", "SAE",
        ]
        st.dataframe(gk_advanced[gk_cols], use_container_width=True, hide_index=True)


def extract_match_id_from_pdf_name(file_path: Path, valid_ids: set[int] | None = None) -> int | None:
    """Extract ID_match from a shot-map PDF filename.

    Expected filename format in the Shoot_map folder:
    - Shoot 12.pdf
    - Shoot 37.pdf

    The number after the word ``Shoot`` is treated as ID_match.
    Files with other names are shown as unlinked.
    """
    stem = file_path.stem.strip()
    normalized = re.sub(r"[_\-]+", " ", stem)
    normalized = re.sub(r"\s+", " ", normalized).strip()

    match = re.match(r"^shoot\s+(\d{1,6})$", normalized, flags=re.IGNORECASE)
    if not match:
        return None

    match_id = int(match.group(1))

    if valid_ids and match_id not in valid_ids:
        return None

    return match_id


@st.cache_data(show_spinner=False)
def list_shoot_map_pdfs(valid_ids_tuple: tuple[int, ...]) -> pd.DataFrame:
    """Return PDFs from the Shoot_map folder in the GitHub repository."""
    valid_ids = set(valid_ids_tuple)
    if not SHOOT_MAP_DIR.exists():
        return pd.DataFrame(columns=["file_path", "file_name", "relative_path", "ID_match"])

    rows: list[dict[str, object]] = []
    for pdf_path in sorted(SHOOT_MAP_DIR.rglob("*")):
        if not pdf_path.is_file() or pdf_path.suffix.lower() != ".pdf":
            continue
        match_id = extract_match_id_from_pdf_name(pdf_path, valid_ids=valid_ids)
        rows.append(
            {
                "file_path": str(pdf_path),
                "file_name": pdf_path.name,
                "relative_path": str(pdf_path.relative_to(BASE_DIR)),
                "ID_match": match_id,
            }
        )

    return pd.DataFrame(rows)


def enrich_shoot_map_files(pdfs: pd.DataFrame, matches: pd.DataFrame) -> pd.DataFrame:
    """Attach match context to shot-map PDF rows by ID_match."""
    if pdfs.empty:
        return pdfs

    out = pdfs.copy()
    if "ID_match" in out.columns:
        out["ID_match"] = pd.to_numeric(out["ID_match"], errors="coerce").astype("Int64")

    match_cols = [
        "ID_match", "Date_text", "Season", "Tournament", "Stage", "Home_Team",
        "Away_Team", "Score", "Winner", "Arena_short", "Arena", "Referees",
    ]
    match_cols = [c for c in match_cols if c in matches.columns]

    if "ID_match" in match_cols:
        out = out.merge(matches[match_cols], on="ID_match", how="left")

    out["match_label"] = out.apply(format_shoot_map_label, axis=1)
    return out


def format_shoot_map_label(row: pd.Series) -> str:
    match_id = row.get("ID_match")
    file_name = row.get("file_name", "")
    if pd.isna(match_id):
        return f"Без ID_match | {file_name}"

    date_text = str(row.get("Date_text", "")).strip()
    home = str(row.get("Home_Team", "")).strip()
    away = str(row.get("Away_Team", "")).strip()
    score = str(row.get("Score", "")).strip()

    parts = [f"#{int(match_id)}"]
    if date_text and date_text != "nan":
        parts.append(date_text)
    if home and away and home != "nan" and away != "nan":
        parts.append(f"{home} {score} {away}" if score and score != "nan" else f"{home} — {away}")
    parts.append(str(file_name))
    return " | ".join(parts)


def render_shoot_map_pdf(pdf_path: Path, height: int = 850) -> None:
    """Provide a download button for the selected shot-map PDF without previewing it."""
    if not pdf_path.exists():
        st.error(f"PDF-файл не найден: {pdf_path}")
        return

    pdf_bytes = pdf_path.read_bytes()
    st.download_button(
        "Скачать PDF карты бросков",
        data=pdf_bytes,
        file_name=pdf_path.name,
        mime="application/pdf",
        key=f"download_shoot_map_{pdf_path.name}",
        use_container_width=True,
    )
    st.caption("Предпросмотр PDF отключён. Выберите файл выше и скачайте карту бросков кнопкой.")


def display_shoot_map_tab(matches: pd.DataFrame) -> None:
    st.subheader("Карта бросков")
    st.caption(
        "PDF-файлы должны лежать в папке `Shoot_map` в корне GitHub-репозитория. "
        "Для автоматической связи с матчем назовите файл в формате `Shoot ID.pdf`, например `Shoot 12.pdf`, где `ID` — номер матча из `Matches.xlsx`."
    )

    valid_ids = tuple(sorted(matches["ID_match"].dropna().astype(int).unique())) if "ID_match" in matches.columns else tuple()
    pdfs = list_shoot_map_pdfs(valid_ids)

    if not SHOOT_MAP_DIR.exists():
        st.warning(
            "Папка `Shoot_map` пока не найдена. Создайте её в корне репозитория рядом с `app.py` "
            "и загрузите туда PDF-файлы карт бросков."
        )
        st.code(
            """cska_rostov_streamlit/
├── app.py
├── data/
│   ├── Matches.xlsx
│   ├── Players.xlsx
│   └── Result.xlsx
└── Shoot_map/
    ├── Shoot 1.pdf
    ├── Shoot 2.pdf
    └── Shoot 3.pdf""",
            language="text",
        )
        return

    if pdfs.empty:
        st.info("В папке `Shoot_map` нет PDF-файлов.")
        return

    view = enrich_shoot_map_files(pdfs, matches)

    f1, f2, f3 = st.columns(3)
    with f1:
        if "Season" in view.columns and view["Season"].notna().any():
            seasons = sorted(view["Season"].dropna().astype(str).unique())
            selected_seasons = st.multiselect("Сезон", seasons, default=seasons, key="shoot_map_season")
            if selected_seasons:
                view = view[view["Season"].astype(str).isin(selected_seasons)]
    with f2:
        team_options = ["Все", ROSTOV, CSKA]
        selected_team = st.selectbox("Команда", team_options, key="shoot_map_team")
        if selected_team != "Все" and {"Home_Team", "Away_Team"}.issubset(view.columns):
            view = view[(view["Home_Team"].astype(str) == selected_team) | (view["Away_Team"].astype(str) == selected_team)]
    with f3:
        only_linked = st.checkbox("Только файлы, связанные с ID_match", value=False, key="shoot_map_only_linked")
        if only_linked and "ID_match" in view.columns:
            view = view[view["ID_match"].notna()]

    if view.empty:
        st.info("После фильтров PDF-файлов не осталось.")
        return

    st.metric("PDF-карт бросков", len(view))

    select_df = view.sort_values(["ID_match", "file_name"], na_position="last").reset_index(drop=True)
    selected_label = st.selectbox("Выберите карту бросков", select_df["match_label"].tolist(), key="shoot_map_pdf_select")
    selected_row = select_df[select_df["match_label"] == selected_label].iloc[0]

    info_cols = st.columns(4)
    info_cols[0].metric("ID матча", int(selected_row["ID_match"]) if pd.notna(selected_row.get("ID_match")) else "—")
    info_cols[1].metric("Сезон", selected_row.get("Season", "—") if pd.notna(selected_row.get("Season", pd.NA)) else "—")
    info_cols[2].metric("Счёт", selected_row.get("Score", "—") if pd.notna(selected_row.get("Score", pd.NA)) else "—")
    info_cols[3].metric("Победитель", selected_row.get("Winner", "—") if pd.notna(selected_row.get("Winner", pd.NA)) else "—")

    if {"Home_Team", "Away_Team"}.issubset(select_df.columns) and pd.notna(selected_row.get("Home_Team", pd.NA)):
        st.markdown(
            f"**Матч:** {selected_row.get('Home_Team', '—')} — {selected_row.get('Away_Team', '—')}  "
            f"**Дата:** {selected_row.get('Date_text', '—')}  "
            f"**Арена:** {selected_row.get('Arena_short', selected_row.get('Arena', '—'))}"
        )

    with st.expander("Список найденных PDF-карт"):
        visible_cols = [
            "relative_path", "ID_match", "Date_text", "Season", "Home_Team",
            "Away_Team", "Score", "Winner", "file_name",
        ]
        visible_cols = [c for c in visible_cols if c in select_df.columns]
        st.dataframe(
            select_df[visible_cols].rename(
                columns={
                    "relative_path": "Путь в репозитории",
                    "ID_match": "ID матча",
                    "Date_text": "Дата",
                    "Season": "Сезон",
                    "Home_Team": "Хозяева",
                    "Away_Team": "Гости",
                    "Score": "Счёт",
                    "Winner": "Победитель",
                    "file_name": "Файл",
                }
            ),
            use_container_width=True,
            hide_index=True,
        )

    render_shoot_map_pdf(Path(selected_row["file_path"]))


def display_achievements_tab() -> None:
    st.subheader("Достижения клубов")
    st.caption("Краткая единообразная справка по ключевым достижениям двух клубов.")

    st.markdown("### Ростов-Дон")
    st.markdown(
        """
**«Ростов-Дон»** — один из самых титулованных женских гандбольных клубов России.

- **Чемпионат России:** 8 чемпионских титулов — 1994, 2015, 2017–2020, 2022 и 2026. Также клуб 10 раз становился серебряным и 9 раз бронзовым призёром чемпионата страны.
- **Кубок России:** 12 побед — 2007, 2008, 2012, 2013, 2015–2021 и 2025. Ещё 5 раз команда становилась серебряным и 1 раз бронзовым призёром турнира.
- **Суперкубок России:** 8 побед — 2015–2021 и 2025.
- **Советский период:** двукратный чемпион СССР (1990, 1991), пятикратный серебряный и двукратный бронзовый призёр чемпионата СССР, двукратный обладатель Кубка СССР (1980, 1982).
- **Пляжный гандбол:** двукратный чемпион России — 2004 и 2005.
- **Еврокубки:** серебряный призёр Лиги чемпионов 2019 года, участник «Финала четырёх» Лиги чемпионов 2018 года, победитель Кубка ЕГФ 2017 года и финалист турнира 2015 года. В активе клуба также победа в Кубке обладателей кубков европейских стран и победа на Vardar Trophy 2017 года.

Источник: https://rostovhandball.com/club/about/achievements
        """
    )

    st.divider()

    st.markdown("### ЦСКА")
    st.markdown(
        """
**ЦСКА** за относительно короткую историю закрепился среди ведущих клубов российского женского гандбола.

- **Чемпионат России:** 4 чемпионских титула — 2020/21, 2022/23, 2023/24 и 2024/25. Победа в 2025 году стала четвёртой в истории клуба и третьей подряд.
- **Кубок России:** 4 победы; четвёртый трофей команда завоевала в 2026 году.
- **Суперкубок России:** 4 победы; четвёртый Суперкубок ЦСКА выиграл в 2026 году.
- **Еврокубки:** главное международное достижение — выход в «Финал четырёх» Лиги чемпионов в сезоне 2020/21.

Источник: https://women.cskahandball.ru/club/history
        """
    )

    st.markdown("### Краткое сравнение")
    comparison = pd.DataFrame(
        [
            {
                "Клуб": "Ростов-Дон",
                "Чемпионат России": "8 побед",
                "Кубок России": "12 побед",
                "Суперкубок России": "8 побед",
                "Главное достижение в Европе": "Серебро ЛЧ-2019, Кубок ЕГФ-2017",
            },
            {
                "Клуб": "ЦСКА",
                "Чемпионат России": "4 победы",
                "Кубок России": "4 победы",
                "Суперкубок России": "4 победы",
                "Главное достижение в Европе": "Финал четырёх ЛЧ-2021",
            },
        ]
    )
    st.dataframe(comparison, use_container_width=True, hide_index=True)


def display_duckdb_tab(tables: dict[str, pd.DataFrame]) -> None:
    st.subheader("DuckDB-связи")
    st.markdown(
        """
        Основная связь проекта: `matches.ID_match` → статистические таблицы `ID_match`.
        Ниже можно выполнить безопасный SELECT-запрос к зарегистрированным таблицам.
        """
    )
    st.code(
        """
Доступные таблицы:
- matches
- players
- officials
- player_stats
- goalkeeper_stats
- aggregate_players
- aggregate_goalkeepers
- player_stats_enriched
- goalkeeper_stats_enriched
        """.strip()
    )

    default_sql = """
SELECT
    m.ID_match,
    m.Date_text,
    m.Home_Team,
    m.Away_Team,
    m.Score,
    m.Winner,
    COUNT(ps.Players) AS player_stat_rows
FROM matches m
LEFT JOIN player_stats ps ON m.ID_match = ps.ID_match
GROUP BY 1,2,3,4,5,6
ORDER BY m.ID_match;
""".strip()

    sql = st.text_area("SQL", default_sql, height=180)
    if not sql.strip().lower().startswith("select"):
        st.error("Для безопасности в демо разрешены только SELECT-запросы.")
        return

    con = duckdb.connect(database=":memory:")
    for name, table in tables.items():
        con.register(name, table)
    try:
        result = con.execute(sql).df()
        st.dataframe(result, use_container_width=True, hide_index=True)
    except Exception as exc:
        st.error(f"Ошибка SQL: {exc}")


def main() -> None:
    st.markdown(
        """
        <div class="main-title">
            <h1>ЦСКА × Ростов Дон</h1>
            <p>История встреч, игроки, статистика полевых игроков и голкиперов · Streamlit + DuckDB</p>
        </div>
        """,
        unsafe_allow_html=True,
    )

    try:
        tables = read_excel_data()
    except Exception as exc:
        st.error("Не удалось загрузить данные из папки data/.")
        st.exception(exc)
        st.stop()

    filtered_matches = filter_by_sidebar(tables["matches"])
    allowed_ids = set(filtered_matches["ID_match"].dropna().astype(int).tolist())

    player_stats = tables["player_stats_enriched"]
    goalkeeper_stats = tables["goalkeeper_stats_enriched"]
    aggregate_players = tables["aggregate_players"]
    aggregate_goalkeepers = tables["aggregate_goalkeepers"]

    if allowed_ids:
        player_stats = player_stats[player_stats["ID_match"].astype("Int64").isin(allowed_ids)]
        goalkeeper_stats = goalkeeper_stats[goalkeeper_stats["ID_match"].astype("Int64").isin(allowed_ids)]
        aggregate_players = aggregate_players[aggregate_players["ID_match"].astype("Int64").isin(allowed_ids)]
        aggregate_goalkeepers = aggregate_goalkeepers[aggregate_goalkeepers["ID_match"].astype("Int64").isin(allowed_ids)]

    tab_matches, tab_players, tab_player_stats, tab_gk_stats, tab_advanced, tab_shoot_map, tab_achievements, tab_sql = st.tabs([
        "🎮 Матчи",
        "🧍 Игроки",
        "📊 Статистика игроков",
        "🧤 Статистика голкиперов",
        "🧠 Advanced метрики",
        "🗺️ Карта бросков",
        "🏆 Достижения",
        "🦆 DuckDB",
    ])

    with tab_matches:
        display_matches_tab(filtered_matches, aggregate_players)
    with tab_players:
        display_players_tab(tables["players"], tables["officials"], player_stats, goalkeeper_stats)
    with tab_player_stats:
        display_player_stats_tab(player_stats)
    with tab_gk_stats:
        display_goalkeeper_stats_tab(goalkeeper_stats, aggregate_goalkeepers)
    with tab_advanced:
        display_advanced_metrics_tab(filtered_matches, player_stats, goalkeeper_stats)
    with tab_shoot_map:
        display_shoot_map_tab(filtered_matches)
    with tab_achievements:
        display_achievements_tab()
    with tab_sql:
        display_duckdb_tab(tables)


if __name__ == "__main__":
    main()
