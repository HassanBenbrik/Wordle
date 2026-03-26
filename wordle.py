"""
wordle.py  ─  Wordle Game Launcher  (v3)
══════════════════════════════════════════════════════════════════════════════
Changes from v2
───────────────
  • Richer database schema — two tables:

    games        – one row per completed game, now also stores:
                     · game_duration_s        seconds from start to finish
                     · invalid_guesses_count  rejected (bad-word) guesses typed
                     · first_guess            the player's very first word

    word_history – one row PER UNIQUE WORD, updated every time it appears:
                     · word                   the secret word (PK)
                     · word_length            letter count (4-8)
                     · times_seen             how many times it was the answer
                     · times_won              times the player found it
                     · times_lost             times the player ran out
                     · total_attempts         sum of all attempt counts
                                              (losses contribute LOSS_SCORE=7)
                     · best_attempts          fewest attempts ever used to win
                     · worst_attempts         most attempts (7 = loss)
                     · avg_attempts           mean over all games
                     · first_seen             ISO timestamp of first encounter
                     · last_seen              ISO timestamp of most recent game
                     · last_result            'win' or 'loss'

  • New API endpoint  GET /api/word-history  (sortable, filterable)
  • Stats modal gains three tabs:
      📈 Summary    – overview numbers + distribution
      🎮 Game Log   – full game-by-game table (date/time, duration, opener…)
      📖 Word History – per-word table, sortable by clicking column headers

Usage:
    python wordle.py
    python wordle.py --length 6
    python wordle.py --daily
    python wordle.py --port 8080

Requirements:
    pip install openpyxl
══════════════════════════════════════════════════════════════════════════════
"""

import argparse
import json
import sqlite3
import sys
import threading
import webbrowser
from datetime import datetime, timezone
from http.server import BaseHTTPRequestHandler, HTTPServer
from pathlib import Path
from urllib.parse import urlparse, parse_qs

import openpyxl


# ─────────────────────────────────────────────────────────────────────────────
#  1.  DATABASE
# ─────────────────────────────────────────────────────────────────────────────

DB_PATH    = Path("wordle_stats.db")
LOSS_SCORE = 7   # sentinel attempt-count stored in word_history for losses


def init_db() -> None:
    """
    Create (or silently upgrade) the SQLite database.

    ┌──────────────┬────────────────────────────────────────────────────────┐
    │ TABLE        │ PURPOSE                                                │
    ├──────────────┼────────────────────────────────────────────────────────┤
    │ games        │ One row per completed game                             │
    │ word_history │ One row per unique word — aggregated running stats     │
    └──────────────┴────────────────────────────────────────────────────────┘
    """
    con = sqlite3.connect(DB_PATH)

    # ── games ─────────────────────────────────────────────────────────────
    con.execute("""
        CREATE TABLE IF NOT EXISTS games (
            id                    INTEGER PRIMARY KEY AUTOINCREMENT,
            played_at             TEXT    NOT NULL,   -- ISO-8601 with seconds
            word_length           INTEGER NOT NULL,   -- 4-8
            answer                TEXT    NOT NULL,   -- the secret word
            guesses               TEXT    NOT NULL,   -- JSON array of guesses
            attempts              INTEGER NOT NULL,   -- guesses used (1-6)
            won                   INTEGER NOT NULL,   -- 1=win 0=loss
            daily_mode            INTEGER NOT NULL DEFAULT 0,
            game_duration_s       REAL    DEFAULT NULL,   -- seconds start→end
            invalid_guesses_count INTEGER DEFAULT 0,      -- rejected entries
            first_guess           TEXT    DEFAULT NULL    -- very first guess
        )
    """)

    # ── word_history ──────────────────────────────────────────────────────
    con.execute("""
        CREATE TABLE IF NOT EXISTS word_history (
            word             TEXT    PRIMARY KEY,
            word_length      INTEGER NOT NULL,
            times_seen       INTEGER NOT NULL DEFAULT 0,  -- total appearances
            times_won        INTEGER NOT NULL DEFAULT 0,  -- games won
            times_lost       INTEGER NOT NULL DEFAULT 0,  -- games lost
            total_attempts   INTEGER NOT NULL DEFAULT 0,  -- sum (loss=7)
            best_attempts    INTEGER          DEFAULT NULL,-- fewest attempts (win only)
            worst_attempts   INTEGER          DEFAULT NULL,-- most attempts (loss=7)
            avg_attempts     REAL             DEFAULT NULL,-- mean attempts
            first_seen       TEXT             DEFAULT NULL,
            last_seen        TEXT             DEFAULT NULL,
            last_result      TEXT             DEFAULT NULL -- 'win' or 'loss'
        )
    """)

    # Index for fast length-filter queries
    con.execute("""
        CREATE INDEX IF NOT EXISTS idx_wh_length ON word_history (word_length)
    """)

    con.commit()
    con.close()


def db_save_game(word_length: int, answer: str, guesses: list,
                 attempts: int, won: bool, daily_mode: bool,
                 game_duration_s=None, invalid_guesses_count: int = 0,
                 first_guess: str = None) -> None:
    """
    Insert one completed game and upsert the word_history aggregate row.

    Losses use LOSS_SCORE (7) in word_history so that avg/worst stats
    reflect the true difficulty of uncracked words.
    """
    now   = datetime.now(timezone.utc).isoformat(timespec="seconds")
    score = attempts if won else LOSS_SCORE  # scoring weight for word_history

    con = sqlite3.connect(DB_PATH)

    # ── Insert into games ─────────────────────────────────────────────────
    con.execute(
        """INSERT INTO games
           (played_at, word_length, answer, guesses, attempts, won,
            daily_mode, game_duration_s, invalid_guesses_count, first_guess)
           VALUES (?,?,?,?,?,?,?,?,?,?)""",
        (
            now, word_length, answer, json.dumps(guesses),
            attempts, 1 if won else 0, 1 if daily_mode else 0,
            game_duration_s, invalid_guesses_count,
            first_guess or (guesses[0] if guesses else None),
        ),
    )

    # ── Upsert word_history ───────────────────────────────────────────────
    existing = con.execute(
        "SELECT * FROM word_history WHERE word = ?", (answer,)
    ).fetchone()

    if existing is None:
        # First time this word has appeared
        best  = attempts if won else None
        worst = score
        avg   = float(score)
        con.execute(
            """INSERT INTO word_history
               (word, word_length, times_seen, times_won, times_lost,
                total_attempts, best_attempts, worst_attempts, avg_attempts,
                first_seen, last_seen, last_result)
               VALUES (?,?,1,?,?,?,?,?,?,?,?,?)""",
            (
                answer, word_length,
                1 if won else 0,
                0 if won else 1,
                score,
                best, worst, round(avg, 2),
                now, now,
                "win" if won else "loss",
            ),
        )
    else:
        # Update running aggregates
        ts   = existing[2] + 1          # times_seen
        tw   = existing[3] + (1 if won else 0)
        tl   = existing[4] + (0 if won else 1)
        ta   = existing[5] + score      # total_attempts

        prev_best  = existing[6]
        prev_worst = existing[7]

        if won:
            new_best = min(prev_best, attempts) if prev_best is not None else attempts
        else:
            new_best = prev_best  # losses never improve best score

        new_worst = max(prev_worst, score) if prev_worst is not None else score
        new_avg   = round(ta / ts, 2)

        con.execute(
            """UPDATE word_history SET
               times_seen=?, times_won=?, times_lost=?,
               total_attempts=?, best_attempts=?, worst_attempts=?,
               avg_attempts=?, last_seen=?, last_result=?
               WHERE word=?""",
            (ts, tw, tl, ta, new_best, new_worst, new_avg,
             now, "win" if won else "loss", answer),
        )

    con.commit()
    con.close()


def db_get_stats() -> dict:
    """Return aggregate stats for the Summary + Game Log tabs."""
    con = sqlite3.connect(DB_PATH)
    con.row_factory = sqlite3.Row
    rows = con.execute("SELECT * FROM games ORDER BY id ASC").fetchall()
    con.close()

    played = len(rows)
    wins   = sum(1 for r in rows if r["won"])
    losses = played - wins
    dist   = [0] * 6

    for r in rows:
        if r["won"] and 1 <= r["attempts"] <= 6:
            dist[r["attempts"] - 1] += 1

    # Current winning streak (walk backwards from most recent game)
    streak = 0
    for r in reversed(rows):
        if r["won"]: streak += 1
        else:        break

    # Longest ever streak
    max_streak = cur = 0
    for r in rows:
        if r["won"]: cur += 1; max_streak = max(max_streak, cur)
        else:        cur = 0

    # Average game duration
    durations = [r["game_duration_s"] for r in rows if r["game_duration_s"]]
    avg_dur = round(sum(durations) / len(durations), 1) if durations else None

    # Most popular opening guess
    first_guesses = [r["first_guess"] for r in rows if r["first_guess"]]
    top_opener = max(set(first_guesses), key=first_guesses.count) if first_guesses else None

    # Last 30 games for the history table, newest first
    history = [
        {
            "id":                    r["id"],
            "played_at":             r["played_at"],
            "word_length":           r["word_length"],
            "answer":                r["answer"],
            "guesses":               json.loads(r["guesses"]),
            "attempts":              r["attempts"],
            "won":                   bool(r["won"]),
            "daily_mode":            bool(r["daily_mode"]),
            "game_duration_s":       r["game_duration_s"],
            "invalid_guesses_count": r["invalid_guesses_count"],
            "first_guess":           r["first_guess"],
        }
        for r in reversed(rows[-30:])
    ]

    return {
        "played":      played,
        "wins":        wins,
        "losses":      losses,
        "win_pct":     round(wins / played * 100, 1) if played else 0,
        "streak":      streak,
        "max_streak":  max_streak,
        "dist":        dist,
        "avg_duration":avg_dur,
        "top_opener":  top_opener,
        "history":     history,
    }


def db_get_word_history(sort_by: str = "times_seen", order: str = "desc",
                        length_filter: int = 0, limit: int = 200) -> list:
    """
    Return word_history rows for the Word History tab.
    Column name is whitelisted to prevent SQL injection.
    """
    allowed = {
        "word", "word_length", "times_seen", "times_won", "times_lost",
        "avg_attempts", "best_attempts", "worst_attempts", "last_seen",
    }
    if sort_by not in allowed: sort_by = "times_seen"
    direction = "DESC" if order.lower() != "asc" else "ASC"
    where     = f"WHERE word_length = {int(length_filter)}" if length_filter else ""

    con = sqlite3.connect(DB_PATH)
    con.row_factory = sqlite3.Row
    rows = con.execute(f"""
        SELECT word, word_length, times_seen, times_won, times_lost,
               total_attempts, best_attempts, worst_attempts, avg_attempts,
               first_seen, last_seen, last_result
        FROM   word_history {where}
        ORDER  BY {sort_by} {direction}
        LIMIT  {int(limit)}
    """).fetchall()
    con.close()
    return [dict(r) for r in rows]


# ─────────────────────────────────────────────────────────────────────────────
#  2.  WORD LIST LOADER
# ─────────────────────────────────────────────────────────────────────────────

def load_word_lists(xlsx_path: str = "Wordle.xlsx") -> dict:
    """Read Wordle.xlsx; return {4:[...], 5:[...], 6:[...], 7:[...], 8:[...]}."""
    if not Path(xlsx_path).exists():
        sys.exit(f"❌  '{xlsx_path}' not found.  Run generate_wordlist.py first.")

    wb = openpyxl.load_workbook(xlsx_path, read_only=True, data_only=True)
    word_lists = {}

    for sheet_name in wb.sheetnames:
        try:    length = int(sheet_name)
        except: continue
        if length not in range(4, 9): continue

        ws    = wb[sheet_name]
        words = []
        for row in ws.iter_rows(min_row=2, min_col=1, max_col=1, values_only=True):
            v = row[0]
            if v and isinstance(v, str):
                w = v.strip().lower()
                if len(w) == length: words.append(w)

        word_lists[length] = words
        print(f"  Loaded {len(words):>4} words  (length {length})")

    wb.close()
    if not word_lists:
        sys.exit("❌  No valid word sheets found.")
    return word_lists


# ─────────────────────────────────────────────────────────────────────────────
#  3.  HTML GAME
# ─────────────────────────────────────────────────────────────────────────────

def build_html(word_lists: dict, default_length: int = 5) -> str:
    words_json = json.dumps({str(k): v for k, v in word_lists.items()})
    loss_score = LOSS_SCORE

    return f"""<!DOCTYPE html>
<html lang="en">
<head>
  <meta charset="UTF-8"/>
  <meta name="viewport" content="width=device-width,initial-scale=1.0"/>
  <title>Wordle</title>
  <link rel="preconnect" href="https://fonts.googleapis.com"/>
  <link rel="preconnect" href="https://fonts.gstatic.com" crossorigin/>
  <link href="https://fonts.googleapis.com/css2?family=Outfit:wght@400;600;700;800&family=JetBrains+Mono:wght@600;700&display=swap" rel="stylesheet"/>

  <style>
  :root {{
    --bg:           #f7f5f0;
    --surface:      #ffffff;
    --surface-2:    #f0ede8;
    --border:       #ddd8d0;
    --border-strong:#b8b0a4;
    --text:         #1a1814;
    --text-muted:   #8a8278;
    --accent:       #5548e0;
    --accent-light: #ede9ff;
    --accent-glow:  rgba(85,72,224,.18);
    --green-tile:   #538d4e;
    --yellow-tile:  #b59f3b;
    --gray-tile:    #787c7e;
    --gray-kb:      #d3d0cb;
    --gray-used:    #a8a49e;
    --tile-size:    62px;
    --gap:          5px;
    --radius:       10px;
    --font-ui:      'Outfit', sans-serif;
    --font-mono:    'JetBrains Mono', monospace;
    --flip-dur:     0.48s;
  }}

  *, *::before, *::after {{ box-sizing:border-box; margin:0; padding:0; }}

  body {{
    background: var(--bg);
    color: var(--text);
    font-family: var(--font-ui);
    min-height: 100vh;
    display: flex;
    flex-direction: column;
    align-items: center;
    background-image:
      linear-gradient(var(--border) 1px, transparent 1px),
      linear-gradient(90deg, var(--border) 1px, transparent 1px);
    background-size: 40px 40px;
  }}

  /* Header */
  header {{
    width:100%; max-width:560px;
    display:flex; align-items:center; justify-content:space-between;
    padding:14px 18px 12px;
    border-bottom:2px solid var(--border);
    background:var(--surface);
    position:sticky; top:0; z-index:10;
    box-shadow:0 2px 12px rgba(0,0,0,.06);
  }}
  .logo {{ font-family:var(--font-mono); font-size:1.55rem; font-weight:700; letter-spacing:.18em; }}
  .logo span {{ color:var(--accent); }}
  .header-controls {{ display:flex; gap:8px; align-items:center; }}

  /* Buttons */
  button {{ font-family:var(--font-ui); cursor:pointer; border:none; border-radius:var(--radius); transition:all .14s ease; }}
  .btn-icon {{
    background:var(--surface-2); border:1px solid var(--border);
    color:var(--text); width:36px; height:36px; font-size:1rem;
    display:flex; align-items:center; justify-content:center; border-radius:50%;
  }}
  .btn-icon:hover {{ border-color:var(--accent); background:var(--accent-light); }}
  .btn-primary {{
    background:var(--accent); color:#fff; font-weight:700;
    font-size:.82rem; padding:8px 18px; letter-spacing:.05em;
    box-shadow:0 2px 8px var(--accent-glow);
  }}
  .btn-primary:hover  {{ filter:brightness(1.1); }}
  .btn-primary:active {{ transform:scale(.97); }}

  /* Mode bar */
  .mode-bar {{ display:flex; gap:6px; align-items:center; padding:10px 0 4px; }}
  .length-btn {{
    background:var(--surface); border:1.5px solid var(--border);
    color:var(--text-muted); font-family:var(--font-mono);
    font-size:.8rem; font-weight:700; padding:5px 13px;
    border-radius:999px; transition:all .14s;
  }}
  .length-btn:hover  {{ border-color:var(--accent); color:var(--accent); }}
  .length-btn.active {{ background:var(--accent); border-color:var(--accent); color:#fff; box-shadow:0 2px 8px var(--accent-glow); }}
  .daily-btn {{
    background:var(--surface); border:1.5px solid var(--border);
    color:var(--text-muted); font-size:.78rem; font-weight:600;
    padding:5px 13px; border-radius:999px; margin-left:4px; transition:all .14s;
  }}
  .daily-btn:hover  {{ border-color:#c49b00; color:#c49b00; }}
  .daily-btn.active {{ background:#fff8dc; border-color:#c49b00; color:#7a5f00; font-weight:700; }}

  /* Toast */
  #toast-container {{
    position:fixed; top:76px; left:50%; transform:translateX(-50%);
    display:flex; flex-direction:column; align-items:center; gap:6px;
    z-index:999; pointer-events:none;
  }}
  .toast {{
    background:var(--text); color:var(--bg); font-weight:700;
    font-size:.85rem; padding:9px 20px; border-radius:999px;
    box-shadow:0 4px 16px rgba(0,0,0,.18);
    animation:toastIn .18s ease, toastOut .28s ease 1.85s forwards;
  }}
  @keyframes toastIn  {{ from{{opacity:0;transform:translateY(-6px)}} to{{opacity:1;transform:none}} }}
  @keyframes toastOut {{ to  {{opacity:0;transform:translateY(-6px)}} }}

  /* Main */
  #main {{ flex:1; width:100%; max-width:560px; display:flex; flex-direction:column; align-items:center; gap:14px; padding:14px 0 28px; }}
  #board {{ display:grid; gap:var(--gap); }}

  /* Tiles */
  .tile {{
    width:var(--tile-size); height:var(--tile-size);
    display:flex; align-items:center; justify-content:center;
    font-family:var(--font-mono); font-weight:700; font-size:1.55rem;
    text-transform:uppercase; border:2px solid var(--border);
    border-radius:8px; background:var(--surface); color:var(--text);
    user-select:none; transition:border-color .08s;
  }}
  .tile.filled {{ border-color:var(--border-strong); animation:pop .07s ease; }}
  @keyframes pop {{ 0%,100%{{transform:scale(1)}} 50%{{transform:scale(1.1)}} }}
  .tile.flip {{ animation:flip var(--flip-dur) ease forwards; }}
  @keyframes flip {{
    0%  {{transform:rotateX(0)}}
    45% {{transform:rotateX(-90deg)}}
    55% {{transform:rotateX(-90deg)}}
    100%{{transform:rotateX(0)}}
  }}
  .tile.correct {{ background:var(--green-tile);  border-color:var(--green-tile);  color:#fff; }}
  .tile.present {{ background:var(--yellow-tile); border-color:var(--yellow-tile); color:#fff; }}
  .tile.absent  {{ background:var(--gray-tile);   border-color:var(--gray-tile);   color:#fff; }}
  .tile.shake   {{ animation:shake .5s ease; }}
  @keyframes shake {{
    0%,100%{{transform:translateX(0)}}
    15%{{transform:translateX(-6px)}} 30%{{transform:translateX(6px)}}
    45%{{transform:translateX(-4px)}} 60%{{transform:translateX(4px)}}
    75%{{transform:translateX(-2px)}} 90%{{transform:translateX(2px)}}
  }}
  .tile.bounce {{ animation:bounceUp .55s ease forwards; }}
  @keyframes bounceUp {{
    0%,100%{{transform:translateY(0)}}
    20%{{transform:translateY(-20px)}}
    50%{{transform:translateY(-10px)}}
    80%{{transform:translateY(-4px)}}
  }}

  /* Keyboard */
  #keyboard-section {{ width:100%; max-width:520px; padding:0 10px; display:flex; flex-direction:column; gap:8px; }}
  .kb-legend {{ display:flex; gap:10px; justify-content:center; flex-wrap:wrap; font-size:.69rem; color:var(--text-muted); padding:0 4px; }}
  .kb-legend-item {{ display:flex; align-items:center; gap:5px; font-weight:600; letter-spacing:.04em; }}
  .kb-legend-dot  {{ width:13px; height:13px; border-radius:3px; flex-shrink:0; }}
  .kb-row {{ display:flex; gap:5px; justify-content:center; }}
  .kb-key {{
    font-family:var(--font-mono); font-weight:700; font-size:.8rem;
    height:54px; min-width:36px; flex:1; max-width:44px;
    border-radius:7px; background:var(--gray-kb); border:1.5px solid transparent;
    color:var(--text); transition:all .12s; text-transform:uppercase; letter-spacing:.03em;
    display:flex; align-items:center; justify-content:center;
    box-shadow:0 1px 3px rgba(0,0,0,.12), inset 0 1px 0 rgba(255,255,255,.8);
  }}
  .kb-key:hover  {{ filter:brightness(.9); }}
  .kb-key:active {{ transform:scale(.93); box-shadow:none; }}
  .kb-key[data-key="enter"], .kb-key[data-key="backspace"] {{ min-width:58px; max-width:66px; font-size:.62rem; letter-spacing:0; }}
  .kb-key.correct {{ background:var(--green-tile);  color:#fff; border-color:var(--green-tile);  box-shadow:0 1px 4px rgba(83,141,78,.3); }}
  .kb-key.present {{ background:var(--yellow-tile); color:#fff; border-color:var(--yellow-tile); box-shadow:0 1px 4px rgba(181,159,59,.3); }}
  .kb-key.absent  {{ background:var(--gray-used);   color:#fff; border-color:var(--gray-used);   box-shadow:none; }}

  /* ══════════════════════ MODAL WITH TABS ══════════════════════ */
  .modal-overlay {{
    position:fixed; inset:0;
    background:rgba(247,245,240,.88);
    backdrop-filter:blur(7px);
    display:flex; align-items:center; justify-content:center;
    z-index:100; opacity:0; pointer-events:none; transition:opacity .2s;
  }}
  .modal-overlay.open {{ opacity:1; pointer-events:all; }}

  .modal {{
    background:var(--surface); border:1.5px solid var(--border);
    border-radius:18px; padding:0;
    max-width:720px; width:96%;
    display:flex; flex-direction:column;
    box-shadow:0 24px 56px rgba(0,0,0,.13), 0 4px 12px rgba(0,0,0,.06);
    max-height:92vh; overflow:hidden;
  }}

  .modal-header {{ padding:18px 24px 0; border-bottom:1px solid var(--border); }}
  .modal-title {{ font-family:var(--font-mono); font-size:.88rem; letter-spacing:.2em; text-align:center; color:var(--accent); margin-bottom:12px; }}

  .tabs {{ display:flex; }}
  .tab-btn {{
    flex:1; padding:9px 4px; font-size:.76rem; font-weight:700;
    letter-spacing:.05em; text-transform:uppercase;
    background:transparent; color:var(--text-muted);
    border-bottom:2.5px solid transparent; border-radius:0; transition:all .14s;
  }}
  .tab-btn:hover  {{ color:var(--text); }}
  .tab-btn.active {{ color:var(--accent); border-bottom-color:var(--accent); }}

  .modal-body {{ overflow-y:auto; padding:18px 20px 16px; flex:1; }}
  .tab-panel {{ display:none; }}
  .tab-panel.active {{ display:block; }}

  /* Summary numbers */
  .stats-grid {{ display:grid; grid-template-columns:repeat(4,1fr); gap:10px; text-align:center; margin-bottom:14px; }}
  .stat-box {{ display:flex; flex-direction:column; gap:3px; }}
  .stat-num {{ font-family:var(--font-mono); font-size:1.75rem; font-weight:700; }}
  .stat-lbl {{ font-size:.62rem; color:var(--text-muted); text-transform:uppercase; letter-spacing:.08em; }}
  .wl-row {{ display:flex; justify-content:center; gap:24px; font-size:.8rem; color:var(--text-muted); margin-bottom:6px; }}
  .extra-stats {{ display:flex; justify-content:center; gap:20px; flex-wrap:wrap; font-size:.75rem; color:var(--text-muted); padding:8px 0; border-top:1px solid var(--border); border-bottom:1px solid var(--border); margin:8px 0; }}
  .extra-stat {{ display:flex; flex-direction:column; align-items:center; gap:2px; }}
  .extra-stat strong {{ font-family:var(--font-mono); font-size:.9rem; color:var(--text); }}

  /* Distribution */
  .section-title {{ font-size:.72rem; font-weight:700; letter-spacing:.1em; color:var(--text-muted); text-transform:uppercase; margin-bottom:6px; margin-top:14px; }}
  .dist-bar-wrap {{ display:flex; flex-direction:column; gap:5px; }}
  .dist-row {{ display:flex; align-items:center; gap:8px; font-size:.78rem; }}
  .dist-num {{ font-family:var(--font-mono); font-weight:700; width:10px; text-align:right; color:var(--text-muted); }}
  .dist-bar {{
    background:var(--surface-2); border:1px solid var(--border);
    height:22px; border-radius:4px; min-width:4px;
    display:flex; align-items:center; justify-content:flex-end; padding-right:6px;
    font-family:var(--font-mono); font-size:.72rem; font-weight:700;
    color:var(--text-muted); transition:width .55s ease;
  }}
  .dist-bar.active {{ background:var(--green-tile); border-color:var(--green-tile); color:#fff; }}

  /* Shared table styles */
  .data-table {{ width:100%; border-collapse:collapse; font-size:.7rem; }}
  .data-table th {{
    font-weight:700; color:var(--text-muted); padding:5px 6px;
    border-bottom:1.5px solid var(--border); text-align:left;
    font-size:.62rem; text-transform:uppercase; letter-spacing:.05em;
    position:sticky; top:0; background:var(--surface); z-index:1;
    cursor:pointer; user-select:none; white-space:nowrap;
    transition:color .1s;
  }}
  .data-table th:hover {{ color:var(--accent); }}
  .data-table th.sort-asc::after  {{ content:" ▲"; font-size:.55rem; }}
  .data-table th.sort-desc::after {{ content:" ▼"; font-size:.55rem; }}
  .data-table td {{ padding:5px 6px; border-bottom:1px solid var(--border); font-family:var(--font-mono); font-size:.68rem; }}
  .data-table tr:last-child td {{ border-bottom:none; }}
  .data-table tr:hover td {{ background:var(--surface-2); }}
  .badge-win   {{ color:var(--green-tile); font-weight:700; }}
  .badge-loss  {{ color:#c0392b;           font-weight:700; }}
  .word-cell   {{ font-weight:700; letter-spacing:.08em; text-transform:uppercase; }}

  /* Word-history specific */
  .wh-controls {{ display:flex; gap:8px; align-items:center; flex-wrap:wrap; margin-bottom:10px; }}
  .wh-controls select {{
    font-family:var(--font-ui); font-size:.78rem; padding:5px 10px;
    border:1.5px solid var(--border); border-radius:8px;
    background:var(--surface); color:var(--text);
    outline:none; transition:border-color .12s;
  }}
  .wh-controls select:focus {{ border-color:var(--accent); }}
  .row-count {{ font-size:.72rem; color:var(--text-muted); margin-bottom:8px; }}

  /* Mini win-rate bar inside avg cell */
  .bar-mini {{ display:inline-block; height:6px; border-radius:3px; background:var(--green-tile); vertical-align:middle; margin-left:4px; }}

  /* DB status + answer */
  #db-status {{ font-size:.68rem; color:var(--text-muted); text-align:center; letter-spacing:.04em; margin-top:6px; }}
  #db-status.ok    {{ color:var(--green-tile); }}
  #db-status.error {{ color:#c0392b; }}
  #answer-reveal {{ font-family:var(--font-mono); font-size:.82rem; text-align:center; color:var(--text-muted); margin-top:4px; }}
  #answer-reveal strong {{ color:var(--accent); }}

  .modal-footer {{ padding:12px 24px; border-top:1px solid var(--border); display:flex; gap:10px; justify-content:center; background:var(--surface); }}

  @media (max-width:440px) {{
    :root {{ --tile-size:52px; }}
    .kb-key {{ height:46px; font-size:.72rem; }}
    .modal {{ border-radius:14px; }}
  }}
  </style>
</head>
<body>

<header>
  <div class="logo">W<span>O</span>RDLE</div>
  <div class="header-controls">
    <button class="btn-icon" id="stats-btn" title="Statistics">📊</button>
    <button class="btn-primary" id="restart-btn">New Game</button>
  </div>
</header>

<div class="mode-bar">
  <button class="length-btn" data-len="4">4</button>
  <button class="length-btn" data-len="5">5</button>
  <button class="length-btn" data-len="6">6</button>
  <button class="length-btn" data-len="7">7</button>
  <button class="length-btn" data-len="8">8</button>
  <button class="daily-btn" id="daily-btn">☀ Daily</button>
</div>

<div id="toast-container"></div>

<div id="main">
  <div id="board"></div>

  <div id="keyboard-section">
    <div class="kb-legend">
      <div class="kb-legend-item"><div class="kb-legend-dot" style="background:var(--green-tile)"></div>Correct spot</div>
      <div class="kb-legend-item"><div class="kb-legend-dot" style="background:var(--yellow-tile)"></div>Wrong spot</div>
      <div class="kb-legend-item"><div class="kb-legend-dot" style="background:var(--gray-used)"></div>Not in word</div>
      <div class="kb-legend-item"><div class="kb-legend-dot" style="background:var(--gray-kb);border:1px solid var(--border)"></div>Unused</div>
    </div>
    <div class="kb-row" id="kb-row-1"></div>
    <div class="kb-row" id="kb-row-2"></div>
    <div class="kb-row" id="kb-row-3"></div>
  </div>
</div>

<!-- ═══════════════════════════ STATS MODAL ═══════════════════════════ -->
<div class="modal-overlay" id="stats-modal">
  <div class="modal">

    <div class="modal-header">
      <div class="modal-title">STATISTICS</div>
      <div class="tabs">
        <button class="tab-btn active" data-tab="summary">📈 Summary</button>
        <button class="tab-btn"        data-tab="games"  >🎮 Game Log</button>
        <button class="tab-btn"        data-tab="words"  >📖 Word History</button>
      </div>
    </div>

    <div class="modal-body">

      <!-- TAB: Summary -->
      <div class="tab-panel active" id="tab-summary">
        <div class="stats-grid">
          <div class="stat-box"><div class="stat-num" id="s-played">–</div><div class="stat-lbl">Played</div></div>
          <div class="stat-box"><div class="stat-num" id="s-winpct">–</div><div class="stat-lbl">Win %</div></div>
          <div class="stat-box"><div class="stat-num" id="s-streak">–</div><div class="stat-lbl">Streak</div></div>
          <div class="stat-box"><div class="stat-num" id="s-maxstreak">–</div><div class="stat-lbl">Best</div></div>
        </div>
        <div class="wl-row">
          <span>Wins: <strong id="s-wins" style="color:var(--green-tile)">–</strong></span>
          <span>Losses: <strong id="s-losses" style="color:#c0392b">–</strong></span>
        </div>
        <div class="extra-stats">
          <div class="extra-stat"><strong id="s-avgdur">–</strong>Avg time</div>
          <div class="extra-stat"><strong id="s-opener" style="text-transform:uppercase">–</strong>Top opener</div>
          <div class="extra-stat"><strong id="s-unique">–</strong>Unique words</div>
        </div>
        <div class="section-title">Guess Distribution</div>
        <div class="dist-bar-wrap" id="dist-bars"></div>
        <div id="answer-reveal"></div>
        <div id="db-status">💾 Connecting…</div>
      </div>

      <!-- TAB: Game Log -->
      <div class="tab-panel" id="tab-games">
        <div class="row-count" id="games-count"></div>
        <div style="overflow-x:auto">
          <table class="data-table">
            <thead><tr>
              <th>#</th>
              <th>Date &amp; Time</th>
              <th>Word</th>
              <th>Len</th>
              <th>Tries</th>
              <th>Result</th>
              <th>Mode</th>
              <th>Duration</th>
              <th>First guess</th>
              <th>Invalid</th>
            </tr></thead>
            <tbody id="history-body">
              <tr><td colspan="10" style="color:var(--text-muted);text-align:center">No games yet</td></tr>
            </tbody>
          </table>
        </div>
      </div>

      <!-- TAB: Word History -->
      <div class="tab-panel" id="tab-words">
        <div class="wh-controls">
          <select id="wh-filter-len">
            <option value="0">All lengths</option>
            <option value="4">4 letters</option>
            <option value="5">5 letters</option>
            <option value="6">6 letters</option>
            <option value="7">7 letters</option>
            <option value="8">8 letters</option>
          </select>
          <select id="wh-sort-col">
            <option value="times_seen">Sort: Times seen</option>
            <option value="avg_attempts">Sort: Avg attempts</option>
            <option value="best_attempts">Sort: Best</option>
            <option value="worst_attempts">Sort: Worst</option>
            <option value="times_won">Sort: Times won</option>
            <option value="times_lost">Sort: Times lost</option>
            <option value="last_seen">Sort: Last played</option>
            <option value="word">Sort: Word A–Z</option>
          </select>
          <select id="wh-sort-order">
            <option value="desc">↓ High first</option>
            <option value="asc">↑ Low first</option>
          </select>
          <button class="btn-primary" id="wh-refresh-btn" style="padding:5px 14px;font-size:.75rem">Refresh</button>
        </div>
        <div class="row-count" id="wh-count"></div>
        <div style="overflow-x:auto">
          <table class="data-table" id="wh-table">
            <thead><tr>
              <th data-col="word">Word</th>
              <th data-col="word_length">Len</th>
              <th data-col="times_seen">Seen</th>
              <th data-col="times_won">Won</th>
              <th data-col="times_lost">Lost</th>
              <th data-col="best_attempts">Best</th>
              <th data-col="worst_attempts">Worst</th>
              <th data-col="avg_attempts">Avg tries</th>
              <th data-col="last_seen">Last played</th>
              <th>Last result</th>
            </tr></thead>
            <tbody id="wh-body">
              <tr><td colspan="10" style="color:var(--text-muted);text-align:center">No word data yet — play some games!</td></tr>
            </tbody>
          </table>
        </div>
      </div>

    </div><!-- /modal-body -->

    <div class="modal-footer">
      <button class="btn-primary" id="modal-restart">New Game</button>
      <button class="btn-icon" id="modal-close" style="border-radius:8px;width:auto;padding:8px 16px;font-size:.82rem">Close</button>
    </div>
  </div>
</div>


<script>
"use strict";

const WORD_LISTS   = {words_json};
const MAX_ATTEMPTS = 6;
const LOSS_SCORE   = {loss_score};
const DEFAULT_LEN  = {default_length};
const API_BASE     = window.location.origin;

const KB_ROWS = [
  ["q","w","e","r","t","y","u","i","o","p"],
  ["a","s","d","f","g","h","j","k","l"],
  ["enter","z","x","c","v","b","n","m","backspace"],
];

let state = {{
  wordLength:        DEFAULT_LEN,
  answer:            "",
  guesses:           [],
  currentGuess:      "",
  gameOver:          false,
  isDailyMode:       false,
  startTime:         null,
  invalidGuessCount: 0,
}};

let whState = {{ sortCol:"times_seen", sortOrder:"desc", lengthFilter:0 }};


// ── API ─────────────────────────────────────────────────────────

async function apiSaveGame(payload) {{
  try {{
    await fetch(API_BASE+"/api/game",{{method:"POST",headers:{{"Content-Type":"application/json"}},body:JSON.stringify(payload)}});
  }} catch(e) {{ console.warn("DB save failed:",e); }}
}}

async function apiGetStats() {{
  return (await fetch(API_BASE+"/api/stats")).json();
}}

async function apiGetWordHistory(sortCol, sortOrder, lengthFilter) {{
  const p = new URLSearchParams({{sort:sortCol, order:sortOrder, length:lengthFilter, limit:200}});
  return (await fetch(API_BASE+"/api/word-history?"+p)).json();
}}


// ── Word selection ───────────────────────────────────────────────

function getDailyWord(length) {{
  const list = WORD_LISTS[String(length)];
  if (!list?.length) return getRandomWord(length);
  const days = Math.floor((new Date()-new Date("2024-01-01"))/86_400_000);
  return list[(days*7+length)%list.length];
}}
function getRandomWord(length) {{
  const list = WORD_LISTS[String(length)];
  return list?.length ? list[Math.floor(Math.random()*list.length)] : null;
}}
function isValidWord(word) {{
  return WORD_LISTS[String(word.length)]?.includes(word.toLowerCase())??false;
}}


// ── Board ────────────────────────────────────────────────────────

const boardEl = document.getElementById("board");
const getTile = (r,c) => document.getElementById(`t-${{r}}-${{c}}`);

function renderBoard() {{
  boardEl.innerHTML="";
  boardEl.style.gridTemplateColumns=`repeat(${{state.wordLength}},var(--tile-size))`;
  for(let r=0;r<MAX_ATTEMPTS;r++)for(let c=0;c<state.wordLength;c++){{
    const t=document.createElement("div");
    t.classList.add("tile"); t.id=`t-${{r}}-${{c}}`; boardEl.appendChild(t);
  }}
  state.guesses.forEach((g,i)=>revealRow(i,g,false));
  updateCurrentRow();
}}

function updateCurrentRow() {{
  const row=state.guesses.length; if(row>=MAX_ATTEMPTS)return;
  for(let c=0;c<state.wordLength;c++){{
    const tile=getTile(row,c), letter=state.currentGuess[c]||"";
    tile.textContent=letter.toUpperCase();
    tile.classList.toggle("filled",letter!=="");
    tile.classList.remove("correct","present","absent","flip","bounce","shake");
  }}
}}

function revealRow(row,guess,animate=true) {{
  const result=scoreGuess(guess,state.answer);
  for(let c=0;c<state.wordLength;c++){{
    const tile=getTile(row,c),delay=animate?c*340:0;
    tile.textContent=guess[c].toUpperCase(); tile.classList.add("filled");
    if(animate){{
      setTimeout(()=>tile.classList.add("flip"),delay);
      setTimeout(()=>tile.classList.add(result[c]),delay+220);
    }}else tile.classList.add(result[c]);
  }}
  setTimeout(()=>updateKeyboard(guess,result),animate?state.wordLength*340:0);
  return result;
}}

function bounceRow(row) {{
  for(let c=0;c<state.wordLength;c++){{
    const t=getTile(row,c);
    setTimeout(()=>{{t.classList.remove("bounce");void t.offsetWidth;t.classList.add("bounce");}},c*90);
  }}
}}
function shakeRow(row) {{
  for(let c=0;c<state.wordLength;c++){{
    const t=getTile(row,c);
    t.classList.remove("shake");void t.offsetWidth;t.classList.add("shake");
    setTimeout(()=>t.classList.remove("shake"),550);
  }}
}}


// ── Keyboard ─────────────────────────────────────────────────────

function renderKeyboard() {{
  [1,2,3].forEach(i=>{{
    const el=document.getElementById(`kb-row-${{i}}`); el.innerHTML="";
    KB_ROWS[i-1].forEach(key=>{{
      const btn=document.createElement("button");
      btn.classList.add("kb-key"); btn.dataset.key=key;
      btn.textContent=key==="backspace"?"⌫":key.toUpperCase();
      btn.addEventListener("click",()=>handleKey(key)); el.appendChild(btn);
    }});
  }});
}}

const KEY_PRIORITY={{correct:3,present:2,absent:1}};

function updateKeyboard(guess,result) {{
  guess.split("").forEach((letter,i)=>{{
    const btn=document.querySelector(`.kb-key[data-key="${{letter}}"]`); if(!btn)return;
    const newCls=result[i],curCls=["correct","present","absent"].find(c=>btn.classList.contains(c));
    if((KEY_PRIORITY[newCls]||0)>(KEY_PRIORITY[curCls]||0)){{
      btn.classList.remove("correct","present","absent"); btn.classList.add(newCls);
    }}
  }});
}}
function resetKeyboard() {{
  document.querySelectorAll(".kb-key").forEach(b=>b.classList.remove("correct","present","absent"));
}}


// ── Scoring ──────────────────────────────────────────────────────

function scoreGuess(guess,answer) {{
  const result=Array(answer.length).fill("absent"),pool=answer.split("");
  for(let i=0;i<answer.length;i++)if(guess[i]===answer[i]){{result[i]="correct";pool[i]=null;}}
  for(let i=0;i<answer.length;i++){{
    if(result[i]==="correct")continue;
    const idx=pool.indexOf(guess[i]);
    if(idx!==-1){{result[i]="present";pool[idx]=null;}}
  }}
  return result;
}}


// ── Input ────────────────────────────────────────────────────────

function handleKey(key) {{
  if(state.gameOver)return;
  key=key.toLowerCase();
  if(key==="backspace"||key==="delete"){{
    state.currentGuess=state.currentGuess.slice(0,-1); updateCurrentRow();
  }}else if(key==="enter"){{
    submitGuess();
  }}else if(/^[a-z]$/.test(key)&&state.currentGuess.length<state.wordLength){{
    state.currentGuess+=key; updateCurrentRow();
  }}
}}

async function submitGuess() {{
  const guess=state.currentGuess.toLowerCase(),row=state.guesses.length;
  if(guess.length<state.wordLength){{ showToast(`Need ${{state.wordLength}} letters`); shakeRow(row); return; }}
  if(!isValidWord(guess)){{ showToast("Not in word list"); shakeRow(row); state.invalidGuessCount++; return; }}

  state.guesses.push(guess); state.currentGuess="";
  const result=revealRow(row,guess,true);
  const isWin=result.every(r=>r==="correct"),isLoss=!isWin&&state.guesses.length>=MAX_ATTEMPTS;
  const delay=state.wordLength*340+360;

  const savePayload=()=>{{
    const dur=state.startTime?(Date.now()-state.startTime)/1000:null;
    return {{
      word_length:state.wordLength, answer:state.answer,
      guesses:state.guesses, attempts:state.guesses.length,
      won:isWin, daily_mode:state.isDailyMode,
      game_duration_s:dur,
      invalid_guesses_count:state.invalidGuessCount,
      first_guess:state.guesses[0]||null,
    }};
  }};

  if(isWin){{
    setTimeout(async()=>{{
      bounceRow(row);
      const msgs=["Genius!","Magnificent!","Impressive!","Splendid!","Great!","Phew!"];
      showToast(msgs[Math.min(state.guesses.length-1,5)],2200);
      state.gameOver=true;
      await apiSaveGame(savePayload());
      setTimeout(()=>openStatsModal(),1900);
    }},delay);
  }}else if(isLoss){{
    setTimeout(async()=>{{
      state.gameOver=true;
      showToast(state.answer.toUpperCase(),4000);
      await apiSaveGame(savePayload());
      setTimeout(()=>openStatsModal(true),2400);
    }},delay);
  }}
}}


// ── Game lifecycle ───────────────────────────────────────────────

function startGame(length,daily=false) {{
  const list=WORD_LISTS[String(length)];
  if(!list?.length){{ showToast(`No words for length ${{length}}`); return; }}
  state={{
    wordLength:length,
    answer:daily?getDailyWord(length):getRandomWord(length),
    guesses:[], currentGuess:"", gameOver:false,
    isDailyMode:daily, startTime:Date.now(), invalidGuessCount:0,
  }};
  document.querySelectorAll(".length-btn")
    .forEach(b=>b.classList.toggle("active",parseInt(b.dataset.len)===length));
  document.getElementById("daily-btn").classList.toggle("active",daily);
  renderBoard(); resetKeyboard();
  document.getElementById("answer-reveal").innerHTML="";
  document.getElementById("stats-modal").classList.remove("open");
  if(daily){{
    const d=new Date().toLocaleDateString("en-US",{{month:"short",day:"numeric",year:"numeric"}});
    showToast(`Daily · ${{d}}`,2000);
  }}
}}
const restartGame=()=>startGame(state.wordLength,state.isDailyMode);


// ── Toast ─────────────────────────────────────────────────────────

function showToast(msg,dur=2000) {{
  const el=Object.assign(document.createElement("div"),{{className:"toast",textContent:msg}});
  document.getElementById("toast-container").appendChild(el);
  setTimeout(()=>el.remove(),dur+300);
}}


// ── Stats modal ───────────────────────────────────────────────────

async function openStatsModal(showAnswer=false) {{
  document.getElementById("stats-modal").classList.add("open");
  await loadSummaryTab(showAnswer);
  if(document.getElementById("tab-words").classList.contains("active"))
    await loadWordHistoryTab();
}}

async function loadSummaryTab(showAnswer=false) {{
  const dbEl=document.getElementById("db-status");
  try {{
    const s=await apiGetStats();
    document.getElementById("s-played").textContent    = s.played;
    document.getElementById("s-winpct").textContent    = s.played?s.win_pct+"%":"–";
    document.getElementById("s-streak").textContent    = s.streak;
    document.getElementById("s-maxstreak").textContent = s.max_streak;
    document.getElementById("s-wins").textContent      = s.wins;
    document.getElementById("s-losses").textContent    = s.losses;
    document.getElementById("s-avgdur").textContent    = s.avg_duration?fmtDuration(s.avg_duration):"–";
    document.getElementById("s-opener").textContent    = s.top_opener?s.top_opener.toUpperCase():"–";
    // Count unique words from history (proxy — full count from word_history on words tab)
    const uniq = new Set(s.history.map(g=>g.answer)).size;
    document.getElementById("s-unique").textContent = s.played > 0 ? "≥"+uniq : "–";

    // Distribution
    const distEl=document.getElementById("dist-bars"); distEl.innerHTML="";
    const maxC=Math.max(...s.dist,1);
    s.dist.forEach((count,i)=>{{
      const pct=Math.max(6,Math.round(count/maxC*100));
      const isLast=state.gameOver&&state.guesses.length===(i+1);
      distEl.innerHTML+=`<div class="dist-row"><span class="dist-num">${{i+1}}</span><div class="dist-bar ${{isLast?"active":""}}" style="width:${{pct}}%">${{count>0?count:""}}</div></div>`;
    }});

    // Game log tab
    const tbody=document.getElementById("history-body");
    document.getElementById("games-count").textContent=
      `Showing last ${{s.history.length}} of ${{s.played}} game${{s.played===1?"":"s"}}`;
    tbody.innerHTML="";
    if(!s.history.length){{
      tbody.innerHTML=`<tr><td colspan="10" style="color:var(--text-muted);text-align:center">No games yet</td></tr>`;
    }}else{{
      s.history.forEach(g=>{{
        const dur=g.game_duration_s!=null?fmtDuration(g.game_duration_s):"–";
        tbody.innerHTML+=`<tr>
          <td>${{g.id}}</td>
          <td style="white-space:nowrap">${{fmtDateTime(g.played_at)}}</td>
          <td class="word-cell">${{g.answer.toUpperCase()}}</td>
          <td>${{g.word_length}}</td>
          <td>${{g.won?g.attempts+"/6":"✗/6"}}</td>
          <td class="${{g.won?"badge-win":"badge-loss"}}">${{g.won?"✓ Win":"✗ Loss"}}</td>
          <td>${{g.daily_mode?"☀ Daily":"🎲 Free"}}</td>
          <td>${{dur}}</td>
          <td class="word-cell">${{g.first_guess||"–"}}</td>
          <td>${{g.invalid_guesses_count||0}}</td>
        </tr>`;
      }});
    }}

    dbEl.className="ok";
    dbEl.textContent=`💾 wordle_stats.db · ${{s.played}} game${{s.played===1?"":"s"}} recorded`;
  }}catch(e){{
    dbEl.className="error"; dbEl.textContent="⚠ Could not connect to database";
    console.error(e);
  }}
  if(showAnswer&&state.gameOver)
    document.getElementById("answer-reveal").innerHTML=
      `The word was <strong>${{state.answer.toUpperCase()}}</strong>`;
}}

async function loadWordHistoryTab() {{
  const tbody=document.getElementById("wh-body"),cntEl=document.getElementById("wh-count");
  tbody.innerHTML=`<tr><td colspan="10" style="color:var(--text-muted);text-align:center">Loading…</td></tr>`;
  try {{
    const rows=await apiGetWordHistory(whState.sortCol,whState.sortOrder,whState.lengthFilter);

    // Column sort indicators
    document.querySelectorAll(".data-table th[data-col]").forEach(th=>{{
      th.classList.remove("sort-asc","sort-desc");
      if(th.dataset.col===whState.sortCol)
        th.classList.add(whState.sortOrder==="asc"?"sort-asc":"sort-desc");
    }});

    cntEl.textContent=`${{rows.length}} unique word${{rows.length===1?"":"s"}} encountered`;
    tbody.innerHTML="";
    if(!rows.length){{
      tbody.innerHTML=`<tr><td colspan="10" style="color:var(--text-muted);text-align:center">No word data yet — play some games!</td></tr>`;
      return;
    }}
    rows.forEach(r=>{{
      const winRate=r.times_seen>0?r.times_won/r.times_seen:0;
      const barW=Math.round(winRate*56);
      const bestStr  = r.best_attempts!=null  ? r.best_attempts  : "–";
      const worstStr = r.worst_attempts!=null ? (r.worst_attempts===LOSS_SCORE?"✗":r.worst_attempts) : "–";
      const avgStr   = r.avg_attempts!=null
        ? (r.avg_attempts>=LOSS_SCORE ? `✗ ${{r.avg_attempts.toFixed(1)}}` : r.avg_attempts.toFixed(1))
        : "–";
      tbody.innerHTML+=`<tr>
        <td class="word-cell">${{r.word.toUpperCase()}}</td>
        <td>${{r.word_length}}</td>
        <td>${{r.times_seen}}</td>
        <td style="color:var(--green-tile);font-weight:700">${{r.times_won}}</td>
        <td style="color:#c0392b;font-weight:700">${{r.times_lost}}</td>
        <td>${{bestStr}}</td>
        <td>${{worstStr}}</td>
        <td>${{avgStr}}<span class="bar-mini" style="width:${{barW}}px" title="${{Math.round(winRate*100)}}% win rate"></span></td>
        <td style="white-space:nowrap">${{r.last_seen?fmtDateTime(r.last_seen):"–"}}</td>
        <td class="${{r.last_result==="win"?"badge-win":"badge-loss"}}">${{r.last_result==="win"?"✓ Win":"✗ Loss"}}</td>
      </tr>`;
    }});
  }}catch(e){{
    tbody.innerHTML=`<tr><td colspan="10" style="color:#c0392b;text-align:center">Error loading word history</td></tr>`;
    console.error(e);
  }}
}}


// ── Helpers ───────────────────────────────────────────────────────

function fmtDateTime(iso) {{
  try {{
    const d=new Date(iso);
    const date=d.toLocaleDateString("en-US",{{month:"short",day:"numeric",year:"numeric"}});
    const time=d.toLocaleTimeString("en-US",{{hour:"2-digit",minute:"2-digit",second:"2-digit",hour12:false}});
    return `${{date}} · ${{time}}`;
  }}catch{{ return iso; }}
}}

function fmtDuration(s) {{
  if(s==null)return"–"; s=Math.round(s);
  return s>=60?`${{Math.floor(s/60)}}m ${{s%60}}s`:`${{s}}s`;
}}

const closeStatsModal=()=>document.getElementById("stats-modal").classList.remove("open");


// ── Event listeners ───────────────────────────────────────────────

document.addEventListener("keydown",e=>{{
  if(e.ctrlKey||e.altKey||e.metaKey)return;
  if(e.key==="Enter")handleKey("enter");
  else if(e.key==="Backspace")handleKey("backspace");
  else if(/^[a-zA-Z]$/.test(e.key))handleKey(e.key);
}});

document.getElementById("restart-btn") .addEventListener("click",restartGame);
document.getElementById("modal-restart").addEventListener("click",()=>{{closeStatsModal();restartGame();}});
document.getElementById("stats-btn")   .addEventListener("click",()=>openStatsModal());
document.getElementById("modal-close") .addEventListener("click",closeStatsModal);
document.getElementById("stats-modal") .addEventListener("click",e=>{{if(e.target.id==="stats-modal")closeStatsModal();}});

document.querySelectorAll(".length-btn").forEach(btn=>
  btn.addEventListener("click",()=>startGame(parseInt(btn.dataset.len),false)));
document.getElementById("daily-btn").addEventListener("click",()=>startGame(state.wordLength,true));

// Tabs
document.querySelectorAll(".tab-btn").forEach(btn=>{{
  btn.addEventListener("click",async()=>{{
    document.querySelectorAll(".tab-btn").forEach(b=>b.classList.remove("active"));
    document.querySelectorAll(".tab-panel").forEach(p=>p.classList.remove("active"));
    btn.classList.add("active");
    document.getElementById("tab-"+btn.dataset.tab).classList.add("active");
    if(btn.dataset.tab==="words") await loadWordHistoryTab();
    if(btn.dataset.tab==="games") await loadSummaryTab(false);
  }});
}});

// Sortable word-history column headers
document.querySelectorAll("#wh-table th[data-col]").forEach(th=>{{
  th.addEventListener("click",async()=>{{
    const col=th.dataset.col;
    if(whState.sortCol===col) whState.sortOrder=whState.sortOrder==="desc"?"asc":"desc";
    else{{ whState.sortCol=col; whState.sortOrder="desc"; }}
    document.getElementById("wh-sort-col").value   = whState.sortCol;
    document.getElementById("wh-sort-order").value = whState.sortOrder;
    await loadWordHistoryTab();
  }});
}});

// Word history filter/sort controls
const syncWhState=async()=>{{
  whState.sortCol      = document.getElementById("wh-sort-col").value;
  whState.sortOrder    = document.getElementById("wh-sort-order").value;
  whState.lengthFilter = parseInt(document.getElementById("wh-filter-len").value);
  await loadWordHistoryTab();
}};
["wh-refresh-btn","wh-filter-len","wh-sort-col","wh-sort-order"].forEach(id=>{{
  const ev = id==="wh-refresh-btn"?"click":"change";
  document.getElementById(id).addEventListener(ev, syncWhState);
}});


// ── Boot ──────────────────────────────────────────────────────────

renderKeyboard();
startGame(DEFAULT_LEN, false);
</script>
</body>
</html>"""


# ─────────────────────────────────────────────────────────────────────────────
#  4.  HTTP SERVER
# ─────────────────────────────────────────────────────────────────────────────

HTML_CONTENT: str = ""


class WordleHandler(BaseHTTPRequestHandler):
    def log_message(self, fmt, *args): pass

    def do_GET(self):
        parsed = urlparse(self.path)
        path   = parsed.path
        query  = parse_qs(parsed.query)

        if path in ("/", "/index.html"):
            self._html(HTML_CONTENT.encode())

        elif path == "/api/stats":
            self._json(db_get_stats())

        elif path == "/api/word-history":
            sort_by = query.get("sort",   ["times_seen"])[0]
            order   = query.get("order",  ["desc"])[0]
            length  = int(query.get("length", [0])[0])
            limit   = int(query.get("limit",  [200])[0])
            self._json(db_get_word_history(sort_by, order, length, limit))

        else:
            self._plain(404, b"Not Found")

    def do_POST(self):
        if urlparse(self.path).path == "/api/game":
            n = int(self.headers.get("Content-Length", 0))
            p = json.loads(self.rfile.read(n))
            db_save_game(
                word_length           = p["word_length"],
                answer                = p["answer"],
                guesses               = p["guesses"],
                attempts              = p["attempts"],
                won                   = p["won"],
                daily_mode            = p.get("daily_mode", False),
                game_duration_s       = p.get("game_duration_s"),
                invalid_guesses_count = p.get("invalid_guesses_count", 0),
                first_guess           = p.get("first_guess"),
            )
            self._json({"status": "ok"})
        else:
            self._plain(404, b"Not Found")

    def _html(self, body):  self._send(200, "text/html; charset=utf-8", body)
    def _json(self, data):  self._send(200, "application/json", json.dumps(data).encode())
    def _plain(self, c, b): self._send(c,   "text/plain", b)

    def _send(self, code, ct, body):
        self.send_response(code)
        self.send_header("Content-Type", ct)
        self.send_header("Content-Length", len(body))
        self.end_headers()
        self.wfile.write(body)


# ─────────────────────────────────────────────────────────────────────────────
#  5.  MAIN
# ─────────────────────────────────────────────────────────────────────────────

def main() -> None:
    global HTML_CONTENT

    parser = argparse.ArgumentParser(description="Wordle Game v3")
    parser.add_argument("--length",  type=int, default=5, choices=range(4,9), metavar="N")
    parser.add_argument("--daily",   action="store_true")
    parser.add_argument("--wordlist",default="Wordle.xlsx")
    parser.add_argument("--port",    type=int, default=5000)
    args = parser.parse_args()

    print(f"\n💾  Database  →  {DB_PATH.resolve()}")
    init_db()

    print(f"\n📂  Loading '{args.wordlist}' …")
    word_lists = load_word_lists(args.wordlist)
    print(f"    Lengths: {sorted(word_lists.keys())}\n")

    if args.length not in word_lists:
        sys.exit(f"❌  No words for length {args.length}.")

    HTML_CONTENT = build_html(word_lists, default_length=args.length)

    server = HTTPServer(("127.0.0.1", args.port), WordleHandler)
    t = threading.Thread(target=server.serve_forever, daemon=True)
    t.start()

    url = f"http://127.0.0.1:{args.port}/"
    print(f"🎮  Server  →  {url}")
    print(f"💾  Stats   →  {DB_PATH.resolve()}")
    print("🌐  Opening browser…\n")
    webbrowser.open(url)

    print("    Press Ctrl+C to quit.\n")
    try:
        t.join()
    except KeyboardInterrupt:
        print("\n👋  Stopped.")
        server.shutdown()


if __name__ == "__main__":
    main()
