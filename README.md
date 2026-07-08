# WNBA Player vs. Defense — Info Sheet Pipeline

A reproducible Python pipeline that turns a WNBA player's game log into an
**analysis-ready info sheet**: every game joined to the **defense faced that
night** (opponent Defensive Rating, league rank, and tier), plus a summary of
how the player performs **against tough vs. soft defenses**.

Built as a working sample for a sports-analytics client who wanted *"an info
sheet on what players have been doing compared to the defenses they're facing,
and what the defense has allowed."* This is that, end to end.

---

## Headline the sheet surfaces

**A'ja Wilson (Las Vegas Aces, 2024 regular season, 38 games)**

- **26.9 PPG / 11.9 RPG / 2.3 APG** on the season
- but **25.2 PPG vs. top-6 defenses** and **28.0 PPG vs. softer defenses**

That gap is exactly the opponent-matchup signal a prop model or betting sheet
needs — and it's computed straight from the game log, not eyeballed.

---

## What it does (pipeline stages)

```
parse  ->  validate  ->  enrich  ->  summarize  ->  export
```

1. **Parse** — reads the raw game log into a typed table; re-derives shooting
   percentages from makes/attempts (never trusts a pre-computed column).
2. **Validate (QC)** — asserts 38 games, unique game dates, and no null core
   stats before anything downstream runs. Bad input fails loudly.
3. **Enrich** — joins each game to the **opponent's 2024 Defensive Rating**,
   ranks all 12 teams, and tags each matchup as
   `Elite / Tough / Average / Soft`.
4. **Summarize** — season averages + a split of the player's production
   **vs. tough (top-6) defenses vs. softer defenses**, plus home/away.
5. **Export** — a formatted, color-coded Excel workbook **and** a clean flat CSV.

Re-running is **idempotent**: same input → same output, no duplicates.

---

## Output

**`AjaWilson_2024_InfoSheet.xlsx`** — the deliverable, with four sheets:

| Sheet | What's in it |
|---|---|
| **Game Log** | Every game + the defense faced (opponent DRtg, rank 1–12, color-coded tier) |
| **Summary** | Season averages + tough-vs-soft-defense split + home/away |
| **Opponent Defense** | All 12 teams' 2024 Defensive Ratings, ranked |
| **README** | Method & source, in-workbook |

**`wnba_ajawilson_2024_gamelog.csv`** — the clean flat file for downstream use.

---

## Run it

```bash
pip install -r requirements.txt
python build_infosheet.py
# -> writes AjaWilson_2024_InfoSheet.xlsx and wnba_ajawilson_2024_gamelog.csv
# -> prints: QC OK: 38 games, PPG 26.9, RPG 11.9, APG 2.3. PPG vs tough D 25.2 vs softer D 28.0.
```

Point the same pipeline at another player/season and it produces the same
clean sheet — the structure (parse → validate → enrich → summarize → export)
is the reusable part.

---

## Data & method

Data from Basketball-Reference (player game log + 2024 team Defensive Ratings).
Percentages are re-derived from makes/attempts; a QC step asserts game count,
unique dates, and no nulls.

Built the way I build every deliverable: **AI does the heavy lifting, every
number is verified against the source.** This is a sample on a public dataset
to show format and quality before a client commits.

_By Jigon — Data & AI-Automation Engineer._
