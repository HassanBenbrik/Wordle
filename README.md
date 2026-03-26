# 🟩 Wordle — Python Edition

A fully-featured Wordle clone with a polished browser UI, built with Python.  
Word lists are stored in an Excel file (`Wordle.xlsx`) and bundled into a
self-contained HTML game by the Python launcher — **no server, no frameworks,
no install beyond two pip packages.**

---

## File Structure

```
wordle_game/
│
├── generate_wordlist.py   # Step 1 – Creates Wordle.xlsx from curated word bank
├── wordle.py              # Step 2 – Reads Excel, builds HTML game, opens browser
├── Wordle.xlsx            # Auto-generated word list (4-to-8-letter words)
├── requirements.txt       # Python dependencies
└── README.md              # This file
```

---

## Quick Start

### 1. Install dependencies

```bash
pip install -r requirements.txt
```

### 2. Generate the word list

```bash
python generate_wordlist.py
```

This creates `Wordle.xlsx` with five sheets named `4`, `5`, `6`, `7`, `8`.  
Each sheet holds curated English words of the corresponding length.

### 3. Launch the game

```bash
python wordle.py                   # default: 5-letter game
python wordle.py --length 6        # start with 6-letter words
python wordle.py --daily           # daily-challenge mode
python wordle.py --length 7 --daily
```

Your browser opens automatically with the game.

---

## Game Features

| Feature | Details |
|---|---|
| Word lengths | 4, 5, 6, 7, 8 letters — switchable mid-session |
| Attempts | 6 per game |
| Guess validation | Words validated against the Excel word list |
| Colour feedback | 🟩 Correct position · 🟨 Wrong position · ⬛ Not in word |
| Duplicate handling | Correct multi-letter scoring algorithm |
| Animations | Tile flip on reveal, bounce on win, shake on invalid |
| Keyboard | On-screen keyboard with live colour updates |
| Physical keyboard | Full keyboard input supported |
| Daily mode | Same word for everyone on the same date |
| Statistics | Wins, streak, best streak, guess distribution |
| Restart | One click, any time |
| Self-contained | Single HTML file, works offline |

---

## CLI Options

```
python wordle.py [OPTIONS]

Options:
  --length N       Starting word length: 4-8  (default: 5)
  --daily          Enable daily-challenge mode
  --wordlist PATH  Path to Excel word list     (default: Wordle.xlsx)
  --output PATH    Output HTML file path       (default: wordle_game.html)
  -h, --help       Show this help message
```

---

## Customising the Word List

Open `generate_wordlist.py` and edit the `WORDS` dictionary.  
Each key is a word length (4–8), and each value is a plain Python list of
strings.  Re-run `generate_wordlist.py` then `wordle.py` to pick up changes.

You can also edit `Wordle.xlsx` directly in Excel or LibreOffice —
the launcher reads whatever words are in column A of each numbered sheet.

---

## How It Works

```
generate_wordlist.py
        │
        │  writes
        ▼
   Wordle.xlsx
   (sheets: 4, 5, 6, 7, 8)
        │
        │  read by
        ▼
    wordle.py
        │
        │  embeds word lists as JSON
        │  generates full HTML + JS game
        │
        ▼
  wordle_game.html  ──►  browser opens automatically
```

The HTML file is 100 % self-contained: it embeds the word lists, all CSS, and
all game logic.  You can share or archive it without any other files.

---

## Requirements

- Python 3.10+
- `openpyxl` ≥ 3.1
- Any modern browser (Chrome, Firefox, Edge, Safari)

---

## License

MIT — free to use, modify, and share.
