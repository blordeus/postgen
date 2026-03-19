# postgen

A CLI tool that generates platform-specific social media posts from a URL, topic, or file — powered by the Anthropic Claude API.

Built for digital marketers who want AI-assisted content creation without leaving the terminal.

---

## Features

- **Auto-detects input** — pass a URL or a topic, no flags needed
- **3 platforms** — generates tailored posts for Instagram, LinkedIn, and Twitter/X
- **Multiple variations** — generate 2-3 drafts per platform to pick the best
- **Batch mode** — process a list of URLs from a CSV file
- **File input** — pass a `.txt` or `.md` brief directly
- **Smart summarizer** — summarizes long articles before generating for better output quality
- **Excel export** — styled report with one sheet per platform
- **Content calendar** — `--schedule` flag exports a dated posting schedule
- **Clipboard copy** — copy any post directly to clipboard
- **Interactive mode** — regenerate or copy individual platforms after seeing results
- **History log** — every generation is saved locally for reference

---

## Setup

**1. Clone the repo**
```bash
git clone https://github.com/blordeus/postgen.git
cd postgen
```

**2. Install dependencies**
```bash
pip install -r requirements.txt
```

**3. Set your Anthropic API key**
```bash
# Windows
set ANTHROPIC_API_KEY=your_key_here

# Mac/Linux
export ANTHROPIC_API_KEY=your_key_here
```

Get a key at [console.anthropic.com](https://console.anthropic.com).

---

## Usage

```bash
# From a URL (auto-detected)
python postgen.py "https://yourblog.com/article"

# From a topic
python postgen.py "5 tips for nonprofit email marketing"

# From a file
python postgen.py --file brief.txt

# Specific platforms only
python postgen.py "product launch" --platforms instagram linkedin

# Multiple variations per platform
python postgen.py "client spotlight" --variations 3

# Summarize long articles before generating (recommended for URLs)
python postgen.py "https://longarticle.com" --summarize

# Export to Excel
python postgen.py "topic" --output posts.xlsx

# Export with a content calendar sheet
python postgen.py "topic" --schedule --output calendar.xlsx

# Copy a platform's post to clipboard
python postgen.py "topic" --copy instagram

# Interactive mode — regenerate or copy after seeing results
python postgen.py "topic" --interactive

# Batch mode — one URL per line in a CSV
python postgen.py --batch urls.csv --output batch.xlsx

# View generation history
python postgen.py --history
```

---

## Output

Each run prints results to the terminal and optionally exports to Excel. Generated posts are also saved to a local history file at `~/.postgen_history.json`.

### Excel report includes:
- One sheet per platform with all variations
- Character count and limit warnings
- Content calendar sheet (when using `--schedule`)
- Metadata sheet with source, date, and settings

---

## Platform Guidelines

| Platform | Max Chars | Style |
|----------|-----------|-------|
| Instagram | 2,200 | Visual storytelling, 5–10 hashtags |
| LinkedIn | 3,000 | Professional hook, 3–5 hashtags, end with a question |
| Twitter/X | 280 | Punchy, one idea, 1–2 hashtags |

---

## Project Structure

```
postgen/
├── postgen.py        ← main script
├── requirements.txt
├── .gitignore
└── README.md
```

---

## Tech Stack

- [Anthropic Python SDK](https://github.com/anthropic-ai/anthropic-sdk-python)
- [BeautifulSoup4](https://www.crummy.com/software/BeautifulSoup/) — URL content extraction
- [openpyxl](https://openpyxl.readthedocs.io/) — Excel export
- [pyperclip](https://github.com/asweigart/pyperclip) — clipboard support
- Python standard library: `argparse`, `json`, `pathlib`, `re`

---

## License

MIT
