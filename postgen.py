"""
Social Post Generator — Full Edition
--------------------------------------
CLI tool that generates platform-specific social media captions
from a URL, topic, or file using the Anthropic API.

Usage:
    python postgen.py "https://example.com/article"
    python postgen.py "5 tips for nonprofit email marketing"
    python postgen.py --file brief.txt
    python postgen.py --batch urls.csv
    python postgen.py "product launch" --platforms instagram linkedin --variations 3
    python postgen.py "client spotlight" --schedule --output calendar.xlsx
    python postgen.py "topic" --interactive

Setup:
    Set your Anthropic API key:
        Windows:   set ANTHROPIC_API_KEY=your_key_here
        Mac/Linux: export ANTHROPIC_API_KEY=your_key_here
"""

import argparse
import os
import sys
import json
import re
from datetime import datetime, timedelta
from pathlib import Path

import anthropic
import requests
from bs4 import BeautifulSoup
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

try:
    import pyperclip
    CLIPBOARD_AVAILABLE = True
except Exception:
    CLIPBOARD_AVAILABLE = False

# ─── CONFIG ───────────────────────────────────────────────────────────────────

HISTORY_FILE = Path.home() / ".postgen_history.json"

PLATFORMS = {
    "instagram": {
        "name": "Instagram",
        "max_chars": 2200,
        "notes": "Engaging, visual storytelling tone. Use 5-10 relevant hashtags at the end. Include a call to action. Use line breaks for readability.",
    },
    "linkedin": {
        "name": "LinkedIn",
        "max_chars": 3000,
        "notes": "Professional but personable tone. Lead with a hook. Share an insight or lesson. Use 3-5 hashtags max. End with a question to drive comments.",
    },
    "twitter": {
        "name": "Twitter/X",
        "max_chars": 280,
        "notes": "Punchy and concise. Max 280 characters. One clear idea. 1-2 hashtags optional.",
    },
}


# ─── INPUT HANDLERS ───────────────────────────────────────────────────────────

def is_url(text: str) -> bool:
    return bool(re.match(r"https?://", text.strip()))


def fetch_url_content(url: str) -> str:
    """Fetch and extract readable text from a URL."""
    print(f"  🌐 Fetching {url}...")
    try:
        headers = {"User-Agent": "Mozilla/5.0 (compatible; PostGen/1.0)"}
        res = requests.get(url, headers=headers, timeout=10)
        res.raise_for_status()
        soup = BeautifulSoup(res.text, "html.parser")
        for tag in soup(["script", "style", "nav", "footer", "header", "aside"]):
            tag.decompose()
        title = soup.find("title")
        title_text = title.get_text(strip=True) if title else ""
        main = soup.find("article") or soup.find("main") or soup.find("body")
        body_text = main.get_text(separator=" ", strip=True) if main else ""
        combined = f"Title: {title_text}\n\n{body_text}"
        return combined[:5000]
    except requests.RequestException as e:
        print(f"  ⚠️  Could not fetch URL: {e}")
        return f"URL: {url}"


def load_file_content(filepath: str) -> str:
    """Load content from a .txt or .md file."""
    path = Path(filepath)
    if not path.exists():
        print(f"❌ File not found: {filepath}")
        sys.exit(1)
    print(f"  📄 Loading file: {filepath}")
    return path.read_text(encoding="utf-8")[:5000]


def load_batch_urls(csv_path: str) -> list:
    """Load a list of URLs from a CSV file (one per line, or first column)."""
    import csv
    path = Path(csv_path)
    if not path.exists():
        print(f"❌ Batch file not found: {csv_path}")
        sys.exit(1)
    urls = []
    with open(path, "r", encoding="utf-8") as f:
        reader = csv.reader(f)
        for row in reader:
            if row and row[0].strip().startswith("http"):
                urls.append(row[0].strip())
    print(f"  📋 Loaded {len(urls)} URLs from {csv_path}")
    return urls


def resolve_input(args) -> tuple:
    """
    Auto-detect input type and return (content, source, link_to_include).
    Handles: --file, --batch, URL, or plain topic.
    """
    if args.file:
        content = load_file_content(args.file)
        return content, args.file, None

    if hasattr(args, "input") and args.input:
        text = args.input
        if is_url(text):
            content = fetch_url_content(text)
            link = text if args.include_url else None
            return content, text, link
        else:
            return text, text, None

    return None, None, None


# ─── SUMMARIZER ───────────────────────────────────────────────────────────────

def summarize_content(client, content: str) -> str:
    """Summarize long content before generating posts — improves output quality."""
    print("  🧠 Summarizing content...")
    message = client.messages.create(
        model="claude-sonnet-4-6",
        max_tokens=512,
        messages=[{
            "role": "user",
            "content": f"Summarize the following content in 3-5 sentences, focusing on the key message, main points, and any notable stats or takeaways. Be concise.\n\n{content}"
        }]
    )
    summary = message.content[0].text.strip()
    print(f"  ✅ Summary: {summary[:100]}...")
    return summary


# ─── GENERATION ───────────────────────────────────────────────────────────────

def build_prompt(content: str, platform: dict, tone: str, variations: int, include_url: str = None) -> str:
    url_instruction = f"\nInclude this link naturally in the post: {include_url}" if include_url else ""
    variation_instruction = (
        f"\nGenerate {variations} distinct variations of this post, separated by '---VARIATION---'."
        if variations > 1 else ""
    )
    return f"""You are a social media copywriter for a digital marketer who works with nonprofits and small businesses.

Generate a {platform['name']} post based on the following content:

---
{content}
---

Platform guidelines:
- {platform['notes']}
- Max length: {platform['max_chars']} characters
- Tone: {tone}
{url_instruction}
{variation_instruction}

Return ONLY the post text — no labels, no explanations, no quotes around it."""


def parse_variations(raw: str, separator: str = "---VARIATION---") -> list:
    parts = [p.strip() for p in raw.split(separator) if p.strip()]
    return parts if parts else [raw.strip()]


def generate_posts(client, content: str, platforms: list, tone: str, variations: int, include_url: str = None) -> dict:
    results = {}
    for platform_key in platforms:
        platform = PLATFORMS[platform_key]
        print(f"  ✍️  Generating {platform['name']} post(s)...")
        prompt = build_prompt(content, platform, tone, variations, include_url)
        message = client.messages.create(
            model="claude-sonnet-4-6",
            max_tokens=1024 * variations,
            messages=[{"role": "user", "content": prompt}],
        )
        raw = message.content[0].text.strip()
        posts = parse_variations(raw) if variations > 1 else [raw]
        results[platform_key] = {
            "platform": platform["name"],
            "posts": posts,
            "max_chars": platform["max_chars"],
        }
    return results


# ─── INTERACTIVE MODE ─────────────────────────────────────────────────────────

def interactive_mode(client, results: dict, tone: str):
    """After generation, let user regenerate individual platforms."""
    print("\n── Interactive Mode ──")
    print("Commands: (r)egenerate <platform>, (c)opy <platform> <variation#>, (d)one")

    while True:
        try:
            cmd = input("\n> ").strip().lower()
        except (KeyboardInterrupt, EOFError):
            break

        if cmd in ("d", "done", "q", "quit"):
            break

        elif cmd.startswith("r ") or cmd.startswith("regen "):
            parts = cmd.split()
            platform_key = parts[1] if len(parts) > 1 else None
            if platform_key not in PLATFORMS:
                print(f"  Unknown platform. Choose from: {', '.join(PLATFORMS.keys())}")
                continue
            source_content = results.get("_content", "")
            new_results = generate_posts(client, source_content, [platform_key], tone, len(results[platform_key]["posts"]))
            results[platform_key] = new_results[platform_key]
            print_platform_results(platform_key, results[platform_key])

        elif cmd.startswith("c ") or cmd.startswith("copy "):
            parts = cmd.split()
            if len(parts) < 2:
                print("  Usage: copy <platform> [variation#]")
                continue
            platform_key = parts[1]
            var_index = int(parts[2]) - 1 if len(parts) > 2 else 0
            if platform_key not in results:
                print(f"  Unknown platform.")
                continue
            posts = results[platform_key]["posts"]
            if var_index >= len(posts):
                var_index = 0
            copy_to_clipboard(posts[var_index], results[platform_key]["platform"])

        else:
            print("  Commands: (r)egenerate <platform>  |  (c)opy <platform> [#]  |  (d)one")


# ─── OUTPUT ───────────────────────────────────────────────────────────────────

def print_platform_results(key: str, data: dict):
    for i, post in enumerate(data["posts"], 1):
        char_count = len(post)
        over = " ⚠️ OVER LIMIT" if char_count > data["max_chars"] else ""
        label = f"Variation {i}" if len(data["posts"]) > 1 else ""
        header = f"── {data['platform']} {label} ({char_count}/{data['max_chars']} chars){over} ──"
        print(f"\n{header}\n")
        print(post)


def print_results(results: dict):
    print("\n" + "=" * 60)
    print("  GENERATED SOCIAL MEDIA POSTS")
    print("=" * 60)
    for key, data in results.items():
        if key.startswith("_"):
            continue
        print_platform_results(key, data)
    print()


def copy_to_clipboard(text: str, label: str = ""):
    if not CLIPBOARD_AVAILABLE:
        print("  ⚠️  Clipboard not available in this environment.")
        return
    try:
        pyperclip.copy(text)
        print(f"  📋 {label} post copied to clipboard.")
    except Exception as e:
        print(f"  ⚠️  Clipboard copy failed: {e}")


def save_excel(results: dict, output_file: str, source: str, schedule: bool):
    """Export posts to a formatted Excel file."""
    wb = Workbook()
    wb.remove(wb.active)  # remove default sheet

    header_fill = PatternFill(start_color="365349", end_color="365349", fill_type="solid")
    header_font = Font(bold=True, color="FFFFFF")
    thin_border = Border(
        bottom=Side(style="thin", color="CCCCCC")
    )

    def style_header(ws, cols):
        for col in range(1, cols + 1):
            cell = ws.cell(row=1, column=col)
            cell.fill = header_fill
            cell.font = header_font
            cell.alignment = Alignment(horizontal="center")

    # Schedule sheet
    if schedule:
        ws_cal = wb.create_sheet("Content Calendar")
        headers = ["Date", "Platform", "Variation", "Post", "Char Count", "Status"]
        for c, h in enumerate(headers, 1):
            ws_cal.cell(row=1, column=c, value=h)
        style_header(ws_cal, len(headers))

        row = 2
        base_date = datetime.now()
        day_offset = 0
        for key, data in results.items():
            if key.startswith("_"):
                continue
            for i, post in enumerate(data["posts"]):
                post_date = (base_date + timedelta(days=day_offset)).strftime("%Y-%m-%d")
                ws_cal.cell(row=row, column=1, value=post_date)
                ws_cal.cell(row=row, column=2, value=data["platform"])
                ws_cal.cell(row=row, column=3, value=f"V{i+1}")
                ws_cal.cell(row=row, column=4, value=post)
                ws_cal.cell(row=row, column=5, value=len(post))
                ws_cal.cell(row=row, column=6, value="Draft")
                for col in range(1, 7):
                    ws_cal.cell(row=row, column=col).border = thin_border
                row += 1
                day_offset += 2

        ws_cal.column_dimensions["A"].width = 14
        ws_cal.column_dimensions["B"].width = 14
        ws_cal.column_dimensions["C"].width = 10
        ws_cal.column_dimensions["D"].width = 60
        ws_cal.column_dimensions["E"].width = 12
        ws_cal.column_dimensions["F"].width = 12
        ws_cal.row_dimensions[1].height = 20

    # Per-platform sheets
    for key, data in results.items():
        if key.startswith("_"):
            continue
        ws = wb.create_sheet(data["platform"])
        ws.cell(row=1, column=1, value="Variation")
        ws.cell(row=1, column=2, value="Post")
        ws.cell(row=1, column=3, value="Chars")
        ws.cell(row=1, column=4, value="Over Limit?")
        style_header(ws, 4)

        for i, post in enumerate(data["posts"], 1):
            char_count = len(post)
            over = "Yes" if char_count > data["max_chars"] else "No"
            ws.cell(row=i+1, column=1, value=f"V{i}")
            ws.cell(row=i+1, column=2, value=post)
            ws.cell(row=i+1, column=3, value=char_count)
            ws.cell(row=i+1, column=4, value=over)
            ws.cell(row=i+1, column=2).alignment = Alignment(wrap_text=True)
            ws.row_dimensions[i+1].height = 80

        ws.column_dimensions["A"].width = 10
        ws.column_dimensions["B"].width = 70
        ws.column_dimensions["C"].width = 10
        ws.column_dimensions["D"].width = 12

    # Meta sheet
    ws_meta = wb.create_sheet("Info")
    ws_meta["A1"] = "Field"
    ws_meta["B1"] = "Value"
    style_header(ws_meta, 2)
    meta = [
        ("Source", source),
        ("Generated", datetime.now().strftime("%Y-%m-%d %H:%M")),
        ("Platforms", ", ".join(k for k in results if not k.startswith("_"))),
        ("Variations", str(len(next(v["posts"] for k, v in results.items() if not k.startswith("_"))))),
    ]
    for i, (field, value) in enumerate(meta, 2):
        ws_meta.cell(row=i, column=1, value=field)
        ws_meta.cell(row=i, column=2, value=value)
    ws_meta.column_dimensions["A"].width = 16
    ws_meta.column_dimensions["B"].width = 50

    output = output_file if output_file.endswith(".xlsx") else output_file + ".xlsx"
    wb.save(output)
    print(f"  ✅ Excel report saved: {output}")
    return output


# ─── HISTORY ──────────────────────────────────────────────────────────────────

def load_history() -> list:
    if HISTORY_FILE.exists():
        with open(HISTORY_FILE, "r") as f:
            return json.load(f)
    return []


def save_to_history(source: str, results: dict, tone: str):
    history = load_history()
    entry = {
        "timestamp": datetime.now().isoformat(),
        "source": source,
        "tone": tone,
        "platforms": {
            k: v["posts"] for k, v in results.items() if not k.startswith("_")
        }
    }
    history.insert(0, entry)
    history = history[:50]  # keep last 50
    with open(HISTORY_FILE, "w") as f:
        json.dump(history, f, indent=2)
    print(f"  💾 Saved to history ({len(history)} entries total)")


def show_history(n: int = 5):
    history = load_history()
    if not history:
        print("No history found.")
        return
    print(f"\n── Last {min(n, len(history))} generations ──\n")
    for entry in history[:n]:
        ts = entry["timestamp"][:16].replace("T", " ")
        platforms = ", ".join(entry["platforms"].keys())
        source = entry["source"][:60] + "..." if len(entry["source"]) > 60 else entry["source"]
        print(f"  {ts}  [{platforms}]  {source}")
    print()


# ─── MAIN ─────────────────────────────────────────────────────────────────────

def main():
    parser = argparse.ArgumentParser(
        description="Generate platform-specific social media posts from a URL, topic, or file.",
        formatter_class=argparse.RawDescriptionHelpFormatter,
        epilog="""
Examples:
  python postgen.py "https://example.com/article"
  python postgen.py "5 tips for nonprofit email marketing"
  python postgen.py --file brief.txt
  python postgen.py --batch urls.csv
  python postgen.py "product launch" --platforms instagram linkedin --variations 3
  python postgen.py "client spotlight" --schedule --output calendar.xlsx
  python postgen.py "topic" --interactive
  python postgen.py --history
        """
    )

    parser.add_argument("input", nargs="?", help="URL or topic (auto-detected)")
    parser.add_argument("--file", type=str, help="Path to a .txt or .md file")
    parser.add_argument("--batch", type=str, help="CSV file with URLs to process in bulk")
    parser.add_argument("--platforms", nargs="+", choices=["instagram", "linkedin", "twitter"],
                        default=["instagram", "linkedin", "twitter"])
    parser.add_argument("--tone", type=str, default="conversational and encouraging")
    parser.add_argument("--variations", type=int, default=1, help="Number of post variations per platform")
    parser.add_argument("--output", type=str, default=None, help="Output Excel filename")
    parser.add_argument("--schedule", action="store_true", help="Add a content calendar sheet to Excel export")
    parser.add_argument("--include-url", action="store_true", help="Include source URL in posts")
    parser.add_argument("--interactive", action="store_true", help="Enter interactive mode after generation")
    parser.add_argument("--copy", type=str, choices=["instagram", "linkedin", "twitter"],
                        help="Auto-copy first variation of this platform to clipboard")
    parser.add_argument("--history", action="store_true", help="Show recent generation history")
    parser.add_argument("--summarize", action="store_true",
                        help="Summarize scraped content before generating (better quality for long articles)")

    args = parser.parse_args()

    # History view — no API needed
    if args.history:
        show_history()
        return

    # Validate input
    if not args.input and not args.file and not args.batch:
        parser.print_help()
        sys.exit(1)

    # Check API key
    if not os.environ.get("ANTHROPIC_API_KEY"):
        print("❌ ANTHROPIC_API_KEY environment variable not set.")
        sys.exit(1)

    client = anthropic.Anthropic(api_key=os.environ.get("ANTHROPIC_API_KEY"))

    print("\n🚀 Social Post Generator")
    print("-" * 40)

    # ── Batch mode ────────────────────────────────────────────────────────────
    if args.batch:
        urls = load_batch_urls(args.batch)
        all_results = []

        for i, url in enumerate(urls, 1):
            print(f"\n[{i}/{len(urls)}] Processing: {url}")
            content = fetch_url_content(url)
            if args.summarize:
                content = summarize_content(client, content)
            link = url if args.include_url else None
            results = generate_posts(client, content, args.platforms, args.tone, args.variations, link)
            results["_content"] = content
            results["_source"] = url
            all_results.append((url, results))
            print_results(results)
            save_to_history(url, results, args.tone)

        if args.output:
            # Merge all results into one Excel with a sheet per URL
            wb = Workbook()
            wb.remove(wb.active)
            for url, results in all_results:
                short_name = url.split("/")[-1][:20] or "post"
                for key, data in results.items():
                    if key.startswith("_"):
                        continue
                    ws = wb.create_sheet(f"{short_name[:10]}-{data['platform'][:3]}")
                    ws.cell(row=1, column=1, value="Post")
                    ws.cell(row=1, column=2, value="Chars")
                    for i, post in enumerate(data["posts"], 2):
                        ws.cell(row=i, column=1, value=post)
                        ws.cell(row=i, column=2, value=len(post))
            out = args.output if args.output.endswith(".xlsx") else args.output + ".xlsx"
            wb.save(out)
            print(f"\n✅ Batch Excel saved: {out}")
        return

    # ── Single mode ───────────────────────────────────────────────────────────
    content, source, link = resolve_input(args)

    if not content:
        print("❌ No content to process.")
        sys.exit(1)

    if args.summarize or (args.input and is_url(args.input)):
        content = summarize_content(client, content)

    print(f"  🎯 Platforms: {', '.join(args.platforms)}")
    print(f"  🎨 Tone: {args.tone}")
    if args.variations > 1:
        print(f"  🔁 Variations: {args.variations}")

    results = generate_posts(client, content, args.platforms, args.tone, args.variations, link)
    results["_content"] = content
    results["_source"] = source

    print_results(results)
    save_to_history(source, results, args.tone)

    # Auto-copy
    if args.copy and args.copy in results:
        copy_to_clipboard(results[args.copy]["posts"][0], results[args.copy]["platform"])

    # Excel export
    if args.output:
        save_excel(results, args.output, source, args.schedule)

    # Interactive mode
    if args.interactive:
        interactive_mode(client, results, args.tone)


if __name__ == "__main__":
    main()
