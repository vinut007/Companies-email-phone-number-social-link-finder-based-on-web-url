# Company Website Contact Scraper

Reads `CompanyEmail.xlsx` (columns: **Company Name | website | Country**),
visits each company website (homepage + contact/about pages) and extracts
**emails, phone numbers and social links**
(X/Twitter, Facebook, YouTube, LinkedIn, Instagram, TikTok, Weibo, WeChat,
Douyin, Xiaohongshu, Telegram, WhatsApp, Pinterest, Reddit, …).

## Install

```powershell
py -m pip install -r requirements.txt
```

Optional — headless-browser fallback for JS-heavy / bot-blocked sites:

```powershell
py -m playwright install chromium
```

## Run

```powershell
# full run (all companies) -> CompanyEmail_Scraped.xlsx + .csv
py scrape_contacts.py --out CompanyEmail_Scraped.xlsx

# quick test on first 50 rows
py scrape_contacts.py --limit 50 --out test.xlsx

# resume an interrupted run (skips rows already in the CSV)
py scrape_contacts.py --resume --out CompanyEmail_Scraped.xlsx

# a slice of rows
py scrape_contacts.py --start 100 --limit 50 --out part.xlsx

# skip the browser fallback (faster)
py scrape_contacts.py --no-js --out CompanyEmail_Scraped.xlsx
```

## Options

| Flag | Default | Meaning |
|---|---|---|
| `--input` | `CompanyEmail.xlsx` | input Excel file |
| `--out` | `CompanyEmail_Scraped.xlsx` | output Excel file (`.csv` written alongside) |
| `--workers` | `12` | parallel threads |
| `--pages` | `3` | max pages crawled per company |
| `--timeout` | `8.0` | read timeout in seconds (connect capped at 4s) |
| `--max-secs` | `40.0` | hard time cap per company |
| `--js / --no-js` | on | headless-browser fallback when plain HTTP fails |
| `--js-limit` | `3` | max browser renders per company |
| `--renderers` | `2` | browser slots |
| `--guess / --no-guess` | on | probe `/contact`, `/contact-us`, `/about/contact` when nothing found |
| `--start / --limit` | `0 / 0` | skip first N rows / process only N rows |
| `--resume` | off | append to existing CSV, skip already-scraped companies |
| `--save-every` | `25` | refresh the xlsx every N results (`0` = only at the end) |

## Output

- **CSV** — updated **live**: every scraped company is appended and flushed
  immediately, so stopping the program (Ctrl+C) never loses data.
- **XLSX** — `Scraped` sheet (one row per company, social links split into
  columns) + `Flat` sheet (one row per email/phone/social link).
- `Status` column: `OK` | `NO DATA` (reachable, nothing found) |
  `UNREACHABLE` (site blocked/dead) | `NO WEBSITE` | `ERROR: ...`.
