# CG Verifier

Verifies the `Aggregate CGPA` column of an Excel sheet against official DTU
results published on [resulthubdtu.com](https://www.resulthubdtu.com/DTU/Results/2027).

## How it works

The results site embeds the full student dataset (roll no, name, semester
GPAs, cumulative GPA) as JSON inside the page HTML. The script downloads the
page for each batch year it needs (auto-detected from the roll numbers in
your sheet — e.g. `23/CS/275` → batch 2027), parses every student record,
and compares each row of your sheet against the official value.

## Usage

### Web app (drag & drop)

```bash
python3 app.py          # then open http://127.0.0.1:5000
```

Drag your `.xlsx` onto the page, optionally set a **CGPA cutoff**, click
**Verify CGPA**, review the summary (match / minor / mismatch / below-cutoff /
not-found counts + a scrollable flagged-rows table), then **Download full
verified report** — a copy of your workbook with every original row and column
preserved, color-coded, and the `Verified_Aggregate_CGPA` column added next to
`Aggregate CGPA`.

### CLI

```bash
python3 verify_cgpa.py input.xlsx               # writes input_verified.xlsx
python3 verify_cgpa.py input.xlsx -o out.xlsx   # custom output path
python3 verify_cgpa.py input.xlsx --refresh     # bypass the 24h page cache
python3 verify_cgpa.py input.xlsx --cutoff 7.5  # flag verified CGPA < 7.5 red
```

The input sheet must contain columns named `Roll No` and `Aggregate CGPA`
(any header row within the first 15 rows; other columns are preserved).

### CGPA cutoff

When a cutoff is given, any row whose **verified** (official) CGPA is below it
is forced **red** with status `below_cutoff`. This takes precedence over the
match-based colors, so a student under the bar is always flagged red regardless
of whether their sheet value was correct. Not-found rows stay gray (no verified
value to test).

## Output

A copy of the input with a `Verified_Aggregate_CGPA` column inserted
immediately after `Aggregate CGPA`, and every data row color-coded:

| Color  | Meaning |
|--------|---------|
| Green  | sheet CGPA exactly matches the website |
| Yellow | difference > 0 and < 0.05 (rounding-level discrepancy) |
| Red    | difference ≥ 0.05, sheet CGPA missing/non-numeric, or verified CGPA below the cutoff |
| Gray   | roll number not found on the website (`NOT FOUND`) |

A summary of all flagged rows is printed to the console.

## Notes

- Roll numbers are normalized automatically: `2K23/CS/275`, `23/cs/275`,
  `23-CS-275`, and unpadded `23/CS/75` all work.
- Fetched pages are cached in `.cache/` for 24 hours; use `--refresh`
  to force a refetch.
- `test_input.xlsx` / `test_input_verified.xlsx` are a sample run
  covering all four flag colors.

## Requirements

```bash
pip install -r requirements.txt   # requests, openpyxl
```

## Deployment (Vercel)

Live at **https://cgverifier001.vercel.app**.

The app is fully stateless — `/verify` returns the verified workbook inline as
base64 in the JSON response rather than stashing it server-side for a later
download request. This matters on serverless platforms: consecutive requests
from the same browser can land on different, independent container instances,
so anything held in memory (or written to local disk) between requests would
be invisible to whichever instance handles the next one. `verify_cgpa.py`'s
page cache follows the same rule — it writes to `/tmp` (the only writable path
in a Vercel function) and fails silently if that's not writable, rather than
crashing the request.

`GET /ping` is a zero-dependency health/warm-up endpoint (no file I/O, no
network call) — cheap to hit on a schedule to reduce cold-start latency.
`vercel.json` schedules a Vercel Cron hit once a day (`0 0 * * *`); Vercel's
**Hobby plan rejects any cron schedule that runs more than once per day**
(confirmed: a `*/10 * * * *` schedule failed the build with
`cron_jobs_limits_reached`), so that's the most frequent built-in option
available without upgrading to Pro. Once-a-day pinging won't meaningfully
prevent cold starts by itself — for that, point an external scheduler (e.g.
[cron-job.org](https://cron-job.org), UptimeRobot, or a scheduled GitHub
Action) at `/ping` every 5–10 minutes instead.
