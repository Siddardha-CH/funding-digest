# Funding Digest

A daily email of startup funding news, with an Excel sheet attached. It runs for free on GitHub Actions every morning at 8:00 IST.

## What it does

1. Reads 12 free RSS feeds, from TechCrunch, Crunchbase News and Fortune to Inc42, YourStory, Entrackr and Economic Times Startups.
2. Keeps stories from the last 48 hours whose headline or summary reads like a funding round: "raises", "Series A", "seed round", "secures ... crore", "led by ... Capital" and similar.
3. Pulls out what it can from each story: company, amount, investors, stated goals, and whether the story mentions hiring or growing the team. Headlines vary, so a blank cell means the story didn't say it plainly. The link has the full story.
4. Emails an HTML digest to you, with the same rows in `funding_digest.xlsx`.

It only collects public news. It does not scrape LinkedIn or guess founders' emails.

## Run it on GitHub Actions

1. Fork this repository.
2. Create a Gmail [app password](https://myaccount.google.com/apppasswords). Your Google account needs 2-step verification for this.
3. In your fork, go to **Settings → Secrets and variables → Actions** and add three secrets:

   | Secret | Value |
   |---|---|
   | `GMAIL_ADDRESS` | the Gmail address that sends the digest |
   | `GMAIL_APP_PASSWORD` | the 16-character app password |
   | `TO_EMAIL` | where the digest goes (can be the same address) |

4. Open the **Actions** tab, choose **Daily Funding Digest** and press **Run workflow** to test it.

The schedule is in `.github/workflows/funding_digest.yml`. GitHub pauses scheduled workflows in a repository with no activity for 60 days; press **Enable workflow** on the Actions tab to turn it back on.

## Run it on your computer

```bash
pip install feedparser openpyxl
export GMAIL_ADDRESS=you@gmail.com
export GMAIL_APP_PASSWORD=your-app-password
export TO_EMAIL=you@gmail.com
python funding_digest.py
```

## Change it

- Sources: the `FEEDS` dictionary at the top of `funding_digest.py`.
- What counts as a funding story: `FUNDING_KEYWORDS`.
- How far back to look: `LOOKBACK_HOURS`.
