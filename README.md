# Bank credit monitor

Which sectors are driving bank credit growth in India?

`pipeline.py` reads RBI's monthly "Sectoral Deployment of Bank Credit" release, downloads new
Excel files, checks them and writes three tables. GitHub Actions runs it daily.

## Run it
1. Create a **public** GitHub repository and upload these files, including `.github/`.
2. Open the Actions tab, choose "Update RBI credit data" and press "Run workflow".
3. A green tick means the tables in `data/` are current. A red cross means a download or check failed; open the log.

On your own computer: `pip install -r requirements.txt`, then `python pipeline.py`.

## Outputs
| File | Contents |
|---|---|
| data/credit_long.csv | Credit outstanding by sector and date, in Rs crore |
| data/contributions.csv | Growth and contribution of the four main sectors, per release |
| data/revisions.csv | Figures that differ between the earliest and latest file loaded |

## Reading the numbers
- Contributions add up to growth in the sector return (about 95% of non-food credit), which differs from RBI's headline non-food figure from a different return.
- Growth from December 2025 compares month-end data with the older fortnight dates a year earlier.
- Rows coded `memo` (priority sector) overlap the other rows. Do not add them in.
- Contribution shows where credit grew, not why.

## Limits
- Releases for January to March 2026 are listed by hand in the script; RBI's listing page shows only recent ones.
- If RBI changes its page or file layout, the run fails and needs a fix.
