# ABQ flight weather history

Builds `ABQ_flight_weather_history.xlsx`: weather for every scheduled flight window since January 2011 at ABQ, Double Eagle (AEG) and Belen.

## Set it up on GitHub

1. Create a new repository. Choose **Private**, because the settings describe a real flying schedule.
2. Choose **Add file > Upload files** and add `abq_flight_weather.py` and `README.md`.
3. Choose **Add file > Create new file**. Name it exactly `.github/workflows/update.yml`, paste in the contents of `update.yml`, and commit.
4. Open the **Actions** tab, choose **Update flight weather history**, then **Run workflow**. Leave it on **Backfill (watch year by year)** and click the green button.
5. When it finishes, the workbook is on the repository's main page. Open it and download.

## The web page

`dashboard.html` is a web page with charts, month-by-month tables and a day lookup. GitHub shows its code instead of the page, so open the file there, click **Download raw file**, then double-click the download. It works offline, has download buttons, and can be emailed.

### Optional: a live web address

**The live page is public. Anyone with the address can see the flight times and minimums, even if the repository is private.** Actual cancellations are never included. GitHub offers this for private repositories only on a paid plan such as Pro.

1. **Settings > Pages**: set **Source** to **GitHub Actions**.
2. **Settings > Secrets and variables > Actions > Variables**: add a repository variable named `PUBLISH_SITE` with the value `yes`.
3. Run the workflow. The address is shown on **Settings > Pages**. It updates after every run.

## Watching the backfill

- **Progress page:** open `PROGRESS.md` in the repository and refresh it. Each year is added when it finishes, newest first, with its coverage, highest gust and flights below minimums.
- **Live log:** on the **Actions** tab, click the running job, then **update**, then **Download weather and build the workbook**. Each download appears as it happens.

The workbook is built once, after the last year. If a run stops early, run it again and it skips the years already saved.

| Option | What it does |
|---|---|
| Backfill (watch year by year) | Downloads anything missing and saves each year as it finishes |
| Update (current year only) | Refreshes the current year and rebuilds the workbook. Any missing year is also downloaded |
| First year of history | Set 2017 for about 10 years, for example. The workbook starts from that year |
| Download saved years again | Only needed if a saved year looks wrong |

The weekly update and outcome uploads always use 2011 as the first year. To change that, edit `'2011'` in `update.yml`.

The first run makes about 200 downloads. After that it updates itself every Saturday and only fetches the current year. If the last step fails with a permission error, go to **Settings > Actions > General > Workflow permissions** and choose **Read and write permissions**.

## Or run it on a computer

Needs Python 3.9 or newer.

    pip install xlsxwriter openpyxl tzdata
    python abq_flight_weather.py

For a quick trial first, add `--start 2025-01-01 --end 2025-03-31`.

## Using the workbook

| Tab | What it shows |
|---|---|
| Flights | One row per flight: below minimums or not, weather pattern, conditions, a blank Outcome column, and a link to its surface chart |
| Minimums | The unit's weather minimums. Change a yellow cell and every tab recalculates |
| By month | Typical weather each month, and the actual weather cancel rate once outcomes are entered |
| By pattern | Conditions and cancel rate under cold fronts, troughs, high pressure and so on |
| Cutoffs | How many flights each cutoff would affect, and suggested cutoffs once outcomes are uploaded |
| Coverage | How complete each station's record is |
| Notes | Definitions, assumptions and sources |

`FINDINGS.md` is a short written review of the same data. It appears in the repository after each run and opens as a page on GitHub.

## Adding real cancellations

1. In a copy of the workbook, choose **Flew**, **Weather cancel** or **Other cancel** in the yellow Outcome column. Leave it blank for flights that were never scheduled.
2. Save the copy as `outcomes.xlsx` and upload it to the main page of the repository.
3. The workflow runs by itself. The entries carry into the new workbook, and `FINDINGS.md` and the Cutoffs tab gain suggested cutoffs.

It needs at least 20 weather cancels and 20 flown flights, counted separately for day and night. Check that the unit is comfortable with its cancellation record being stored on GitHub before uploading it.

Flight days, times, minimums and the start date are in the `SETTINGS` section at the top of the script. 