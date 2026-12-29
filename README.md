# ABQ flight weather

Downloads public weather records for Albuquerque-area airports and publishes a password-protected web page. It updates itself every Saturday.

The flight times, minimums and results are not in this repository. They exist only in the encrypted page.

## Setup

1. **Settings > Secrets and variables > Actions > New repository secret.** Add two:
   - `SITE_PASSWORD`: a password you make up, at least 14 characters.
   - `FLIGHT_SETTINGS`: the settings, written like the example below.
2. **Settings > Pages:** set **Source** to **GitHub Actions**.
3. **Actions > Update flight weather > Run workflow.** The first run downloads every year since 2011.

Example settings (sample values):

    morning = 9:00-11:00
    morning extra minutes = 0, 0
    afternoon = 13:00-15:00
    afternoon extra minutes = 0, 0
    night minutes after sunset = 60
    night hours = 2
    night extra minutes = 0, 0
    ceiling = 1000
    visibility = 3
    highest altitude = 18000

"Extra minutes" are how long before takeoff and after landing to check the weather.

## Changing things later

- **Password or settings:** edit the secret, then run the workflow. GitHub never shows a saved secret, so keep your own copy of the settings.
- **If updates stop:** open the Actions tab and click **Enable workflow** if it is offered, then run it.
- **Do not upload cancellation records or finished workbooks here.** Everything in this repository is public.
