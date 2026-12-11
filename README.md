# Elentra Calendar Sync

Your school's Elentra calendar shows up in Outlook as a **read-only** subscription, so you can't delete the sessions you don't need to attend. This tool keeps an **editable copy** of it, called **Elentra - Personalized**, up to date automatically.

- Copies new and changed sessions every 12 hours (180 days ahead).
- **Delete an event from the copy and it stays deleted.** It won't come back on the next sync.
- If Elentra removes or cancels a session, it is removed from your copy.
- Your original Elentra calendar is never changed.

It runs in **your own** free Azure account. Nothing is sent to anyone else, and the person who shared this with you cannot see your calendar.

## Setup (about 10 minutes)

**1. Subscribe to Elentra in Outlook** (you probably already have). You should see a calendar called `Elentra` in Outlook on the web.

**2. Get a free Azure for Students account.** Go to <https://azure.microsoft.com/free/students> and sign in with your school email. No credit card needed.

**3. Open Azure Cloud Shell.** Go to <https://shell.azure.com>, choose **Bash**. If it asks for storage, accept the defaults.

**4. Paste this and press Enter:**

```bash
curl -sL https://raw.githubusercontent.com/grighi/elentra-sync/main/setup.sh | bash
```

It asks two questions (just press Enter to accept the defaults), then shows a code. Open <https://microsoft.com/devicelogin>, enter the code, sign in with your school account, and click **Accept**. When it finishes, open Outlook: the new calendar is there.

## Day to day

Run these in Cloud Shell:

```bash
# Did the last sync work?
curl -sL https://raw.githubusercontent.com/grighi/elentra-sync/main/setup.sh | bash -s -- report

# Sync right now
curl -sL https://raw.githubusercontent.com/grighi/elentra-sync/main/setup.sh | bash -s -- sync

# Syncing stopped (e.g. you changed your password)? Sign in again
curl -sL https://raw.githubusercontent.com/grighi/elentra-sync/main/setup.sh | bash -s -- relogin

# Remove everything this created
curl -sL https://raw.githubusercontent.com/grighi/elentra-sync/main/setup.sh | bash -s -- remove
```

## What permissions does it use? (please read)

During sign-in you give **your own copy** of the tool permission to *read and write your calendars* (Microsoft's `Calendars.ReadWrite`). Microsoft does not offer a permission for a single calendar, so this covers all your calendars, even though the code only touches the two named above. It does **not** cover your email or files.

The sign-in token is stored in a storage account inside **your** Azure subscription. Don't share your Azure login or the contents of that storage account with anyone. To revoke access at any time, run the `remove` command above, or go to <https://myapps.microsoft.com> and remove the app.

You can read all the code in [`function/`](function/) and [`setup.sh`](setup.sh).

## Cost

The function runs twice a day and costs pennies per month. Azure for Students gives you about $100 of credit, and the subscription needs to be renewed after 12 months (the sync stops if it lapses).

## Troubleshooting

- **"No calendar named 'Elentra' was found"**: the script lists your calendars. Re-run and type the exact name of your Elentra subscription.
- **Could not create the app registration**: your school may restrict this. Ask your IT help desk, or the person who shared this.
- **Report says FAILED**: the report includes the last lines of output. Include them when asking for help.
- **No calendar appears after 10 minutes**: run the `report` command above.
- Region errors: set a different one first, e.g. `export ELENTRA_LOCATION=eastus2`, then run the install command again. The script is safe to re-run.
