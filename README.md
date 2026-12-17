# phelwick-v3: the outreach engine (Google Apps Script)

**The backend of Phelwick Ops: five small bots plus an orchestrator, running on Google Apps Script with Google Sheets as the database.**

The dashboard that controls it is in [phelwick-ops](https://github.com/ozain612/phelwick-ops).

<!-- TODO: add the pipeline diagram below as an image, or keep the text version -->

## What it does
It takes a lead from "unknown person" to "approved email sent", pausing for a human decision at the important points.

| Bot | Job |
|---|---|
| **Bot 1** | Finds candidates by searching the web and LinkedIn three times a day, rotating its queries |
| **Bot 2** | Enriches and scores each candidate |
| **Bot 3** | Deep research, and finds the email address using several email-finding services |
| **Bot 4** | Drafts two different emails and sends the approved one |
| **Bot 5** | Monitors replies every two hours |

An **orchestrator** runs every five minutes. It promotes the candidates I kept, then does the next step that is needed, in order: score → research → draft.

## Design choices
- **Human in the loop.** Candidates, research and drafts all wait for my approval. The bots prepare, I decide.
- **Google Sheets as the database,** with tabs for candidates, pipeline, confirmed, archive, logs, a blacklist and tokens. Easy to read and fix by hand.
- **Zero servers to maintain.** Time-based triggers run the bots.
- **Safety nets:** a blacklist, duplicate-email warnings, undo, reopen and override actions.
- **No secrets in the code.** API keys live in Apps Script properties, not in the repository.

## Files
- `Google app script/Phelwick v3.json`: the exported Apps Script project (manifest and `Code.gs`)

## Setup
1. Create an Apps Script project and import the code.
2. Set the script properties: the spreadsheet ID and the API keys for the services you use.
3. Run `bootstrapProject` once, then `setupTriggers` to schedule the bots.
4. Deploy as a web app and put its URL into the dashboard's `APPS_SCRIPT_URL`.

## My role
I'm the only developer. I planned the system, then built it over more than five weeks, working with AI tools. It is in use at my company.

## Where to look in the code
<!-- TODO: name the functions you wrote or reworked yourself, e.g. orchestrate() or the scoring in bot2 -->

## License
<!-- TODO: choose a license, or write "All rights reserved" if you prefer -->

*Solo project by Omar Zain Hassan.*
