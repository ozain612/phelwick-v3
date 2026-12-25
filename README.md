# phelwick-v3: the outreach engine

**Five small bots and an orchestrator that take a lead from "unknown person" to "approved email sent". Runs on Google Apps Script with Google Sheets as the database.**

The dashboard that controls it is [phelwick-ops](https://github.com/ozain612/phelwick-ops).

- **Bot 1:** finds candidates by searching the web and LinkedIn three times a day.
- **Bot 2:** enriches and scores each one.
- **Bot 3:** researches them and finds email addresses using several services.
- **Bot 4:** drafts two different emails and sends the approved one.
- **Bot 5:** watches for replies every two hours.

An orchestrator runs every five minutes and does the next step that is needed. Candidates, research and drafts all wait for a human decision.

No servers to maintain, and no secrets in the code.

Google Apps Script · Google Sheets

## License

Copyright (c) 2026 Phelwick & Co. All rights reserved. Not open source. See LICENSE.

*Solo project by Omar Zain Hassan.*
