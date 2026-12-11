# My Agent: a personal AI assistant with approval controls

A personal AI assistant that I designed, tested and improved over 44 build phases, written in Python with AI-assisted coding. It runs on my own Windows PC as a Streamlit chat app on the Anthropic API.

The aim was practical: take everyday work from email, files and data through to a finished result, without the assistant ever acting on its own.

## What it does

- **Reads** typed messages, uploaded files (PDF, Word, CSV, text) and scanned PDFs or images.
- **Email and calendar:** summarises unread Gmail, drafts replies and proposes calendar events.
- **Dashboards:** turns a dataset into an interactive Plotly dashboard. Each script is test-run on a copy of the data, and the chart pictures are checked before I see them.
- **Documents:** Word reports, letters, CVs, meeting minutes, invoices, PowerPoint decks, and combined PDFs. Layout is built in code; the model supplies content only.
- **Web:** web search and page reading; form filling in its own browser, step by step.
- **Morning brief:** one click for today's email and calendar.

## Controls I built in

- **Nothing happens without approval.** Emails, events, forms and every file wait for an Approve click. Sent emails get a 10-second cancel window.
- **Cost control.** Each message is routed to one of four models by the kind of work. The most expensive model is capped at three answers a day, and the sidebar shows an estimated running cost.
- **Privacy guard.** Warns before a web address or search could carry personal details.
- **Fact checks on writing.** Letters and CVs may only use facts from my own evidence file; names, dates and numbers that are not in it are flagged.
- **Secrets stay local.** The API key is read from Windows' environment, and Google sign-ins are encrypted with Windows DPAPI. Version control uses an allow-list, so personal files, sign-ins, memory and logs are never committed.

## Build log

`BUILD_LOG.md` summarises every phase: what was built, what broke, and how it was fixed, including a security audit (Phase 36) that found and closed a network exposure. The full working log, which holds personal details, is kept privately.

## Running it

Windows only (it uses DPAPI for encryption).

1. Create a virtual environment and install the packages imported in `app.py` and the tool files.
2. Set `ANTHROPIC_API_KEY` as a Windows user environment variable.
3. For Gmail and Calendar, add your own Google OAuth client file (not included).
4. Run `python -m streamlit run app.py`.

No personal data, documents or keys are included in this repository.
