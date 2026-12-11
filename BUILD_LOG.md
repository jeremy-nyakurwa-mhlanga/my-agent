# Build log (public version)

How this personal AI assistant was built, phase by phase, from October to December 2026: what was added,
what broke, and how it was fixed. This is the public summary. The full working log, which includes personal
details (documents, job applications, test data), is kept privately and is not in this repository.

The assistant was designed, tested and improved by me, with AI-assisted coding (Claude).

## Foundations
- **Phase 1: Setup.** Python, a virtual environment and the Anthropic API key (read from the Windows environment, never stored in a file).
- **Phase 2: Basic agent.** A terminal agent with web search and file reading. Fixed: an empty message crashed it.
- **Phase 3: Memory and approvals.** Memory that persists between sessions; every file write waits for the user's approval.
- **Phase 4: Chat app.** A Streamlit chat window with uploads for PDFs, Word files and images. Workaround: Windows Application Control blocked `streamlit.exe`, so the app runs with `python -m streamlit`.
- **Phase 5: Google.** Reads unread Gmail and calendar events; saves Gmail drafts only after approval; one-click morning brief.
- **Phase 6: Reading web pages.** Headless browser reading. Fixed: empty pages, caused by reading before the page settled.
- **Phase 7: Sending email.** Nothing is sent without approval; a new recipient's address must be retyped before Approve unlocks; a 10-second cancel window after approval.
- **Phase 8: Filling web forms.** The agent proposes each step; nothing is typed or clicked until approved, and the final submit needs its own approval.

## Cost and data
- **Phase 9: Model routing.** Each message goes to the cheapest model that fits (quick, standard, analysis, deep), with a daily cap on the most expensive one and a running cost estimate.
- **Phase 10: Data dashboards.** The agent writes a pandas and Plotly script; the app checks which modules it imports, test-runs it on a copy of the data, renders the charts as pictures so the agent can check its own visuals, and runs it for real only after approval.
- **Phase 11: Reconnecting Google, and a chat-history fix.** Fixed an expired Google sign-in, and a history bug where a reply cut off mid-tool-call broke every later message.
- **Phase 12: Word reports.** Reports built in code from dashboard results. Tables come straight from the CSV files; every number in the text is checked against the source data, and claims such as "every year" or "because" are flagged.

## Letters, CVs and learning
- **Phase 13: Letters.** One-page Word letters with the layout fixed in code; the user reads the whole letter before saving.
- **Phase 14: Hiring research.** A digest of current evidence on screening systems, CV formats and cover letters, with confidence levels. Finding: "robots reject most CVs" is largely a myth; most rejections come from knockout questions.
- **Phases 15-18: Fact-checking.** Tested on real job ads. Found and fixed: the model mixed up an awarding body and a place of study, guessed a person's gender from a name, presented "areas to improve" as strengths, and invented a department. Every name, degree title, date and number must now appear in the user's evidence file, or the letter is sent back for revision.
- **Phases 19-20: Learning loop.** The agent does not learn by itself between chats, so lessons about how to write are proposed after reviews and corrections, and saved only when the user approves them. They are added to the rules automatically.
- **Phases 21-22: CVs and PDFs.** CVs built in code to be safe for screening systems (one column, standard headings, real bullets), checked like letters; PDF export through Microsoft Word; rules changed by research (for example, no photo by default).
- **Phase 23: Research refresh.** The agent can check for new hiring research on request and propose updates with sources, for approval.
- **Phase 24: New model, expiring keys.** Moved the deep tier to a newer model. That model rejects a conversation whose instructions change mid-way, so the instructions are now fixed for each chat.
- **Phase 25: CV tested in the app.** First real CV: all facts matched the evidence file; trimmed for length.
- **Phase 26: Proposals survive a restart.** Waiting proposals kept in a file.
- **Phase 27: Cost cuts.** Every call was sending about 19,000 tokens of rules and tool definitions; prompt caching and a cheaper standard model cut the cost of repeated calls.
- **Phase 28: Research that changes the writing.** Research findings become lessons the user approves, instead of the model searching the web for every CV.
- **Phase 29: First real application.** A real letter and CV from a job ad. Review found an unfilled placeholder and an unused piece of evidence; both became rules.

## Documents and interaction
- **Phase 30: Minutes, invoices and quotations.** Word documents built in code. On invoices, every amount is calculated by the app (exact decimal arithmetic), never by the model.
- **Phase 31: Option buttons.** The agent can ask one question with tappable answers; buttons are never used for approvals.
- **Phases 32-33: Dashboard colour themes.** Eight themes. Every chart palette is checked by a colour validator for neighbouring colours, including for colour-blind readers. Two measures are never drawn on two y-axes.
- **Phases 34-35: Signed-in websites.** The agent can use sites the user signed in to, in its own separate Edge profile. Windows Application Control blocked the bundled browser, so it uses Edge. Some sites' bot protection refuses automated sign-in; that is respected, not worked around.

## Security
- **Phase 36: Security audit.** Found a critical exposure: the app was reachable from other devices on a shared public network. Fixed by binding the app to the local machine only, and tightening the firewall rule.
- **Phase 37: Closing the leak routes.** Dashboard scripts are cut off from the network by a Python audit hook that cannot be removed once running (no internet, no network shares, no other programs, no secret environment variables). Web addresses that could carry personal details need approval first. The Google sign-in is encrypted with Windows DPAPI. 7 + 13 + 7 tests.
- **Phase 38: Version history.** Git with an allow-list: only the code, the public log and app settings are ever committed; personal files, sign-ins, memory and logs never are.

## PowerPoint decks
- **Phase 39: Decks.** Twelve layouts built in code (16:9), Plotly charts computed from CSV files with pandas, the dashboard themes or client brand colours (checked by the colour validator before use on charts), fade or morph transitions, speaker notes. Every deck is opened in PowerPoint to make slide pictures, which the agent checks before the user sees them. A number check compares every figure on the slides with the chart data.
- **Phase 40: Moving 3D charts.** Inserting real 3D models from code failed; the cause was an expired Office licence, which blocks inserting new content. Built instead: 3D charts that sway or turn as animated pictures, which play in any PowerPoint. Drawing all camera angles in one picture cut the build time from 221 to about 40 seconds.
- **Phase 41: Live test fixes.** Money in replies was rendered as maths formulas ("$...$"); the number check wrongly flagged chart labels, losses written without a minus sign, and percentages of fractions; 3D charts could not show totals.
- **Phase 42: Honest comparisons.** A data-honesty bug: missing combinations (no orders of a category at a discount level) were drawn as $0, as if those orders broke even; they are now gaps. Shares of a total are given only when nothing is negative. Groups are compared in 2D first. Found that the app could close the user's own PowerPoint (PowerPoint runs only one copy); it now never does.
- **Phase 43: Proposals survive a refresh or a new tab.** Waiting file proposals are kept in a DPAPI-encrypted file and stay in step across tabs, so nothing can be approved twice. Emails, events and forms are deliberately not kept.
- **Phase 44: Margins worked out by the app.** Ratios such as profit margin are calculated by the app (sum of profit divided by sum of sales), so the model never calculates a figure. Also: the app now repairs a damaged Windows COM cache that had silently broken every deck.
