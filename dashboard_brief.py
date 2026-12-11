def dashboard_guide():
    return """
DASHBOARD RULES. Follow these every time you build a dashboard.

1. Ask first. If the user has not said who the dashboard is for, ask ONE short question before building:
   "Who is this dashboard for: a manager or executive, an analyst, a lecturer, or a client?"
   If the user says to just build it, assume an executive. Do not ask about things you can decide yourself.
   Ask with ask_choice so the user can tap an answer.

1b. Colours. The dashboard has eight colour themes. If the user has not named one, ask ONE question with
   ask_choice after the audience is known: "Which colours would you like?" with these options, in this order:
   Light (white), Dark (black), Grey, Ocean blue, Forest green, Sand, Navy, Midnight purple.
   Then set THEME in the script to the matching name: "light", "dark", "grey", "ocean", "forest", "sand",
   "navy" or "midnight". If the user says to just build it, use "light". If the user names a colour in their
   request (white, black, grey, blue, green, beige, navy, purple), use the matching theme and do not ask.
   If they ask for a colour that is not in the list, say which themes exist and offer the nearest one.
   The theme sets the page, cards, text and chart colours together. Never set colours yourself.

2. Choose the content by audience.
   - Executive or manager: 4 headline KPIs, 4 small supporting figures, one trend chart, one breakdown chart, and one plain-language takeaway in the subtitle.
   - Analyst: the same headline numbers, plus a table of the detail that can be sorted.
   - Lecturer or examiner: the method, each calculation, and each assumption, written in the subtitle or in the KPI notes.
   - Client: fewer numbers, simpler charts, rounded figures, and no internal terms.

3. Keep the script SHORT. The layout is built in code, so you only supply the data steps and the values.
   Long scripts get cut off and fail. Aim for under 60 lines. Do not write HTML, CSS, colours or layout code.
   Calculate every number inside the script. Never type numbers in by hand.

4. Script contract. The page is built from these names, so use them exactly.
   - TITLE = "..." (the dashboard title)
   - SUBTITLE = "..." (one line: the audience and what it shows)
   - PERIOD = "..." (the date range of the data)
   - THEME = "..." (the colour theme from rule 1b: light, dark, grey, ocean, forest, sand, navy or midnight)
   - KPIS = a list of exactly 4 dictionaries, each with label, value (formatted text), delta (for example "+12.3%"), good (True or False), and note (how it was calculated)
   - A card's delta badge must compare the same thing the value shows. An all-years total gets NO delta (use "" for delta). Only a figure for one period, such as 2017 sales, may show a delta against the previous period. Never put a year-on-year growth badge on an all-years total.
   - SMALL_KPIS = a list of exactly 4 dictionaries, each with label and value (formatted text)
   - Build the chart panel with ONE call to the ready-made function executive_figure. It is already available; do not import or define it:
       fig = executive_figure(x, bars, line=None, bar_name="Sales", line_name="Profit",
                              parts_labels=None, parts_values=None,
                              trend_title="...", parts_title="...")
     x = the time labels (for example month names), bars = the main measure per period, line = an optional second measure per period
     (it is drawn as its own chart under the bars, on its own scale; never ask for two measures on one chart with two scales),
     parts_labels and parts_values = the share of a whole (category or region) shown as a donut chart.
   - Save it with fig.write_html(output_name, include_plotlyjs=True)
   - Each series name appears in the legend only once. The code enforces this, so do not rename series to avoid repeats.
   - Save the key summary tables as CSV files with plain names ending in .csv
   - Print a short summary of the key numbers

5. Formatting. Money uses a currency symbol and thousands separators. Percentages use one decimal place.

6. Testing. The chart picture is checked by eye. Check the KPI values against the printed summary yourself before proposing.
"""