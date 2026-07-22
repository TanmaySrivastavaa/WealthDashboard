# Adding Screenshots

This folder is where the dashboard screenshots go for the GitHub README. They need to be taken from your own machine (I don't have a browser available in this environment to render them for you), but it only takes about 2 minutes:

1. Run `python app.py` in your real WealthDashboard folder (with your real data) to generate a fresh set of dashboard HTML files.
2. Open each dashboard you want to show — e.g. `home_dashboard.html`, `wealth_dashboard.html`, `mfc_dashboard.html` — in your browser.
3. Click the **"Privacy"** button already built into the top of each dashboard. This blurs every number on screen.
4. Take a screenshot (Cmd+Shift+4 on Mac) of the full window.
5. Save it into this `screenshots/` folder, e.g. `home_dashboard.png`, `wealth_dashboard.png`.
6. Delete this instructions file once you've added your screenshots.

Once added, reference them in the main README like:

```markdown
![Home Dashboard](screenshots/home_dashboard.png)
![Wealth Dashboard](screenshots/wealth_dashboard.png)
```
