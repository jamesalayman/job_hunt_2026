# Job Search Dashboard

Static dashboard for GitHub Pages. It reads and updates your Job Search Tracker Google Sheet through an Apps Script endpoint protected by a token.

1. Apps Script: paste `Code.gs`, run `setupToken()`, copy the token from the execution log.
2. Deploy as a Web app (Execute as: Me, Access: Anyone). Copy the URL.
3. Push `index.html` to a GitHub repo, then Settings > Pages > deploy from the main branch.
4. Open the page, click Connection, paste the Web app URL and token. They stay in your browser only.

Add `?demo` to the page URL to preview with sample data.
