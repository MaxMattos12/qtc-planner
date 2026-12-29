# Crew day planner

Plans tree crews for the day: job margin, crews, trucks, trailers, morning prep, results, fleet and reports.
It installs on phones and computers from a link. A Google Sheet holds the data.

**Setting it up?** Follow [SETUP.md](SETUP.md).

## How it fits together

| Part | Where it runs | What it is |
| --- | --- | --- |
| `index.html`, `app.css`, `app.js` | GitHub Pages | The screens. No company data in here. |
| `sw.js`, `manifest.webmanifest`, `icons/` | GitHub Pages | Lets it install and open with no signal. |
| `google/server.gs` | Google Apps Script | Stores the data and decides what each link may see or change. |
| `google/Code.gs` | Google Apps Script | Made by the build: the script above plus the screens, so it also works without GitHub. Paste this one. |
| `demo.html` | Anywhere | The real app on made-up data. |

A personal link looks like `https://you.github.io/planner/#s=<script id>&k=<private code>`.
Everything after `#` stays in the browser and is not sent to GitHub.

## Changing something

1. Edit `app.js`, `app.css`, `index.html` or `google/server.gs`.
2. Run `node tools/build.mjs`, then `node --test`.
3. Commit. GitHub Pages updates the app. If `server.gs` changed, paste the new `google/Code.gs` into Apps Script and deploy a **new version** of the same deployment.

Good to know:

- `app.js` may not contain two slashes in a row. Google's page cuts the rest of such a line off. The build stops if it finds one.
- In `server.gs`, do not add or remove headings in `HEAD_`. Saved records are read from the columns after them.
- The server decides who may see prices. Hiding something in `app.js` is not protection.
- Fonts: Barlow Semi Condensed, under the license in `fonts/LICENSE.txt`.

**Never put employee names, prices, links or codes in this project. It is public.**
