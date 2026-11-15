<div align="center">

# 🌊 SailKind Global Voices

**An interactive world map of ocean conservation stories, shared by communities around the globe.**

![HTML](https://img.shields.io/badge/HTML%20%2B%20JS-No%20Framework-E34F26?style=for-the-badge&logo=html5&logoColor=white)
![Leaflet](https://img.shields.io/badge/Leaflet-1.9-199900?style=for-the-badge&logo=leaflet&logoColor=white)
![Google Apps Script](https://img.shields.io/badge/Google-Apps%20Script-4285F4?style=for-the-badge&logo=google&logoColor=white)
[![Live site](https://img.shields.io/badge/Live-sailkind.com-0E7C86?style=for-the-badge)](https://sailkind.com)

<img src="share.png" alt="SailKind Global Voices" width="720">

</div>

## ✨ What it does

SailKind Global Voices puts ocean conservation stories on a map. Click a pin to read how a community
somewhere in the world is protecting its coastline, with photos. Anyone can add their own story with
the **Share your story** button; a reviewer approves it, and it appears on the map shortly after.

## 🚀 Features

- **Story map**: pins on an interactive world map, each opening a story panel with location and text.
- **Photo slideshows**: swipeable photos at the top of each story, with arrows and dots.
- **Easy submissions**: a Google Form lets anyone share a story, photos included.
- **Review dashboard**: a password-protected `/admin` page with "To review", "On the map" and "Denied" tabs and one-click approve or deny.
- **Fast updates**: approved stories reach the map within seconds through a live feed, with a scheduled backup import.
- **Share-ready**: link previews, site icon, sitemap and robots file for search engines and social media.

## 🛠️ How it works

```mermaid
flowchart LR
    A[Visitor fills in<br/>Google Form] --> B[(Google Sheet)]
    B --> C["/admin review page<br/>+ Apps Script API"]
    C -->|approve| D[Public tab]
    D --> E[Feed Apps Script<br/>serves CSV]
    E --> F[🗺️ Map on sailkind.com]
    D --> G[GitHub Action every 15 min<br/>rewrites stories.json]
    G --> F
```

| File | Role |
| --- | --- |
| `index.html` | The whole public site: Leaflet map + story panel |
| `form.js` | Turns the sheet's Public tab into stories |
| `stories.json` | Every published story, kept up to date by a GitHub Action |
| `admin.html` | The static review page; all data comes from the API after sign-in |
| `admin/Code.gs` | Review API, an Apps Script bound to the form's sheet |
| `feed/Code.gs` | Serves the Public tab as CSV, skipping Google's 5-minute publish delay |

Security was taken seriously for a small site: reviewer passwords are salted and hashed over many rounds,
private helper functions can't be called from a browser, and every form answer is escaped before it is
shown on the review page.

The site is self-hosted on a home server behind a Cloudflare Tunnel, which pulls `main` every 5 minutes.

## 📦 Getting started

View the site locally by serving the repo root with any static server, for example:

```bash
npx serve .
```

To add a reviewer or change a password, run the helper and paste the two lines it prints into the
Apps Script project's **Script Properties**:

```bash
node admin/set-login.mjs
```

Apps Script changes go live with `admin/deploy.ps1` or `feed/deploy.ps1` (they use `clasp`), not by pushing to git.

## 🧰 Built with

- **HTML, CSS and vanilla JavaScript**
- **Leaflet** for the map
- **Google Forms + Sheets + Apps Script** for submissions, review and the live feed
- **GitHub Actions** for scheduled story imports
- **Cloudflare Tunnel** for hosting
