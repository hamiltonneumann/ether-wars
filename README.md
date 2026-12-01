# Ether Wars

A space-themed, top-down real-time strategy game that runs in the browser. Mine the void, hold your station, break theirs.

**Play:** https://hamiltonneumann.github.io/ether-wars/ (once GitHub Pages is turned on)

## What's here

| Path | What it is |
| --- | --- |
| `index.html` | The whole game: one file of HTML, CSS and JavaScript. Art and sound are drawn and synthesized in code. |
| `manifest.webmanifest`, `icons/` | Home-screen app settings and icons. |
| `tools/build-gh.sh` | Builds this `index.html` from the claude.ai artifact source. |
| `vendor/peerjs.min.js` | [PeerJS](https://peerjs.com) 1.5.4 (MIT), used for multiplayer connections. |

No build step. Open `index.html` through any static web server (for example `python3 -m http.server`) to play locally.

## Full screen on phones

The site is an installable web app (`manifest.webmanifest`, `icons/`), so it can run without the browser bars:

- **iPhone / iPad (Safari):** Share → **Add to Home Screen**, then open Ether Wars from the home screen.
- **Android (Chrome):** ⋮ menu → **Add to Home screen** / **Install app**. Or tap **Full screen** on the main menu or in the in-game menu.
- **Desktop:** the **Full screen** button, or install it from the address bar.

## Multiplayer

Main menu → **Multiplayer** → **Host** (you get a 4-character code) or **Join** (type the code). Up to 4 players share a lobby. When everyone is ready a 5-second countdown starts the match.

How players connect:

- Players connect straight to each other over WebRTC. The host's browser is the hub: each player sends it their lobby card (name, faction, color, ready) and the host sends everyone the full list.
- The free PeerJS cloud server only introduces the browsers to each other. No game data goes through it, and there is no backend to run.
- On a few strict networks (some office Wi-Fi or mobile carriers) a direct connection can fail. The fix is a TURN relay: set `window.EW_PEER = { config: { iceServers: [...] } }` before the game script, or point `EW_PEER` at a self-hosted PeerServer (`{ host, port, path, secure }`).
- In the code, `Net` is the only network layer (`set`, `peers`, `onPeers`, `leave`). When the page runs on claude.ai it uses the artifact room instead of PeerJS.

**Status:** the lobby works. Syncing the match itself between players is the next step. For now, other players' bases are flown by the computer under their names, colors and factions.

## Hosting on GitHub Pages

Settings → Pages → Source: "Deploy from a branch" → `main`, `/ (root)`. Every push to `main` updates the site within a minute or two.
