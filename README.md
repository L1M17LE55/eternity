# Eternity

An extension for the Genshin Impact [Eternity Achievement Tracker](https://docs.google.com/spreadsheets/d/18fYzPwB-_81qwOX1-mYxnEEMM5oo-vCeqhC8LIwxXWw/edit?gid=1415171340#gid=1415171340).

## What is the Eternity Achievement Tracker?

Created in 2023 by L1M17LE55, the Eternity Achievement Tracker (hereafter referred to as "Tracker") is a Google Sheets checklist for tracking Genshin Impact Wonders of the World hidden achievements.

With every game patch, the Tracker template is updated to include the latest achievements, which players can then carry over into their own Tracker copies.

Throughout the years, the Tracker has significantly evolved and gained its own userbase.

## The purpose of Eternity

Eternity was created to eliminate the need for manual updates. Previously, every player had to manually copy-paste any changes made to the template. With Eternity, the update can be performed in just a few clicks.

### Features

- **Update tracker.** Get the latest template updates for your personal copy.
- **Import progress.** Transfer achievement progress from an old Wonders of the World checklist.
- **Custom UI.** Animated Genshin Impact-themed interface integrated directly into Google Sheets.

## How it works

The Tracker has a bound Google Apps Script. When a copy of the Tracker is made, the script is copied along with it.

The script is a lightweight [Gateway](https://script.google.com/u/0/home/projects/1BsvwKNZxZX-eFTmu39Je5rz4mRE_Vjk-FvG3R8xrX4gw9LO33X9wZI21/edit), whose job is to fetch and store [Nexus](src/nexus.js) and serve as a bridge between the HTML interface and the backend.

[Nexus](src/nexus.js) acts as the launcher. It fetches and caches the Eternity bundle, checks compatibility between itself and the bundle, and handles its own updates. It also exposes Eternity's functions to the Gateway.

This architecture allows Eternity to deliver updates remotely, without requiring players to manually update their bound scripts.

## Getting started

1. Make a copy of the [Eternity Achievement Tracker](https://docs.google.com/spreadsheets/d/18fYzPwB-_81qwOX1-mYxnEEMM5oo-vCeqhC8LIwxXWw/copy).
2. On the Google Sheets toolbar, click *Eternity* > *Open sidebar*.
3. Eternity will request permission to run. Click *OK* > *Go to Eternity (unsafe)* > *Select all* and *Continue*. You only need to do this once.

## Contact

If you face any bugs or have any questions or suggestions, feel free to contact me:
- Discord: `l1m17le55`
- [HoYoLAB](https://www.hoyolab.com/article/19661357)
- Genshin Impact UID: `744467672`
