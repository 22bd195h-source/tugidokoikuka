# CLAUDE.md

This file provides guidance to Claude Code (claude.ai/code) when working with code in this repository.

## Project Overview

「次どこ行くか」(Where to go next) — a Japanese-language static web app that randomly picks one of Japan's 47 prefectures as a travel destination, with a slot-machine-style spin animation. Users can enable/disable individual prefectures and adjust per-prefecture selection weights (1–10); results and settings persist in the browser.

## Structure

The entire application is a single file: `index.html`. CSS, HTML, and JavaScript all live inline in that file — there is no build step, no dependencies, no package manager, and no test suite. UI text is in Japanese; keep new user-facing strings in Japanese.

## Development

There are no build, lint, or test commands. To run the app, open `index.html` directly in a browser, or serve it locally:

```bash
python3 -m http.server 8000
```

Verify changes manually in the browser (note that `localStorage` persistence requires testing across a reload).

## Architecture

All logic is in the inline `<script>` at the bottom of `index.html`:

- **Data**: `REGIONS` is the source of truth — an array of 7 region groups (北海道・東北, 関東, 中部, 近畿, 中国, 四国, 九州・沖縄) whose `prefs` arrays flatten into `ALL_PREFS` (all 47 prefectures, keyed by Japanese name).
- **State**: `state` maps each prefecture name to `{ enabled, weight }`, persisted to `localStorage` under the key `prefState`. `loadState()` backfills any missing prefectures with defaults (`enabled: true, weight: 5`), so schema additions must be handled there for existing users. Spin history (last 20 results) is stored separately under `prefHistory`.
- **Selection**: `pickRandom()` does weighted random selection over enabled prefectures; `getProbability()` computes the displayed percentage from the same weights.
- **UI**: `buildPrefList()` generates the settings grid from `REGIONS` at load time. Event handlers are wired via inline `onclick`/`onchange` attributes referencing global functions (`togglePref`, `setWeight`, `setAll`, `resetWeights`, `toggleSection`), so those functions must stay in global scope. The spin animation in the `btnGo` click handler uses a `spinning` flag to prevent re-entry and a self-scheduling `setTimeout` loop that slows down over 2 seconds before committing the real `pickRandom()` result.
