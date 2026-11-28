# Spanish Trainer

Vocab, tenses and grammar practice. Works fully offline and syncs with a Google Sheet.

- **Web app (phone, tablet, Windows):** https://soeren1991.github.io/spanish-trainer/ → Chrome ⋮ › Install app
- **Android APK:** Releases › *Spanish Trainer (latest build)* › `SpanishTrainer.apk`
- **First run on each device:** ⚙ › paste the Sheet link + Key (Sheet: Apps Script › run `appSetupInfo`, or menu 🇪🇸 Spanish Trainer › Offline app setup)

## Files
| File | What it is |
|---|---|
| `index.html` | The whole app |
| `sw.js`, `manifest.webmanifest`, `icon-*.png` | Offline support and install icon |
| `apps-script/Code.gs` | Paste into the Sheet’s Apps Script (Extensions › Apps Script) |
| `apps-script/Trainer.html` | Same as `index.html`, for practising inside the Sheet |
| `.github/workflows/build-apk.yml` | Builds the Android APK on every update |

No vocab data or keys live in this repo. They stay in your Google Sheet and on your devices.
