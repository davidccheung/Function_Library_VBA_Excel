# Ride Planner & Log

A web app for iPhone for planning reserved Lyft and Uber rides in the Salt Lake
City area, logging what actually happened, and reviewing each shift. You add it
to your Home Screen from Safari. It then opens full-screen like an app and
works offline.

- **Plan:** add reserved ride offers by hand or from screenshots. It checks
  whether you can reach each pickup in time, flags tight connections and gaps,
  shows $/hr against on-demand driving, and points out the weakest ride.
- **Actual:** log completed rides, tips, online hours and miles.
- **Review:** compare the plan with what actually happened, and get a short
  coaching review.

## Put it on your iPhone

The app has to be served from a web address. The free way is GitHub Pages:

1. On GitHub, open this repository's **Settings → Pages**.
2. Under **Build and deployment**, choose **Deploy from a branch**, pick the
   branch (`main` once this is merged) and the `/ (root)` folder, then **Save**.
3. After a minute the app is at
   `https://<your-github-username>.github.io/Function_Library_VBA_Excel/Ride_Plan_App/`.
4. Open that address in **Safari** on your iPhone. Tap **Share → Add to Home Screen**.

## Your data

- Your days are saved **on your phone only**, in the app's own storage. Nothing
  is uploaded except the screenshots and coaching requests described below.
- Use **Days → Save backup** now and then to keep a copy in Files or iCloud
  Drive. **Restore from backup** brings it back on a new phone. If you remove
  the app from your Home Screen, its saved days are deleted too.
- The backup file uses the same format as the original Claude version of this
  page.

## Screenshot reading and coaching

These use Claude. Add your own Claude API key under **Days → Screenshot reading
& coaching** (get one at console.anthropic.com → API Keys). The key stays on
your phone and is sent only to Anthropic. Each screenshot or review costs a few
cents, billed to your key. Everything else works without a key.

If you open `index.html` as a Claude artifact instead, it uses Claude directly
and saves your days to your Claude account, as before. No key is needed there.

## Files

| File | What it is |
|---|---|
| `index.html` | The app: screens, saving, backup, and the Claude calls |
| `logic.js` | The calculations: areas and drive estimates, plan and actual analysis, matching, screenshot import, coaching prompt |
| `sw.js` | Offline support |
| `manifest.webmanifest`, `icons/` | Home Screen name and icon |
| `tests/logic.test.js` | Unit tests for `logic.js` |

## Tests

```
node --test Ride_Plan_App/tests/*.test.js
```

The expected numbers come from running the original page's code.
