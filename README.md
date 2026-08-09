# MIS API

This is the small hosted service that does the real work for the SaaS: parses a filled
"MIS Input" Excel file and either (a) returns the data as JSON for the Bubble dashboard,
or (b) generates the investor-ready PowerPoint report.

It wraps the same parsing and report-generation logic we already tested locally —
nothing new here, just packaged so Bubble can call it over the internet.

## What's in this folder

- `server.js` — the web server with two endpoints (see below)
- `lib/parseWorkbook.js` — reads a filled Excel file, returns structured monthly data
- `lib/buildDeck.js` — turns that data into a PowerPoint report
- `package.json` — the list of libraries it needs (installed automatically when deployed)

## Endpoints

### `POST /api/dashboard-data`
Send a file upload (field name `file`) with the filled MIS Input template.
Returns JSON: `{ monthly, opexBreakup, companyName, sheetUsed }` — use this to
populate the Bubble dashboard page.

### `POST /api/export-pptx`
Same input. Returns the generated `.pptx` file as a direct download.

### `GET /`
Health check — open this URL in any browser once deployed. If you see
`{"status":"ok",...}` the server is running correctly.

## Deploying this (one-time setup, ~15 minutes)

We'll use **Render** (render.com) — it has a free tier, and deployment is mostly
clicking buttons once the code is on GitHub.

1. **Put this code on GitHub.**
   - Go to github.com, sign up if you don't have an account.
   - Create a new repository (e.g. `mis-api`).
   - Upload this entire `mis-api` folder to it (GitHub's website lets you drag-and-drop
     files directly — no command line needed, use "Add file" → "Upload files").

2. **Create the service on Render.**
   - Go to render.com, sign up (you can sign up using your GitHub account directly,
     which makes step 3 easier).
   - Click "New +" → "Web Service".
   - Connect your GitHub account and select the `mis-api` repository.

3. **Configure the service.**
   - Name: anything, e.g. `mis-api`
   - Region: closest to you (e.g. Singapore)
   - Build command: `npm install`
   - Start command: `npm start`
   - Instance type: Free
   - Click "Create Web Service".

4. **Wait for the first deploy** (a few minutes). Render will show build logs —
   if it says "MIS API listening on port ..." at the end, it worked.

5. **Copy your service's URL.** Render gives you a URL like
   `https://mis-api-xxxx.onrender.com`. Visit it — you should see the health check
   JSON. This is the URL you'll plug into Bubble's API Connector in the next step.

Note: Render's free tier "sleeps" the service after inactivity, so the first request
after a while takes ~30 seconds to wake up. Fine for testing; worth upgrading to a
paid tier ($7/mo) once you have real users so it doesn't feel slow.

## What's next

Once this is deployed and you have the URL, we'll set up Bubble's API Connector to
point at these two endpoints, so the upload button and dashboard in Bubble actually
call this service instead of using sample data.
