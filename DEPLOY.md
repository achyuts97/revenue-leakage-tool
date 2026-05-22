# Deployment Guide — Profit Intelligence Platform

Deploy the Flask app to Render, then point your subdomain at it from Vercel.
Total time: ~20 minutes.

---

## Step 1 — Push to GitHub

1. Create a **new private repository** on GitHub (e.g. `profit-intelligence`)
2. From this folder (`MVP-prod`), run:

```bash
git init
git add .
git commit -m "Initial production build"
git remote add origin https://github.com/YOUR_USERNAME/profit-intelligence.git
git push -u origin main
```

> `.gitignore` already excludes `.env` and `__pycache__`.

---

## Step 2 — Deploy on Render

1. Go to [render.com](https://render.com) → **New** → **Web Service**
2. Connect your GitHub account → select `profit-intelligence` repo
3. Render auto-detects `render.yaml` — all settings are pre-filled:
   - **Runtime:** Python
   - **Build command:** `pip install -r requirements.txt`
   - **Start command:** `gunicorn app:app --workers 2 --threads 2 --timeout 120`
4. Click **Create Web Service**
5. Render builds and deploys (~3 mins). You'll get a URL like:
   ```
   https://profit-intelligence.onrender.com
   ```
6. Open the URL — verify the app loads and "Try with sample data" buttons work.

### Free vs Paid tier
| | Free | Starter ($7/mo) |
|---|---|---|
| Sleeps after inactivity | Yes (15 min) | No |
| Custom domain / HTTPS | ✅ | ✅ |
| Good for demo? | ✅ (fine) | Better for always-on |

---

## Step 3 — Add subdomain in Vercel (your existing setup)

1. **Vercel Dashboard** → your project → **Settings** → **Domains**
2. Add domain: `demo.yourdomain.com`
3. Vercel will show you a required DNS record — but since Vercel manages your DNS, it adds it automatically. Just click **Add**.

   > If your DNS is managed externally (not Vercel), add this manually:
   > ```
   > Type  : CNAME
   > Name  : demo
   > Value : profit-intelligence.onrender.com
   > TTL   : 3600 (or Auto)
   > ```

4. **Render Dashboard** → your service → **Settings** → **Custom Domains** → **Add Custom Domain**
   - Enter: `demo.yourdomain.com`
   - Render auto-provisions an SSL certificate (Let's Encrypt). Takes ~2 mins.

5. Visit `https://demo.yourdomain.com` — it should load your app over HTTPS. ✅

---

## Step 4 — Set environment variables on Render

Go to Render → your service → **Environment** tab:

| Key | Value |
|---|---|
| `FLASK_ENV` | `production` |
| `SECRET_KEY` | Auto-generated (Render does this via render.yaml) |
| `MAX_UPLOAD_MB` | `10` |

---

## Step 5 (Optional) — Enable Supabase usage logging

If you want to log every demo scan (source, rows analyzed, total leakage found) to Supabase for lead/usage tracking:

### Create the tables in Supabase

Run this in your Supabase SQL editor:

```sql
-- Lead capture table (primary -- filled when user unlocks report)
create table leads (
  id             bigserial primary key,
  created_at     timestamptz default now(),
  name           text,
  email          text,
  phone          text,
  company        text,
  designation    text,
  source         text,
  rows_analyzed  int,
  total_leakage  numeric,
  findings_count int
);

-- Optional: anonymous scan log (every upload, before form)
create table demo_scans (
  id             bigserial primary key,
  ts             timestamptz default now(),
  source         text,
  rows           int,
  total_leakage  numeric,
  findings_count int
);
```

### Add credentials to Render

In Render → Environment, add:

| Key | Value |
|---|---|
| `SUPABASE_URL` | `https://your-project.supabase.co` |
| `SUPABASE_KEY` | Your **anon** key (from Supabase → Settings → API) |

The app will automatically start logging every scan. Nothing else to change.

---

## Step 6 — Add "Try Demo" button to your main Vercel site

Wherever you want the CTA on your website:

```html
<a href="https://demo.yourdomain.com" target="_blank">
  Try the Demo →
</a>
```

---

## File Structure (what gets deployed)

```
MVP-prod/
├── app.py              ← production Flask app
├── config.py           ← env-var based config
├── Procfile            ← tells Render/Heroku how to start
├── render.yaml         ← one-click Render config
├── requirements.txt    ← includes gunicorn
├── .gitignore          ← excludes .env
├── .env.example        ← template (never commit .env)
├── engine/
│   ├── cleaner.py
│   ├── detector.py
│   └── reporter.py
├── templates/
│   └── index.html      ← production landing page with hero + sample buttons
├── static/
│   ├── style.css
│   └── app.js          ← includes loadSample() for one-click demo
└── sample_data/        ← all 5 source sample files bundled
```

---

## What's different from the local MVP

| | Local MVP | Production (MVP-prod) |
|---|---|---|
| Server | Flask dev server | Gunicorn (2 workers) |
| Debug mode | On | Off |
| Security headers | None | X-Frame, XSS, CORS |
| File size limit | 16 MB | 10 MB (configurable) |
| Config | Hardcoded | Environment variables |
| Sample files | One generic file | 5 source-specific files |
| Landing page | Plain upload box | Hero section + one-click sample buttons |
| Supabase logging | No | Optional (env-var gated) |
| `.env` support | No | Yes (python-dotenv) |
