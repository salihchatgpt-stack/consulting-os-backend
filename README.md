# Consulting OS Backend
## Deployment Guide — Railway

---

## What this does
This server receives file generation requests from your Consulting OS app and returns real .xlsx, .docx, and .pptx files.

---

## Deploy to Railway (5 minutes)

1. Go to **railway.app** and sign up with Google (free)
2. Click **"New Project"**
3. Click **"Deploy from GitHub"** OR **"Empty Project"**
4. If Empty Project: click **"Add Service"** → **"GitHub Repo"**
   - Or use the Railway CLI: drag and drop this folder

### Easiest method — GitHub:
1. Create a free GitHub account at github.com
2. Create a new repository called "consulting-os-backend"
3. Upload all files from this folder to that repo
4. On Railway: New Project → Deploy from GitHub → select your repo
5. Railway auto-detects Node.js and deploys

### After deployment:
1. Railway gives you a URL like: https://consulting-os-backend-xyz.railway.app
2. Copy that URL
3. Open your Netlify app's index.html
4. Find: BACKEND_URL = 'YOUR_RAILWAY_URL_HERE'
5. Replace with your Railway URL
6. Redeploy to Netlify

---

## Environment Variables (optional)
Railway dashboard → Your service → Variables:
- ANTHROPIC_API_KEY = your key (already in code, but safer to use env var)

---

## Test it's working
Open: https://your-railway-url.railway.app
Should show: {"status":"Consulting OS Backend running","version":"1.0"}
