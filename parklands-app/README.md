# Parklands Dental — Implant Intake App

Voice/type intake form → generates Word letter → downloads in browser + emails to drjsdaesthetics@gmail.com

---

## Deploy in ~10 minutes

### 1. Get a Resend API key
1. Go to https://resend.com and sign up (free)
2. Dashboard → API Keys → Create API Key
3. Copy the key (looks like `re_xxxxxxxxxxxx`)

### 2. Push to GitHub
1. Go to https://github.com and create a free account
2. Click **New repository** → name it `parklands-intake` → Create
3. Upload all files from this folder (drag and drop onto the GitHub page)

### 3. Deploy to Vercel
1. Go to https://vercel.com → Continue with GitHub
2. Click **Add New Project** → Import `parklands-intake`
3. Click **Deploy** (leave all settings as default)

### 4. Add your Resend API key
1. In Vercel → your project → **Settings** → **Environment Variables**
2. Add:
   - Name: `RESEND_API_KEY`
   - Value: `re_xxxxxxxxxxxx` (your key from step 1)
3. Click **Save** → go to **Deployments** → **Redeploy**

### 5. Done
Vercel gives you a URL like `https://parklands-intake.vercel.app`

Share it with anyone. When they submit:
- Letter downloads instantly as a Word doc in the browser
- Copy also emailed to drjsdaesthetics@gmail.com

---

## Files
- `public/index.html` — the full frontend (voice + form)
- `api/generate.js` — serverless function: builds Word doc + sends email
- `package.json` — dependencies (docx, resend)
- `vercel.json` — routing config
