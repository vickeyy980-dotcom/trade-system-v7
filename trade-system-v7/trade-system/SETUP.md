# Trade System — Supabase Setup Guide

## Step 1: Create Supabase Project (FREE)
1. Go to https://supabase.com
2. Click **Start your project** → Sign up (free)
3. Click **New project**
4. Enter project name: `trade-system`
5. Set a database password (save it)
6. Select region: **South Asia (Mumbai)** → Click **Create project**
7. Wait ~2 minutes for setup

---

## Step 2: Create Database Tables
1. In Supabase dashboard → click **SQL Editor** (left sidebar)
2. Click **New query**
3. Open the file `supabase_setup.sql` from this folder
4. Copy all contents → Paste into SQL editor
5. Click **Run** (green button)
6. You should see: "Success. No rows returned"

---

## Step 3: Get Your API Keys
1. In Supabase dashboard → click **Settings** (gear icon, left sidebar)
2. Click **API**
3. Copy:
   - **Project URL** → looks like `https://abcdefgh.supabase.co`
   - **anon public** key → long string starting with `eyJ...`

---

## Step 4: Add Keys to Vercel
1. Go to your project on **vercel.com**
2. Click **Settings** → **Environment Variables**
3. Add two variables:

| Name | Value |
|------|-------|
| `VITE_SUPABASE_URL` | your Project URL |
| `VITE_SUPABASE_ANON_KEY` | your anon public key |

4. Click **Save**
5. Go to **Deployments** → click the 3 dots on latest → **Redeploy**

---

## Step 5: Test
1. Open your Vercel URL
2. Login with: **admin / admin123**
3. Go to **Users** tab → create a new user
4. Open the site on your phone or another browser
5. Login with the new user — it works! ✅

---

## Default Login
- Username: `admin`
- Password: `admin123`

> **Important:** Change the admin password after first login!

---

## How Data is Stored
- **Users**: stored in Supabase `users` table — works on all devices
- **Trades**: auto-saved to Supabase every 1.5 seconds after any change
- Each user has their own separate trade data
