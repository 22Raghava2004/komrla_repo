# Komarla LiveOps

Full-stack **Next.js (App Router + API Routes) + React + TypeScript + Tailwind CSS + Prisma** multi-user spreadsheet & AI Graph Studio web app.

## Features
- **Isolated Multi-User Gmail Sessions (`src/lib/auth.ts`):** Every user signs in with Google OAuth (`Sign in with Google`) with an HTTP-only HMAC-signed session cookie (`komarla_session`) so workbooks, Drive tokens, and personal Gemini API keys stay strictly separated per user.
- **Private Workbooks & Real Share Enforcement:** Workbooks track `ownerEmail`. Users only see sheets they own, sheets shared with their email in **Share With Others** (`owner` / `editor` / `commenter` / `viewer` enforced on the backend), or `Anyone with the link` (`/?wb=<id>`) URLs.
- **Real-Time Sheet Grid (`@tanstack/react-virtual`):** Smoothly scrolls 5,000+ rows with Excel-style Ribbon (`Home`, `Insert`, `Operations`, `Data`), `fx` formula bar, 5 column variable types (`char`, `num`, `date`, `time`, `boolean`), right-click `Cut / Copy / Paste (Selected, Row, Col)`, `Set Row as Headings`, inline file & tab renaming, and `+ New Sheet` templates.
- **Undo / Redo (`Ctrl+Z` / `Ctrl+Y`), Cut (`Ctrl+X`), Save (`Ctrl+S`):** Per-tab 50-step Undo/Redo history paired with database persistence and an **Owner Audit History** feed.
- **Google Drive & Sheets 2-Way Sync:** Connect a Google Sheet from Drive, sync saves back to Google Sheets API v4, and manage collaborator roles (`Editor`, `Commenter`, `Viewer`, `Restricted` vs `Anyone with the link`).
- **Excel / CSV Import & Monthly Stock Rollover:** Import `.xlsx` / `.csv` / `.tsv` workbooks directly and roll closing stock balances into next month's opening balances with 1 click.
- **Smart Column Filter & Drag-Drop Variant Merging:** Drag typo/duplicate category pills (e.g. `Rk-roller` onto `RK ROLLERS`) to normalize rows cleanly across the sheet and charts.
- **AI Graph Studio & `@` Chat Copilot:** Powered by `@google/genai` (with server key or per-user BYOK in Settings, plus offline deterministic fallback), generating `Fixed → Removed` continuous span timelines, Bar, Line, and Pie charts.

## Local Setup (SQLite)

1. Install dependencies:
   ```bash
   npm install
   ```
2. Check `.env` (already pre-populated for local SQLite dev):
   - `DATABASE_URL="file:./dev.db"`
   - `SESSION_SECRET="..."` (generate a strong random secret for production)
   - `GOOGLE_CLIENT_ID` & `GOOGLE_CLIENT_SECRET` (optional for local dev; required for real Google OAuth)
   - `GOOGLE_REDIRECT_URI="http://localhost:3000/api/auth/google/callback"`
   - `GEMINI_API_KEY` (optional, or each user can paste their own key in Settings)
3. Push the Prisma SQLite schema:
   ```bash
   npx prisma db push
   ```
4. Run tests & start the dev server:
   ```bash
   npm test
   npm run dev
   ```
   Open [http://localhost:3000](http://localhost:3000).

## Public Web Deployment (Vercel + PostgreSQL / Neon / Supabase)

1. **Create a PostgreSQL database** on [Neon](https://neon.tech) or [Supabase](https://supabase.com) and copy its `DATABASE_URL` connection string (`postgresql://...`).
2. **Generate Prisma Client & push the PostgreSQL schema:**
   ```bash
   npx prisma generate --schema=prisma/schema.postgresql.prisma
   npx prisma db push --schema=prisma/schema.postgresql.prisma
   ```
3. **Configure Google Cloud OAuth Consent Screen:**
   - Authorized JavaScript origins: `https://your-domain.vercel.app`
   - Authorized redirect URI: `https://your-domain.vercel.app/api/auth/google/callback`
   - Privacy Policy URL: `https://your-domain.vercel.app/privacy`
   - Terms of Service URL: `https://your-domain.vercel.app/terms`
   - Add test users while in Testing mode, or submit for verification so any Gmail user can sign in.
4. **Set Environment Variables in Vercel:**
   - `DATABASE_URL` = your Neon/Supabase PostgreSQL URL
   - `SESSION_SECRET` = 32+ char random string (`openssl rand -hex 32`)
   - `GOOGLE_CLIENT_ID` & `GOOGLE_CLIENT_SECRET`
   - `GOOGLE_REDIRECT_URI` = `https://your-domain.vercel.app/api/auth/google/callback`
   - `GEMINI_API_KEY` (optional fallback if users don't enter their own key)
5. **Vercel Build Command override (for PostgreSQL schema):**
   ```bash
   npx prisma generate --schema=prisma/schema.postgresql.prisma && next build
   ```
