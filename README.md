# IVS Timeclock

Employee time tracking application with multi-user support and real-time sync.

## Features

- **Time Tracking**: Clock in/out with automatic timestamp recording
- **Role-Based Access**: Admin, Manager, Timekeeper, and Employee roles
- **Scheduling**: Set employee schedules with late arrival detection
- **Timesheet Approval**: Manager approval workflow
- **Payroll Export**: PDF and Excel export for payroll processing
- **Holiday & PTO Tracking**: US holiday calendar with PTO management
- **Real-Time Sync**: All data syncs across devices in real-time

## Setup Instructions

### 1. Create a Supabase Project

1. Go to [supabase.com](https://supabase.com) and sign up/sign in
2. Click "New Project"
3. Choose a name and password for your database
4. Wait for the project to be created (~2 minutes)

### 2. Set Up the Database

1. In your Supabase dashboard, go to **SQL Editor**
2. Click "New Query"
3. Copy the contents of `supabase-schema.sql` and paste it
4. Click "Run" to create all tables and initial data

### 3. Get Your API Keys

1. In Supabase, go to **Settings** > **API**
2. Copy your **Project URL** (looks like `https://xxxxx.supabase.co`)
3. Copy your **anon/public** key (starts with `eyJ...`)

### 4. Configure Environment Variables

#### For Local Development:
Create a `.env` file in the project root:
```
VITE_SUPABASE_URL=https://your-project-id.supabase.co
VITE_SUPABASE_ANON_KEY=your-anon-key-here
```

#### For Vercel Deployment:
1. Go to your Vercel project settings
2. Navigate to **Settings** > **Environment Variables**
3. Add:
   - `VITE_SUPABASE_URL` = your Supabase project URL
   - `VITE_SUPABASE_ANON_KEY` = your Supabase anon key

### 5. Install Dependencies

```bash
npm install
```

### 6. Run Locally

```bash
npm run dev
```

### 7. Deploy to Vercel

```bash
# Install Vercel CLI if needed
npm i -g vercel

# Deploy
vercel
```

Or connect your GitHub repo to Vercel for automatic deployments.

## Default Login

After setup, use these credentials:
- **Admin**: username `admin`, password `1vshdp4ss!`

## Database Tables

- `users` - User accounts and roles
- `punches` - Clock in/out records
- `schedules` - Employee work schedules
- `locations` - Work locations
- `earn_codes` - Pay rules and overtime settings
- `approvals` - Timesheet approval records
- `pto_entries` - PTO/vacation time
- `notifications` - User notifications
- `missed_punch_issues` - Missing punch tracking

## Real-Time Updates

The app uses Supabase real-time subscriptions. When one user makes a change:
- All connected users see the update instantly
- No page refresh needed
- Works across devices and browsers

## Security Notes

- Change the default admin password after first login
- The `anon` key is safe to use in frontend code (RLS policies protect data)
- For production, consider implementing proper authentication with Supabase Auth
