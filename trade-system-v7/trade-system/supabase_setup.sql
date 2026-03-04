-- ============================================================
-- TRADE SYSTEM — Supabase Database Setup
-- Run this in: Supabase Dashboard → SQL Editor → Run
-- ============================================================

-- 1. USERS TABLE
create table if not exists users (
  id         uuid primary key default gen_random_uuid(),
  username   text unique not null,
  password   text not null,
  name       text default '',
  role       text default 'USER' check (role in ('ADMIN','USER')),
  active     boolean default true,
  created_at timestamptz default now()
);

-- 2. USER DATA TABLE (trades + settings per user)
create table if not exists user_data (
  username       text primary key references users(username) on delete cascade,
  trades         jsonb default '[]',
  nse_rate       numeric default 3000,
  mcx_scripts    jsonb default '[]',
  trade_username text default '',
  updated_at     timestamptz default now()
);

-- 3. Disable Row Level Security (simple setup — no auth tokens needed)
alter table users     disable row level security;
alter table user_data disable row level security;

-- 4. Insert default admin user (password: admin123)
insert into users (username, password, name, role, active)
values ('admin', 'admin123', 'Administrator', 'ADMIN', true)
on conflict (username) do nothing;

-- ============================================================
-- DONE! Your database is ready.
-- ============================================================
