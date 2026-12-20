-- Supabase schema for the AP Invoice Streamlit app
-- Run this in the Supabase SQL Editor before running seed_supabase.py

-- 1. Vendors table (replaces local PM Vendor Number List.xlsx)
create table if not exists public.vendors (
    vendor_no text primary key,
    company_no text default '1',
    name text not null,
    sort_name text default '',
    minority text default '',
    phone_no text default '',
    extension_num text default '',
    updated_at timestamptz not null default now()
);

create index if not exists idx_vendors_name on public.vendors (name);

-- 2. AP template metadata table (binary .xlsm lives in Supabase Storage bucket)
create table if not exists public.ap_templates (
    id bigserial primary key,
    name text not null unique,
    storage_path text not null,
    is_active boolean not null default true,
    sha256 text not null default '',
    uploaded_at timestamptz not null default now()
);

-- 3. Private Storage bucket for .xlsm macro-enabled templates
insert into storage.buckets (id, name, public)
values ('ap-templates', 'ap-templates', false)
on conflict (id) do nothing;

-- 4. Enable Row-Level Security (service_role bypasses RLS automatically;
--    if using an anon key with Supabase Auth, add appropriate authenticated policies).
alter table public.vendors enable row level security;
alter table public.ap_templates enable row level security;

-- 5. App login accounts (salted PBKDF2-SHA256 password hashes only)
create table if not exists public.app_users (
    username text primary key,
    password_hash text not null,
    created_at timestamptz not null default now()
);

alter table public.app_users enable row level security;

-- Example read-only policies for authenticated users (uncomment if using user JWTs):
-- create policy "Authenticated read vendors"
--   on public.vendors for select to authenticated using (true);
-- create policy "Authenticated read active template meta"
--   on public.ap_templates for select to authenticated using (true);
