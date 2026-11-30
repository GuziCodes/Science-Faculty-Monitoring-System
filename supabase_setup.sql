-- =====================================================================
--  JNHS Science Resource Inventory & Risk Monitoring — database setup
--  (Project STARS / SCI-CARE)
--
--  Run this ONCE in Supabase:  SQL Editor  ->  New query  ->  paste  ->  Run.
--  It is safe to run again at ANY time; it never deletes your data.
--
--  What it creates / upgrades
--    staff               the list of e-mail addresses allowed to use the site
--    inventory_items     Resource & Property Tracker rows (new DepEd columns)
--    risk_entries        Facility & Risk Monitoring Checklist rows
--    utilization_entries Equipment Utilization Rate (EUR) rows
--    requisition_meta    Lab Requisition header (one shared form)
--    requisition_items   Lab Requisition item rows
--    export_settings     the Word-export look, shared by all staff
--
--  Security: every table is locked. Only a signed-in person whose e-mail is
--  on the `staff` list can read or change anything. Everyone else
--  (including visitors who are not logged in) gets nothing.
-- =====================================================================


-- 1) Who is allowed in ------------------------------------------------------
create table if not exists public.staff (
  email      text not null,
  full_name  text,
  created_at timestamptz not null default now()
);
create unique index if not exists staff_email_key on public.staff (lower(email));
alter table public.staff enable row level security;

-- true when the person making the request is signed in AND on the staff list
create or replace function public.is_staff()
returns boolean
language sql
stable
security definer
set search_path = public
as $$
  select exists (
    select 1 from public.staff s
    where lower(s.email) = lower(coalesce(auth.jwt() ->> 'email', ''))
  );
$$;
revoke all on function public.is_staff() from public, anon;
grant execute on function public.is_staff() to authenticated;

drop policy if exists "staff can read the staff list" on public.staff;
create policy "staff can read the staff list"
  on public.staff for select to authenticated
  using (public.is_staff());
-- (No insert/update/delete policy on purpose: staff are added by an
--  administrator in the SQL Editor, never from the website.)


-- 2) Resource & Property Tracker --------------------------------------------
--    First created with the original columns; this section upgrades it to
--    the new DepEd column set WITHOUT losing existing rows.
create table if not exists public.inventory_items (
  id           uuid primary key default gen_random_uuid(),
  seq          bigint generated always as identity,          -- keeps rows in the order they were added
  article      text not null check (btrim(article) <> ''),   -- Article / Item name
  description  text not null default '',                     -- specifications / details
  category     text not null default 'Science Equipment',
  old_property_no text not null default '',                  -- Old Property No. Assigned (was "tag")
  new_property_no text not null default '',                  -- New Property No. (0000-00-00-0000-00)
  unit_of_measure text not null default 'piece',
  unit_value   numeric(14,2) not null default 0 check (unit_value >= 0),
  qty_property_card  numeric(12,2) not null default 0 check (qty_property_card >= 0),   -- Quantity per Property Card
  qty_physical_count numeric(12,2) not null default 0 check (qty_physical_count >= 0),  -- Quantity per Physical Count
  acquired_on  date,
  condition    text not null default 'Serviceable',
  location     text not null default '',
  focal_person text not null default '',
  facility_risk_classification text not null default '',     -- chemicals & reagents only
  remarks      text not null default '',
  created_at   timestamptz not null default now(),
  created_by   uuid default auth.uid(),
  updated_at   timestamptz not null default now(),
  updated_by   uuid
);

-- --- upgrade an OLDER database that still has the original columns ---------
do $$ begin
  -- rename old "tag" column to old_property_no (keeps its values)
  if exists (select 1 from information_schema.columns
             where table_schema = 'public' and table_name = 'inventory_items' and column_name = 'tag')
     and not exists (select 1 from information_schema.columns
             where table_schema = 'public' and table_name = 'inventory_items' and column_name = 'old_property_no') then
    alter table public.inventory_items rename column tag to old_property_no;
  end if;
end $$;

alter table public.inventory_items
  add column if not exists article        text not null default '',
  add column if not exists description    text not null default '',
  add column if not exists new_property_no text not null default '',
  add column if not exists unit_of_measure text not null default 'piece',
  add column if not exists qty_property_card  numeric(12,2) not null default 0,
  add column if not exists qty_physical_count numeric(12,2) not null default 0,
  add column if not exists facility_risk_classification text not null default '';

-- Fill the new columns from the old ones (only where still empty)
update public.inventory_items set article  = description      where btrim(coalesce(article,'')) = '';
update public.inventory_items set qty_property_card  = coalesce(qty, 0) where qty_property_card = 0;
update public.inventory_items set qty_physical_count = coalesce(qty, 0) where qty_physical_count = 0;

-- Total Value is always calculated: Qty per PHYSICAL COUNT x Unit Value
alter table public.inventory_items drop column if exists total_value;
alter table public.inventory_items
  add column total_value numeric generated always as (round(coalesce(qty_physical_count,0) * unit_value, 2)) stored;

-- two different items may not share the same old property number (blanks are fine)
create unique index if not exists inventory_items_property_no_key
  on public.inventory_items (lower(old_property_no)) where old_property_no <> '';


-- 3) Facility & Risk Monitoring Checklist -----------------------------------
create table if not exists public.risk_entries (
  id          uuid primary key default gen_random_uuid(),
  seq         bigint generated always as identity,
  area        text not null check (btrim(area) <> ''),       -- Area / Risk Domain
  parameter   text not null default '',                      -- inspection parameters (one per line)
  status      text not null default 'Partial',               -- Compliant / Partial / Non-Compliant
  severity    text not null default 'Medium',                -- Low / Medium / High
  deficiencies text not null default '',
  action_plan text not null default '',
  target_date text not null default '',                      -- text so "Ongoing" is allowed
  responsible text not null default '',
  created_at  timestamptz not null default now(),
  created_by  uuid default auth.uid(),
  updated_at  timestamptz not null default now(),
  updated_by  uuid
);


-- 4) Equipment Utilization Rate (EUR) ----------------------------------------
--    EUR% = items utilized / total available x 100  (calculated on the site)
create table if not exists public.utilization_entries (
  id              uuid primary key default gen_random_uuid(),
  seq             bigint generated always as identity,
  article         text not null check (btrim(article) <> ''),  -- equipment / material name
  total_available numeric(12,2) not null default 0 check (total_available >= 0),
  items_utilized  numeric(12,2) not null default 0 check (items_utilized >= 0),
  created_at      timestamptz not null default now(),
  created_by      uuid default auth.uid(),
  updated_at      timestamptz not null default now(),
  updated_by      uuid
);


-- 5) Lab Requisition (single shared form: one header + item rows) ------------
create table if not exists public.requisition_meta (
  id            int primary key default 1 check (id = 1),
  control_no    text not null default '',
  request_date  text not null default '',
  teacher       text not null default '',
  grade_section text not null default '',
  subject_topic text not null default '',
  activity_date text not null default '',
  lab_room      text not null default '',
  updated_at    timestamptz not null default now(),
  updated_by    uuid
);

create table if not exists public.requisition_items (
  id              uuid primary key default gen_random_uuid(),
  seq             bigint generated always as identity,
  property_tag    text not null default '',
  description     text not null check (btrim(description) <> ''),
  qty_issued      numeric(12,2) not null default 0 check (qty_issued >= 0),
  issuance_status text not null default 'Borrowed',           -- Borrowed / Reserved / Returned
  return_condition text not null default 'Intact / Good',     -- Intact / Good / Damaged / Lost
  created_at      timestamptz not null default now(),
  created_by      uuid default auth.uid(),
  updated_at      timestamptz not null default now(),
  updated_by      uuid
);


-- 6) Export look, shared by everyone (a single row) ---------------------------
create table if not exists public.export_settings (
  id         int primary key default 1 check (id = 1),
  data       jsonb not null,
  updated_at timestamptz not null default now(),
  updated_by uuid default auth.uid()
);


-- 7) Record who changed a row, and when --------------------------------------
create or replace function public.touch_row()
returns trigger
language plpgsql
as $$
begin
  new.updated_at := now();
  new.updated_by := auth.uid();
  return new;
end;
$$;

do $$ begin
  if not exists (select 1 from information_schema.tables
                 where table_schema = 'public' and table_name = 'inventory_items') then
    return;
  end if;
end $$;

drop trigger if exists inventory_items_touch on public.inventory_items;
create trigger inventory_items_touch before update on public.inventory_items
  for each row execute function public.touch_row();

drop trigger if exists risk_entries_touch on public.risk_entries;
create trigger risk_entries_touch before update on public.risk_entries
  for each row execute function public.touch_row();

drop trigger if exists utilization_entries_touch on public.utilization_entries;
create trigger utilization_entries_touch before update on public.utilization_entries
  for each row execute function public.touch_row();

drop trigger if exists requisition_meta_touch on public.requisition_meta;
create trigger requisition_meta_touch before update on public.requisition_meta
  for each row execute function public.touch_row();

drop trigger if exists requisition_items_touch on public.requisition_items;
create trigger requisition_items_touch before update on public.requisition_items
  for each row execute function public.touch_row();

drop trigger if exists export_settings_touch on public.export_settings;
create trigger export_settings_touch before update on public.export_settings
  for each row execute function public.touch_row();


-- 8) Lock everything: staff only ---------------------------------------------
alter table public.inventory_items     enable row level security;
alter table public.risk_entries        enable row level security;
alter table public.utilization_entries enable row level security;
alter table public.requisition_meta    enable row level security;
alter table public.requisition_items   enable row level security;
alter table public.export_settings     enable row level security;

do $$
declare t text;
begin
  foreach t in array array['inventory_items','risk_entries','utilization_entries',
                           'requisition_meta','requisition_items','export_settings']
  loop
    execute format('drop policy if exists "staff full access" on public.%I', t);
    execute format(
      'create policy "staff full access" on public.%I for all to authenticated
       using (public.is_staff()) with check (public.is_staff())', t);
  end loop;
end $$;

-- belt and braces: visitors who are not logged in get no table access at all
revoke all on public.staff, public.inventory_items, public.risk_entries,
  public.utilization_entries, public.requisition_meta, public.requisition_items,
  public.export_settings from anon;


-- 9) Add the first staff member ----------------------------------------------
-- Remove the two dashes at the start of the next line, put in YOUR e-mail
-- (the same one you use to log in), and run it again. Add more people the same way.
--
-- insert into public.staff (email, full_name) values ('you@example.com', 'Your Name') on conflict do nothing;
