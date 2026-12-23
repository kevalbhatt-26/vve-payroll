create table app_users (user_id uuid primary key references auth.users on delete cascade);

create table settings (
  id int primary key default 1 check (id = 1),
  pf_rate numeric default 12, pf_ceiling numeric default 25000,
  esic_rate numeric default 0.75, esic_ceiling numeric default 21000,
  pt_above numeric default 12000, pt_amount numeric default 200
);
insert into settings default values;

create table employees (
  id bigint generated always as identity primary key,
  name text not null, company text not null check (company in ('VE','VEPL')),
  site text not null, designation text,
  basic numeric not null check (basic >= 0),
  hra numeric not null default 0 check (hra >= 0),
  allowance numeric not null default 0 check (allowance >= 0),
  uan text, bank_account text unique, ifsc text,
  active boolean not null default true
);

create table attendance (
  employee_id bigint references employees, month text,
  days numeric not null check (days between 0 and 31),
  ot numeric not null default 0 check (ot >= 0),
  advance numeric not null default 0 check (advance >= 0),
  primary key (employee_id, month)
);

create table payroll (
  employee_id bigint references employees, month text,
  data jsonb not null, locked_at timestamptz default now(),
  primary key (employee_id, month)
);

create function is_member() returns boolean language sql stable security definer
set search_path = public as $$ select exists (select 1 from app_users where user_id = auth.uid()) $$;

alter table app_users enable row level security;
alter table settings enable row level security;
alter table employees enable row level security;
alter table attendance enable row level security;
alter table payroll enable row level security;

create policy r on settings for select using (is_member());
create policy a on employees for all using (is_member()) with check (is_member());
create policy a on attendance for all using (is_member()) with check (is_member());
create policy r on payroll for select using (is_member());
create policy i on payroll for insert with check (is_member());
-- No update or delete policy on payroll: saved salary stays locked.
