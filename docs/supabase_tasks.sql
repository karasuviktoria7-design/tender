create table if not exists public.assistant_tasks (id bigint generated always as identity primary key, created_at timestamptz default now(), tender_no text, text text not null, status text default 'new', answer text, done_at timestamptz);
alter table public.assistant_tasks enable row level security;
create policy "owner all" on public.assistant_tasks for all using (auth.email() = 'karasuviktoria7@gmail.com') with check (auth.email() = 'karasuviktoria7@gmail.com');
grant select, insert, update, delete on public.assistant_tasks to authenticated;
