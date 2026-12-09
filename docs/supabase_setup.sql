create table if not exists public.tender_state (no text primary key, status text, note text, due_result date, due_contract date, our_price numeric, updated_at timestamptz default now());
alter table public.tender_state enable row level security;
create policy "read all" on public.tender_state for select using (true);
create policy "owner insert" on public.tender_state for insert with check (auth.email() = 'karasuviktoria7@gmail.com');
create policy "owner update" on public.tender_state for update using (auth.email() = 'karasuviktoria7@gmail.com');
create policy "owner delete" on public.tender_state for delete using (auth.email() = 'karasuviktoria7@gmail.com');
grant select on public.tender_state to anon, authenticated;
grant insert, update, delete on public.tender_state to authenticated;
