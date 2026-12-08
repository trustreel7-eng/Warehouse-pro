-- Keep RLS authorization helpers outside the exposed PostgREST API schema.
-- Policies retain their function OIDs when a function is moved between schemas.
create schema if not exists private authorization postgres;
revoke all on schema private from public, anon;
grant usage on schema private to authenticated;

alter function public.has_org_role(uuid, text[]) set schema private;
alter function public.is_org_member(uuid) set schema private;

revoke all on function private.has_org_role(uuid, text[]) from public, anon;
revoke all on function private.is_org_member(uuid) from public, anon;
grant execute on function private.has_org_role(uuid, text[]) to authenticated;
grant execute on function private.is_org_member(uuid) to authenticated;

-- Public application RPCs keep their explicit authorization checks,
-- but those checks now use the non-exposed helper.
do $$
declare
  f record;
  definition text;
begin
  for f in
    select p.oid
    from pg_proc p
    join pg_namespace n on n.oid = p.pronamespace
    where n.nspname = 'public'
      and p.proname in (
        'allocate_warehouse_box_item',
        'mark_warehouse_order_ready',
        'record_warehouse_scan'
      )
  loop
    definition := pg_get_functiondef(f.oid);
    definition := replace(definition, 'public.has_org_role', 'private.has_org_role');
    execute definition;
  end loop;
end;
$$;

-- A table UNIQUE constraint already enforces the same key pair.
-- This partial index duplicated that uniqueness rule.
drop index if exists public.scans_org_idempotency_key_uidx;