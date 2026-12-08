-- Preserve the existing authenticated Supabase RPC contract without exposing
-- SECURITY DEFINER implementations through PostgREST.
alter function public.create_workspace(text) set schema private;
alter function public.allocate_warehouse_box_item(uuid, uuid, integer) set schema private;
alter function public.mark_warehouse_order_ready(uuid) set schema private;
alter function public.record_warehouse_scan(uuid, text, text) set schema private;

revoke all on function private.create_workspace(text) from public, anon;
revoke all on function private.allocate_warehouse_box_item(uuid, uuid, integer) from public, anon;
revoke all on function private.mark_warehouse_order_ready(uuid) from public, anon;
revoke all on function private.record_warehouse_scan(uuid, text, text) from public, anon;

grant execute on function private.create_workspace(text) to authenticated;
grant execute on function private.allocate_warehouse_box_item(uuid, uuid, integer) to authenticated;
grant execute on function private.mark_warehouse_order_ready(uuid) to authenticated;
grant execute on function private.record_warehouse_scan(uuid, text, text) to authenticated;

create or replace function public.create_workspace(workspace_name text)
returns uuid
language sql
security invoker
set search_path = ''
as $function$
  select private.create_workspace(workspace_name);
$function$;

create or replace function public.allocate_warehouse_box_item(box_uuid uuid, item_uuid uuid, add_quantity integer)
returns integer
language sql
security invoker
set search_path = ''
as $function$
  select private.allocate_warehouse_box_item(box_uuid, item_uuid, add_quantity);
$function$;

create or replace function public.mark_warehouse_order_ready(order_uuid uuid)
returns boolean
language sql
security invoker
set search_path = ''
as $function$
  select private.mark_warehouse_order_ready(order_uuid);
$function$;

create or replace function public.record_warehouse_scan(item_uuid uuid, scanned_code text, scan_key text)
returns integer
language sql
security invoker
set search_path = ''
as $function$
  select private.record_warehouse_scan(item_uuid, scanned_code, scan_key);
$function$;

revoke all on function public.create_workspace(text) from public, anon, authenticated;
revoke all on function public.allocate_warehouse_box_item(uuid, uuid, integer) from public, anon, authenticated;
revoke all on function public.mark_warehouse_order_ready(uuid) from public, anon, authenticated;
revoke all on function public.record_warehouse_scan(uuid, text, text) from public, anon, authenticated;

grant execute on function public.create_workspace(text) to authenticated;
grant execute on function public.allocate_warehouse_box_item(uuid, uuid, integer) to authenticated;
grant execute on function public.mark_warehouse_order_ready(uuid) to authenticated;
grant execute on function public.record_warehouse_scan(uuid, text, text) to authenticated;
