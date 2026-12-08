-- Align barcode validation with keyboard-wedge and camera scanner normalisation.
-- Preserve the existing SECURITY DEFINER function's membership checks and transaction lock.
create or replace function public.record_warehouse_scan(item_uuid uuid, scanned_code text, scan_key text)
returns integer
language plpgsql
security definer
set search_path = ''
as $function$
declare
  item_row public.order_items%rowtype;
  product_row public.products%rowtype;
  current_user_id uuid;
  normalised_scan text;
  new_count integer;
begin
  current_user_id := auth.uid();
  if current_user_id is null then
    raise exception 'Authentication required';
  end if;

  normalised_scan := upper(
    regexp_replace(
      regexp_replace(trim(coalesce(scanned_code, '')), '^\](C1|E0|D2)', '', 'i'),
      '[^A-Za-z0-9]', '', 'g'
    )
  );
  if normalised_scan = '' then
    raise exception 'No barcode data received. Check the scanner input and try again';
  end if;
  if scan_key is null or trim(scan_key) = '' then
    raise exception 'Scan request key is missing';
  end if;

  select oi.* into item_row
  from public.order_items oi
  where oi.id = item_uuid
  for update;

  if not found then
    raise exception 'Order item not found';
  end if;
  if not public.has_org_role(item_row.organization_id, array['owner','admin','worker']) then
    raise exception 'Not authorised';
  end if;

  if item_row.product_id is not null then
    select p.* into product_row
    from public.products p
    where p.id = item_row.product_id
      and p.organization_id = item_row.organization_id;
  else
    select p.* into product_row
    from public.products p
    where p.organization_id = item_row.organization_id
      and upper(regexp_replace(p.name, '[^A-Za-z0-9]', '', 'g'))
          = upper(regexp_replace(item_row.product_name, '[^A-Za-z0-9]', '', 'g'))
      and normalised_scan in (
        upper(regexp_replace(coalesce(p.sku, ''), '[^A-Za-z0-9]', '', 'g')),
        upper(regexp_replace(coalesce(p.barcode, ''), '[^A-Za-z0-9]', '', 'g')),
        upper(regexp_replace(coalesce(p.isbn, ''), '[^A-Za-z0-9]', '', 'g'))
      )
    limit 1;
  end if;

  if not (
    normalised_scan = upper(regexp_replace(coalesce(item_row.sku, ''), '[^A-Za-z0-9]', '', 'g'))
    or normalised_scan = upper(regexp_replace(coalesce(item_row.barcode, ''), '[^A-Za-z0-9]', '', 'g'))
    or normalised_scan = upper(regexp_replace(coalesce(item_row.isbn, ''), '[^A-Za-z0-9]', '', 'g'))
    or normalised_scan = upper(regexp_replace(coalesce(product_row.sku, ''), '[^A-Za-z0-9]', '', 'g'))
    or normalised_scan = upper(regexp_replace(coalesce(product_row.barcode, ''), '[^A-Za-z0-9]', '', 'g'))
    or normalised_scan = upper(regexp_replace(coalesce(product_row.isbn, ''), '[^A-Za-z0-9]', '', 'g'))
  ) then
    raise exception 'Barcode does not match this order item';
  end if;

  if item_row.quantity_scanned >= item_row.quantity_ordered then
    raise exception 'Required quantity already scanned';
  end if;

  insert into public.scans(organization_id, order_item_id, code, scanned_by, idempotency_key)
  values (item_row.organization_id, item_row.id, normalised_scan, current_user_id, scan_key);

  new_count := item_row.quantity_scanned + 1;
  update public.order_items
  set quantity_scanned = new_count, updated_at = now()
  where id = item_row.id;

  update public.orders
  set status = 'picking', updated_at = now()
  where id = item_row.order_id
    and status in ('new', 'imported');

  return new_count;
end;
$function$;
