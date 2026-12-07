# Warehouse Pro

Warehouse Pro is a responsive warehouse order-fulfilment app built with Next.js 15, Supabase Auth/Postgres/Storage and Vercel.

## Included workflows

- Email/password sign-up, login, password reset and workspace creation
- Multi-tenant data access enforced by Supabase RLS and role checks
- Dashboard, manual order creation and order listing
- XLSX/XLS/CSV order import with original files stored in the private `warehouse-imports` bucket
- Client create, edit and delete
- Product create, edit, delete and bulk XLSX/XLS/CSV import
- Product identifiers: SKU, barcode, ISBN
- Product and box dimensions (length, width, height) and weight
- Keyboard-wedge USB/Bluetooth barcode scanner input
- Database-validated scanning with over-scan and mismatched-code rejection
- Multi-box packing with transactional quantity allocation
- Database-validated dispatch readiness; boxes are sealed only after all ordered units are scanned and allocated

## Import format

For order spreadsheets, include a header row with columns such as:

- Product / Product Name
- SKU
- Barcode / EAN / UPC
- ISBN
- Quantity

For product imports, include Product / Product Name plus optional SKU, Barcode, ISBN, Description, Length (mm), Width (mm), Height (mm), and Weight (g).

**PDF order import is intentionally paused.** PDF text extraction can misread multi-column tables and silently combine unrelated fields. Export the source PDF table to XLSX/CSV or enter the order manually. This is safer than importing guessed product rows. A reviewed PDF extraction workflow is a future enhancement.

## Required environment variables

Copy `.env.example` to `.env.local` and set:

- `NEXT_PUBLIC_SUPABASE_URL`
- `NEXT_PUBLIC_SUPABASE_PUBLISHABLE_KEY`

## Run locally

```bash
npm install
npm run dev
```

## Supabase requirements

The app expects the Warehouse Pro schema and private `warehouse-imports` storage bucket. The database migration history and RPCs are applied to the connected project. The authenticated RPCs used by the app are:

- `create_workspace(workspace_name)`
- `record_warehouse_scan(item_uuid, scanned_code, scan_key)`
- `allocate_warehouse_box_item(box_uuid, item_uuid, add_quantity)`
- `mark_warehouse_order_ready(order_uuid)`

The last two RPCs perform allocation and dispatch checks transactionally in the database.

## Production handover checklist

Before staff use the app for live orders:

1. Set Supabase Auth Site URL to the chosen production URL and add its redirect wildcard.
2. Configure production SMTP so confirmation and password-reset emails are delivered reliably.
3. Enable Supabase leaked-password protection.
4. Create a real owner account and confirm the email flow.
5. Create a workspace; add a client and product; verify edit and delete.
6. Import a representative XLSX/CSV order and product catalogue; reconcile totals with the source files.
7. Test valid, invalid, duplicate and excess scans with the actual USB/Bluetooth scanner.
8. Pack the same SKU across multiple boxes, including adding more quantity to the same box; verify over-packing is rejected.
9. Verify an order cannot become ready until every unit is scanned and packed; verify boxes become sealed.
10. Test on the warehouse's actual phones/tablets and desktop browsers.
11. Configure backups, monitoring and an operational rollback owner.

A green Vercel build and HTTP 200 confirm deployment health, not the end-to-end acceptance steps above. PDF extraction, camera scanning, shipping/carrier integrations and dispatch label generation are not currently included.
