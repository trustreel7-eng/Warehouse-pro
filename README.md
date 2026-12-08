# Warehouse Pro

Warehouse Pro is a mobile-first warehouse order-fulfilment app built with Next.js 15, Supabase Auth/Postgres/Storage and Vercel.

## Included workflows

- Email/password sign-up and sign-in
- Password reset email with a dedicated new-password recovery screen
- Workspace creation and multi-tenant access enforced by Supabase Row Level Security (RLS)
- Dashboard, manual order creation and order listing
- XLSX/XLS/CSV order import with detected headers and original files stored in the private `warehouse-imports` bucket
- Text-based PDF table extraction with an editable review step before saving
- Client create, edit and delete
- Product create, edit, delete and bulk XLSX/XLS/CSV import
- Product identifiers: SKU, barcode and ISBN
- Product and box dimensions (length, width, height) and weight
- USB/Bluetooth keyboard-wedge barcode scanner support
- Dedicated full-screen mobile camera scanner with a wide label scan target
- Success beep and vibration after the database confirms an accepted scan (device/browser support permitting)
- Database-validated scanning with mismatched-code and over-scan rejection
- Multi-box packing with transactional quantity allocation
- Dispatch readiness checks; boxes are sealed only after every ordered unit is scanned and allocated

## Import formats

### Order spreadsheets

Include a header row with fields such as:

- Product / Product Name / Item
- SKU (optional)
- Barcode / EAN / UPC (optional)
- ISBN (optional)
- Quantity (required)

The importer searches for a suitable header row near the top of the worksheet. Each imported line must have a product identifier/name and a positive whole-number quantity.

### PDF order manifests

PDF extraction uses embedded text and positioned table cells. Include clear **Product** (or **Item**) and **Quantity** column headings. SKU, Barcode and ISBN columns are optional. Extracted rows are shown in an editable review step before the order is saved.

Scanned/image-only PDFs are not OCR-processed. Convert those documents to a text-based PDF or XLSX/CSV before importing. Always reconcile the review rows and order totals against the source document.

### Product catalogue

For product imports, include Product / Product Name plus optional SKU, Barcode, ISBN, Description, Length (mm), Width (mm), Height (mm) and Weight (g).

## Local development

Copy `.env.example` to `.env.local` and set:

- `NEXT_PUBLIC_SUPABASE_URL`
- `NEXT_PUBLIC_SUPABASE_PUBLISHABLE_KEY`

Then run:

```bash
npm install
npm run dev
```

For a production compilation check:

```bash
npm run build
```

## Supabase production configuration

The hosted Warehouse Pro project already contains the app tables, RLS policies, transactional RPCs and private `warehouse-imports` bucket. The app calls these authenticated RPCs:

- `create_workspace(workspace_name)`
- `record_warehouse_scan(item_uuid, scanned_code, scan_key)`
- `allocate_warehouse_box_item(box_uuid, item_uuid, add_quantity)`
- `mark_warehouse_order_ready(order_uuid)`

The public RPC endpoints are `SECURITY INVOKER` wrappers. Their privileged implementations and the RLS membership/role helpers live in the non-exposed `private` schema, with explicit authenticated-only grants. Allocation and dispatch checks run transactionally in the database. A live authenticated database QA transaction has passed: GS1 prefix scanning, wrong-code rejection, over-scan rejection, same-box quantity increment, multi-box allocation, over-pack rejection, dispatch readiness and box sealing. The temporary QA rows were rolled back after the test.

**Migration portability note:** the repository now tracks the hosted hardening migrations for barcode normalisation, private RLS helper functions, duplicate scan-index cleanup, and invoker RPC wrappers. The earlier historical schema migrations that originally created the app tables, policies, storage bucket and first RPCs are still missing from Git. Do not run a production reset or assume `supabase db reset` can recreate the hosted database from this repository. A complete clean-install schema baseline still needs to be checked in before fresh-project provisioning is repeatable.

## Production handover checklist

The production site is deployed, but these account/device acceptance items still need to be completed:

1. In [Supabase Auth URL Configuration](https://supabase.com/dashboard/project/hnyxonxttvkxgtwbteej/auth/url-configuration), set **Site URL** to `https://warehouse-pro-rebuild.vercel.app` and add **Redirect URL** `https://warehouse-pro-rebuild.vercel.app/**`. Keep `http://localhost:3000/**` only if local development is required.
2. Configure and verify custom SMTP for confirmation and password-reset emails. SMTP provider credentials must be supplied by the project owner in the Supabase Dashboard; do not commit SMTP secrets to Git or Vercel source files.
3. Leaked-password protection is currently disabled. This Supabase organization is on the Free plan, and Supabase documents this feature as Pro-plan-and-above. Upgrade only after approving the subscription cost.
4. Create/confirm the production owner account and complete one real password-reset cycle.
5. Create a workspace, then verify client and product create/edit/delete.
6. Import a representative XLSX/CSV order, product catalogue and a text-based PDF; compare the resulting rows and totals to the source files.
7. Test valid, invalid, duplicate and excess scans using the actual USB/Bluetooth scanner.
8. Test camera scanning on the actual warehouse phone/tablet, including camera permissions, focus, beep and vibration.
9. Pack the same SKU across multiple boxes, including adding additional quantity to the same box; confirm over-packing is rejected.
10. Verify an order cannot become ready until every unit is scanned and allocated; confirm boxes become sealed.
11. Verify the workflow on the warehouse's actual mobile and desktop browsers.
12. Configure backups, monitoring and an operational rollback owner.

A green Vercel build and HTTP 200 confirm deployment health, not the end-to-end acceptance steps above.

## Not included

- OCR for scanned/image-only PDF files
- Carrier integrations, shipping-rate purchase or dispatch-label generation
- Automated real-device camera/scanner acceptance tests
