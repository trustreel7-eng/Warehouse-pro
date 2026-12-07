# Warehouse Pro

Warehouse order fulfilment app built with Next.js 15, Supabase Auth/Postgres/Storage and Vercel.

## Current application areas
- Email/password sign-up, login and password reset
- Tenant workspace creation
- Order dashboard and manual order creation
- Excel/CSV import, plus best-effort PDF text extraction
- Client and product records
- SKU/barcode/ISBN scanning with the database's atomic `record_warehouse_scan` RPC
- Multiple packing boxes per order, dimensions and weight, with scanned-quantity allocation checks

## Required environment variables
Copy `.env.example` to `.env.local` and set the Supabase project URL and publishable key.

## Run locally
```bash
npm install
npm run dev
```

## Production verification still required
A successful Vercel build is not a complete end-to-end acceptance test. Before operational handover, verify a real account can sign up and confirm email, create a workspace, import sample Excel and PDF documents, review extracted lines, create/edit/delete clients and products, scan valid/invalid/duplicate/excess barcodes, allocate units across multiple boxes, and mark an order ready only when every ordered unit is scanned and packed. Test on mobile and desktop. Configure Supabase Auth Site URL/redirect URLs and production SMTP. PDF extraction is heuristic and needs human review against the source document.
