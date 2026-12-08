import type { Metadata } from "next";
import "./globals.css";
export const metadata: Metadata = { title: "Pick Pack Pro | Warehouse Fulfilment", description: "Pick, scan and pack orders faster with Pick Pack Pro — a mobile-first warehouse fulfilment workspace." };
export default function RootLayout({ children }: Readonly<{children: React.ReactNode}>) { return <html lang="en"><body>{children}</body></html>; }
