import type { Metadata } from "next";
import "./globals.css";
export const metadata: Metadata = { title: "Warehouse Pro | Order Fulfilment", description: "Fast, accurate warehouse picking, scanning and multi-box packing." };
export default function RootLayout({ children }: Readonly<{children: React.ReactNode}>) { return <html lang="en"><body>{children}</body></html>; }
