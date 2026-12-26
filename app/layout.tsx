import type { Metadata } from "next";
import "./globals.css";

export const metadata: Metadata = {
  title: "AJARPRO AI | Smart Teaching Document Generator",
  description:
    "Platform AI untuk menyusun perangkat pembelajaran secara lengkap, sistematis, dan terintegrasi.",
};

export default function RootLayout({
  children,
}: Readonly<{
  children: React.ReactNode;
}>) {
  return (
    <html lang="id">
      <body>{children}</body>
    </html>
  );
}