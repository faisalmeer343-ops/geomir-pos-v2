import type { Metadata } from "next";
import "./globals.css";

export const metadata: Metadata = {
  title: "XYZ Medical Store POS",
  description: "Complete Pharmacy POS System",
};

export default function RootLayout({
  children,
}: {
  children: React.ReactNode;
}) {
  return (
    <html lang="en">
      <body>{children}</body>
    </html>
  );
}