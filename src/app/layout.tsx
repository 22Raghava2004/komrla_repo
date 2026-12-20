import type { Metadata } from "next";
import "./globals.css";

export const metadata: Metadata = {
  title: "Komarla LiveOps — Factory Sheets & AI Analytics",
  description:
    "Real-time Google Sheets sync, shop-floor stock tracking, formula engine, and AI report studio for Komarla Feeds & Foods.",
};

export default function RootLayout({
  children,
}: Readonly<{
  children: React.ReactNode;
}>) {
  return (
    <html lang="en">
      <body className="theme-day antialiased m-0 p-0 transition-colors duration-200">
        {children}
      </body>
    </html>
  );
}
