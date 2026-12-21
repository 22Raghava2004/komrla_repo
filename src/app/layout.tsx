import type { Metadata } from "next";
import "./globals.css";

export const metadata: Metadata = {
  title: "Komarla LiveOps — Google Sheets & Report Studio",
  description:
    "Real-time Google Sheets sync, shop-floor stock tracking, formula engine, and drag-and-drop report studio for Komarla Feeds & Foods.",
};

export default function RootLayout({
  children,
}: Readonly<{
  children: React.ReactNode;
}>) {
  return (
    <html lang="en">
      <head>
        <link rel="preconnect" href="https://fonts.googleapis.com" />
        <link rel="preconnect" href="https://fonts.gstatic.com" crossOrigin="anonymous" />
        <link
          href="https://fonts.googleapis.com/css2?family=JetBrains+Mono:wght@400;500;600&family=Plus+Jakarta+Sans:wght@400;500;600;700;800&display=swap"
          rel="stylesheet"
        />
      </head>
      <body className="theme-day antialiased m-0 p-0 transition-colors duration-200">
        {children}
      </body>
    </html>
  );
}
