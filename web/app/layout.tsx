import type { Metadata } from "next";
import { Inter, JetBrains_Mono } from "next/font/google";
import "./globals.css";

const geistSans = Inter({
  subsets: ["latin"],
  variable: "--font-geist-sans",
  display: "swap",
});

const geistMono = JetBrains_Mono({
  subsets: ["latin"],
  variable: "--font-geist-mono",
  display: "swap",
});

export const metadata: Metadata = {
  title: "in.torma Jersey Studio v3.1 — Grading & Nesting Portal",
  description:
    "Portal web untuk validasi CSV order, simulasi grading pola multi-panel, preview nesting roll Skyline Bottom-Left, dan unduhan plugin CorelDRAW VBA v3.1.",
};

export default function RootLayout({
  children,
}: {
  children: React.ReactNode;
}) {
  return (
    <html lang="id" className={`${geistSans.variable} ${geistMono.variable}`}>
      <body className="min-h-screen bg-black font-sans text-[#ededed] antialiased">
        {children}
      </body>
    </html>
  );
}
