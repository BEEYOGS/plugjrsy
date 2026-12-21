import type { Metadata } from "next";
import localFont from "next/font/local";
import "./globals.css";
import { SiteHeader } from "@/components/SiteHeader";
import { SiteFooter } from "@/components/SiteFooter";

const geistSans = localFont({
  src: [
    { path: "./fonts/Geist-Regular.ttf", weight: "400", style: "normal" },
    { path: "./fonts/Geist-Medium.ttf", weight: "500", style: "normal" },
    { path: "./fonts/Geist-SemiBold.ttf", weight: "600", style: "normal" },
    { path: "./fonts/Geist-Bold.ttf", weight: "700", style: "normal" },
  ],
  variable: "--font-geist-sans",
  display: "swap",
});

const themeInit = `(function(){try{var t=localStorage.getItem('int-theme');if(t==='light'){document.documentElement.classList.remove('dark')}else{document.documentElement.classList.add('dark')}}catch(e){}})();`;

export const metadata: Metadata = {
  title: {
    default: "in.torma Jersey Studio v3.1 - Plugin CorelDRAW & Studio Web",
    template: "%s · in.torma Jersey Studio",
  },
  description:
    "Unduh plugin CorelDRAW in.torma Jersey Studio v3.1: grading multi-panel, auto-fit nama/nomor, nesting roll Skyline Bottom-Left, pre-flight PF-01..14, dan bridge lokal 127.0.0.1:47890.",
  icons: {
    icon: "/brand/icon.svg",
    apple: "/brand/apple-touch-icon.png",
  },
};

export default function RootLayout({
  children,
}: {
  children: React.ReactNode;
}) {
  return (
    <html lang="id" className={`dark ${geistSans.variable}`} suppressHydrationWarning>
      <body className="surface-mesh min-h-dvh font-sans antialiased">
        <script dangerouslySetInnerHTML={{ __html: themeInit }} />
        <SiteHeader />
        {children}
        <SiteFooter />
      </body>
    </html>
  );
}
