import Link from "next/link";
import { ArrowUpRight, Github } from "lucide-react";
import { BrandLogo } from "@/components/BrandLogo";
import { ThemeToggle } from "@/components/ThemeToggle";
import { GITHUB_REPO } from "@/lib/site";

const NAV_LINKS = [
  { href: "/tutorial", label: "Tutorial" },
  { href: "/#unduh", label: "Unduh" },
  { href: "/studio", label: "Studio Web" },
  { href: "/#faq", label: "FAQ" },
] as const;

export function SiteHeader() {
  return (
    <header className="sticky top-0 z-50 border-b border-[var(--border)] bg-[var(--bg)]/85 backdrop-blur-xl">
      <div className="shell flex h-16 items-center justify-between gap-3">
        <Link href="/" aria-label="in.torma beranda" className="inline-flex shrink-0 items-center">
          <BrandLogo className="h-5 w-auto" />
        </Link>

        <nav aria-label="Navigasi utama" className="hidden items-center gap-0.5 md:flex">
          {NAV_LINKS.map((item) => (
            <Link
              key={item.href}
              href={item.href}
              className="inline-flex h-9 items-center rounded-full px-3.5 text-[0.8125rem] font-medium text-[var(--text-secondary)] transition-colors hover:bg-[var(--accent-soft)] hover:text-[var(--accent-on-soft)]"
            >
              {item.label}
            </Link>
          ))}
          <a
            href={GITHUB_REPO}
            target="_blank"
            rel="noopener noreferrer"
            className="inline-flex h-9 items-center gap-1.5 rounded-full px-3.5 text-[0.8125rem] font-medium text-[var(--text-secondary)] transition-colors hover:bg-[var(--accent-soft)] hover:text-[var(--accent-on-soft)]"
          >
            <Github className="size-3.5" />
            GitHub
          </a>
        </nav>

        <div className="flex shrink-0 items-center gap-1">
          <ThemeToggle />
          <Link href="/#unduh" className="btn btn-primary btn-sm hidden sm:inline-flex">
            Unduh Plugin
            <ArrowUpRight className="size-3.5" />
          </Link>
        </div>
      </div>

      <div className="shell flex gap-1 overflow-x-auto pb-2 md:hidden">
        {NAV_LINKS.map((item) => (
          <Link key={item.href} href={item.href} className="chip">
            {item.label}
          </Link>
        ))}
        <a href={GITHUB_REPO} target="_blank" rel="noopener noreferrer" className="chip">
          <Github className="size-3.5" />
          GitHub
        </a>
      </div>
    </header>
  );
}
