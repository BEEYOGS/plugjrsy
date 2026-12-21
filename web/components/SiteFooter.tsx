import Link from "next/link";
import { ArrowUpRight } from "lucide-react";
import { BrandLogo } from "@/components/BrandLogo";
import { CSV_TEMPLATE, GITHUB_REPO, PLUGIN_ZIP, VERSION_LABEL } from "@/lib/site";

const PRODUCT_LINKS = [
  { href: PLUGIN_ZIP, label: "Unduh plugin (.zip)", download: true },
  { href: CSV_TEMPLATE, label: "Template CSV order", download: true },
  { href: "/studio", label: "Studio web & preview" },
  { href: "/tutorial", label: "Tutorial instalasi" },
];

const INFO_LINKS = [
  { href: GITHUB_REPO, label: "Repo GitHub", external: true },
  { href: "/#fitur", label: "Fitur plugin" },
  { href: "/#faq", label: "Pertanyaan umum" },
  { href: "mailto:lucky77ag@gmail.com", label: "lucky77ag@gmail.com", external: true },
];

export function SiteFooter() {
  return (
    <footer className="border-t border-[var(--border)] bg-[var(--bg-subtle)]">
      <div className="shell pb-10 pt-14 md:pt-16">
        <div className="grid grid-cols-2 gap-10 lg:grid-cols-12">
          <div className="col-span-2 lg:col-span-6">
            <Link href="/" aria-label="in.torma beranda" className="inline-flex items-center">
              <BrandLogo className="h-6 w-auto" />
            </Link>
            <p className="mt-4 max-w-sm text-sm leading-relaxed text-[var(--text-secondary)]">
              Plugin CorelDRAW untuk grading pola jahit multi-panel, auto-fit nama dan
              nomor punggung, tagging objek, pre-flight, serta nesting roll Skyline
              Bottom-Left.
            </p>
            <p className="mt-4 font-mono text-[11px] uppercase tracking-[0.12em] text-[var(--text-muted)]">
              Jersey Studio {VERSION_LABEL} · CorelDRAW VBA
            </p>
          </div>

          <div className="lg:col-span-3">
            <h3 className="eyebrow">Produk</h3>
            <ul className="mt-4 space-y-2.5 text-sm text-[var(--text-secondary)]">
              {PRODUCT_LINKS.map((link) => (
                <li key={link.href}>
                  {link.download ? (
                    <a href={link.href} download className="transition-colors hover:text-[var(--accent)]">
                      {link.label}
                    </a>
                  ) : (
                    <Link href={link.href} className="transition-colors hover:text-[var(--accent)]">
                      {link.label}
                    </Link>
                  )}
                </li>
              ))}
            </ul>
          </div>

          <div className="lg:col-span-3">
            <h3 className="eyebrow">Info</h3>
            <ul className="mt-4 space-y-2.5 text-sm text-[var(--text-secondary)]">
              {INFO_LINKS.map((link) => (
                <li key={link.href}>
                  <a
                    href={link.href}
                    {...(link.external ? { target: "_blank", rel: "noopener noreferrer" } : {})}
                    className="inline-flex items-center gap-1 transition-colors hover:text-[var(--accent)]"
                  >
                    {link.label}
                    {link.external && <ArrowUpRight className="size-3" />}
                  </a>
                </li>
              ))}
            </ul>
          </div>
        </div>

        <div className="mt-12 flex flex-col gap-3 border-t border-[var(--border)] pt-6 sm:flex-row sm:items-center sm:justify-between">
          <p className="font-mono text-[11px] uppercase tracking-[0.12em] text-[var(--text-muted)]">
            © {new Date().getFullYear()} in.torma Studio
          </p>
          <span className="font-mono text-[11px] uppercase tracking-[0.12em] text-[var(--text-muted)]">
            Desain &amp; cetak · Indonesia
          </span>
        </div>
      </div>
    </footer>
  );
}
