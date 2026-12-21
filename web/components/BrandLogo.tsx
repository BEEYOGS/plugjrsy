const RASIO_LEBAR = 11811;
const RASIO_TINGGI = 2545;

/**
 * Logo resmi in.torma dari aset vektor asli.
 * Mode gelap -> int.svg (putih), mode terang -> int-dark.svg (#111111).
 * Dua <img> dengan kelas dark: agar tetap kompatibel tanpa JavaScript.
 */
export function BrandLogo({
  className = "h-5 w-auto",
}: {
  className?: string;
}) {
  return (
    <span className="inline-flex items-center">
      {/* eslint-disable-next-line @next/next/no-img-element */}
      <img
        src="/brand/int-dark.svg"
        alt="in.torma"
        width={RASIO_LEBAR}
        height={RASIO_TINGGI}
        className={`block select-none object-contain dark:hidden ${className}`}
        draggable={false}
      />
      {/* eslint-disable-next-line @next/next/no-img-element */}
      <img
        src="/brand/int.svg"
        alt=""
        aria-hidden="true"
        width={RASIO_LEBAR}
        height={RASIO_TINGGI}
        className={`hidden select-none object-contain dark:block ${className}`}
        draggable={false}
      />
    </span>
  );
}
