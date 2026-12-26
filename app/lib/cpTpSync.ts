export interface AnalisisCpTpPayload<T = unknown> {
  cpHash: string;
  cpSnapshot: string;
  mapel: string;
  faseKelas: string;
  updatedAt: string;
  lockedByManualEdit?: boolean;
  items: T[];
}

export const EVENT_CP_CHANGED = "ajarpro:cp-changed";

function hashFnv1a(raw: string): string {
  let hash = 0x811c9dc5;
  for (let i = 0; i < raw.length; i += 1) {
    hash ^= raw.charCodeAt(i);
    hash = Math.imul(hash, 0x01000193);
  }
  return (hash >>> 0).toString(16);
}

export function buatCpHash(input: {
  capaianPembelajaran?: string;
  mataPelajaran?: string;
  fase?: string;
  kelas?: string;
  jenisKurikulum?: string;
}): string {
  const raw = [
    input.jenisKurikulum ?? "",
    input.mataPelajaran ?? "",
    input.fase ?? "",
    input.kelas ?? "",
    (input.capaianPembelajaran ?? "").trim().replace(/\s+/g, " ").toLowerCase(),
  ].join("|");

  return `cp_${hashFnv1a(raw)}`;
}

export function buatSumberHash(input: {
  capaianPembelajaran?: string;
  mataPelajaran?: string;
  fase?: string;
  kelas?: string;
  jenisKurikulum?: string;
  jpPerMinggu?: number;
  menitPerJp?: number;
  totalJp?: number;
  materiRingkas?: string;
}): string {
  const raw = [
    buatCpHash(input),
    String(input.jpPerMinggu ?? ""),
    String(input.menitPerJp ?? ""),
    String(input.totalJp ?? ""),
    (input.materiRingkas ?? "").trim().toLowerCase(),
  ].join("|");

  return `src_${hashFnv1a(raw)}`;
}

export function siarkanCpBerubah(cpHash: string) {
  if (typeof window === "undefined") return;
  window.dispatchEvent(
    new CustomEvent(EVENT_CP_CHANGED, { detail: { cpHash } })
  );
  window.dispatchEvent(new Event("ajarpro:kurikulum-updated"));
  window.dispatchEvent(new Event("ajarpro:sync"));
}

export function cekStatusCpTerhadapTp<T>(
  tersimpan: AnalisisCpTpPayload<T> | null | undefined,
  cpHashSekarang: string
): {
  cpBerubah: boolean;
  perluKonfirmasiManual: boolean;
  harusRegenerateOtomatis: boolean;
} {
  if (!tersimpan || !tersimpan.cpHash) {
    return {
      cpBerubah: false,
      perluKonfirmasiManual: false,
      harusRegenerateOtomatis: true,
    };
  }
  const cpBerubah = tersimpan.cpHash !== cpHashSekarang;
  if (!cpBerubah) {
    return {
      cpBerubah: false,
      perluKonfirmasiManual: false,
      harusRegenerateOtomatis: false,
    };
  }
  if (tersimpan.lockedByManualEdit) {
    return {
      cpBerubah: true,
      perluKonfirmasiManual: true,
      harusRegenerateOtomatis: false,
    };
  }
  return {
    cpBerubah: true,
    perluKonfirmasiManual: false,
    harusRegenerateOtomatis: true,
  };
}