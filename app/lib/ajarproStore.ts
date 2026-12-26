import { scopedKey } from "./accountScope";

export interface AnalisisTpItem {
  kode: string;
  materi: string;
  semester: "1" | "2";
  tp: string;
  jp: number;
  iktp?: string[];
  urutanAtp?: number;
}

export interface AnalisisAiData {
  updatedAt?: string;
  ringkasan?: string;
  pendekatan?: string;
  mataPelajaran?: string;
  kelas?: string;
  fase?: string;
  tahunAjaran?: string;
  semesterAktif?: "1" | "2";
  mingguEfektifSem1?: number;
  mingguEfektifSem2?: number;
  totalJpTarget?: number;
  tpList: AnalisisTpItem[];
}

export interface ProtaBaris {
  id: string;
  kodeTp: string;
  atp: string;
  semester: "1" | "2";
  materi: string;
  jp: number;
}

export interface PromesBaris {
  id: string;
  noLabel: string;
  materi: string;
  jpLabel: string;
  jenis: "materi" | "asesmen" | "cadangan";
  mingguNilai: number[];
}

export interface AlokasiWaktuBaris {
  id: string;
  materi: string;
  semester: "1" | "2";
  jumlahTp: number;
  jp: number;
  perkiraanPertemuan: number;
}

export interface CpKeTpBaris {
  id: string;
  kodeTp: string;
  materi: string;
  semester: "1" | "2";
  tp: string;
  jp: number;
}

export interface AtpBaris {
  id: string;
  urutan: number;
  kodeTp: string;
  materi: string;
  semester: "1" | "2";
  tp: string;
  jp: number;
}

export interface IktpBaris {
  id: string;
  kodeTp: string;
  materi: string;
  semester: "1" | "2";
  indikator: string[];
}

export const AJARPRO_KEYS = {
  identitas: "ajarpro_identitas",
  kurikulum: "ajarpro_kurikulum",
  analisisAi: "ajarpro_analisis_ai",
  alokasiWaktu: "ajarpro_alokasi_waktu_v1",
  cpMenjadiTp: "ajarpro_cp_menjadi_tp_v1",
  atp: "ajarpro_atp_v1",
  iktp: "ajarpro_iktp_v1",
  prota: "ajarpro_program_tahunan_v1",
  protaLock: "ajarpro_prota_locked",
  promes: "ajarpro_program_semester_v1",
  promesLock: "ajarpro_promes_locked",
} as const;

const ALL_MODULE_LOCKS = [
  AJARPRO_KEYS.protaLock,
  AJARPRO_KEYS.promesLock,
  "ajarpro_alokasi_locked",
  "ajarpro_cptp_locked",
  "ajarpro_atp_locked",
  "ajarpro_iktp_locked",
];

export const BULAN_PROMES: Record<"1" | "2", Array<{ nama: string; minggu: number[] }>> = {
  "1": [
    { nama: "Juli", minggu: [1, 2, 3, 4, 5] },
    { nama: "Agustus", minggu: [1, 2, 3, 4] },
    { nama: "September", minggu: [1, 2, 3, 4, 5] },
    { nama: "Oktober", minggu: [1, 2, 3, 4] },
    { nama: "November", minggu: [1, 2, 3, 4] },
    { nama: "Desember", minggu: [1, 2, 3, 4] },
  ],
  "2": [
    { nama: "Januari", minggu: [1, 2, 3, 4] },
    { nama: "Februari", minggu: [1, 2, 3, 4] },
    { nama: "Maret", minggu: [1, 2, 3, 4, 5] },
    { nama: "April", minggu: [1, 2, 3, 4] },
    { nama: "Mei", minggu: [1, 2, 3, 4] },
    { nama: "Juni", minggu: [1, 2, 3, 4, 5] },
  ],
};

export function storageKey(baseKey: string): string {
  return scopedKey(baseKey);
}

export function bacaJsonAman<T>(key: string, fallback: T): T {
  if (typeof window === "undefined") return fallback;
  try {
    const activeKey = scopedKey(key);
    const raw = localStorage.getItem(activeKey);
    return raw ? (JSON.parse(raw) as T) : fallback;
  } catch {
    return fallback;
  }
}

export function tulisJsonAman(key: string, value: unknown): void {
  if (typeof window === "undefined") return;
  try {
    localStorage.setItem(scopedKey(key), JSON.stringify(value));
  } catch {
    // Abaikan error penyimpanan lokal
  }
}

export function bacaAnalisisAi(): AnalisisAiData | null {
  const raw = bacaJsonAman<AnalisisAiData | AnalisisTpItem[] | null>(
    AJARPRO_KEYS.analisisAi,
    null
  );
  if (!raw) return null;

  const list = Array.isArray(raw) ? raw : Array.isArray(raw.tpList) ? raw.tpList : [];
  if (list.length === 0) return null;

  const normalizedList: AnalisisTpItem[] = list.map((item, idx) => ({
    kode: String(item.kode || `TP-${idx + 1}`),
    materi: String(item.materi || "Materi"),
    semester: item.semester === "2" ? "2" : "1",
    tp: String(item.tp || ""),
    jp: Math.max(1, Number(item.jp) || 4),
    iktp: Array.isArray(item.iktp) ? item.iktp.filter(Boolean) : [],
    urutanAtp: Number(item.urutanAtp) || idx + 1,
  }));

  if (Array.isArray(raw)) return { tpList: normalizedList };
  return { ...raw, tpList: normalizedList };
}

export function bangunAlokasiDariAnalisis(tpList: AnalisisTpItem[]): AlokasiWaktuBaris[] {
  const map = new Map<string, AlokasiWaktuBaris>();
  for (const t of tpList) {
    const sem: "1" | "2" = t.semester === "2" ? "2" : "1";
    const key = `${sem}__${t.materi.trim()}`;
    const existing = map.get(key);
    const jp = Math.max(1, Number(t.jp) || 4);
    if (existing) {
      existing.jumlahTp += 1;
      existing.jp += jp;
      existing.perkiraanPertemuan = Math.max(1, Math.ceil(existing.jp / 2));
    } else {
      map.set(key, {
        id: `alo-${key}`,
        materi: t.materi.trim() || "Materi",
        semester: sem,
        jumlahTp: 1,
        jp,
        perkiraanPertemuan: Math.max(1, Math.ceil(jp / 2)),
      });
    }
  }
  return Array.from(map.values()).sort((a, b) => a.semester.localeCompare(b.semester));
}

export function bangunCpKeTpDariAnalisis(tpList: AnalisisTpItem[]): CpKeTpBaris[] {
  return tpList.map((t, idx) => ({
    id: `cptp-${idx + 1}`,
    kodeTp: t.kode || `TP-${idx + 1}`,
    materi: t.materi || "Materi",
    semester: t.semester === "2" ? "2" : "1",
    tp: t.tp || "",
    jp: Math.max(1, Number(t.jp) || 4),
  }));
}

export function bangunAtpDariAnalisis(tpList: AnalisisTpItem[]): AtpBaris[] {
  return [...tpList]
    .sort((a, b) => (a.urutanAtp ?? 999) - (b.urutanAtp ?? 999))
    .map((t, idx) => ({
      id: `atp-${idx + 1}`,
      urutan: idx + 1,
      kodeTp: t.kode || `TP-${idx + 1}`,
      materi: t.materi || "Materi",
      semester: t.semester === "2" ? "2" : "1",
      tp: t.tp || "",
      jp: Math.max(1, Number(t.jp) || 4),
    }));
}

export function bangunIktpDariAnalisis(tpList: AnalisisTpItem[]): IktpBaris[] {
  return tpList.map((t, idx) => ({
    id: `iktp-${idx + 1}`,
    kodeTp: t.kode || `TP-${idx + 1}`,
    materi: t.materi || "Materi",
    semester: t.semester === "2" ? "2" : "1",
    indikator:
      t.iktp && t.iktp.length > 0
        ? t.iktp
        : [`Mampu menguasai dan membuktikan indikator untuk ${t.materi}`],
  }));
}

export function bangunProtaDariAnalisis(tpList: AnalisisTpItem[]): ProtaBaris[] {
  return [...tpList]
    .sort((a, b) => (a.urutanAtp ?? 999) - (b.urutanAtp ?? 999))
    .map((t, idx) => ({
      id: `prota-ai-${idx + 1}`,
      kodeTp: t.kode || `TP-${idx + 1}`,
      atp: t.tp || "",
      semester: t.semester === "2" ? "2" : "1",
      materi: t.materi || "Materi",
      jp: Math.max(1, Number(t.jp) || 4),
    }));
}

export function bangunPromesDariAnalisis(sem: "1" | "2", tpList: AnalisisTpItem[]): PromesBaris[] {
  const totalCols = BULAN_PROMES[sem].reduce((s, b) => s + b.minggu.length, 0);
  const filtered = tpList
    .filter((t) => (t.semester === "2" ? "2" : "1") === sem)
    .sort((a, b) => (a.urutanAtp ?? 999) - (b.urutanAtp ?? 999));

  if (filtered.length === 0) {
    return [
      {
        id: `promes-${sem}-empty`,
        noLabel: "1",
        materi: "Belum ada TP di semester ini",
        jpLabel: "0 JP",
        jenis: "materi",
        mingguNilai: Array<number>(totalCols).fill(0),
      },
      {
        id: `promes-${sem}-cad`,
        noLabel: "Cadangan",
        materi: "",
        jpLabel: "0 JP",
        jenis: "cadangan",
        mingguNilai: Array<number>(totalCols).fill(0),
      },
    ];
  }

  const grouped = new Map<string, number>();
  for (const t of filtered) {
    const nama = (t.materi || "Materi").trim();
    grouped.set(nama, (grouped.get(nama) || 0) + Math.max(2, Number(t.jp) || 4));
  }

  let cursor = 0;
  let nomor = 1;
  const rows: PromesBaris[] = [];

  for (const [materi, jpTotal] of grouped.entries()) {
    const nilai = Array<number>(totalCols).fill(0);
    let sisa = jpTotal;
    while (sisa > 0 && cursor < totalCols) {
      const chunk = Math.min(2, sisa);
      nilai[cursor] = chunk;
      sisa -= chunk;
      cursor++;
    }
    rows.push({
      id: `promes-ai-${sem}-m-${nomor}`,
      noLabel: String(nomor),
      materi,
      jpLabel: `${jpTotal} JP`,
      jenis: "materi",
      mingguNilai: nilai,
    });
    nomor++;

    const asesVals = Array<number>(totalCols).fill(0);
    if (cursor < totalCols) {
      asesVals[cursor] = 2;
      cursor++;
    }
    rows.push({
      id: `promes-ai-${sem}-a-${nomor}`,
      noLabel: "Asasment",
      materi: "",
      jpLabel: "2 JP",
      jenis: "asesmen",
      mingguNilai: asesVals,
    });
  }

  const cadVals = Array<number>(totalCols).fill(0);
  let cadJp = 0;
  if (cursor < totalCols) {
    cadVals[cursor] = 2;
    cadJp = 2;
  }
  rows.push({
    id: `promes-ai-${sem}-c`,
    noLabel: "Cadangan",
    materi: "",
    jpLabel: `${cadJp} JP`,
    jenis: "cadangan",
    mingguNilai: cadVals,
  });

  return rows;
}

export function sebarkanAnalisisAiKeSemuaModul(payload: AnalisisAiData) {
  if (typeof window === "undefined") return;
  const list = payload.tpList || [];

  tulisJsonAman(AJARPRO_KEYS.analisisAi, payload);
  tulisJsonAman(AJARPRO_KEYS.alokasiWaktu, bangunAlokasiDariAnalisis(list));
  tulisJsonAman(AJARPRO_KEYS.cpMenjadiTp, bangunCpKeTpDariAnalisis(list));
  tulisJsonAman(AJARPRO_KEYS.atp, bangunAtpDariAnalisis(list));
  tulisJsonAman(AJARPRO_KEYS.iktp, bangunIktpDariAnalisis(list));
  tulisJsonAman(AJARPRO_KEYS.prota, bangunProtaDariAnalisis(list));
  tulisJsonAman(AJARPRO_KEYS.promes, {
    "1": bangunPromesDariAnalisis("1", list),
    "2": bangunPromesDariAnalisis("2", list),
  });

  for (const lockKey of ALL_MODULE_LOCKS) {
    localStorage.removeItem(scopedKey(lockKey));
  }

  siarkanSync("analisis-ai");
}

export function siarkanSync(source: string) {
  if (typeof window === "undefined") return;
  window.dispatchEvent(new CustomEvent("ajarpro:sync", { detail: { source } }));
}