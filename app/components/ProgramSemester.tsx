"use client";

import { useState, useEffect, useCallback, useMemo } from "react";
import {
  CalendarRange,
  Save,
  RefreshCw,
  Printer,
  FileSpreadsheet,
  Eye,
  Pencil,
  Plus,
  Trash2,
  CheckCircle2,
  RotateCcw,
} from "lucide-react";
import {
  AJARPRO_KEYS,
  BULAN_PROMES,
  bacaAnalisisAi,
  bacaJsonAman,
  bangunPromesDariAnalisis,
  siarkanSync,
  type PromesBaris,
} from "../lib/ajarproStore";

type SemesterKey = "1" | "2";
type StatusPekan = "kbm" | "libur" | "ujian" | "rapor";

interface IdentitasSnapshot {
  namaSekolah?: string;
  npsn?: string;
  alamatSekolah?: string;
  logoSekolah?: string;
  namaGuru?: string;
  nipGuru?: string;
  kotaTanggal?: string;
  tahunAjaran?: string;
}

interface KurikulumSnapshot {
  mataPelajaran?: string;
  kelas?: string;
  fase?: string;
  tahunAjaran?: string;
}

interface PromesStore {
  "1": PromesBaris[];
  "2": PromesBaris[];
}

interface ProtaRawItem {
  kelas?: "XI" | "XII" | "X" | string;
  semester?: "1" | "2" | string;
  materi?: string;
  jp?: number;
}

interface MingguEfektifMateri {
  materi?: string;
  namaMateri?: string;
  judul?: string;
  topik?: string;
  kelas?: "XI" | "XII" | "X" | string;
  semester?: "1" | "2" | string;
  jp?: number;
  alokasiJp?: number;
  minggu?: number[];
}

interface BulanEfektifItem {
  nama: string;
  minggu: number[];
}

const STORAGE_PROTA = "ajarpro_prota_rows_v2";
const STORAGE_PEKAN_STATUS = "ajarpro_pekan_status_v1";
const STORAGE_PEKAN_WARNA = "ajarpro_pekan_warna_v1";
const STORAGE_ALOKASI_DOCX = "ajarpro_alokasi_waktu_docx";
const EVENT_MINGGU_EFEKTIF = "ajarpro:minggu-efektif-updated";

const MINGGU_EFEKTIF_KEYS = [
  "ajarpro_minggu_efektif_v2",
  "ajarpro_minggu_efektif_v1",
  "ajarpro_efektif_materi_v1",
  "ajarpro_alokasi_waktu_v1",
];

const LABEL_PEKAN: Record<StatusPekan, string> = {
  kbm: "KBM Efektif",
  libur: "Libur / Tidak Masuk",
  ujian: "STS / SAS / Ujian",
  rapor: "Bagi Rapor / Non-Belajar",
};

const WARNA_DEFAULT: Record<StatusPekan, string> = {
  kbm: "#FFFFFF",
  libur: "#FCA5A5",
  ujian: "#7030A0",
  rapor: "#FDE047",
};

const KETERANGAN_SEMESTER: Record<SemesterKey, string[]> = {
  "1": [
    "Libur PAT 2025/2026 dan MPLS",
    "STS/PTS Semester 1",
    "TKA Kelas XII",
    "SAS/PAT Semester 1",
    "Bagi Raport Semester 1",
    "Libur Akhir Semester 1",
  ],
  "2": [
    "STS/PTS Semester 2",
    "Ujian Sekolah Kelas XII",
    "SAS Semester 2",
    "Bagi Raport Semester 2",
    "Libur Akhir Semester 2",
  ],
};

function normalisasiHex(hex?: string, fallback = "#FFFFFF"): string {
  if (!hex || typeof hex !== "string") return fallback;
  const clean = hex.trim().replace(/^#/, "");
  if (/^[0-9a-fA-F]{6}$/.test(clean)) return `#${clean.toUpperCase()}`;
  return fallback;
}

function warnaTeksKontras(hex: string): "#000000" | "#FFFFFF" {
  const clean = normalisasiHex(hex).slice(1);
  const r = parseInt(clean.slice(0, 2), 16) / 255;
  const g = parseInt(clean.slice(2, 4), 16) / 255;
  const b = parseInt(clean.slice(4, 6), 16) / 255;
  const lum = 0.2126 * r + 0.7152 * g + 0.0722 * b;
  return lum > 0.52 ? "#000000" : "#FFFFFF";
}

function muatWarnaPekan(): Record<StatusPekan, string> {
  try {
    const raw = localStorage.getItem(STORAGE_PEKAN_WARNA);
    if (raw) {
      const p = JSON.parse(raw) as Partial<Record<StatusPekan, string>>;
      return {
        kbm: normalisasiHex(p.kbm, WARNA_DEFAULT.kbm),
        libur: normalisasiHex(p.libur, WARNA_DEFAULT.libur),
        ujian: normalisasiHex(p.ujian, WARNA_DEFAULT.ujian),
        rapor: normalisasiHex(p.rapor, WARNA_DEFAULT.rapor),
      };
    }
  } catch {
    // abaikan
  }
  return { ...WARNA_DEFAULT };
}

function simpanWarnaPekan(warna: Record<StatusPekan, string>) {
  try {
    localStorage.setItem(STORAGE_PEKAN_WARNA, JSON.stringify(warna));
    window.dispatchEvent(
      new CustomEvent(EVENT_MINGGU_EFEKTIF, { detail: { warnaPekan: warna } })
    );
  } catch {
    // abaikan
  }
}

function colLetter(colIdx: number): string {
  let n = colIdx;
  let s = "";
  while (n > 0) {
    const mod = (n - 1) % 26;
    s = String.fromCharCode(65 + mod) + s;
    n = Math.floor((n - 1) / 26);
  }
  return s;
}

function bersihkanTeks(raw: unknown): string {
  if (typeof raw !== "string") return "";
  return raw
    .replace(/\bkonsep\s+dkk\.?/gi, "")
    .replace(/\s*,?\s*dkk\.?$/i, "")
    .replace(/\s+/g, " ")
    .trim();
}

function muatPekanStatus(): Record<string, StatusPekan> {
  try {
    const raw = localStorage.getItem(STORAGE_PEKAN_STATUS);
    if (raw) {
      const parsed = JSON.parse(raw) as Record<string, StatusPekan>;
      if (parsed && typeof parsed === "object") return parsed;
    }
    const rawAlokasi = localStorage.getItem(STORAGE_ALOKASI_DOCX);
    if (rawAlokasi) {
      const parsed = JSON.parse(rawAlokasi) as {
        pekanStatus?: Record<string, StatusPekan>;
      };
      if (parsed.pekanStatus && typeof parsed.pekanStatus === "object") {
        return parsed.pekanStatus;
      }
    }
  } catch {
    // abaikan
  }
  return {};
}

function simpanPekanStatus(map: Record<string, StatusPekan>) {
  try {
    localStorage.setItem(STORAGE_PEKAN_STATUS, JSON.stringify(map));
    const rawAlokasi = localStorage.getItem(STORAGE_ALOKASI_DOCX);
    const alokasiLama = rawAlokasi
      ? (JSON.parse(rawAlokasi) as Record<string, unknown>)
      : {};
    const alokasiBaru = {
      ...alokasiLama,
      pekanStatus: map,
      updatedAt: Date.now(),
    };
    localStorage.setItem(STORAGE_ALOKASI_DOCX, JSON.stringify(alokasiBaru));
    window.dispatchEvent(
      new CustomEvent(EVENT_MINGGU_EFEKTIF, { detail: alokasiBaru })
    );
  } catch {
    // abaikan
  }
}

function normalisasiBulanEfektif(
  rawBulan: unknown,
  fallback: BulanEfektifItem[]
): BulanEfektifItem[] {
  const base = fallback.map((b) => ({ nama: b.nama, minggu: [...b.minggu] }));

  if (rawBulan && typeof rawBulan === "object" && !Array.isArray(rawBulan)) {
    const rec = rawBulan as Record<string, unknown>;
    return base.map((b) => {
      const keyMatch = Object.keys(rec).find(
        (k) => k.toLowerCase() === b.nama.toLowerCase()
      );
      if (!keyMatch) return b;
      const v = rec[keyMatch];
      if (Array.isArray(v)) {
        const nums = v
          .map((n, i) => Number(n) || i + 1)
          .filter((n) => n > 0);
        return nums.length > 0 ? { nama: b.nama, minggu: nums } : b;
      }
      const count = Number(v);
      if (Number.isFinite(count) && count >= 0) {
        const clamped = Math.min(6, Math.max(0, Math.round(count)));
        return {
          nama: b.nama,
          minggu: Array.from({ length: clamped }, (_, i) => i + 1),
        };
      }
      return b;
    });
  }

  if (!Array.isArray(rawBulan) || rawBulan.length === 0) {
    return base;
  }

  const parsed: BulanEfektifItem[] = [];
  rawBulan.forEach((item, idx) => {
    if (!item || typeof item !== "object") return;
    const obj = item as Record<string, unknown>;
    const nama =
      bersihkanTeks(obj.nama ?? obj.bulan ?? obj.label) ||
      base[idx]?.nama ||
      `Bulan ${idx + 1}`;

    if (Array.isArray(obj.minggu)) {
      const nums = obj.minggu
        .map((n, i) => Number(n) || i + 1)
        .filter((n) => n > 0);
      parsed.push({ nama, minggu: nums });
      return;
    }

    const jumlah = Number(
      obj.mingguEfektif ??
        obj.jumlahMinggu ??
        obj.efektif ??
        obj.weeks ??
        obj.count
    );
    if (Number.isFinite(jumlah) && jumlah >= 0) {
      const clamped = Math.min(6, Math.max(0, Math.round(jumlah)));
      parsed.push({
        nama,
        minggu: Array.from({ length: clamped }, (_, i) => i + 1),
      });
    }
  });

  const nonEmpty = parsed.filter((p) => p.minggu.length > 0);
  return nonEmpty.length > 0 ? nonEmpty : base;
}

function ambilBulanDariMingguEfektif(
  semester: SemesterKey,
  kelasLabel?: string
): BulanEfektifItem[] {
  const fallback = BULAN_PROMES[semester] || [];
  const klsFilter = /xii|12/i.test(String(kelasLabel || "")) ? "XII" : "XI";

  for (const key of MINGGU_EFEKTIF_KEYS) {
    const raw = bacaJsonAman<unknown>(key, null);
    if (!raw || typeof raw !== "object") continue;

    const obj = raw as Record<string, unknown>;
    const perKelas =
      (obj[klsFilter] as Record<string, unknown> | undefined) ||
      (obj[klsFilter.toLowerCase()] as Record<string, unknown> | undefined);

    const kandidatBulan =
      obj[`bulanSem${semester}`] ??
      obj[`bulanSemester${semester}`] ??
      obj[`mingguPerBulanSem${semester}`] ??
      obj.bulan ??
      obj.mingguPerBulan ??
      (obj[semester] && typeof obj[semester] === "object"
        ? (obj[semester] as Record<string, unknown>).bulan ??
          (obj[semester] as Record<string, unknown>).mingguPerBulan
        : undefined) ??
      (perKelas
        ? perKelas[`bulanSem${semester}`] ??
          perKelas[`mingguPerBulanSem${semester}`] ??
          perKelas[`sem${semester}`] ??
          (perKelas[semester] && typeof perKelas[semester] === "object"
            ? (perKelas[semester] as Record<string, unknown>).bulan ??
              (perKelas[semester] as Record<string, unknown>).mingguPerBulan
            : undefined)
        : undefined);

    if (kandidatBulan !== undefined && kandidatBulan !== null) {
      return normalisasiBulanEfektif(kandidatBulan, fallback);
    }
  }

  return fallback.map((b) => ({ nama: b.nama, minggu: [...b.minggu] }));
}

function ambilMateriMingguEfektif(
  semester: SemesterKey,
  kelasLabel?: string
): { materi: string; jp: number; minggu?: number[] }[] {
  const klsRawLabel = String(kelasLabel || "").toUpperCase();
  const klsFilter = /XII|12/.test(klsRawLabel)
    ? "XII"
    : /XI|11/.test(klsRawLabel)
    ? "XI"
    : /X|10/.test(klsRawLabel)
    ? "X"
    : "";

  for (const key of MINGGU_EFEKTIF_KEYS) {
    const raw = bacaJsonAman<unknown>(key, null);
    if (!raw) continue;

    let list: MingguEfektifMateri[] = [];
    if (Array.isArray(raw)) {
      list = raw as MingguEfektifMateri[];
    } else if (typeof raw === "object" && raw !== null) {
      const obj = raw as Record<string, unknown>;
      const candidate =
        obj[`sem${semester}`] ||
        obj[`semester${semester}`] ||
        obj[semester] ||
        obj.materiList ||
        obj.items ||
        obj.rows;
      if (Array.isArray(candidate)) list = candidate as MingguEfektifMateri[];
    }

    const mapped = list
      .filter((item) => {
        if (!item) return false;
        const semOk = !item.semester || String(item.semester) === semester;
        if (!klsFilter) return semOk;
        const klsRaw = String(item.kelas || "").toUpperCase();
        const klsOk =
          !klsRaw || klsRaw.includes(klsFilter) || klsRaw === "SEMUA";
        return semOk && klsOk;
      })
      .map((item) => ({
        materi: bersihkanTeks(
          item.materi || item.namaMateri || item.judul || item.topik
        ),
        jp: Math.max(0, Number(item.jp ?? item.alokasiJp ?? 0)),
        minggu: Array.isArray(item.minggu) ? item.minggu : undefined,
      }))
      .filter((x) => x.materi.length > 0 && x.jp > 0);

    if (mapped.length > 0) return mapped;
  }

  const protaRows = bacaJsonAman<ProtaRawItem[]>(STORAGE_PROTA, []);
  const map = new Map<string, { materi: string; jp: number }>();

  protaRows.forEach((r) => {
    const sem = r.semester === "2" ? "2" : "1";
    if (sem !== semester) return;
    if (klsFilter) {
      const rKls = String(r.kelas || "").toUpperCase();
      if (rKls && !rKls.includes(klsFilter)) return;
    }
    const nama = bersihkanTeks(r.materi);
    if (!nama) return;
    const key = nama.toLowerCase();
    const prev = map.get(key) || { materi: nama, jp: 0 };
    prev.jp += Math.max(0, Number(r.jp) || 0);
    map.set(key, prev);
  });

  if (map.size === 0 && protaRows.length > 0) {
    protaRows.forEach((r) => {
      const sem = r.semester === "2" ? "2" : "1";
      if (sem !== semester) return;
      const nama = bersihkanTeks(r.materi);
      if (!nama) return;
      const key = nama.toLowerCase();
      const prev = map.get(key) || { materi: nama, jp: 0 };
      prev.jp += Math.max(0, Number(r.jp) || 0);
      map.set(key, prev);
    });
  }

  return Array.from(map.values()).filter((x) => x.jp > 0);
}

function bangunBarisPromesDariEfektif(
  semester: SemesterKey,
  totalMingguCols: number,
  kelasLabel?: string
): PromesBaris[] | null {
  const sumber = ambilMateriMingguEfektif(semester, kelasLabel);
  if (sumber.length === 0 || totalMingguCols <= 0) return null;

  let cursor = 0;
  const rows: PromesBaris[] = [];

  sumber.forEach((m, idx) => {
    const dist = Array<number>(totalMingguCols).fill(0);
    const ases = Array<number>(totalMingguCols).fill(0);
    const jpMateri = Math.max(1, m.jp);
    const jpAsesmen = 2;

    if (m.minggu && m.minggu.length > 0) {
      const valid = m.minggu
        .map((n) => Number(n) - 1)
        .filter((i) => i >= 0 && i < totalMingguCols);
      if (valid.length > 0) {
        const perSlot = Math.max(1, Math.floor(jpMateri / valid.length));
        let sisa = jpMateri;
        valid.forEach((slot, i) => {
          const val = i === valid.length - 1 ? sisa : Math.min(perSlot, sisa);
          dist[slot] = val;
          sisa -= val;
        });
        ases[Math.min(totalMingguCols - 1, valid[valid.length - 1] + 1)] =
          jpAsesmen;
      }
    } else {
      const slots = Math.max(1, Math.ceil(jpMateri / 2));
      let sisa = jpMateri;
      for (let s = 0; s < slots && cursor < totalMingguCols; s++) {
        const val = Math.min(2, sisa);
        dist[cursor] = val;
        sisa -= val;
        cursor++;
      }
      if (cursor < totalMingguCols) {
        ases[cursor] = jpAsesmen;
        cursor++;
      } else {
        ases[totalMingguCols - 1] = jpAsesmen;
      }
    }

    rows.push({
      id: `promes-${semester}-mat-${idx + 1}`,
      noLabel: String(idx + 1),
      materi: m.materi,
      jpLabel: `${jpMateri} JP`,
      jenis: "materi",
      mingguNilai: dist,
    });

    rows.push({
      id: `promes-${semester}-ases-${idx + 1}`,
      noLabel: "Asesmen",
      materi: "",
      jpLabel: `${jpAsesmen} JP`,
      jenis: "asesmen",
      mingguNilai: ases,
    });
  });

  return rows;
}

export default function ProgramSemester() {
  const [semester, setSemester] = useState<SemesterKey>("1");
  const [viewMode, setViewMode] = useState<"preview" | "edit">("preview");
  const [isExporting, setIsExporting] = useState(false);
  const [pesan, setPesan] = useState<string | null>(null);
  const [sumberAi, setSumberAi] = useState(false);

  const [identitas, setIdentitas] = useState<IdentitasSnapshot>({});
  const [kurikulum, setKurikulum] = useState<KurikulumSnapshot>({});
  const [pekanStatus, setPekanStatus] = useState<Record<string, StatusPekan>>({});
  const [warnaPekan, setWarnaPekan] = useState<Record<StatusPekan, string>>(
    () => ({ ...WARNA_DEFAULT })
  );
  const [kuasStatus, setKuasStatus] = useState<StatusPekan>("libur");
  const [bulanMap, setBulanMap] = useState<Record<SemesterKey, BulanEfektifItem[]>>(
    () => ({
      "1": (BULAN_PROMES["1"] || []).map((b) => ({
        nama: b.nama,
        minggu: [...b.minggu],
      })),
      "2": (BULAN_PROMES["2"] || []).map((b) => ({
        nama: b.nama,
        minggu: [...b.minggu],
      })),
    })
  );
  const [store, setStore] = useState<PromesStore>(() => ({ "1": [], "2": [] }));

  const bulanList = useMemo(
    () => (bulanMap[semester] || []).filter((b) => b.minggu.length > 0),
    [bulanMap, semester]
  );

  const flatPekanKeys = useMemo(
    () =>
      bulanList.flatMap((b) =>
        b.minggu.map((m) => ({
          bulan: b.nama,
          minggu: m,
          key: `${b.nama.toLowerCase()}-${m}`,
        }))
      ),
    [bulanList]
  );

  const totalMingguCols = flatPekanKeys.length;

  const muatData = useCallback((forceAi = false) => {
    const id = bacaJsonAman<IdentitasSnapshot>(AJARPRO_KEYS.identitas, {});
    const kur = bacaJsonAman<KurikulumSnapshot>(AJARPRO_KEYS.kurikulum, {});
    setIdentitas(id);
    setKurikulum(kur);
    setPekanStatus(muatPekanStatus());
    setWarnaPekan(muatWarnaPekan());

    const b1 = ambilBulanDariMingguEfektif("1", kur.kelas);
    const b2 = ambilBulanDariMingguEfektif("2", kur.kelas);
    setBulanMap({ "1": b1, "2": b2 });

    const cols1 = b1.reduce((s, b) => s + b.minggu.length, 0);
    const cols2 = b2.reduce((s, b) => s + b.minggu.length, 0);

    const efektif1 = bangunBarisPromesDariEfektif("1", cols1, kur.kelas);
    const efektif2 = bangunBarisPromesDariEfektif("2", cols2, kur.kelas);

    const ana = bacaAnalisisAi();
    const isLocked = localStorage.getItem(AJARPRO_KEYS.promesLock) === "1";

    if (forceAi) {
      const nextStore: PromesStore = {
        "1": efektif1 ?? (ana ? bangunPromesDariAnalisis("1", ana.tpList) : []),
        "2": efektif2 ?? (ana ? bangunPromesDariAnalisis("2", ana.tpList) : []),
      };
      setStore(nextStore);
      setSumberAi(!efektif1 && !efektif2);
      localStorage.removeItem(AJARPRO_KEYS.promesLock);
      setPesan(
        "Disinkronkan dari Minggu Efektif (jumlah kolom per bulan, materi, & warna pekan)."
      );
      setTimeout(() => setPesan(null), 3000);
      return;
    }

    if (!isLocked && (efektif1 || efektif2 || ana)) {
      const nextStore: PromesStore = {
        "1": efektif1 ?? (ana ? bangunPromesDariAnalisis("1", ana.tpList) : []),
        "2": efektif2 ?? (ana ? bangunPromesDariAnalisis("2", ana.tpList) : []),
      };
      setStore(nextStore);
      setSumberAi(!efektif1 && !efektif2);
      return;
    }

    const saved = bacaJsonAman<PromesStore | null>(AJARPRO_KEYS.promes, null);
    if (saved && Array.isArray(saved["1"]) && Array.isArray(saved["2"])) {
      const hasData = saved["1"].length > 0 || saved["2"].length > 0;
      if (hasData || (!efektif1 && !efektif2 && !ana)) {
        setStore(saved);
        setSumberAi(false);
        return;
      }
    }

    if (efektif1 || efektif2 || ana) {
      setStore({
        "1": efektif1 ?? (ana ? bangunPromesDariAnalisis("1", ana.tpList) : []),
        "2": efektif2 ?? (ana ? bangunPromesDariAnalisis("2", ana.tpList) : []),
      });
      setSumberAi(!efektif1 && !efektif2);
    }
  }, []);

  useEffect(() => {
    muatData(false);
    const onSync = (ev: Event) => {
      const detail = (ev as CustomEvent<{ source?: string }>).detail;
      muatData(
        detail?.source === "analisis-ai" || detail?.source === "minggu-efektif"
      );
    };
    const onStorage = () => muatData(false);
    const onPekanUpdate = () => {
      setPekanStatus(muatPekanStatus());
      setWarnaPekan(muatWarnaPekan());
    };

    window.addEventListener("storage", onStorage);
    window.addEventListener("ajarpro:sync", onSync);
    window.addEventListener(EVENT_MINGGU_EFEKTIF, onPekanUpdate);
    return () => {
      window.removeEventListener("storage", onStorage);
      window.removeEventListener("ajarpro:sync", onSync);
      window.removeEventListener(EVENT_MINGGU_EFEKTIF, onPekanUpdate);
    };
  }, [muatData]);

  const toggleWarnaKolom = (pekanKey: string) => {
    setPekanStatus((prev) => {
      const current = prev[pekanKey] ?? "kbm";
      const nextStatus: StatusPekan = current === kuasStatus ? "kbm" : kuasStatus;
      const nextMap = { ...prev, [pekanKey]: nextStatus };
      simpanPekanStatus(nextMap);
      return nextMap;
    });
  };

  const ubahWarnaKategori = (status: StatusPekan, hexBaru: string) => {
    const clean = normalisasiHex(hexBaru, WARNA_DEFAULT[status]);
    setWarnaPekan((prev) => {
      const next = { ...prev, [status]: clean };
      simpanWarnaPekan(next);
      return next;
    });
  };

  const resetWarnaKategori = () => {
    const next = { ...WARNA_DEFAULT };
    setWarnaPekan(next);
    simpanWarnaPekan(next);
  };

  const rows = useMemo(() => {
    const raw = store[semester] || [];
    return raw.map((r) => {
      const nextVals = Array<number>(totalMingguCols).fill(0);
      for (
        let i = 0;
        i < Math.min(totalMingguCols, r.mingguNilai.length);
        i++
      ) {
        nextVals[i] = Number(r.mingguNilai[i]) || 0;
      }
      const noLabel = r.jenis === "asesmen" ? "Asesmen" : r.noLabel;
      return { ...r, noLabel, mingguNilai: nextVals };
    });
  }, [store, semester, totalMingguCols]);

  const totalJpPerKolom = useMemo(() => {
    const totals = Array<number>(totalMingguCols).fill(0);
    for (const r of rows) {
      r.mingguNilai.forEach((val, idx) => {
        totals[idx] += Number(val) || 0;
      });
    }
    return totals;
  }, [rows, totalMingguCols]);

  const totalJpSemester = useMemo(
    () => totalJpPerKolom.reduce((sum, v) => sum + v, 0),
    [totalJpPerKolom]
  );

  const namaSekolah = identitas.namaSekolah || "SMA Islam Plus Musthofa Kamal";
  const alamatSekolah =
    identitas.alamatSekolah ||
    "Montong Baik, Kec. Montong Gading, Kab. Lombok Timur";
  const npsn = identitas.npsn || "";
  const mataPelajaran = kurikulum.mataPelajaran || "Fisika";
  const kelasFase = `${kurikulum.kelas || "Sepuluh (X)"}/${(
    kurikulum.fase || "E"
  ).replace(/^Fase\s+/i, "")}`;
  const labelSemester = semester === "1" ? "Ganjil" : "Genap";
  const tahunAjaran =
    identitas.tahunAjaran || kurikulum.tahunAjaran || "2026/2027";
  const kotaTanggal = identitas.kotaTanggal || "Montong Baik, 4 Januari 2026";
  const namaGuru = identitas.namaGuru || "M. Riadi, S.Pd., Gr";

  const simpan = () => {
    const nextStore: PromesStore = { ...store, [semester]: rows };
    setStore(nextStore);
    localStorage.setItem(AJARPRO_KEYS.promes, JSON.stringify(nextStore));
    localStorage.setItem(AJARPRO_KEYS.promesLock, "1");
    simpanPekanStatus(pekanStatus);
    simpanWarnaPekan(warnaPekan);
    setSumberAi(false);
    siarkanSync("program-semester");
    setPesan(
      `Program Semester ${labelSemester}, status pekan, & warna kustom disimpan.`
    );
    setTimeout(() => setPesan(null), 3000);
  };

  const updateRowCell = (rowIdx: number, colIdx: number, value: number) => {
    const nextRows = rows.map((r, idx) => {
      if (idx !== rowIdx) return r;
      const nextVals = [...r.mingguNilai];
      nextVals[colIdx] = Math.max(0, Number(value) || 0);
      const sumJp = nextVals.reduce((a, b) => a + b, 0);
      return { ...r, mingguNilai: nextVals, jpLabel: `${sumJp} JP` };
    });
    setStore((prev) => ({ ...prev, [semester]: nextRows }));
  };

  const tambahBaris = (jenis: PromesBaris["jenis"]) => {
    const nomorMateri = rows.filter((r) => r.jenis === "materi").length + 1;
    const newRow: PromesBaris = {
      id: `promes-${semester}-${Date.now()}`,
      noLabel:
        jenis === "materi"
          ? String(nomorMateri)
          : jenis === "asesmen"
          ? "Asesmen"
          : "Cadangan",
      materi: jenis === "materi" ? "Materi Baru" : "",
      jpLabel: "0 JP",
      jenis,
      mingguNilai: Array<number>(totalMingguCols).fill(0),
    };
    setStore((prev) => ({ ...prev, [semester]: [...rows, newRow] }));
  };

  const hapusBaris = (rowIdx: number) => {
    setStore((prev) => ({
      ...prev,
      [semester]: rows.filter((_, i) => i !== rowIdx),
    }));
  };

  const downloadExcel = async () => {
    if (isExporting) return;
    setIsExporting(true);
    try {
      const ExcelJSModule = await import("exceljs");
      const ExcelJS = ExcelJSModule.default ?? ExcelJSModule;
      const wb = new ExcelJS.Workbook();
      const ws = wb.addWorksheet(`Promes Sem ${semester}`, {
        views: [{ showGridLines: true }],
        pageSetup: {
          paperSize: 9,
          orientation: "landscape",
          fitToPage: true,
          fitToWidth: 1,
          fitToHeight: 1,
          margins: {
            left: 0.35,
            right: 0.35,
            top: 0.35,
            bottom: 0.35,
            header: 0.2,
            footer: 0.2,
          },
        },
      });

      const weekCols = Math.max(1, totalMingguCols);
      const totalCols = 3 + weekCols;
      const lastCol = colLetter(totalCols);

      const thin = { style: "thin" as const, color: { argb: "FF000000" } };
      const med = { style: "medium" as const, color: { argb: "FF000000" } };
      const doubleBot = {
        style: "double" as const,
        color: { argb: "FF000000" },
      };
      const gridBorder = { top: thin, bottom: thin, left: thin, right: thin };
      const totalBorder = {
        top: med,
        bottom: doubleBot,
        left: thin,
        right: thin,
      };

      ws.mergeCells(`A1:${lastCol}1`);
      ws.getCell("A1").value = namaSekolah.toUpperCase();
      ws.getCell("A1").font = { name: "Times New Roman", size: 14, bold: true };
      ws.getCell("A1").alignment = { horizontal: "center", vertical: "middle" };
      ws.getRow(1).height = 24;

      ws.mergeCells(`A2:${lastCol}2`);
      ws.getCell("A2").value = alamatSekolah;
      ws.getCell("A2").font = { name: "Times New Roman", size: 10 };
      ws.getCell("A2").alignment = { horizontal: "center", vertical: "middle" };
      ws.getRow(2).height = 18;

      ws.mergeCells(`A3:${lastCol}3`);
      ws.getCell("A3").value = npsn ? `NPSN: ${npsn}` : "";
      ws.getCell("A3").font = { name: "Times New Roman", size: 9.5 };
      ws.getCell("A3").alignment = { horizontal: "center", vertical: "middle" };
      ws.getRow(3).height = 18;
      for (let c = 1; c <= totalCols; c++) {
        ws.getCell(3, c).border = { bottom: doubleBot };
      }

      if (
        identitas.logoSekolah &&
        /^data:image\/(png|jpeg|jpg);base64,/i.test(identitas.logoSekolah)
      ) {
        const ext = identitas.logoSekolah.toLowerCase().includes("png")
          ? "png"
          : "jpeg";
        const base64 = identitas.logoSekolah.split(",")[1];
        const imageId = wb.addImage({ base64, extension: ext });
        ws.addImage(imageId, {
          tl: { col: 0.2, row: 0.2 },
          ext: { width: 56, height: 56 },
        });
      }

      ws.getRow(4).height = 8;

      ws.mergeCells(`A5:${lastCol}5`);
      ws.getCell("A5").value = "PROGRAM SEMESTER";
      ws.getCell("A5").font = { name: "Times New Roman", size: 13, bold: true };
      ws.getCell("A5").alignment = { horizontal: "center", vertical: "middle" };
      ws.getRow(5).height = 24;
      ws.getRow(6).height = 8;

      const meta: [string, string][] = [
        ["Nama Sekolah", namaSekolah],
        ["Mata Pelajaran", mataPelajaran],
        ["Kelas/Fase", kelasFase],
        ["Semester", labelSemester],
        ["Tahun Pelajaran", tahunAjaran],
      ];
      meta.forEach(([k, v], i) => {
        const r = 7 + i;
        ws.getCell(r, 1).value = k;
        ws.getCell(r, 1).font = { name: "Times New Roman", size: 10.5, bold: true };
        ws.getCell(r, 2).value = ":";
        ws.getCell(r, 2).alignment = { horizontal: "center", vertical: "middle" };
        ws.getCell(r, 2).font = { name: "Times New Roman", size: 10.5, bold: true };
        ws.getCell(r, 3).value = v;
        ws.getCell(r, 3).font = { name: "Times New Roman", size: 10.5 };
        ws.getRow(r).height = 18;
      });

      ws.getRow(12).height = 8;

      const hStart = 13;
      ws.mergeCells(`A${hStart}:A${hStart + 2}`);
      ws.mergeCells(`B${hStart}:B${hStart + 2}`);
      ws.mergeCells(`C${hStart}:C${hStart + 2}`);
      ws.mergeCells(`D${hStart}:${lastCol}${hStart}`);

      ws.getCell(`A${hStart}`).value = "NO";
      ws.getCell(`B${hStart}`).value = "Materi";
      ws.getCell(`C${hStart}`).value = "Alokasi Waktu";
      ws.getCell(`D${hStart}`).value = "Bulan";

      ws.getRow(hStart).height = 22;
      ws.getRow(hStart + 1).height = 20;
      ws.getRow(hStart + 2).height = 18;

      let mCursor = 4;
      bulanList.forEach((b) => {
        const len = Math.max(1, b.minggu.length);
        const startL = colLetter(mCursor);
        const endL = colLetter(mCursor + len - 1);
        if (len > 1) {
          ws.mergeCells(`${startL}${hStart + 1}:${endL}${hStart + 1}`);
        }
        ws.getCell(hStart + 1, mCursor).value = b.nama;

        b.minggu.forEach((m, idx) => {
          ws.getCell(hStart + 2, mCursor + idx).value = m;
        });
        mCursor += len;
      });

      for (let r = hStart; r <= hStart + 2; r++) {
        for (let c = 1; c <= totalCols; c++) {
          const cell = ws.getCell(r, c);
          cell.alignment = {
            horizontal: "center",
            vertical: "middle",
            wrapText: true,
          };
          cell.border = gridBorder;

          const pekanMeta = r === hStart + 2 && c >= 4 ? flatPekanKeys[c - 4] : null;
          const status = pekanMeta ? pekanStatus[pekanMeta.key] ?? "kbm" : "kbm";

          if (pekanMeta && status !== "kbm") {
            const hex = normalisasiHex(warnaPekan[status]).slice(1);
            const fg = warnaTeksKontras(hex).slice(1);
            cell.fill = {
              type: "pattern",
              pattern: "solid",
              fgColor: { argb: `FF${hex}` },
            };
            cell.font = {
              name: "Times New Roman",
              size: 8.5,
              bold: true,
              color: { argb: `FF${fg}` },
            };
          } else {
            cell.fill = {
              type: "pattern",
              pattern: "solid",
              fgColor: {
                argb:
                  r === hStart
                    ? "FFDCE6F1"
                    : r === hStart + 1
                    ? "FFEDF2F7"
                    : "FFF8FAFC",
              },
            };
            cell.font = {
              name: "Times New Roman",
              size: r === hStart + 2 ? 8.5 : 9.5,
              bold: true,
            };
          }
        }
      }

      const bodyStart = hStart + 3;
      rows.forEach((rowItem, i) => {
        const r = bodyStart + i;
        const isAsesmen =
          rowItem.jenis === "asesmen" ||
          rowItem.noLabel.trim().toLowerCase() === "asesmen";

        ws.getCell(r, 1).value = rowItem.noLabel;
        ws.getCell(r, 2).value = rowItem.materi;
        ws.getCell(r, 3).value = { formula: `SUM(D${r}:${lastCol}${r})` };

        for (let w = 0; w < weekCols; w++) {
          const val = Number(rowItem.mingguNilai[w]) || 0;
          if (val > 0) ws.getCell(r, 4 + w).value = val;
        }

        const lines = Math.max(1, Math.ceil((rowItem.materi || "").length / 34));
        ws.getRow(r).height = isAsesmen ? 22 : Math.max(22, lines * 15 + 6);

        const zebra = !isAsesmen && Math.floor(i / 2) % 2 === 1;
        for (let c = 1; c <= totalCols; c++) {
          const cell = ws.getCell(r, c);
          cell.border = gridBorder;

          const pekanMeta = c >= 4 ? flatPekanKeys[c - 4] : null;
          const status = pekanMeta ? pekanStatus[pekanMeta.key] ?? "kbm" : "kbm";

          if (pekanMeta && status !== "kbm") {
            const hex = normalisasiHex(warnaPekan[status]).slice(1);
            const fg = warnaTeksKontras(hex).slice(1);
            cell.fill = {
              type: "pattern",
              pattern: "solid",
              fgColor: { argb: `FF${hex}` },
            };
            cell.font = {
              name: "Times New Roman",
              size: 9.5,
              bold: true,
              color: { argb: `FF${fg}` },
            };
          } else if (isAsesmen) {
            cell.fill = {
              type: "pattern",
              pattern: "solid",
              fgColor: { argb: "FFFEF9C3" },
            };
            cell.font = {
              name: "Times New Roman",
              size: 9,
              bold: true,
              italic: c <= 2,
            };
          } else {
            if (zebra && c > 3) {
              cell.fill = {
                type: "pattern",
                pattern: "solid",
                fgColor: { argb: "FFFAFBFD" },
              };
            }
            cell.font = {
              name: "Times New Roman",
              size: 9.5,
              bold: c === 1 || c === 3,
            };
          }

          cell.alignment =
            c === 2
              ? { horizontal: "left", vertical: "middle", wrapText: true }
              : { horizontal: "center", vertical: "middle" };

          if (c === 3) cell.numFmt = '0" JP"';
          else if (c > 3) cell.numFmt = "#,##0";
        }
      });

      const totalRow = bodyStart + rows.length;
      ws.mergeCells(`A${totalRow}:B${totalRow}`);
      ws.getCell(totalRow, 1).value = "Total";
      ws.getCell(totalRow, 3).value = {
        formula: `SUM(C${bodyStart}:C${totalRow - 1})`,
      };
      for (let c = 4; c <= totalCols; c++) {
        const colL = colLetter(c);
        ws.getCell(totalRow, c).value = {
          formula: `SUM(${colL}${bodyStart}:${colL}${totalRow - 1})`,
        };
      }
      ws.getRow(totalRow).height = 24;

      for (let c = 1; c <= totalCols; c++) {
        const cell = ws.getCell(totalRow, c);
        cell.border = totalBorder;
        const pekanMeta = c >= 4 ? flatPekanKeys[c - 4] : null;
        const status = pekanMeta ? pekanStatus[pekanMeta.key] ?? "kbm" : "kbm";

        if (pekanMeta && status !== "kbm") {
          const hex = normalisasiHex(warnaPekan[status]).slice(1);
          const fg = warnaTeksKontras(hex).slice(1);
          cell.fill = {
            type: "pattern",
            pattern: "solid",
            fgColor: { argb: `FF${hex}` },
          };
          cell.font = {
            name: "Times New Roman",
            size: 10,
            bold: true,
            color: { argb: `FF${fg}` },
          };
        } else {
          cell.fill = {
            type: "pattern",
            pattern: "solid",
            fgColor: { argb: "FFE2E8F0" },
          };
          cell.font = { name: "Times New Roman", size: 10, bold: true };
        }
        cell.alignment = { horizontal: "center", vertical: "middle" };
        if (c === 3) cell.numFmt = '0" JP"';
        else if (c > 3) cell.numFmt = "#,##0";
      }

      const footStart = totalRow + 2;
      const ttdStartCol = Math.max(4, totalCols - 3);
      const ttdStartL = colLetter(ttdStartCol);
      const ketEndL = colLetter(ttdStartCol - 1);

      const leftLines = [
        "KETERANGAN:",
        ...KETERANGAN_SEMESTER[semester].map((k) => `• ${k}`),
      ];
      const rightLines = [
        kotaTanggal,
        "Guru Mata Pelajaran",
        "",
        "",
        namaGuru,
        ...(identitas.nipGuru ? [`NIP. ${identitas.nipGuru}`] : []),
      ];
      const maxFoot = Math.max(leftLines.length, rightLines.length);

      for (let i = 0; i < maxFoot; i++) {
        const r = footStart + i;
        ws.getRow(r).height = 18;

        if (leftLines[i]) {
          ws.mergeCells(`A${r}:${ketEndL}${r}`);
          const lc = ws.getCell(r, 1);
          lc.value = leftLines[i];
          lc.font = {
            name: "Times New Roman",
            size: i === 0 ? 10 : 9.5,
            bold: i === 0,
          };
          lc.alignment = { horizontal: "left", vertical: "middle" };
        }

        if (rightLines[i]) {
          ws.mergeCells(`${ttdStartL}${r}:${lastCol}${r}`);
          const rc = ws.getCell(r, ttdStartCol);
          rc.value = rightLines[i];
          const isName = rightLines[i] === namaGuru;
          rc.font = {
            name: "Times New Roman",
            size: isName ? 10.5 : 10,
            bold: isName,
            underline: isName,
          };
          rc.alignment = { horizontal: "center", vertical: "middle" };
        }
      }

      const legStart = footStart + maxFoot + 1;
      ws.getCell(legStart, 1).value = "LEGENDA WARNA:";
      ws.getCell(legStart, 1).font = { name: "Times New Roman", size: 9, bold: true };
      (Object.keys(LABEL_PEKAN) as StatusPekan[]).forEach((st, idx) => {
        const r = legStart + 1 + idx;
        const hex = normalisasiHex(warnaPekan[st]).slice(1);
        const fg = warnaTeksKontras(hex).slice(1);
        const swatch = ws.getCell(r, 1);
        swatch.value = " ";
        swatch.border = gridBorder;
        swatch.fill = {
          type: "pattern",
          pattern: "solid",
          fgColor: { argb: `FF${hex}` },
        };
        swatch.font = { color: { argb: `FF${fg}` } };
        ws.mergeCells(`B${r}:C${r}`);
        ws.getCell(r, 2).value = LABEL_PEKAN[st];
        ws.getCell(r, 2).font = { name: "Times New Roman", size: 9 };
      });

      ws.getColumn(1).width = 11;
      ws.getColumn(2).width = 38;
      ws.getColumn(3).width = 14;
      for (let c = 4; c <= totalCols; c++) {
        ws.getColumn(c).width = 4.3;
      }

      const buffer = await wb.xlsx.writeBuffer();
      const blob = new Blob([buffer], {
        type: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
      });
      const url = URL.createObjectURL(blob);
      const a = document.createElement("a");
      const safeMapel = mataPelajaran.replace(/[^a-zA-Z0-9_-]+/g, "_");
      a.href = url;
      a.download = `PROGRAM_SEMESTER_${semester}_${safeMapel}_${tahunAjaran.replace(
        "/",
        "-"
      )}_RAPI.xlsx`;
      document.body.appendChild(a);
      a.click();
      a.remove();
      setTimeout(() => URL.revokeObjectURL(url), 3000);
    } finally {
      setIsExporting(false);
    }
  };

  return (
    <div className="space-y-5">
      <div className="rounded-2xl border border-slate-200 bg-white p-6 shadow-sm space-y-5">
        <div className="flex flex-wrap items-center justify-between gap-3 border-b border-slate-100 pb-4 print:hidden">
          <div className="flex items-center gap-3">
            <div className="flex h-10 w-10 items-center justify-center rounded-xl bg-indigo-50 text-indigo-700">
              <CalendarRange className="h-5 w-5" />
            </div>
            <div>
              <h3 className="text-lg font-bold text-slate-800">
                Program Semester {labelSemester} ({totalJpSemester} JP &middot;{" "}
                {totalMingguCols} Minggu)
              </h3>
              <p className="text-xs text-slate-500">
                {sumberAi
                  ? "Auto-sinkron dari Analisis AI"
                  : "Sinkron Minggu Efektif / Manual"}{" "}
                &middot; {namaSekolah}
              </p>
            </div>
          </div>

          <div className="flex flex-wrap items-center gap-2">
            <div className="inline-flex rounded-xl border border-slate-200 bg-slate-50 p-1">
              <button
                type="button"
                onClick={() => setSemester("1")}
                className={`rounded-lg px-3 py-1.5 text-xs font-semibold ${
                  semester === "1"
                    ? "bg-indigo-600 text-white"
                    : "text-slate-700"
                }`}
              >
                Semester 1
              </button>
              <button
                type="button"
                onClick={() => setSemester("2")}
                className={`rounded-lg px-3 py-1.5 text-xs font-semibold ${
                  semester === "2"
                    ? "bg-indigo-600 text-white"
                    : "text-slate-700"
                }`}
              >
                Semester 2
              </button>
            </div>

            <div className="inline-flex rounded-xl border border-slate-200 bg-slate-50 p-1">
              <button
                type="button"
                onClick={() => setViewMode("preview")}
                className={`inline-flex items-center gap-1 rounded-lg px-3 py-1.5 text-xs font-semibold ${
                  viewMode === "preview"
                    ? "bg-slate-900 text-white"
                    : "text-slate-700"
                }`}
              >
                <Eye className="h-3.5 w-3.5" />
                <span>Pratinjau</span>
              </button>
              <button
                type="button"
                onClick={() => setViewMode("edit")}
                className={`inline-flex items-center gap-1 rounded-lg px-3 py-1.5 text-xs font-semibold ${
                  viewMode === "edit"
                    ? "bg-indigo-600 text-white"
                    : "text-slate-700"
                }`}
              >
                <Pencil className="h-3.5 w-3.5" />
                <span>Edit</span>
              </button>
            </div>

            <button
              type="button"
              onClick={() => muatData(true)}
              className="inline-flex items-center gap-1.5 rounded-xl border border-slate-200 px-3 py-2 text-xs font-semibold text-slate-700 hover:bg-slate-50"
            >
              <RefreshCw className="h-4 w-4" />
              <span>Sinkron AI</span>
            </button>
            <button
              type="button"
              onClick={() => window.print()}
              className="inline-flex items-center gap-1.5 rounded-xl border border-slate-200 px-3 py-2 text-xs font-semibold text-slate-700 hover:bg-slate-50"
            >
              <Printer className="h-4 w-4" />
              <span>Cetak / PDF</span>
            </button>
            <button
              type="button"
              disabled={isExporting}
              onClick={downloadExcel}
              className="inline-flex items-center gap-1.5 rounded-xl bg-emerald-700 px-3.5 py-2 text-xs font-semibold text-white hover:bg-emerald-800 disabled:opacity-60"
            >
              <FileSpreadsheet className="h-4 w-4" />
              <span>Excel (.xlsx)</span>
            </button>
            <button
              type="button"
              onClick={simpan}
              className="inline-flex items-center gap-1.5 rounded-xl bg-emerald-600 px-4 py-2 text-xs font-semibold text-white hover:bg-emerald-700"
            >
              <Save className="h-4 w-4" />
              <span>Simpan</span>
            </button>
          </div>
        </div>

        <div className="flex flex-wrap items-center justify-between gap-3 rounded-xl border border-indigo-100 bg-indigo-50/40 px-4 py-2.5 print:hidden">
          <p className="text-xs font-semibold text-slate-700">
            Kuas &amp; Warna Kustom:{" "}
            <span className="font-normal text-slate-500">
              klik tombol untuk memilih kuas, klik kotak warna untuk ubah warna bebas.
            </span>
          </p>
          <div className="flex flex-wrap items-center gap-2">
            {(Object.keys(LABEL_PEKAN) as StatusPekan[]).map((st) => {
              const bg = normalisasiHex(warnaPekan[st]);
              const fg = warnaTeksKontras(bg);
              return (
                <div
                  key={st}
                  className={`inline-flex items-center gap-1.5 rounded-lg border border-slate-400 px-2 py-1 ${
                    kuasStatus === st ? "ring-2 ring-slate-900 ring-offset-1" : ""
                  }`}
                  style={{ backgroundColor: bg, color: fg }}
                >
                  <button
                    type="button"
                    onClick={() => setKuasStatus(st)}
                    className="text-xs font-semibold"
                  >
                    {LABEL_PEKAN[st]}
                  </button>
                  <input
                    type="color"
                    aria-label={`Warna ${LABEL_PEKAN[st]}`}
                    value={bg}
                    onChange={(e) => ubahWarnaKategori(st, e.target.value)}
                    className="h-5 w-5 cursor-pointer rounded border border-black/30 bg-transparent p-0"
                    title={`Ubah warna ${LABEL_PEKAN[st]}`}
                  />
                </div>
              );
            })}
            <button
              type="button"
              onClick={resetWarnaKategori}
              title="Kembalikan warna default"
              className="inline-flex items-center gap-1 rounded-lg border border-slate-300 bg-white px-2.5 py-1 text-xs font-semibold text-slate-700 hover:bg-slate-50"
            >
              <RotateCcw className="h-3.5 w-3.5" />
              <span>Reset</span>
            </button>
          </div>
        </div>

        {pesan && (
          <div className="flex items-center gap-2 rounded-xl border border-emerald-200 bg-emerald-50 px-4 py-3 text-xs font-semibold text-emerald-800 print:hidden">
            <CheckCircle2 className="h-4 w-4" />
            <span>{pesan}</span>
          </div>
        )}

        {rows.length === 0 && viewMode === "preview" ? (
          <div className="rounded-xl border border-amber-200 bg-amber-50 p-4 text-xs text-amber-800">
            Belum ada materi di <strong>Minggu Efektif</strong> atau{" "}
            <strong>Analisis AI</strong>. Input materi di Minggu Efektif lalu
            klik <strong>Sinkron AI</strong>.
          </div>
        ) : null}

        {viewMode === "preview" && rows.length > 0 && (
          <div className="overflow-x-auto rounded-xl bg-slate-100/80 p-4 print:bg-white print:p-0">
            <div className="w-full min-w-[920px] border border-slate-300 bg-white p-6 font-serif text-[10pt] text-black shadow-md space-y-4">
              <div className="flex items-center gap-4 border-b-[3px] border-double border-black pb-3">
                {identitas.logoSekolah ? (
                  <img
                    src={identitas.logoSekolah}
                    alt="Logo Sekolah"
                    className="h-14 w-14 shrink-0 object-contain"
                  />
                ) : null}
                <div className="flex-1 text-center">
                  <p className="text-[13.5pt] font-bold uppercase tracking-wide">
                    {namaSekolah}
                  </p>
                  <p className="text-[9.5pt] text-slate-800">{alamatSekolah}</p>
                  {npsn ? (
                    <p className="text-[9pt] text-slate-700">NPSN: {npsn}</p>
                  ) : null}
                </div>
              </div>

              <h2 className="text-center text-[13pt] font-bold uppercase tracking-wide">
                PROGRAM SEMESTER
              </h2>

              <table className="w-full max-w-md text-[10pt]">
                <tbody>
                  <tr>
                    <td className="w-36 font-bold py-0.5">Nama Sekolah</td>
                    <td className="w-4">:</td>
                    <td>{namaSekolah}</td>
                  </tr>
                  <tr>
                    <td className="font-bold py-0.5">Mata Pelajaran</td>
                    <td>:</td>
                    <td>{mataPelajaran}</td>
                  </tr>
                  <tr>
                    <td className="font-bold py-0.5">Kelas/Fase</td>
                    <td>:</td>
                    <td>{kelasFase}</td>
                  </tr>
                  <tr>
                    <td className="font-bold py-0.5">Semester</td>
                    <td>:</td>
                    <td>{labelSemester}</td>
                  </tr>
                  <tr>
                    <td className="font-bold py-0.5">Tahun Pelajaran</td>
                    <td>:</td>
                    <td>{tahunAjaran}</td>
                  </tr>
                </tbody>
              </table>

              <table className="w-full table-fixed border-collapse border border-black text-[8.5pt]">
                <thead>
                  <tr className="bg-[#e8eef5] font-bold text-center">
                    <th rowSpan={3} className="border border-black px-1 py-1 w-14">
                      NO
                    </th>
                    <th rowSpan={3} className="border border-black px-1.5 py-1 w-44">
                      Materi
                    </th>
                    <th rowSpan={3} className="border border-black px-1 py-1 w-16">
                      Alokasi Waktu
                    </th>
                    <th
                      colSpan={Math.max(1, totalMingguCols)}
                      className="border border-black px-1.5 py-1"
                    >
                      Bulan
                    </th>
                  </tr>
                  <tr className="bg-[#f1f5f9] font-bold text-center">
                    {bulanList.map((b) => (
                      <th
                        key={b.nama}
                        colSpan={b.minggu.length}
                        className="border border-black px-1 py-1"
                      >
                        {b.nama}
                      </th>
                    ))}
                  </tr>
                  <tr className="font-bold text-center">
                    {flatPekanKeys.map((pk) => {
                      const status = pekanStatus[pk.key] ?? "kbm";
                      const bg =
                        status === "kbm" ? "#F8FAFC" : normalisasiHex(warnaPekan[status]);
                      const fg = status === "kbm" ? "#000000" : warnaTeksKontras(bg);
                      return (
                        <th
                          key={pk.key}
                          onClick={() => toggleWarnaKolom(pk.key)}
                          title={`Klik untuk warnai ${pk.bulan} pekan ${pk.minggu} (${LABEL_PEKAN[status]})`}
                          style={{ backgroundColor: bg, color: fg }}
                          className="cursor-pointer select-none border border-black px-0.5 py-0.5 text-[8pt] transition"
                        >
                          {pk.minggu}
                        </th>
                      );
                    })}
                  </tr>
                </thead>
                <tbody>
                  {rows.map((r) => {
                    const sumRow = r.mingguNilai.reduce(
                      (a, b) => a + (Number(b) || 0),
                      0
                    );
                    const bgRow =
                      r.jenis === "asesmen"
                        ? "bg-amber-50"
                        : r.jenis === "cadangan"
                        ? "bg-slate-50"
                        : "";
                    return (
                      <tr key={r.id} className={bgRow}>
                        <td className="border border-black px-1 py-1 text-center font-semibold">
                          {r.noLabel}
                        </td>
                        <td className="border border-black px-1.5 py-1 break-words">
                          {r.materi}
                        </td>
                        <td className="border border-black px-1 py-1 text-center font-semibold">
                          {sumRow} JP
                        </td>
                        {r.mingguNilai.map((v, i) => {
                          const pk = flatPekanKeys[i];
                          const status = pk ? pekanStatus[pk.key] ?? "kbm" : "kbm";
                          const bg =
                            status === "kbm"
                              ? undefined
                              : normalisasiHex(warnaPekan[status]);
                          const fg = bg ? warnaTeksKontras(bg) : undefined;
                          return (
                            <td
                              key={i}
                              onClick={() => pk && toggleWarnaKolom(pk.key)}
                              title={
                                pk
                                  ? `${pk.bulan} pekan ${pk.minggu}: ${LABEL_PEKAN[status]}`
                                  : ""
                              }
                              style={
                                bg
                                  ? { backgroundColor: bg, color: fg, fontWeight: 600 }
                                  : undefined
                              }
                              className="cursor-pointer border border-black px-0.5 py-1 text-center"
                            >
                              {v > 0 ? v : ""}
                            </td>
                          );
                        })}
                      </tr>
                    );
                  })}
                  <tr className="bg-slate-200 font-bold">
                    <td
                      colSpan={2}
                      className="border border-black px-1.5 py-1 text-center"
                    >
                      Total
                    </td>
                    <td className="border border-black px-1 py-1 text-center">
                      {totalJpSemester} JP
                    </td>
                    {totalJpPerKolom.map((v, i) => {
                      const pk = flatPekanKeys[i];
                      const status = pk ? pekanStatus[pk.key] ?? "kbm" : "kbm";
                      const bg =
                        status === "kbm"
                          ? undefined
                          : normalisasiHex(warnaPekan[status]);
                      const fg = bg ? warnaTeksKontras(bg) : undefined;
                      return (
                        <td
                          key={i}
                          style={
                            bg ? { backgroundColor: bg, color: fg } : undefined
                          }
                          className="border border-black px-0.5 py-1 text-center"
                        >
                          {v}
                        </td>
                      );
                    })}
                  </tr>
                </tbody>
              </table>

              <div className="grid grid-cols-12 gap-4 pt-2 text-[9.5pt]">
                <div className="col-span-7 space-y-1.5">
                  <p className="font-bold">KETERANGAN:</p>
                  <div className="space-y-0.5">
                    {KETERANGAN_SEMESTER[semester].map((ket) => (
                      <p key={ket}>&bull; {ket}</p>
                    ))}
                  </div>
                  <div className="flex flex-wrap gap-3 pt-1 text-[8.5pt]">
                    {(Object.keys(LABEL_PEKAN) as StatusPekan[]).map((st) => {
                      const bg = normalisasiHex(warnaPekan[st]);
                      return (
                        <span key={st} className="inline-flex items-center gap-1.5">
                          <span
                            className="inline-block h-3 w-3 border border-black"
                            style={{ backgroundColor: bg }}
                          />
                          <span>{LABEL_PEKAN[st]}</span>
                        </span>
                      );
                    })}
                  </div>
                </div>
                <div className="col-span-5 text-center space-y-8">
                  <div>
                    <p>{kotaTanggal}</p>
                    <p>Guru Mata Pelajaran</p>
                  </div>
                  <div>
                    <p className="font-bold underline">{namaGuru}</p>
                    {identitas.nipGuru ? <p>NIP. {identitas.nipGuru}</p> : null}
                  </div>
                </div>
              </div>
            </div>
          </div>
        )}

        {viewMode === "edit" && (
          <div className="space-y-4">
            <div className="flex flex-wrap items-center justify-between gap-2">
              <p className="text-xs font-semibold text-slate-600">
                Isi JP per minggu (0 jika kosong). Jumlah kolom per bulan
                mengikuti Minggu Efektif ({totalMingguCols} minggu).
              </p>
              <div className="flex gap-2">
                <button
                  type="button"
                  onClick={() => tambahBaris("materi")}
                  className="inline-flex items-center gap-1 rounded-xl bg-indigo-600 px-3 py-1.5 text-xs font-semibold text-white"
                >
                  <Plus className="h-3.5 w-3.5" />
                  <span>Materi</span>
                </button>
                <button
                  type="button"
                  onClick={() => tambahBaris("asesmen")}
                  className="inline-flex items-center gap-1 rounded-xl bg-amber-600 px-3 py-1.5 text-xs font-semibold text-white"
                >
                  <Plus className="h-3.5 w-3.5" />
                  <span>Asesmen</span>
                </button>
                <button
                  type="button"
                  onClick={() => tambahBaris("cadangan")}
                  className="inline-flex items-center gap-1 rounded-xl bg-slate-700 px-3 py-1.5 text-xs font-semibold text-white"
                >
                  <Plus className="h-3.5 w-3.5" />
                  <span>Cadangan</span>
                </button>
              </div>
            </div>

            {rows.map((r, rIdx) => {
              let offset = 0;
              return (
                <div
                  key={r.id}
                  className="rounded-xl border border-slate-200 bg-slate-50 p-3 space-y-2"
                >
                  <div className="flex flex-wrap items-center gap-2">
                    <input
                      type="text"
                      value={r.noLabel}
                      onChange={(e) => {
                        const next = [...rows];
                        next[rIdx] = { ...next[rIdx], noLabel: e.target.value };
                        setStore((prev) => ({ ...prev, [semester]: next }));
                      }}
                      className="w-28 rounded-lg border border-slate-200 bg-white px-2.5 py-1.5 text-xs font-semibold"
                    />
                    <input
                      type="text"
                      value={r.materi}
                      onChange={(e) => {
                        const next = [...rows];
                        next[rIdx] = { ...next[rIdx], materi: e.target.value };
                        setStore((prev) => ({ ...prev, [semester]: next }));
                      }}
                      placeholder="Nama Materi"
                      className="flex-1 min-w-[180px] rounded-lg border border-slate-200 bg-white px-2.5 py-1.5 text-xs"
                    />
                    <button
                      type="button"
                      onClick={() => hapusBaris(rIdx)}
                      className="inline-flex items-center gap-1 rounded-lg border border-rose-200 bg-white px-2.5 py-1.5 text-xs font-semibold text-rose-600"
                    >
                      <Trash2 className="h-3.5 w-3.5" />
                      <span>Hapus</span>
                    </button>
                  </div>

                  <div className="flex flex-wrap gap-1.5">
                    {bulanList.flatMap((b) => {
                      const baseOffset = offset;
                      offset += b.minggu.length;
                      return b.minggu.map((m, mIdx) => {
                        const flatIdx = baseOffset + mIdx;
                        const status =
                          pekanStatus[`${b.nama.toLowerCase()}-${m}`] ?? "kbm";
                        const bg =
                          status === "kbm"
                            ? "#FFFFFF"
                            : normalisasiHex(warnaPekan[status]);
                        const fg = warnaTeksKontras(bg);
                        return (
                          <label
                            key={`${r.id}-${b.nama}-${m}-${mIdx}`}
                            style={{ backgroundColor: bg, color: fg }}
                            className="flex flex-col items-center rounded border border-slate-300 px-1 py-0.5 text-[10px]"
                          >
                            <span className="opacity-80">
                              {b.nama.slice(0, 3)} {m}
                            </span>
                            <input
                              type="number"
                              min={0}
                              value={r.mingguNilai[flatIdx] ?? 0}
                              onChange={(e) =>
                                updateRowCell(
                                  rIdx,
                                  flatIdx,
                                  Number(e.target.value)
                                )
                              }
                              className="w-10 bg-transparent text-center text-xs font-semibold outline-none"
                            />
                          </label>
                        );
                      });
                    })}
                  </div>
                </div>
              );
            })}
          </div>
        )}
      </div>
    </div>
  );
}