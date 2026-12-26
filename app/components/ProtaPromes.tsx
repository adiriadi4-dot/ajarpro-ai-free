"use client";

import { useState, useEffect, useCallback, useMemo } from "react";
import {
  Save,
  RefreshCw,
  CheckCircle2,
  Calendar,
  AlertTriangle,
  Plus,
  Trash2,
  FileSpreadsheet,
  RotateCcw,
} from "lucide-react";
import { simpanKalenderKeSupabase } from "../lib/ajarproSupabase";

interface MateriCpItem {
  id: string;
  materi: string;
  semester: "1" | "2";
  keterangan?: string;
}

interface KurikulumData {
  jenisKurikulum?: string;
  jenjang?: string;
  mataPelajaran?: string;
  kelas?: string;
  fase?: string;
  semester?: string;
  tahunAjaran?: string;
  materiList?: MateriCpItem[];
}

interface BarisAlokasiMateri {
  id: string;
  materi: string;
  semester: "1" | "2";
  keterangan?: string;
  jp: number;
}

interface KalenderBulanItem {
  mingguTotal: number;
  mingguTidakEfektif: number;
  keterangan: string;
}

interface BulanKalender {
  key: string;
  nama: string;
  semester: "1" | "2";
  mingguTotal: number;
  mingguTidakEfektif: number;
  keterangan: string;
}

type StatusPekan = "kbm" | "libur" | "ujian" | "rapor";

interface AlokasiDocxPayload {
  semesterAktif?: "1" | "2";
  jpPerMinggu?: number;
  kalenderSemester?: Record<string, Partial<KalenderBulanItem>>;
  pekanStatus?: Record<string, StatusPekan>;
  pekanKeterangan?: Record<string, string>;
  warnaPekan?: Record<StatusPekan, string>;
  materiRows?: BarisAlokasiMateri[];
  catatanSemester?: string;
  totalJpDidapatSemester?: number;
  updatedAt?: number;
}

const STORAGE_KURIKULUM = "ajarpro_kurikulum";
const STORAGE_ALOKASI_DOCX = "ajarpro_alokasi_waktu_docx";
const STORAGE_PEKAN_STATUS = "ajarpro_pekan_status_v1";
const STORAGE_PEKAN_KETERANGAN = "ajarpro_pekan_keterangan_v1";
const STORAGE_PEKAN_WARNA = "ajarpro_pekan_warna_v1";
const EVENT_KURIKULUM = "ajarpro:kurikulum-updated";
const EVENT_MINGGU_EFEKTIF = "ajarpro:minggu-efektif-updated";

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

const URUTAN_STATUS: StatusPekan[] = ["kbm", "libur", "ujian", "rapor"];

const BULAN_GANJIL: BulanKalender[] = [
  { key: "juli", nama: "Juli", semester: "1", mingguTotal: 4, mingguTidakEfektif: 2, keterangan: "MPLS & awal masuk" },
  { key: "agustus", nama: "Agustus", semester: "1", mingguTotal: 4, mingguTidakEfektif: 0, keterangan: "" },
  { key: "september", nama: "September", semester: "1", mingguTotal: 4, mingguTidakEfektif: 0, keterangan: "" },
  { key: "oktober", nama: "Oktober", semester: "1", mingguTotal: 5, mingguTidakEfektif: 0, keterangan: "" },
  { key: "november", nama: "November", semester: "1", mingguTotal: 4, mingguTidakEfektif: 0, keterangan: "" },
  { key: "desember", nama: "Desember", semester: "1", mingguTotal: 4, mingguTidakEfektif: 3, keterangan: "SAS & libur semester" },
];

const BULAN_GENAP: BulanKalender[] = [
  { key: "januari", nama: "Januari", semester: "2", mingguTotal: 4, mingguTidakEfektif: 1, keterangan: "Awal semester genap" },
  { key: "februari", nama: "Februari", semester: "2", mingguTotal: 4, mingguTidakEfektif: 0, keterangan: "" },
  { key: "maret", nama: "Maret", semester: "2", mingguTotal: 5, mingguTidakEfektif: 1, keterangan: "Libur/kegiatan" },
  { key: "april", nama: "April", semester: "2", mingguTotal: 4, mingguTidakEfektif: 0, keterangan: "" },
  { key: "mei", nama: "Mei", semester: "2", mingguTotal: 4, mingguTidakEfektif: 0, keterangan: "" },
  { key: "juni", nama: "Juni", semester: "2", mingguTotal: 5, mingguTidakEfektif: 3, keterangan: "SAT & pembagian rapor" },
];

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
    // Abaikan error baca warna
  }
  return { ...WARNA_DEFAULT };
}

function simpanWarnaPekan(warna: Record<StatusPekan, string>) {
  try {
    localStorage.setItem(STORAGE_PEKAN_WARNA, JSON.stringify(warna));
    const rawAlokasi = localStorage.getItem(STORAGE_ALOKASI_DOCX);
    const alokasiLama = rawAlokasi
      ? (JSON.parse(rawAlokasi) as Record<string, unknown>)
      : {};
    const alokasiBaru = { ...alokasiLama, warnaPekan: warna, updatedAt: Date.now() };
    localStorage.setItem(STORAGE_ALOKASI_DOCX, JSON.stringify(alokasiBaru));
    window.dispatchEvent(new CustomEvent(EVENT_MINGGU_EFEKTIF, { detail: alokasiBaru }));
  } catch {
    // Abaikan error simpan warna
  }
}

function deteksiSemesterCp(raw?: string): "1" | "2" {
  const val = String(raw || "").toLowerCase();
  if (val.includes("genap") || val.trim() === "2") return "2";
  return "1";
}

function buatKalenderAwal(): Record<string, KalenderBulanItem> {
  const map: Record<string, KalenderBulanItem> = {};
  [...BULAN_GANJIL, ...BULAN_GENAP].forEach((b) => {
    map[b.key] = {
      mingguTotal: b.mingguTotal,
      mingguTidakEfektif: b.mingguTidakEfektif,
      keterangan: b.keterangan,
    };
  });
  return map;
}

function buatPekanAwal(): Record<string, StatusPekan> {
  const map: Record<string, StatusPekan> = {};
  [...BULAN_GANJIL, ...BULAN_GENAP].forEach((b) => {
    for (let w = 1; w <= 5; w++) {
      const key = `${b.key}-${w}`;
      if (b.key === "juli" && w <= 2) map[key] = "libur";
      else if (b.key === "desember" && w === 3) map[key] = "ujian";
      else if (b.key === "desember" && w >= 4) map[key] = "libur";
      else if (b.key === "januari" && w === 1) map[key] = "libur";
      else if (b.key === "maret" && w === 3) map[key] = "libur";
      else if (b.key === "juni" && w === 3) map[key] = "ujian";
      else if (b.key === "juni" && w === 4) map[key] = "rapor";
      else if (b.key === "juni" && w === 5) map[key] = "libur";
      else map[key] = "kbm";
    }
  });
  return map;
}

export default function ProtaPromes() {
  const [infoCp, setInfoCp] = useState<KurikulumData>({
    jenisKurikulum: "Kurikulum Merdeka",
    jenjang: "SMA/MA",
    mataPelajaran: "Fisika",
    kelas: "XI",
    fase: "Fase F",
    semester: "Genap (2)",
    tahunAjaran: "2026/2027",
    materiList: [],
  });

  const [semesterAktif, setSemesterAktif] = useState<"1" | "2">("2");
  const [jpPerMinggu, setJpPerMinggu] = useState<number>(4);
  const [catatanSemester, setCatatanSemester] = useState<string>("");

  const [kalender, setKalender] = useState<Record<string, KalenderBulanItem>>(
    buatKalenderAwal
  );
  const [pekanStatus, setPekanStatus] = useState<Record<string, StatusPekan>>(
    buatPekanAwal
  );
  const [pekanKeterangan, setPekanKeterangan] = useState<Record<string, string>>(
    {}
  );
  const [warnaPekan, setWarnaPekan] = useState<Record<StatusPekan, string>>(
    () => ({ ...WARNA_DEFAULT })
  );
  const [kuasStatus, setKuasStatus] = useState<StatusPekan>("libur");

  const [semuaMateriJp, setSemuaMateriJp] = useState<BarisAlokasiMateri[]>([]);
  const [pesan, setPesan] = useState<string>("");

  const susunBarisDariCp = useCallback(
    (
      materiCp: MateriCpItem[],
      existingRows: BarisAlokasiMateri[]
    ): BarisAlokasiMateri[] => {
      const mapLama = new Map<string, BarisAlokasiMateri>();
      existingRows.forEach((row) => {
        const k = `${row.semester}::${row.materi.trim().toLowerCase()}`;
        mapLama.set(k, row);
        mapLama.set(row.id, row);
      });

      const bersih = materiCp.filter((m) => m.materi.trim().length > 0);
      return bersih.map((m, idx) => {
        const sem: "1" | "2" = m.semester === "2" ? "2" : "1";
        const key = `${sem}::${m.materi.trim().toLowerCase()}`;
        const lama = mapLama.get(key) || mapLama.get(m.id);
        return {
          id: m.id || `mat-${sem}-${idx + 1}`,
          materi: m.materi.trim(),
          semester: sem,
          keterangan: m.keterangan ?? "",
          jp: lama && typeof lama.jp === "number" ? lama.jp : 4,
        };
      });
    },
    []
  );

  const sinkronDenganCp = useCallback(() => {
    try {
      let existingAlokasi: AlokasiDocxPayload = {};
      const rawAlokasi = localStorage.getItem(STORAGE_ALOKASI_DOCX);
      if (rawAlokasi) {
        existingAlokasi = JSON.parse(rawAlokasi) as AlokasiDocxPayload;
      }

      if (typeof existingAlokasi.jpPerMinggu === "number" && existingAlokasi.jpPerMinggu > 0) {
        setJpPerMinggu(existingAlokasi.jpPerMinggu);
      }
      if (typeof existingAlokasi.catatanSemester === "string") {
        setCatatanSemester(existingAlokasi.catatanSemester);
      }
      if (existingAlokasi.kalenderSemester) {
        setKalender((prev) => {
          const next = { ...prev };
          Object.entries(existingAlokasi.kalenderSemester || {}).forEach(([key, val]) => {
            const base = next[key] ?? { mingguTotal: 4, mingguTidakEfektif: 0, keterangan: "" };
            next[key] = {
              mingguTotal: typeof val?.mingguTotal === "number" ? val.mingguTotal : base.mingguTotal,
              mingguTidakEfektif:
                typeof val?.mingguTidakEfektif === "number"
                  ? val.mingguTidakEfektif
                  : base.mingguTidakEfektif,
              keterangan: typeof val?.keterangan === "string" ? val.keterangan : base.keterangan,
            };
          });
          return next;
        });
      }

      const rawPekan = localStorage.getItem(STORAGE_PEKAN_STATUS);
      const pekanSaved = existingAlokasi.pekanStatus
        ? existingAlokasi.pekanStatus
        : rawPekan
        ? (JSON.parse(rawPekan) as Record<string, StatusPekan>)
        : null;
      if (pekanSaved && typeof pekanSaved === "object") {
        setPekanStatus((prev) => ({ ...prev, ...pekanSaved }));
      }

      const rawKet = localStorage.getItem(STORAGE_PEKAN_KETERANGAN);
      const ketSaved = existingAlokasi.pekanKeterangan
        ? existingAlokasi.pekanKeterangan
        : rawKet
        ? (JSON.parse(rawKet) as Record<string, string>)
        : null;
      if (ketSaved && typeof ketSaved === "object") {
        setPekanKeterangan((prev) => ({ ...prev, ...ketSaved }));
      }

      const warnaSaved = muatWarnaPekan();
      if (existingAlokasi.warnaPekan && !localStorage.getItem(STORAGE_PEKAN_WARNA)) {
        setWarnaPekan({
          kbm: normalisasiHex(existingAlokasi.warnaPekan.kbm, WARNA_DEFAULT.kbm),
          libur: normalisasiHex(existingAlokasi.warnaPekan.libur, WARNA_DEFAULT.libur),
          ujian: normalisasiHex(existingAlokasi.warnaPekan.ujian, WARNA_DEFAULT.ujian),
          rapor: normalisasiHex(existingAlokasi.warnaPekan.rapor, WARNA_DEFAULT.rapor),
        });
      } else {
        setWarnaPekan(warnaSaved);
      }

      const rowsLama = Array.isArray(existingAlokasi.materiRows)
        ? existingAlokasi.materiRows
        : [];

      const rawKur = localStorage.getItem(STORAGE_KURIKULUM);
      if (rawKur) {
        const kur = JSON.parse(rawKur) as KurikulumData;
        setInfoCp(kur);
        const semDipakai: "1" | "2" =
          existingAlokasi.semesterAktif === "1" || existingAlokasi.semesterAktif === "2"
            ? existingAlokasi.semesterAktif
            : deteksiSemesterCp(kur.semester);
        setSemesterAktif(semDipakai);

        const listCp = Array.isArray(kur.materiList) ? kur.materiList : [];
        if (listCp.length > 0) {
          setSemuaMateriJp(susunBarisDariCp(listCp, rowsLama));
        } else {
          setSemuaMateriJp(rowsLama);
        }
      } else {
        if (existingAlokasi.semesterAktif === "1" || existingAlokasi.semesterAktif === "2") {
          setSemesterAktif(existingAlokasi.semesterAktif);
        }
        setSemuaMateriJp(rowsLama);
      }
    } catch {
      // Abaikan error baca localStorage
    }
  }, [susunBarisDariCp]);

  const gantiSemesterAktif = (semBaru: "1" | "2") => {
    setSemesterAktif(semBaru);
    const labelSemester = semBaru === "2" ? "Genap (2)" : "Ganjil (1)";
    setInfoCp((prev) => ({ ...prev, semester: labelSemester }));

    try {
      const rawKur = localStorage.getItem(STORAGE_KURIKULUM);
      const kurLama = rawKur ? (JSON.parse(rawKur) as Record<string, unknown>) : {};
      const kurBaru = { ...kurLama, semester: labelSemester, updatedAt: Date.now() };
      localStorage.setItem(STORAGE_KURIKULUM, JSON.stringify(kurBaru));
      window.dispatchEvent(new CustomEvent(EVENT_KURIKULUM, { detail: kurBaru }));
    } catch {
      // Abaikan error sinkron kurikulum
    }

    try {
      const rawAlokasi = localStorage.getItem(STORAGE_ALOKASI_DOCX);
      const alokasiLama = rawAlokasi
        ? (JSON.parse(rawAlokasi) as Record<string, unknown>)
        : {};
      const alokasiBaru = { ...alokasiLama, semesterAktif: semBaru, updatedAt: Date.now() };
      localStorage.setItem(STORAGE_ALOKASI_DOCX, JSON.stringify(alokasiBaru));
      window.dispatchEvent(new CustomEvent(EVENT_MINGGU_EFEKTIF, { detail: alokasiBaru }));
    } catch {
      // Abaikan error sinkron alokasi
    }
  };

  useEffect(() => {
    sinkronDenganCp();
    const onSync = () => sinkronDenganCp();
    window.addEventListener("storage", onSync);
    window.addEventListener(EVENT_KURIKULUM, onSync);
    window.addEventListener(EVENT_MINGGU_EFEKTIF, onSync);
    return () => {
      window.removeEventListener("storage", onSync);
      window.removeEventListener(EVENT_KURIKULUM, onSync);
      window.removeEventListener(EVENT_MINGGU_EFEKTIF, onSync);
    };
  }, [sinkronDenganCp]);

  const daftarBulanSemester = semesterAktif === "1" ? BULAN_GANJIL : BULAN_GENAP;

  const pekanDitandai = useMemo(
    () =>
      daftarBulanSemester.flatMap((b) => {
        const totalPekan = kalender[b.key]?.mingguTotal ?? b.mingguTotal;
        return [1, 2, 3, 4, 5]
          .filter((w) => w <= totalPekan)
          .map((w) => ({
            key: `${b.key}-${w}`,
            bulan: b.nama,
            minggu: w,
            status: pekanStatus[`${b.key}-${w}`] ?? "kbm",
          }))
          .filter(
            (item) =>
              item.status !== "kbm" || Boolean(pekanKeterangan[item.key]?.trim())
          );
      }),
    [daftarBulanSemester, kalender, pekanStatus, pekanKeterangan]
  );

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

  const togglePekanWarna = (bulanKey: string, mingguKe: number, pakaiKuas = false) => {
    const k = `${bulanKey}-${mingguKe}`;
    setPekanStatus((prev) => {
      const current = prev[k] ?? "kbm";
      const nextStatus: StatusPekan = pakaiKuas
        ? current === kuasStatus
          ? "kbm"
          : kuasStatus
        : URUTAN_STATUS[(URUTAN_STATUS.indexOf(current) + 1) % URUTAN_STATUS.length];

      const nextMap = { ...prev, [k]: nextStatus };

      const bulanInfo = [...BULAN_GANJIL, ...BULAN_GENAP].find((b) => b.key === bulanKey);
      const totalMingguBulan = kalender[bulanKey]?.mingguTotal ?? bulanInfo?.mingguTotal ?? 4;
      let nonEfektif = 0;
      for (let w = 1; w <= totalMingguBulan; w++) {
        const st = nextMap[`${bulanKey}-${w}`] ?? "kbm";
        if (st !== "kbm") nonEfektif += 1;
      }

      setKalender((prevKal) => {
        const base = prevKal[bulanKey] ?? {
          mingguTotal: totalMingguBulan,
          mingguTidakEfektif: 0,
          keterangan: "",
        };
        return {
          ...prevKal,
          [bulanKey]: {
            ...base,
            mingguTidakEfektif: Math.min(base.mingguTotal, nonEfektif),
          },
        };
      });

      return nextMap;
    });
  };

  const ringkasanMinggu = useMemo(() => {
    let totalMinggu = 0;
    let totalTidakEfektif = 0;
    let totalEfektif = 0;

    daftarBulanSemester.forEach((b) => {
      const data = kalender[b.key] ?? {
        mingguTotal: b.mingguTotal,
        mingguTidakEfektif: b.mingguTidakEfektif,
        keterangan: b.keterangan,
      };
      const efektif = Math.max(0, data.mingguTotal - data.mingguTidakEfektif);
      totalMinggu += data.mingguTotal;
      totalTidakEfektif += data.mingguTidakEfektif;
      totalEfektif += efektif;
    });

    const jpPerMingguAman = Math.max(1, jpPerMinggu);
    return {
      totalMinggu,
      totalTidakEfektif,
      totalEfektif,
      totalJpDidapat: totalEfektif * jpPerMingguAman,
    };
  }, [daftarBulanSemester, kalender, jpPerMinggu]);

  const materiSemesterAktif = useMemo(
    () => semuaMateriJp.filter((m) => m.semester === semesterAktif),
    [semuaMateriJp, semesterAktif]
  );

  const totalJpMateri = useMemo(
    () => materiSemesterAktif.reduce((sum, item) => sum + (Number(item.jp) || 0), 0),
    [materiSemesterAktif]
  );

  const selisihJp = ringkasanMinggu.totalJpDidapat - totalJpMateri;

  const ubahAngkaKalender = (
    key: string,
    field: "mingguTotal" | "mingguTidakEfektif",
    nilai: number
  ) => {
    const aman = Math.max(0, Math.min(6, Number.isFinite(nilai) ? nilai : 0));
    setKalender((prev) => {
      const base = prev[key] ?? { mingguTotal: 4, mingguTidakEfektif: 0, keterangan: "" };
      return { ...prev, [key]: { ...base, [field]: aman } };
    });
  };

  const ubahKeteranganKalender = (key: string, keterangan: string) => {
    setKalender((prev) => {
      const base = prev[key] ?? { mingguTotal: 4, mingguTidakEfektif: 0, keterangan: "" };
      return { ...prev, [key]: { ...base, keterangan } };
    });
  };

  const tambahMateriSemester = () => {
    setSemuaMateriJp((prev) => [
      ...prev,
      {
        id: `mat-${semesterAktif}-${Date.now()}-${Math.random().toString(36).slice(2, 6)}`,
        materi: "",
        semester: semesterAktif,
        keterangan: "",
        jp: Math.max(1, jpPerMinggu),
      },
    ]);
  };

  const ubahMateriField = (
    id: string,
    field: "materi" | "keterangan" | "jp",
    value: string | number
  ) => {
    setSemuaMateriJp((prev) =>
      prev.map((item) => {
        if (item.id !== id) return item;
        if (field === "jp") {
          const aman = Math.max(0, Number.isFinite(Number(value)) ? Number(value) : 0);
          return { ...item, jp: aman };
        }
        return { ...item, [field]: String(value) };
      })
    );
  };

  const hapusMateriSemester = (id: string) => {
    setSemuaMateriJp((prev) => prev.filter((item) => item.id !== id));
  };

  const simpanMingguEfektif = () => {
    let existing: Record<string, unknown> = {};
    try {
      const raw = localStorage.getItem(STORAGE_ALOKASI_DOCX);
      if (raw) existing = JSON.parse(raw) as Record<string, unknown>;
    } catch {
      existing = {};
    }

    const payload: AlokasiDocxPayload & Record<string, unknown> = {
      ...existing,
      semesterAktif,
      jpPerMinggu: Math.max(1, jpPerMinggu),
      mingguEfektifSemester: ringkasanMinggu.totalEfektif,
      totalJpDidapatSemester: ringkasanMinggu.totalJpDidapat,
      totalJpSemester: totalJpMateri,
      kalenderSemester: kalender,
      pekanStatus,
      pekanKeterangan,
      warnaPekan,
      materiRows: semuaMateriJp,
      catatanSemester: catatanSemester.trim(),
      updatedAt: Date.now(),
    };

    localStorage.setItem(STORAGE_ALOKASI_DOCX, JSON.stringify(payload));
    localStorage.setItem(STORAGE_PEKAN_STATUS, JSON.stringify(pekanStatus));
    localStorage.setItem(STORAGE_PEKAN_KETERANGAN, JSON.stringify(pekanKeterangan));
    localStorage.setItem(STORAGE_PEKAN_WARNA, JSON.stringify(warnaPekan));

    try {
      const rawKur = localStorage.getItem(STORAGE_KURIKULUM);
      const kurLama = rawKur ? (JSON.parse(rawKur) as Record<string, unknown>) : {};
      const materiSinkron: MateriCpItem[] = semuaMateriJp
        .filter((m) => m.materi.trim().length > 0)
        .map((m) => ({
          id: m.id,
          materi: m.materi.trim(),
          semester: m.semester,
          keterangan: m.keterangan ?? "",
        }));
      localStorage.setItem(
        STORAGE_KURIKULUM,
        JSON.stringify({
          ...kurLama,
          semester: semesterAktif === "2" ? "Genap (2)" : "Ganjil (1)",
          materiList: materiSinkron,
          updatedAt: Date.now(),
        })
      );
      window.dispatchEvent(new CustomEvent(EVENT_KURIKULUM));
    } catch {
      // Abaikan error sinkron CP
    }

    window.dispatchEvent(new CustomEvent(EVENT_MINGGU_EFEKTIF, { detail: payload }));
    void simpanKalenderKeSupabase({
      tahunAjaran: infoCp.tahunAjaran || "2026/2027",
      mataPelajaran: infoCp.mataPelajaran || "Fisika",
      kelas: infoCp.kelas || "XI",
      semesterAktif,
      jpPerMinggu: Math.max(1, jpPerMinggu),
      catatanSemester: catatanSemester.trim(),
      kalenderSemester: kalender,
      pekanStatus,
      pekanKeterangan,
      warnaPekan,
      materiRows: semuaMateriJp,
    });
    setPesan(
      `Tersimpan: ${ringkasanMinggu.totalEfektif} minggu efektif (${ringkasanMinggu.totalJpDidapat} JP didapat), warna & keterangan pekan.`
    );
    setTimeout(() => setPesan(""), 3500);
  };

  const gabungKeteranganBulan = (bulanKey: string, keteranganBulan: string) => {
    const catatanPekan = [1, 2, 3, 4, 5]
      .map((w) => {
        const txt = (pekanKeterangan[`${bulanKey}-${w}`] || "").trim();
        return txt ? `M${w}: ${txt}` : "";
      })
      .filter(Boolean);
    return [keteranganBulan.trim(), ...catatanPekan].filter(Boolean).join(" | ");
  };

  const eksporExcelBerwarna = async () => {
    try {
      const ExcelJS = await import("exceljs");
      const wb = new ExcelJS.Workbook();
      const ws = wb.addWorksheet(
        semesterAktif === "1" ? "Semester 1" : "Semester 2"
      );

      ws.addRow([`PROGRAM SEMESTER — ${infoCp.mataPelajaran || "Fisika"}`]);
      ws.addRow([
        "Sekolah",
        infoCp.jenjang || "SMA/MA",
        "Kelas/Fase",
        `${infoCp.kelas || ""} / ${infoCp.fase || ""}`,
        "Semester",
        semesterAktif === "1" ? "Ganjil" : "Genap",
        "Tahun Pelajaran",
        infoCp.tahunAjaran || "2026/2027",
      ]);
      ws.addRow([]);

      const header = ["Bulan", "M1", "M2", "M3", "M4", "M5", "Efektif", "Keterangan"];
      const headerRow = ws.addRow(header);
      headerRow.font = { bold: true };

      daftarBulanSemester.forEach((b) => {
        const kal = kalender[b.key] ?? {
          mingguTotal: b.mingguTotal,
          mingguTidakEfektif: b.mingguTidakEfektif,
          keterangan: b.keterangan,
        };
        const efektif = Math.max(0, kal.mingguTotal - kal.mingguTidakEfektif);
        const rowValues: Array<string | number> = [b.nama];
        const statuses: StatusPekan[] = [];

        for (let w = 1; w <= 5; w++) {
          const st = pekanStatus[`${b.key}-${w}`] ?? "kbm";
          statuses.push(st);
          rowValues.push(w <= kal.mingguTotal ? (st === "kbm" ? "KBM" : st.toUpperCase()) : "-");
        }
        rowValues.push(efektif, gabungKeteranganBulan(b.key, kal.keterangan || ""));

        const row = ws.addRow(rowValues);
        for (let w = 1; w <= 5; w++) {
          const st = statuses[w - 1];
          const cell = row.getCell(w + 1);
          const hex = normalisasiHex(warnaPekan[st]).slice(1);
          const fg = warnaTeksKontras(hex).slice(1);
          cell.alignment = { horizontal: "center", vertical: "middle" };
          cell.fill = {
            type: "pattern",
            pattern: "solid",
            fgColor: { argb: `FF${hex}` },
          };
          cell.font = { color: { argb: `FF${fg}` }, bold: st !== "kbm" };
          cell.border = {
            top: { style: "thin" },
            left: { style: "thin" },
            bottom: { style: "thin" },
            right: { style: "thin" },
          };
        }
      });

      ws.addRow([]);
      ws.addRow(["KETERANGAN WARNA PEKAN:"]);
      (Object.keys(LABEL_PEKAN) as StatusPekan[]).forEach((st) => {
        const r = ws.addRow([LABEL_PEKAN[st], ""]);
        const hex = normalisasiHex(warnaPekan[st]).slice(1);
        const fg = warnaTeksKontras(hex).slice(1);
        r.getCell(1).fill = {
          type: "pattern",
          pattern: "solid",
          fgColor: { argb: `FF${hex}` },
        };
        r.getCell(1).font = { color: { argb: `FF${fg}` }, bold: true };
      });

      const buf = await wb.xlsx.writeBuffer();
      const blob = new Blob([buf], {
        type: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
      });
      const url = URL.createObjectURL(blob);
      const a = document.createElement("a");
      a.href = url;
      a.download = `PROGRAM_SEMESTER_${semesterAktif === "1" ? "GANJIL" : "GENAP"}.xlsx`;
      a.click();
      setTimeout(() => URL.revokeObjectURL(url), 2000);
    } catch {
      const lines = [
        ["Bulan", "M1", "M2", "M3", "M4", "M5", "Efektif", "Keterangan"].join(","),
        ...daftarBulanSemester.map((b) => {
          const kal = kalender[b.key] ?? {
            mingguTotal: b.mingguTotal,
            mingguTidakEfektif: b.mingguTidakEfektif,
            keterangan: b.keterangan,
          };
          const efektif = Math.max(0, kal.mingguTotal - kal.mingguTidakEfektif);
          const pekanCols = [1, 2, 3, 4, 5].map((w) =>
            w <= kal.mingguTotal ? (pekanStatus[`${b.key}-${w}`] ?? "kbm").toUpperCase() : "-"
          );
          const ketGabung = gabungKeteranganBulan(b.key, kal.keterangan || "");
          return [b.nama, ...pekanCols, efektif, `"${ketGabung.replace(/"/g, '""')}"`].join(
            ","
          );
        }),
      ];
      const blob = new Blob([lines.join("\n")], { type: "text/csv;charset=utf-8;" });
      const url = URL.createObjectURL(blob);
      const a = document.createElement("a");
      a.href = url;
      a.download = `PROGRAM_SEMESTER_${semesterAktif === "1" ? "GANJIL" : "GENAP"}.csv`;
      a.click();
      setTimeout(() => URL.revokeObjectURL(url), 2000);
      setPesan("Paket exceljs tidak terpasang; diunduh sebagai CSV (warna & keterangan tetap tersimpan).");
      setTimeout(() => setPesan(""), 4000);
    }
  };

  return (
    <div className="space-y-6">
      <div className="rounded-2xl border border-slate-200 bg-white p-6 shadow-sm space-y-6">
        <div className="flex flex-wrap items-center justify-between gap-3 border-b border-slate-100 pb-4">
          <div>
            <div className="flex items-center gap-2">
              <Calendar className="h-5 w-5 text-indigo-600" />
              <h3 className="text-lg font-bold text-slate-800">
                Minggu Efektif &amp; Pengaturan JP (1 Semester)
              </h3>
            </div>
            <p className="mt-0.5 text-xs text-slate-500">
              {infoCp.jenisKurikulum || "Kurikulum Merdeka"} · {infoCp.jenjang || "Jenjang"} ·{" "}
              {infoCp.mataPelajaran || "Mapel"} · {infoCp.fase || "Fase"} Kelas{" "}
              {infoCp.kelas || ""} · TP {infoCp.tahunAjaran || ""}
            </p>
          </div>

          <div className="flex flex-wrap items-center gap-2">
            {pesan && (
              <span className="inline-flex items-center gap-1.5 rounded-full bg-emerald-50 px-3 py-1.5 text-xs font-semibold text-emerald-700">
                <CheckCircle2 className="h-4 w-4 shrink-0" />
                {pesan}
              </span>
            )}
            <button
              type="button"
              onClick={eksporExcelBerwarna}
              className="inline-flex items-center gap-1.5 rounded-xl border border-emerald-200 bg-emerald-50 px-3.5 py-2 text-xs font-semibold text-emerald-800 hover:bg-emerald-100"
            >
              <FileSpreadsheet className="h-4 w-4" />
              <span>Ekspor .xlsx Warna</span>
            </button>
            <button
              type="button"
              onClick={sinkronDenganCp}
              className="inline-flex items-center gap-1.5 rounded-xl border border-slate-200 px-3.5 py-2 text-xs font-semibold text-slate-700 hover:bg-slate-50"
            >
              <RefreshCw className="h-4 w-4" />
              <span>Tarik Ulang dari CP</span>
            </button>
            <button
              type="button"
              onClick={simpanMingguEfektif}
              className="inline-flex items-center gap-1.5 rounded-xl bg-emerald-600 px-4 py-2 text-xs font-semibold text-white hover:bg-emerald-700"
            >
              <Save className="h-4 w-4" />
              <span>Simpan JP &amp; Minggu Efektif</span>
            </button>
          </div>
        </div>

        <div className="space-y-3 rounded-xl border border-indigo-100 bg-indigo-50/40 p-4">
          <div className="flex flex-wrap items-center justify-between gap-2">
            <div>
              <h4 className="text-sm font-bold text-slate-800">
                Peta Pekan Berwarna (Klik Kotak untuk Menandai Libur / Ujian / Rapor)
              </h4>
              <p className="text-xs text-slate-500">
                Pilih kuas lalu klik kotak pekan; klik kotak warna untuk mengganti warna bebas.
              </p>
            </div>
            <div className="flex flex-wrap items-center gap-1.5">
              {(Object.keys(LABEL_PEKAN) as StatusPekan[]).map((st) => {
                const bg = normalisasiHex(warnaPekan[st]);
                const fg = warnaTeksKontras(bg);
                return (
                  <div
                    key={st}
                    className={`inline-flex items-center gap-1.5 rounded-lg border border-slate-400 px-2 py-1 transition ${
                      kuasStatus === st ? "ring-2 ring-slate-900 ring-offset-1" : "opacity-90"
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

          <div className="grid grid-cols-1 gap-2.5 sm:grid-cols-2 lg:grid-cols-3">
            {daftarBulanSemester.map((b) => {
              const totalPekan = kalender[b.key]?.mingguTotal ?? b.mingguTotal;
              return (
                <div
                  key={b.key}
                  className="rounded-xl border border-slate-200 bg-white p-3 space-y-2"
                >
                  <div className="flex items-center justify-between">
                    <span className="text-xs font-bold text-slate-800">{b.nama}</span>
                    <span className="text-[11px] text-slate-400">{totalPekan} pekan</span>
                  </div>
                  <div className="grid grid-cols-5 gap-1.5">
                    {[1, 2, 3, 4, 5].map((w) => {
                      const aktif = w <= totalPekan;
                      const st = pekanStatus[`${b.key}-${w}`] ?? "kbm";
                      const ket = (pekanKeterangan[`${b.key}-${w}`] || "").trim();
                      const bg = normalisasiHex(warnaPekan[st]);
                      const fg = warnaTeksKontras(bg);
                      return (
                        <button
                          key={w}
                          type="button"
                          disabled={!aktif}
                          onClick={() => togglePekanWarna(b.key, w, true)}
                          title={
                            aktif
                              ? `Pekan ${w}: ${LABEL_PEKAN[st]}${ket ? ` — ${ket}` : ""} (klik ubah)`
                              : "Tidak ada pekan"
                          }
                          style={aktif ? { backgroundColor: bg, color: fg } : undefined}
                          className={`h-8 rounded-md border text-[11px] font-bold transition ${
                            aktif
                              ? "border-slate-400"
                              : "border-slate-100 bg-slate-50 text-slate-300 cursor-not-allowed"
                          }`}
                        >
                          M{w}
                        </button>
                      );
                    })}
                  </div>
                </div>
              );
            })}
          </div>

          {pekanDitandai.length > 0 && (
            <div className="mt-3 rounded-xl border border-slate-200 bg-white p-3 space-y-2">
              <div className="flex items-center justify-between">
                <span className="text-xs font-bold text-slate-800">
                  Keterangan Pekan yang Ditandai ({pekanDitandai.length})
                </span>
                <span className="text-[11px] text-slate-400">
                  Tersimpan otomatis saat klik Simpan
                </span>
              </div>
              <div className="grid grid-cols-1 gap-2 md:grid-cols-2">
                {pekanDitandai.map((item) => {
                  const bg = normalisasiHex(warnaPekan[item.status]);
                  const fg = warnaTeksKontras(bg);
                  return (
                    <div
                      key={item.key}
                      className="flex items-center gap-2 rounded-lg border border-slate-200 bg-slate-50/70 px-2.5 py-1.5"
                    >
                      <span
                        style={{ backgroundColor: bg, color: fg }}
                        className="shrink-0 rounded border border-slate-400 px-2 py-0.5 text-[11px] font-bold"
                      >
                        {item.bulan} M{item.minggu}
                      </span>
                      <input
                        type="text"
                        value={pekanKeterangan[item.key] ?? ""}
                        onChange={(e) =>
                          setPekanKeterangan((prev) => ({
                            ...prev,
                            [item.key]: e.target.value,
                          }))
                        }
                        placeholder={`Keterangan ${item.bulan} pekan ${item.minggu}...`}
                        className="w-full rounded border border-slate-200 bg-white px-2 py-1 text-xs focus:border-indigo-500 focus:outline-none"
                      />
                    </div>
                  );
                })}
              </div>
            </div>
          )}
        </div>

        <div className="grid grid-cols-1 gap-4 rounded-xl border border-slate-200 bg-slate-50/70 p-4 md:grid-cols-3">
          <div>
            <label className="mb-1 block text-xs font-bold text-slate-700">
              Semester Aktif
            </label>
            <select
              value={semesterAktif}
              onChange={(e) =>
                gantiSemesterAktif(e.target.value === "2" ? "2" : "1")
              }
              className="w-full rounded-xl border border-slate-200 bg-white px-3 py-2 text-sm focus:border-indigo-500 focus:outline-none"
            >
              <option value="1">Ganjil (1) — Juli s.d. Desember</option>
              <option value="2">Genap (2) — Januari s.d. Juni</option>
            </select>
          </div>

          <div>
            <label className="mb-1 block text-xs font-bold text-slate-700">
              JP per Minggu
            </label>
            <input
              type="number"
              min={1}
              max={40}
              value={jpPerMinggu}
              onChange={(e) => setJpPerMinggu(Math.max(1, Number(e.target.value) || 1))}
              className="w-full rounded-xl border border-slate-200 bg-white px-3 py-2 text-sm focus:border-indigo-500 focus:outline-none"
            />
          </div>

          <div>
            <label className="mb-1 block text-xs font-bold text-slate-700">
              Catatan Semester (Opsional)
            </label>
            <input
              type="text"
              value={catatanSemester}
              onChange={(e) => setCatatanSemester(e.target.value)}
              placeholder="Contoh: Libur PTS/PAS & kegiatan sekolah"
              className="w-full rounded-xl border border-slate-200 bg-white px-3 py-2 text-sm focus:border-indigo-500 focus:outline-none"
            />
          </div>
        </div>

        <div className="grid grid-cols-2 gap-3 lg:grid-cols-4">
          <div className="rounded-xl border border-slate-200 p-3.5">
            <p className="text-[11px] font-semibold text-slate-500">Minggu Efektif (1 Sem)</p>
            <p className="mt-1 text-xl font-bold text-indigo-700">
              {ringkasanMinggu.totalEfektif} Minggu
            </p>
            <p className="text-[11px] text-slate-400">
              Dari {ringkasanMinggu.totalMinggu} minggu ({ringkasanMinggu.totalTidakEfektif} tdk efektif)
            </p>
          </div>

          <div className="rounded-xl border border-indigo-200 bg-indigo-50/40 p-3.5">
            <p className="text-[11px] font-semibold text-indigo-700">Total JP Didapat (1 Sem)</p>
            <p className="mt-1 text-xl font-bold text-indigo-900">
              {ringkasanMinggu.totalJpDidapat} JP
            </p>
            <p className="text-[11px] text-indigo-600">
              {ringkasanMinggu.totalEfektif} minggu × {jpPerMinggu} JP/minggu
            </p>
          </div>

          <div className="rounded-xl border border-slate-200 p-3.5">
            <p className="text-[11px] font-semibold text-slate-500">Total JP Materi CP</p>
            <p className="mt-1 text-xl font-bold text-emerald-700">{totalJpMateri} JP</p>
            <p className="text-[11px] text-slate-400">
              {materiSemesterAktif.length} materi di semester ini
            </p>
          </div>

          <div className="rounded-xl border border-slate-200 p-3.5">
            <p className="text-[11px] font-semibold text-slate-500">Selisih JP</p>
            <p
              className={`mt-1 text-xl font-bold ${
                selisihJp >= 0 ? "text-slate-800" : "text-rose-600"
              }`}
            >
              {selisihJp >= 0 ? `+${selisihJp} JP` : `${selisihJp} JP`}
            </p>
            <p className="text-[11px] text-slate-400">
              {selisihJp >= 0 ? "Cukup / ada cadangan" : "Melebihi JP didapat"}
            </p>
          </div>
        </div>

        <div className="space-y-2.5">
          <h4 className="text-sm font-bold text-slate-800">
            1. Rincian Minggu Efektif Semester{" "}
            {semesterAktif === "1" ? "Ganjil (1)" : "Genap (2)"}
          </h4>
          <div className="overflow-x-auto rounded-xl border border-slate-200">
            <table className="w-full text-left text-sm">
              <thead className="bg-slate-50 text-xs font-bold text-slate-600">
                <tr>
                  <th className="px-4 py-2.5">Bulan</th>
                  <th className="px-4 py-2.5">Jumlah Minggu</th>
                  <th className="px-4 py-2.5">Tidak Efektif</th>
                  <th className="px-4 py-2.5">Minggu Efektif</th>
                  <th className="px-4 py-2.5">Keterangan</th>
                </tr>
              </thead>
              <tbody className="divide-y divide-slate-100">
                {daftarBulanSemester.map((b) => {
                  const data = kalender[b.key] ?? {
                    mingguTotal: b.mingguTotal,
                    mingguTidakEfektif: b.mingguTidakEfektif,
                    keterangan: b.keterangan,
                  };
                  const efektif = Math.max(0, data.mingguTotal - data.mingguTidakEfektif);
                  return (
                    <tr key={b.key}>
                      <td className="px-4 py-2.5 font-medium text-slate-800">{b.nama}</td>
                      <td className="px-4 py-2.5">
                        <input
                          type="number"
                          min={0}
                          max={6}
                          value={data.mingguTotal}
                          onChange={(e) =>
                            ubahAngkaKalender(b.key, "mingguTotal", Number(e.target.value))
                          }
                          className="w-20 rounded-lg border border-slate-200 px-2.5 py-1 text-sm"
                        />
                      </td>
                      <td className="px-4 py-2.5">
                        <input
                          type="number"
                          min={0}
                          max={6}
                          value={data.mingguTidakEfektif}
                          onChange={(e) =>
                            ubahAngkaKalender(
                              b.key,
                              "mingguTidakEfektif",
                              Number(e.target.value)
                            )
                          }
                          className="w-20 rounded-lg border border-slate-200 px-2.5 py-1 text-sm"
                        />
                      </td>
                      <td className="px-4 py-2.5 font-bold text-indigo-700">
                        {efektif} minggu
                      </td>
                      <td className="px-4 py-2.5">
                        <input
                          type="text"
                          value={data.keterangan}
                          onChange={(e) => ubahKeteranganKalender(b.key, e.target.value)}
                          placeholder="Ketik keterangan bulan..."
                          className="w-full min-w-[180px] rounded-lg border border-slate-200 px-2.5 py-1 text-sm focus:border-indigo-500 focus:outline-none"
                        />
                      </td>
                    </tr>
                  );
                })}
              </tbody>
              <tfoot className="border-t-2 border-slate-200 bg-slate-50 font-bold text-slate-900">
                <tr>
                  <td className="px-4 py-3">Total (1 Semester)</td>
                  <td className="px-4 py-3">{ringkasanMinggu.totalMinggu} minggu</td>
                  <td className="px-4 py-3 text-rose-700">
                    {ringkasanMinggu.totalTidakEfektif} minggu
                  </td>
                  <td className="px-4 py-3 text-indigo-700">
                    {ringkasanMinggu.totalEfektif} minggu
                  </td>
                  <td className="px-4 py-3 text-xs font-semibold text-emerald-700">
                    Total JP Didapat: {ringkasanMinggu.totalJpDidapat} JP
                  </td>
                </tr>
              </tfoot>
            </table>
          </div>
        </div>

        <div className="space-y-4 rounded-xl border border-slate-200 bg-slate-50/50 p-4">
          <div className="space-y-1.5">
            <h4 className="text-sm font-bold text-slate-800">2. Jumlah minggu efektif</h4>
            <div className="overflow-x-auto rounded-lg border border-slate-300 bg-white">
              <table className="w-full text-left text-sm">
                <tbody className="divide-y divide-slate-200">
                  <tr>
                    <td className="w-52 px-4 py-2 font-medium text-slate-700">
                      Jumlah minggu efektif
                    </td>
                    <td className="w-8 px-2 py-2 text-center font-bold text-slate-600">=</td>
                    <td className="px-4 py-2 text-slate-700">
                      Jumlah Minggu Total &minus; Jumlah Minggu Tidak Efektif
                    </td>
                  </tr>
                  <tr>
                    <td className="px-4 py-2 font-medium text-slate-700">
                      Jumlah minggu efektif
                    </td>
                    <td className="px-2 py-2 text-center font-bold text-slate-600">=</td>
                    <td className="px-4 py-2 font-bold text-indigo-700">
                      {ringkasanMinggu.totalMinggu} &minus; {ringkasanMinggu.totalTidakEfektif}{" "}
                      = {ringkasanMinggu.totalEfektif} Minggu
                    </td>
                  </tr>
                </tbody>
              </table>
            </div>
          </div>

          <div className="space-y-1.5">
            <h4 className="text-sm font-bold text-slate-800">3. Jumlah jam efektif</h4>
            <div className="overflow-x-auto rounded-lg border border-slate-300 bg-white">
              <table className="w-full text-left text-sm">
                <tbody className="divide-y divide-slate-200">
                  <tr>
                    <td className="w-52 px-4 py-2 font-medium text-slate-700">
                      Jumlah jam efektif
                    </td>
                    <td className="w-8 px-2 py-2 text-center font-bold text-slate-600">=</td>
                    <td className="px-4 py-2 text-slate-700">
                      Jumlah minggu efektif &times; Jumlah JP per minggu
                    </td>
                  </tr>
                  <tr>
                    <td className="px-4 py-2 font-medium text-slate-700">
                      Jumlah jam efektif
                    </td>
                    <td className="px-2 py-2 text-center font-bold text-slate-600">=</td>
                    <td className="px-4 py-2 font-bold text-emerald-700">
                      {ringkasanMinggu.totalEfektif} minggu &times; {jpPerMinggu} JP ={" "}
                      {ringkasanMinggu.totalJpDidapat} JP (Semester{" "}
                      {semesterAktif === "1" ? "Ganjil" : "Genap"})
                    </td>
                  </tr>
                </tbody>
              </table>
            </div>
          </div>
        </div>

        <div className="space-y-3 border-t border-slate-100 pt-5">
          <div className="flex flex-wrap items-center justify-between gap-2">
            <div>
              <h4 className="text-sm font-bold text-slate-800">
                Daftar Materi &amp; Pengaturan JP (Sinkron dengan CP)
              </h4>
              <p className="text-xs text-slate-500">
                Bisa tambah, edit, atau hapus materi langsung di sini maupun di menu CP.
              </p>
            </div>
            <div className="flex flex-wrap items-center gap-2">
              {selisihJp < 0 && (
                <span className="inline-flex items-center gap-1 rounded-full bg-rose-50 px-3 py-1 text-xs font-semibold text-rose-700">
                  <AlertTriangle className="h-3.5 w-3.5" />
                  Total JP materi melebihi JP didapat semester
                </span>
              )}
              <button
                type="button"
                onClick={tambahMateriSemester}
                className="inline-flex items-center gap-1.5 rounded-xl bg-indigo-600 px-3.5 py-2 text-xs font-semibold text-white hover:bg-indigo-700"
              >
                <Plus className="h-4 w-4" />
                <span>Tambah Materi</span>
              </button>
            </div>
          </div>

          {materiSemesterAktif.length === 0 ? (
            <div className="rounded-xl border border-dashed border-slate-300 p-6 text-center text-xs text-slate-500">
              Belum ada materi untuk semester{" "}
              {semesterAktif === "1" ? "Ganjil (1)" : "Genap (2)"}. Klik{" "}
              <strong>Tambah Materi</strong> di atas atau isi di menu <strong>CP</strong>.
            </div>
          ) : (
            <div className="space-y-2.5">
              {materiSemesterAktif.map((item, index) => {
                const estimasiMinggu =
                  jpPerMinggu > 0 ? (item.jp / jpPerMinggu).toFixed(1) : "0.0";
                return (
                  <div
                    key={item.id}
                    className="grid grid-cols-1 gap-2.5 rounded-xl border border-slate-200 bg-slate-50/60 p-3 md:grid-cols-12 md:items-center"
                  >
                    <div className="text-xs font-bold text-slate-500 md:col-span-1">
                      #{index + 1}
                    </div>
                    <div className="md:col-span-4">
                      <input
                        type="text"
                        value={item.materi}
                        onChange={(e) => ubahMateriField(item.id, "materi", e.target.value)}
                        placeholder="Nama materi / topik..."
                        className="w-full rounded-lg border border-slate-200 bg-white px-3 py-1.5 text-sm"
                      />
                    </div>
                    <div className="md:col-span-3">
                      <input
                        type="text"
                        value={item.keterangan ?? ""}
                        onChange={(e) =>
                          ubahMateriField(item.id, "keterangan", e.target.value)
                        }
                        placeholder="Catatan (opsional)"
                        className="w-full rounded-lg border border-slate-200 bg-white px-3 py-1.5 text-sm"
                      />
                    </div>
                    <div className="flex items-center gap-1.5 md:col-span-2">
                      <label className="text-xs font-semibold text-slate-600">JP:</label>
                      <input
                        type="number"
                        min={0}
                        max={200}
                        value={item.jp}
                        onChange={(e) => ubahMateriField(item.id, "jp", Number(e.target.value))}
                        className="w-20 rounded-lg border border-slate-200 bg-white px-2.5 py-1.5 text-sm font-semibold"
                      />
                    </div>
                    <div className="flex items-center justify-between gap-2 md:col-span-2 md:justify-end">
                      <span className="text-xs font-medium text-slate-500">
                        ≈ {estimasiMinggu} mgg
                      </span>
                      <button
                        type="button"
                        onClick={() => hapusMateriSemester(item.id)}
                        title="Hapus materi"
                        className="rounded-lg border border-rose-200 bg-white p-1.5 text-rose-600 hover:bg-rose-50"
                      >
                        <Trash2 className="h-4 w-4" />
                      </button>
                    </div>
                  </div>
                );
              })}
            </div>
          )}
        </div>
      </div>
    </div>
  );
}