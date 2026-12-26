"use client";

import { useState, useEffect, useCallback, useMemo } from "react";
import {
  Save,
  RefreshCw,
  Printer,
  FileText,
  Eye,
  Pencil,
  Plus,
  Trash2,
  CheckCircle2,
  CheckSquare,
  AlertCircle,
} from "lucide-react";
import {
  Document,
  Packer,
  Paragraph,
  Table,
  TableRow,
  TableCell,
  TextRun,
  ImageRun,
  WidthType,
  TableLayoutType,
  AlignmentType,
  BorderStyle,
  ShadingType,
  VerticalAlign,
  type ITableCellBorders,
} from "docx";
import {
  AJARPRO_KEYS,
  bacaAnalisisAi,
  bacaJsonAman,
  siarkanSync,
  type AnalisisAiData,
} from "../lib/ajarproStore";
import {
  consumeFreeQuota,
  getFreeQuotaRemaining,
  MONETAG_DOWNLOAD_URL,
  PRO_CHECKOUT_URL,
  QUOTA_EVENT,
} from "../lib/freeDownloadGate";

interface IdentitasSnapshot {
  namaSekolah?: string;
  yayasan?: string;
  akreditasi?: string;
  alamatSekolah?: string;
  alamat?: string;
  npsn?: string;
  npsnSekolah?: string;
  logoSekolah?: string;
  logo?: string;
  namaGuru?: string;
  nipGuru?: string;
  namaKepalaSekolah?: string;
  kepalaSekolah?: string;
  nipKepalaSekolah?: string;
  nipKepsek?: string;
  kotaTanggal?: string;
  tahunAjaran?: string;
}

interface KurikulumSnapshot {
  mataPelajaran?: string;
  kelas?: string;
  fase?: string;
  semester?: string;
  tahunAjaran?: string;
  jpPerMinggu?: number;
  materiList?: MateriMingguEfektifInput[];
}

interface MateriMingguEfektifInput {
  id?: string;
  nama?: string;
  materi?: string;
  judul?: string;
  topik?: string;
  kelas?: string;
  semester?: "1" | "2" | "Ganjil" | "Genap" | number;
  jp?: number;
  alokasiJp?: number;
  jumlahJp?: number;
  jumlahTp?: number;
  pertemuan?: number;
  perkiraanPertemuan?: number;
}

interface AlokasiDocxMingguSnapshot {
  semesterAktif?: "1" | "2";
  jpPerMinggu?: number;
  materiRows?: MateriMingguEfektifInput[];
}

interface IktpRow {
  id: string;
  kodeTp: string;
  semester: "1" | "2";
  materi: string;
  tp: string;
  jp: number;
  kriteria: string[];
  skorKetercapaian: string;
}

interface IktpGroup {
  key: string;
  no: number;
  semester: "1" | "2";
  materi: string;
  totalJp: number;
  totalPertemuan: number;
  totalTp: number;
  totalIndikator: number;
  bagian: {
    judul: string;
    items: IktpRow[];
  }[];
}

type AksiEksporIktp = "print" | "docx";

const STORAGE_IKTP = "ajarpro_iktp_rows_v1";
const STORAGE_PROTA = "ajarpro_prota_rows_v2";
const STORAGE_ALOKASI_DOCX = "ajarpro_alokasi_waktu_docx";
const EVENT_MINGGU_EFEKTIF = "ajarpro:minggu-efektif-updated";
const EVENT_KURIKULUM = "ajarpro:kurikulum-updated";
const LOCK_KEY = "ajarpro_iktp_locked";
const DOCX_MIME =
  "application/vnd.openxmlformats-officedocument.wordprocessingml.document";

const CONTENT_WIDTH_DXA = 10466;

const CELL_BORDERS: ITableCellBorders = {
  top: { style: BorderStyle.SINGLE, size: 4, color: "000000" },
  bottom: { style: BorderStyle.SINGLE, size: 4, color: "000000" },
  left: { style: BorderStyle.SINGLE, size: 4, color: "000000" },
  right: { style: BorderStyle.SINGLE, size: 4, color: "000000" },
};

const NO_BORDERS: ITableCellBorders = {
  top: { style: BorderStyle.NONE, size: 0, color: "FFFFFF" },
  bottom: { style: BorderStyle.NONE, size: 0, color: "FFFFFF" },
  left: { style: BorderStyle.NONE, size: 0, color: "FFFFFF" },
  right: { style: BorderStyle.NONE, size: 0, color: "FFFFFF" },
};

const TABLE_NO_BORDERS = {
  top: { style: BorderStyle.NONE, size: 0, color: "FFFFFF" },
  bottom: { style: BorderStyle.NONE, size: 0, color: "FFFFFF" },
  left: { style: BorderStyle.NONE, size: 0, color: "FFFFFF" },
  right: { style: BorderStyle.NONE, size: 0, color: "FFFFFF" },
  insideHorizontal: { style: BorderStyle.NONE, size: 0, color: "FFFFFF" },
  insideVertical: { style: BorderStyle.NONE, size: 0, color: "FFFFFF" },
};

const KOP_BORDERS: ITableCellBorders = {
  top: { style: BorderStyle.NONE, size: 0, color: "FFFFFF" },
  bottom: { style: BorderStyle.DOUBLE, size: 12, color: "000000" },
  left: { style: BorderStyle.NONE, size: 0, color: "FFFFFF" },
  right: { style: BorderStyle.NONE, size: 0, color: "FFFFFF" },
};

function normalisasiAlamat(raw?: string): string {
  const base = (raw || "Jl. Montong Gading-Perian, Montong Betok").trim();
  if (!base) return "Jl. Montong Gading-Perian, Montong Betok";
  const replaced = base
    .replace(/\bjl\.?\s*/gi, "Jl. ")
    .replace(/\bjalan\b/gi, "Jl.");
  return replaced.replace(
    /\b([a-z])([a-z]*)/g,
    (_, first: string, rest: string) => {
      const lower = `${first}${rest}`.toLowerCase();
      if (
        lower === "jl." ||
        lower === "npsn" ||
        lower === "rt" ||
        lower === "rw"
      ) {
        return lower === "jl." ? "Jl." : lower.toUpperCase();
      }
      return `${first.toUpperCase()}${rest}`;
    }
  );
}

function parseLogoBase64(
  logo?: string
): { data: Uint8Array; type: "png" | "jpg" } | null {
  if (!logo || typeof logo !== "string") return null;
  const match = logo.match(/^data:image\/(png|jpe?g);base64,(.+)$/i);
  if (!match) return null;
  try {
    const rawType = match[1].toLowerCase();
    const type: "png" | "jpg" = rawType === "png" ? "png" : "jpg";
    const binary = atob(match[2]);
    const bytes = new Uint8Array(binary.length);
    for (let i = 0; i < binary.length; i += 1) {
      bytes[i] = binary.charCodeAt(i);
    }
    return { data: bytes, type };
  } catch {
    return null;
  }
}

function bersihkanTeks(raw: unknown): string {
  if (typeof raw === "string") {
    return raw
      .replace(/\bkonsep\s+dkk\.?/gi, "")
      .replace(/\s*,?\s*dkk\.?$/i, "")
      .replace(/\s+/g, " ")
      .trim();
  }
  if (raw && typeof raw === "object") {
    const obj = raw as Record<string, unknown>;
    return bersihkanTeks(obj.teks ?? obj.tp ?? obj.materi ?? "");
  }
  return "";
}

function normalisasiSemester(
  raw: MateriMingguEfektifInput["semester"],
  fallback: "1" | "2"
): "1" | "2" {
  if (raw === 2 || raw === "2") return "2";
  if (raw === 1 || raw === "1") return "1";
  if (typeof raw === "string" && /genap/i.test(raw)) return "2";
  if (typeof raw === "string" && /ganjil/i.test(raw)) return "1";
  return fallback;
}

function buatIndikatorOperasional(tp: string, materi: string): string[] {
  const tpClean = bersihkanTeks(tp);
  const matClean = bersihkanTeks(materi);
  const inti = tpClean
    .replace(/^peserta didik mampu\s+/i, "")
    .replace(/\.$/, "");

  return [
    `Mengidentifikasi istilah, simbol, dan besaran fisis yang terkait dengan ${inti}.`,
    `Menjelaskan prinsip atau hukum dasar pada ${matClean} secara runtut dan tepat.`,
    `Menentukan variabel, satuan SI, serta batas/kondisi penerapan dalam konteks ${matClean}.`,
    `Menganalisis data, grafik, atau persamaan matematis untuk membuktikan ${inti}.`,
    `Menyelesaikan soal kontekstual dan menyajikan kesimpulan ilmiah secara logis.`,
  ];
}

function bangunIktpDariMingguEfektif(
  materiMingguEfektif: MateriMingguEfektifInput[],
  semesterDefault: "1" | "2",
  ana: AnalisisAiData | null
): IktpRow[] {
  const tpList = ana?.tpList || [];
  const rows: IktpRow[] = [];

  materiMingguEfektif.forEach((m, mIdx) => {
    const materi = bersihkanTeks(
      m.materi ?? m.nama ?? m.judul ?? m.topik ?? ""
    );
    if (!materi) return;

    const sem = normalisasiSemester(m.semester, semesterDefault);
    const totalJp = Math.max(
      1,
      Number(m.jp ?? m.alokasiJp ?? m.jumlahJp ?? 2) || 2
    );

    const matchedTp = tpList.filter((t) => {
      const tMat = bersihkanTeks(t.materi).toLowerCase();
      const mLow = materi.toLowerCase();
      return tMat && (tMat.includes(mLow) || mLow.includes(tMat));
    });

    const jumlahTpTarget = Math.max(
      1,
      matchedTp.length > 0 ? matchedTp.length : Number(m.jumlahTp) || 2
    );
    const jpPerTp = Math.max(1, Math.round(totalJp / jumlahTpTarget));

    if (matchedTp.length > 0) {
      matchedTp.forEach((t, tIdx) => {
        const tpTeks =
          bersihkanTeks(t.tp) ||
          `Peserta didik mampu memahami dan menerapkan ${materi}.`;
        const existing = Array.isArray(t.iktp)
          ? t.iktp.map((k) => bersihkanTeks(k)).filter(Boolean)
          : [];
        const kriteria =
          existing.length >= 4
            ? existing
            : [...existing, ...buatIndikatorOperasional(tpTeks, materi)].slice(
                0,
                5
              );
        const batas = Math.max(1, Math.ceil(kriteria.length * 0.75));
        const jpItem =
          tIdx === matchedTp.length - 1
            ? Math.max(1, totalJp - jpPerTp * (matchedTp.length - 1))
            : jpPerTp;

        rows.push({
          id: `iktp-me-${mIdx + 1}-${tIdx + 1}`,
          kodeTp: bersihkanTeks(t.kode) || `TP.${mIdx + 1}.${tIdx + 1}`,
          semester: sem,
          materi,
          tp: tpTeks,
          jp: jpItem,
          kriteria,
          skorKetercapaian: `Tuntas jika memenuhi ≥ ${batas}/${kriteria.length} indikator (75%)`,
        });
      });
    } else {
      const tahapan = [
        `Peserta didik mampu menjelaskan konsep dasar dan besaran pada ${materi}.`,
        `Peserta didik mampu menganalisis hubungan matematis serta menerapkan ${materi} dalam pemecahan masalah.`,
      ].slice(0, jumlahTpTarget);

      tahapan.forEach((tpTeks, tIdx) => {
        const kriteria = buatIndikatorOperasional(tpTeks, materi);
        const batas = Math.max(1, Math.ceil(kriteria.length * 0.75));
        const jpItem =
          tIdx === tahapan.length - 1
            ? Math.max(1, totalJp - jpPerTp * (tahapan.length - 1))
            : jpPerTp;

        rows.push({
          id: `iktp-me-${mIdx + 1}-${tIdx + 1}`,
          kodeTp: `TP.${mIdx + 1}.${tIdx + 1}`,
          semester: sem,
          materi,
          tp: tpTeks,
          jp: jpItem,
          kriteria,
          skorKetercapaian: `Tuntas jika memenuhi ≥ ${batas}/${kriteria.length} indikator (75%)`,
        });
      });
    }
  });

  return rows;
}

function bangunIktpDariAnalisis(ana: AnalisisAiData): IktpRow[] {
  return (ana.tpList || []).map((item, idx) => {
    const materi = bersihkanTeks(item.materi) || `Materi ${idx + 1}`;
    const tp = bersihkanTeks(item.tp) || "";
    const kriteriaRaw = Array.isArray(item.iktp)
      ? item.iktp.map((k) => bersihkanTeks(k)).filter(Boolean)
      : [];
    const kriteria =
      kriteriaRaw.length >= 4
        ? kriteriaRaw
        : [...kriteriaRaw, ...buatIndikatorOperasional(tp, materi)].slice(0, 5);
    const batas = Math.max(1, Math.ceil(kriteria.length * 0.75));
    return {
      id: `iktp-${idx + 1}`,
      kodeTp: bersihkanTeks(item.kode) || `TP.${idx + 1}`,
      semester: item.semester === "2" ? "2" : "1",
      materi,
      tp,
      jp: Math.max(2, Number(item.jp) || 2),
      kriteria,
      skorKetercapaian: `Tuntas jika memenuhi ≥ ${batas}/${kriteria.length} indikator (75%)`,
    };
  });
}

function kelompokkanIktpPerMateri(
  rows: IktpRow[],
  jpPerMinggu: number
): IktpGroup[] {
  const map = new Map<string, IktpRow[]>();
  rows.forEach((r) => {
    const materiClean = bersihkanTeks(r.materi) || "Materi Pokok";
    const key = `${r.semester}::${materiClean.toLowerCase()}`;
    const arr = map.get(key) || [];
    arr.push({ ...r, materi: materiClean });
    map.set(key, arr);
  });

  const groups: IktpGroup[] = [];
  let no = 1;
  map.forEach((items, key) => {
    const first = items[0];
    const totalJp = items.reduce((s, it) => s + (Number(it.jp) || 0), 0);
    const totalPertemuan = Math.max(
      1,
      Math.ceil(totalJp / Math.max(1, jpPerMinggu))
    );
    const totalIndikator = items.reduce(
      (s, it) => s + (it.kriteria?.length || 0),
      0
    );

    const bagian: IktpGroup["bagian"] = [];
    if (items.length <= 2) {
      bagian.push({ judul: "Bagian 1 — Pemahaman & Penerapan", items });
    } else if (items.length <= 4) {
      const mid = Math.ceil(items.length / 2);
      bagian.push(
        { judul: "Bagian 1 — Konsep & Dasar", items: items.slice(0, mid) },
        { judul: "Bagian 2 — Analisis & Aplikasi", items: items.slice(mid) }
      );
    } else {
      const cut1 = Math.max(1, Math.floor(items.length * 0.35));
      const cut2 = Math.max(cut1 + 1, Math.floor(items.length * 0.8));
      bagian.push(
        { judul: "Bagian 1 — Pemahaman Konsep", items: items.slice(0, cut1) },
        {
          judul: "Bagian 2 — Analisis & Perhitungan",
          items: items.slice(cut1, cut2),
        },
        { judul: "Bagian 3 — Penerapan & Penguatan", items: items.slice(cut2) }
      );
    }

    groups.push({
      key,
      no: no++,
      semester: first.semester,
      materi: first.materi,
      totalJp,
      totalPertemuan,
      totalTp: items.length,
      totalIndikator,
      bagian: bagian.filter((b) => b.items.length > 0),
    });
  });

  return groups;
}

function triggerDownload(blob: Blob, filename: string) {
  const url = URL.createObjectURL(blob);
  const a = document.createElement("a");
  a.href = url;
  a.download = filename;
  a.rel = "noopener noreferrer";
  document.body.appendChild(a);
  a.click();
  a.remove();
  setTimeout(() => URL.revokeObjectURL(url), 3000);
}

function makeCell(
  paragraphs: Paragraph[] | string,
  opts?: {
    bold?: boolean;
    align?: (typeof AlignmentType)[keyof typeof AlignmentType];
    fill?: string;
    columnSpan?: number;
    widthDxa?: number;
  }
) {
  const content =
    typeof paragraphs === "string"
      ? [
          new Paragraph({
            alignment: opts?.align ?? AlignmentType.LEFT,
            spacing: { before: 40, after: 40 },
            children: [
              new TextRun({
                text: paragraphs,
                bold: opts?.bold,
                font: "Times New Roman",
                size: 19,
              }),
            ],
          }),
        ]
      : paragraphs;

  return new TableCell({
    columnSpan: opts?.columnSpan,
    borders: CELL_BORDERS,
    verticalAlign: VerticalAlign.TOP,
    width: opts?.widthDxa
      ? { size: opts.widthDxa, type: WidthType.DXA }
      : undefined,
    shading: opts?.fill
      ? { type: ShadingType.CLEAR, color: "auto", fill: opts.fill }
      : undefined,
    children: content,
  });
}

export default function Iktp() {
  const [viewMode, setViewMode] = useState<"preview" | "edit">("preview");
  const [isExporting, setIsExporting] = useState(false);
  const [pesan, setPesan] = useState<string | null>(null);
  const [errorGate, setErrorGate] = useState<string | null>(null);
  const [kuotaHabis, setKuotaHabis] = useState(false);
  const [sisaKuota, setSisaKuota] = useState<number>(3);
  const [pendingAksi, setPendingAksi] = useState<AksiEksporIktp | null>(null);

  const [identitas, setIdentitas] = useState<IdentitasSnapshot>({});
  const [kurikulum, setKurikulum] = useState<KurikulumSnapshot>({});
  const [jpPerMinggu, setJpPerMinggu] = useState<number>(4);
  const [rows, setRows] = useState<IktpRow[]>([]);

  const bacaKuotaTersisa = useCallback((): number => {
    const sisa = getFreeQuotaRemaining();
    const habis = sisa <= 0;
    setSisaKuota(sisa);
    setKuotaHabis(habis);
    if (habis) {
      setPendingAksi(null);
    } else {
      setErrorGate(null);
    }
    return sisa;
  }, []);

  const pakaiSatuKuota = useCallback((): boolean => {
    if (!consumeFreeQuota()) {
      setSisaKuota(0);
      setKuotaHabis(true);
      setPendingAksi(null);
      setErrorGate(
        "Kuota uji coba FREE habis. Klaim bonus sponsor (+1) atau upgrade ke PRO."
      );
      return false;
    }
    bacaKuotaTersisa();
    return true;
  }, [bacaKuotaTersisa]);

  const bukaSponsor = useCallback((): boolean => {
    try {
      const popup = window.open(
        MONETAG_DOWNLOAD_URL,
        "_blank",
        "noopener,noreferrer"
      );
      if (!popup) {
        setErrorGate(
          "Tab sponsor diblokir browser. Izinkan pop-up lalu klik Buka Ulang Sponsor atau Upgrade ke PRO."
        );
        return false;
      }
      setErrorGate(null);
      return true;
    } catch {
      setErrorGate(
        "Tab sponsor diblokir browser. Izinkan pop-up lalu klik Buka Ulang Sponsor atau Upgrade ke PRO."
      );
      return false;
    }
  }, []);

  const mulaiAlurEkspor = (aksi: AksiEksporIktp) => {
    setErrorGate(null);
    const sisa = bacaKuotaTersisa();
    if (sisa <= 0) {
      setPendingAksi(null);
      setErrorGate(
        "Kuota uji coba FREE habis. Klaim bonus sponsor (+1) atau upgrade ke PRO."
      );
      return;
    }
    setPendingAksi(aksi);
    bukaSponsor();
  };

  const muatData = useCallback((forceSync = false) => {
    const id = bacaJsonAman<IdentitasSnapshot>(AJARPRO_KEYS.identitas, {});
    const kur = bacaJsonAman<KurikulumSnapshot>(AJARPRO_KEYS.kurikulum, {});
    const docx = bacaJsonAman<AlokasiDocxMingguSnapshot>(
      STORAGE_ALOKASI_DOCX,
      {}
    );
    const ana = bacaAnalisisAi();

    setIdentitas(id);
    setKurikulum(kur);

    const jpMgg = Math.max(
      1,
      Number(docx.jpPerMinggu ?? kur.jpPerMinggu ?? 4) || 4
    );
    setJpPerMinggu(jpMgg);

    const semDefault: "1" | "2" =
      docx.semesterAktif === "1" || docx.semesterAktif === "2"
        ? docx.semesterAktif
        : /genap/i.test(String(kur.semester || "")) || kur.semester === "2"
        ? "2"
        : "1";

    const protaFallback = bacaJsonAman<MateriMingguEfektifInput[]>(
      STORAGE_PROTA,
      []
    );
    const saved = bacaJsonAman<IktpRow[]>(STORAGE_IKTP, []);

    const rawMingguEfektif =
      Array.isArray(docx.materiRows) && docx.materiRows.length > 0
        ? docx.materiRows
        : Array.isArray(kur.materiList) && kur.materiList.length > 0
        ? kur.materiList
        : protaFallback;

    const isLocked = localStorage.getItem(LOCK_KEY) === "1";

    if (rawMingguEfektif.length > 0 && (forceSync || !isLocked)) {
      const mapped = bangunIktpDariMingguEfektif(
        rawMingguEfektif,
        semDefault,
        ana
      );
      setRows(mapped);
      setErrorGate(null);
      if (forceSync) {
        localStorage.removeItem(LOCK_KEY);
        setPesan(`IKTP disinkronkan (${mapped.length} TP).`);
        setTimeout(() => setPesan(null), 3000);
      }
      return;
    }

    if (saved.length > 0) {
      setRows(saved);
      setErrorGate(null);
      return;
    }

    if (rawMingguEfektif.length > 0) {
      setRows(bangunIktpDariMingguEfektif(rawMingguEfektif, semDefault, ana));
      setErrorGate(null);
      return;
    }

    const fromAna = ana ? bangunIktpDariAnalisis(ana) : [];
    setRows(fromAna);
    if (forceSync && fromAna.length === 0) {
      setPesan(
        "Belum ada materi tersimpan di Minggu Efektif/Analisis AI. Gunakan tombol Edit untuk menambah baris IKTP."
      );
      setTimeout(() => setPesan(null), 4000);
    }
  }, []);

  useEffect(() => {
    muatData(false);
    bacaKuotaTersisa();
    const onQuotaSync = () => bacaKuotaTersisa();
    const onSync = (ev: Event) => {
      const detail = (ev as CustomEvent<{ source?: string; sourceTab?: string }>)
        .detail;
      const src = detail?.source || detail?.sourceTab;
      if (src === "iktp") return;
      if (ev.type === "ajarpro:identitas-updated") {
        muatData(false);
        return;
      }
      if (
        ev.type === EVENT_MINGGU_EFEKTIF ||
        ev.type === EVENT_KURIKULUM ||
        src === "alokasi-waktu" ||
        src === "analisis-ai" ||
        src === "atp" ||
        src === "cp-tp"
      ) {
        localStorage.removeItem(LOCK_KEY);
        muatData(false);
      }
    };
    const onStorage = () => {
      muatData(false);
      bacaKuotaTersisa();
    };
    window.addEventListener("storage", onStorage);
    window.addEventListener(QUOTA_EVENT, onQuotaSync);
    window.addEventListener("ajarpro:sync", onSync);
    window.addEventListener("ajarpro:identitas-updated", onSync);
    window.addEventListener(EVENT_MINGGU_EFEKTIF, onSync);
    window.addEventListener(EVENT_KURIKULUM, onSync);
    return () => {
      window.removeEventListener("storage", onStorage);
      window.removeEventListener(QUOTA_EVENT, onQuotaSync);
      window.removeEventListener("ajarpro:sync", onSync);
      window.removeEventListener("ajarpro:identitas-updated", onSync);
      window.removeEventListener(EVENT_MINGGU_EFEKTIF, onSync);
      window.removeEventListener(EVENT_KURIKULUM, onSync);
    };
  }, [muatData, bacaKuotaTersisa]);

  const simpan = () => {
    const normalized = rows.map((r) => ({
      ...r,
      materi: bersihkanTeks(r.materi),
      tp: bersihkanTeks(r.tp),
      jp: Math.max(0, Number(r.jp) || 0),
      kriteria: (r.kriteria || []).map((k) => bersihkanTeks(k)).filter(Boolean),
    }));
    localStorage.setItem(STORAGE_IKTP, JSON.stringify(normalized));
    localStorage.setItem(LOCK_KEY, "1");
    setRows(normalized);
    siarkanSync("iktp");
    setPesan("Indikator Ketercapaian Tujuan Pembelajaran (IKTP) disimpan.");
    setTimeout(() => setPesan(null), 3000);
  };

  const groups = useMemo(
    () => kelompokkanIktpPerMateri(rows, jpPerMinggu),
    [rows, jpPerMinggu]
  );

  const rekap = useMemo(() => {
    const sem1 = rows.filter((r) => r.semester !== "2");
    const sem2 = rows.filter((r) => r.semester === "2");
    const sem1Indikator = sem1.reduce(
      (s, r) => s + (r.kriteria?.length || 0),
      0
    );
    const sem2Indikator = sem2.reduce(
      (s, r) => s + (r.kriteria?.length || 0),
      0
    );
    const totalJp = rows.reduce((s, r) => s + (Number(r.jp) || 0), 0);
    return {
      sem1Count: sem1.length,
      sem2Count: sem2.length,
      sem1Indikator,
      sem2Indikator,
      totalGroups: groups.length,
      totalCount: rows.length,
      totalIndikator: sem1Indikator + sem2Indikator,
      totalJp,
    };
  }, [rows, groups]);

  const namaSekolah = (
    identitas.namaSekolah || "SMA ISLAM PLUS MUSTHOFA KAMAL"
  ).toUpperCase();
  const yayasan = (
    identitas.yayasan || "YAYASAN PENDIDIKAN ISLAM MUSTHOFA KAMAL"
  ).toUpperCase();
  const akreditasi =
    identitas.akreditasi || 'TERAKREDITASI "A" — NOMOR: 036/BAN-PDM/SK/2023';
  const alamatSekolah = normalisasiAlamat(
    identitas.alamatSekolah || identitas.alamat
  );
  const npsn = identitas.npsn || identitas.npsnSekolah || "70014086";
  const logoSekolah = identitas.logoSekolah || identitas.logo || "";
  const mataPelajaran = kurikulum.mataPelajaran || "Fisika";
  const kelasFase = `${kurikulum.kelas || "XI"}/${(
    kurikulum.fase || "Fase F"
  ).replace(/^Fase\s+/i, "")}`;
  const tahunAjaran =
    identitas.tahunAjaran || kurikulum.tahunAjaran || "2026/2027";
  const kotaTanggal = identitas.kotaTanggal || "Montong Baik, 13 Juli 2026";
  const namaGuru = identitas.namaGuru || "M. Riadi, S.Pd., Gr";
  const nipGuru = identitas.nipGuru || "-";
  const namaKepsek =
    identitas.namaKepalaSekolah ||
    identitas.kepalaSekolah ||
    "M. Irwan, S.Pd., M.Pd., Gr";
  const nipKepsek = identitas.nipKepalaSekolah || identitas.nipKepsek || "-";

  const downloadWord = async () => {
    if (isExporting) return;
    if (!pakaiSatuKuota()) return;
    setIsExporting(true);
    try {
      const parsedLogo = parseLogoBase64(logoSekolah);

      const kopTable = new Table({
        width: { size: CONTENT_WIDTH_DXA, type: WidthType.DXA },
        layout: TableLayoutType.FIXED,
        columnWidths: [1674, 8792],
        borders: {
          top: { style: BorderStyle.NONE, size: 0, color: "FFFFFF" },
          bottom: { style: BorderStyle.DOUBLE, size: 12, color: "000000" },
          left: { style: BorderStyle.NONE, size: 0, color: "FFFFFF" },
          right: { style: BorderStyle.NONE, size: 0, color: "FFFFFF" },
          insideHorizontal: { style: BorderStyle.NONE, size: 0, color: "FFFFFF" },
          insideVertical: { style: BorderStyle.NONE, size: 0, color: "FFFFFF" },
        },
        rows: [
          new TableRow({
            cantSplit: true,
            children: [
              new TableCell({
                width: { size: 1674, type: WidthType.DXA },
                borders: KOP_BORDERS,
                verticalAlign: VerticalAlign.CENTER,
                children: [
                  new Paragraph({
                    alignment: AlignmentType.CENTER,
                    children: parsedLogo
                      ? [
                          new ImageRun({
                            data: parsedLogo.data,
                            type: parsedLogo.type,
                            transformation: { width: 72, height: 72 },
                          }),
                        ]
                      : [
                          new TextRun({
                            text: "[LOGO]",
                            bold: true,
                            font: "Times New Roman",
                            size: 18,
                          }),
                        ],
                  }),
                ],
              }),
              new TableCell({
                width: { size: 8792, type: WidthType.DXA },
                borders: KOP_BORDERS,
                verticalAlign: VerticalAlign.CENTER,
                children: [
                  new Paragraph({
                    alignment: AlignmentType.CENTER,
                    spacing: { after: 20 },
                    children: [
                      new TextRun({
                        text: yayasan,
                        bold: true,
                        font: "Times New Roman",
                        size: 20,
                      }),
                    ],
                  }),
                  new Paragraph({
                    alignment: AlignmentType.CENTER,
                    spacing: { after: 20 },
                    children: [
                      new TextRun({
                        text: namaSekolah,
                        bold: true,
                        font: "Times New Roman",
                        size: 28,
                      }),
                    ],
                  }),
                  new Paragraph({
                    alignment: AlignmentType.CENTER,
                    spacing: { after: 20 },
                    children: [
                      new TextRun({
                        text: `NPSN: ${npsn} | ${akreditasi}`,
                        font: "Times New Roman",
                        size: 18,
                      }),
                    ],
                  }),
                  new Paragraph({
                    alignment: AlignmentType.CENTER,
                    spacing: { after: 80 },
                    children: [
                      new TextRun({
                        text: alamatSekolah,
                        font: "Times New Roman",
                        size: 18,
                      }),
                    ],
                  }),
                ],
              }),
            ],
          }),
        ],
      });

      const colWidths = [520, 2580, 1180, 4446, 1740];

      const table = new Table({
        width: { size: CONTENT_WIDTH_DXA, type: WidthType.DXA },
        layout: TableLayoutType.FIXED,
        columnWidths: colWidths,
        rows: [
          new TableRow({
            tableHeader: true,
            cantSplit: true,
            children: [
              makeCell("NO", {
                bold: true,
                align: AlignmentType.CENTER,
                fill: "E8EEF5",
                widthDxa: colWidths[0],
              }),
              makeCell("MATERI & TP (BERBAGIAN)", {
                bold: true,
                align: AlignmentType.CENTER,
                fill: "E8EEF5",
                widthDxa: colWidths[1],
              }),
              makeCell("JP", {
                bold: true,
                align: AlignmentType.CENTER,
                fill: "E8EEF5",
                widthDxa: colWidths[2],
              }),
              makeCell("INDIKATOR KETERCAPAIAN (IKTP)", {
                bold: true,
                align: AlignmentType.CENTER,
                fill: "E8EEF5",
                widthDxa: colWidths[3],
              }),
              makeCell("KETERANGAN", {
                bold: true,
                align: AlignmentType.CENTER,
                fill: "E8EEF5",
                widthDxa: colWidths[4],
              }),
            ],
          }),
          ...groups.map((g) => {
            const tpParagraphs: Paragraph[] = [
              new Paragraph({
                spacing: { before: 20, after: 20 },
                children: [
                  new TextRun({
                    text: `${g.materi} (Sem ${g.semester})`,
                    bold: true,
                    font: "Times New Roman",
                    size: 19,
                  }),
                ],
              }),
            ];
            const indParagraphs: Paragraph[] = [];

            g.bagian.forEach((bag) => {
              tpParagraphs.push(
                new Paragraph({
                  spacing: { before: 50, after: 15 },
                  children: [
                    new TextRun({
                      text: bag.judul,
                      bold: true,
                      font: "Times New Roman",
                      size: 18,
                    }),
                  ],
                })
              );
              indParagraphs.push(
                new Paragraph({
                  spacing: { before: 50, after: 15 },
                  children: [
                    new TextRun({
                      text: bag.judul,
                      bold: true,
                      font: "Times New Roman",
                      size: 18,
                    }),
                  ],
                })
              );

              bag.items.forEach((it) => {
                tpParagraphs.push(
                  new Paragraph({
                    spacing: { before: 15, after: 20 },
                    indent: { left: 140 },
                    children: [
                      new TextRun({
                        text: `${it.kodeTp} (${it.jp} JP): `,
                        bold: true,
                        font: "Times New Roman",
                        size: 18,
                      }),
                      new TextRun({
                        text: it.tp,
                        font: "Times New Roman",
                        size: 18,
                      }),
                    ],
                  })
                );

                indParagraphs.push(
                  new Paragraph({
                    spacing: { before: 25, after: 10 },
                    indent: { left: 120 },
                    children: [
                      new TextRun({
                        text: `[${it.kodeTp}]`,
                        bold: true,
                        font: "Times New Roman",
                        size: 17,
                      }),
                    ],
                  })
                );
                (it.kriteria || []).forEach((k, idx) => {
                  indParagraphs.push(
                    new Paragraph({
                      spacing: { before: 10, after: 15 },
                      indent: { left: 260 },
                      children: [
                        new TextRun({
                          text: `${idx + 1}. ${k}`,
                          font: "Times New Roman",
                          size: 17,
                        }),
                      ],
                    })
                  );
                });
              });
            });

            const minTuntas = Math.max(1, Math.ceil(g.totalIndikator * 0.75));

            return new TableRow({
              cantSplit: true,
              children: [
                makeCell(String(g.no), {
                  align: AlignmentType.CENTER,
                  widthDxa: colWidths[0],
                }),
                makeCell(tpParagraphs, { widthDxa: colWidths[1] }),
                makeCell(
                  [
                    new Paragraph({
                      alignment: AlignmentType.CENTER,
                      spacing: { before: 20, after: 10 },
                      children: [
                        new TextRun({
                          text: `${g.totalJp} JP`,
                          bold: true,
                          font: "Times New Roman",
                          size: 19,
                        }),
                      ],
                    }),
                    new Paragraph({
                      alignment: AlignmentType.CENTER,
                      spacing: { before: 0, after: 20 },
                      children: [
                        new TextRun({
                          text: `(${g.totalPertemuan}x)`,
                          font: "Times New Roman",
                          size: 17,
                        }),
                      ],
                    }),
                  ],
                  { widthDxa: colWidths[2] }
                ),
                makeCell(indParagraphs, { widthDxa: colWidths[3] }),
                makeCell(
                  [
                    new Paragraph({
                      spacing: { before: 20, after: 30 },
                      children: [
                        new TextRun({
                          text: `Tuntas jika memenuhi ≥ ${minTuntas} dari ${g.totalIndikator} indikator (75%).`,
                          font: "Times New Roman",
                          size: 18,
                        }),
                      ],
                    }),
                  ],
                  { widthDxa: colWidths[4] }
                ),
              ],
            });
          }),
          new TableRow({
            cantSplit: true,
            children: [
              makeCell(
                `TOTAL (${rekap.totalGroups} MATERI · ${rekap.totalIndikator} INDIKATOR)`,
                {
                  bold: true,
                  align: AlignmentType.RIGHT,
                  fill: "E2E8F0",
                  columnSpan: 2,
                }
              ),
              makeCell(`${rekap.totalJp} JP`, {
                bold: true,
                align: AlignmentType.CENTER,
                fill: "E2E8F0",
                widthDxa: colWidths[2],
              }),
              makeCell("", { fill: "E2E8F0", columnSpan: 2 }),
            ],
          }),
        ],
      });

      const legendaTable = new Table({
        width: { size: CONTENT_WIDTH_DXA, type: WidthType.DXA },
        layout: TableLayoutType.FIXED,
        columnWidths: [2000, 2600, 5866],
        rows: [
          new TableRow({
            cantSplit: true,
            children: [
              makeCell("RENTANG", {
                bold: true,
                fill: "E8EEF5",
                widthDxa: 2000,
              }),
              makeCell("KRITERIA", {
                bold: true,
                fill: "E8EEF5",
                widthDxa: 2600,
              }),
              makeCell("TINDAK LANJUT", {
                bold: true,
                fill: "E8EEF5",
                widthDxa: 5866,
              }),
            ],
          }),
          ...[
            [
              "0% - 40%",
              "Belum Mencapai Tujuan",
              "Intervensi penuh dan remedial di seluruh bagian.",
            ],
            [
              "41% - 65%",
              "Belum Mencapai Tujuan",
              "Remedial atau perbaikan pada indikator yang belum dikuasai.",
            ],
            [
              "66% - 85%",
              "Sudah Mencapai Tujuan",
              "Tuntas dan dapat melanjutkan ke TP berikutnya.",
            ],
            [
              "86% - 100%",
              "Sudah Mencapai Tujuan",
              "Tuntas dan diberikan pengayaan/tantangan lanjutan.",
            ],
          ].map(
            ([r, k, t]) =>
              new TableRow({
                cantSplit: true,
                children: [
                  makeCell(r, { bold: true, widthDxa: 2000 }),
                  makeCell(k, { widthDxa: 2600 }),
                  makeCell(t, { widthDxa: 5866 }),
                ],
              })
          ),
        ],
      });

      const ttdTable = new Table({
        width: { size: CONTENT_WIDTH_DXA, type: WidthType.DXA },
        layout: TableLayoutType.FIXED,
        columnWidths: [5233, 5233],
        borders: TABLE_NO_BORDERS,
        rows: [
          new TableRow({
            cantSplit: true,
            children: [
              new TableCell({
                width: { size: 5233, type: WidthType.DXA },
                borders: NO_BORDERS,
                margins: { top: 260, bottom: 40, left: 120, right: 120 },
                children: [
                  new Paragraph({
                    alignment: AlignmentType.CENTER,
                    children: [
                      new TextRun({
                        text: "Mengetahui,",
                        font: "Times New Roman",
                        size: 21,
                      }),
                    ],
                  }),
                  new Paragraph({
                    alignment: AlignmentType.CENTER,
                    children: [
                      new TextRun({
                        text: "Kepala Sekolah",
                        bold: true,
                        font: "Times New Roman",
                        size: 21,
                      }),
                    ],
                  }),
                  new Paragraph({
                    alignment: AlignmentType.CENTER,
                    spacing: { before: 640 },
                    children: [
                      new TextRun({
                        text: namaKepsek,
                        bold: true,
                        underline: {},
                        font: "Times New Roman",
                        size: 21,
                      }),
                    ],
                  }),
                  new Paragraph({
                    alignment: AlignmentType.CENTER,
                    spacing: { before: 20 },
                    children: [
                      new TextRun({
                        text: `NIP. ${nipKepsek}`,
                        font: "Times New Roman",
                        size: 20,
                      }),
                    ],
                  }),
                ],
              }),
              new TableCell({
                width: { size: 5233, type: WidthType.DXA },
                borders: NO_BORDERS,
                margins: { top: 260, bottom: 40, left: 120, right: 120 },
                children: [
                  new Paragraph({
                    alignment: AlignmentType.CENTER,
                    children: [
                      new TextRun({
                        text: kotaTanggal,
                        font: "Times New Roman",
                        size: 21,
                      }),
                    ],
                  }),
                  new Paragraph({
                    alignment: AlignmentType.CENTER,
                    children: [
                      new TextRun({
                        text: "Guru Mata Pelajaran",
                        bold: true,
                        font: "Times New Roman",
                        size: 21,
                      }),
                    ],
                  }),
                  new Paragraph({
                    alignment: AlignmentType.CENTER,
                    spacing: { before: 640 },
                    children: [
                      new TextRun({
                        text: namaGuru,
                        bold: true,
                        underline: {},
                        font: "Times New Roman",
                        size: 21,
                      }),
                    ],
                  }),
                  new Paragraph({
                    alignment: AlignmentType.CENTER,
                    spacing: { before: 20 },
                    children: [
                      new TextRun({
                        text: `NIP. ${nipGuru}`,
                        font: "Times New Roman",
                        size: 20,
                      }),
                    ],
                  }),
                ],
              }),
            ],
          }),
        ],
      });

      const doc = new Document({
        sections: [
          {
            properties: {
              page: {
                size: { width: 11906, height: 16838 },
                margin: { top: 720, right: 720, bottom: 720, left: 720 },
              },
            },
            children: [
              new Paragraph({
                alignment: AlignmentType.CENTER,
                spacing: { after: 80 },
                children: [
                  new TextRun({
                    text:
                      sisaKuota > 0
                        ? "AJARPRO AI FREE — WATERMARK AKTIF (UPGRADE KE PRO UNTUK MENGHAPUS)"
                        : "AJARPRO AI FREE — KUOTA UJI COBA HABIS (UPGRADE KE PRO)",
                    bold: true,
                    color: "B45309",
                    font: "Times New Roman",
                    size: 16,
                  }),
                ],
              }),
              kopTable,
              new Paragraph({
                alignment: AlignmentType.CENTER,
                spacing: { before: 200, after: 120 },
                children: [
                  new TextRun({
                    text: "INDIKATOR KETERCAPAIAN TUJUAN PEMBELAJARAN (IKTP)",
                    bold: true,
                    font: "Times New Roman",
                    size: 24,
                  }),
                ],
              }),
              new Paragraph({
                spacing: { after: 120 },
                children: [
                  new TextRun({
                    text: `Mata Pelajaran: ${mataPelajaran} | Kelas/Fase: ${kelasFase} | Tahun Pelajaran: ${tahunAjaran} | Total: ${rekap.totalGroups} Materi · ${rekap.totalJp} JP · ${rekap.totalIndikator} Indikator`,
                    font: "Times New Roman",
                    size: 20,
                  }),
                ],
              }),
              table,
              new Paragraph({
                spacing: { before: 180, after: 60 },
                children: [
                  new TextRun({
                    text: "Keterangan Interval Ketercapaian",
                    bold: true,
                    font: "Times New Roman",
                    size: 21,
                  }),
                ],
              }),
              legendaTable,
              new Paragraph({ spacing: { before: 240, after: 0 } }),
              ttdTable,
            ],
          },
        ],
      });

      const blob = await Packer.toBlob(doc);
      triggerDownload(
        new Blob([blob], { type: DOCX_MIME }),
        `IKTP_${mataPelajaran.replace(/\s+/g, "_")}_${tahunAjaran.replace(
          "/",
          "-"
        )}_FREE.docx`
      );
      setPesan("File IKTP (.docx) edisi FREE berhasil diunduh.");
      setTimeout(() => setPesan(null), 3000);
    } finally {
      setIsExporting(false);
    }
  };

  const lanjutkanPendingAksi = async () => {
    if (!pendingAksi) return;
    if (bacaKuotaTersisa() <= 0) {
      setErrorGate(
        "Kuota uji coba FREE habis. Klaim bonus sponsor (+1) atau upgrade ke PRO."
      );
      return;
    }
    const aksi = pendingAksi;
    setPendingAksi(null);
    if (aksi === "docx") {
      await downloadWord();
      return;
    }
    if (!pakaiSatuKuota()) return;
    window.print();
  };

  return (
    <div className="space-y-4">
      <div className="flex flex-wrap items-center justify-between gap-3 print:hidden">
        <div className="inline-flex flex-wrap items-center gap-1.5 rounded-2xl border border-slate-200 bg-white p-1.5 shadow-sm">
          <button
            type="button"
            onClick={() => setViewMode("preview")}
            className={`inline-flex items-center gap-1.5 rounded-xl px-3.5 py-2 text-xs font-bold ${
              viewMode === "preview"
                ? "bg-slate-900 text-white"
                : "text-slate-700 hover:bg-slate-100"
            }`}
          >
            <Eye className="h-3.5 w-3.5" />
            <span>Pratinjau</span>
          </button>
          <button
            type="button"
            onClick={() => setViewMode("edit")}
            className={`inline-flex items-center gap-1.5 rounded-xl px-3.5 py-2 text-xs font-bold ${
              viewMode === "edit"
                ? "bg-indigo-600 text-white"
                : "text-slate-700 hover:bg-slate-100"
            }`}
          >
            <Pencil className="h-3.5 w-3.5" />
            <span>Edit</span>
          </button>
          <button
            type="button"
            onClick={() => muatData(true)}
            className="inline-flex items-center gap-1.5 rounded-xl px-3.5 py-2 text-xs font-bold text-slate-700 hover:bg-slate-100"
          >
            <RefreshCw className="h-3.5 w-3.5" />
            <span>Sinkron Minggu Efektif</span>
          </button>
          <button
            type="button"
            disabled={kuotaHabis}
            onClick={() => mulaiAlurEkspor("print")}
            className="inline-flex items-center gap-1.5 rounded-xl px-3.5 py-2 text-xs font-bold text-slate-700 hover:bg-slate-100 disabled:opacity-50"
          >
            <Printer className="h-3.5 w-3.5" />
            <span>{kuotaHabis ? "Cetak (PRO)" : "Cetak / PDF"}</span>
          </button>
          <button
            type="button"
            disabled={isExporting || kuotaHabis}
            onClick={() => mulaiAlurEkspor("docx")}
            className="inline-flex items-center gap-1.5 rounded-xl bg-indigo-600 px-3.5 py-2 text-xs font-bold text-white hover:bg-indigo-700 disabled:opacity-60"
          >
            <FileText className="h-3.5 w-3.5" />
            <span>{kuotaHabis ? "Word (PRO)" : "Word (.docx)"}</span>
          </button>
          <button
            type="button"
            onClick={simpan}
            className="inline-flex items-center gap-1.5 rounded-xl bg-emerald-600 px-4 py-2 text-xs font-bold text-white hover:bg-emerald-700"
          >
            <Save className="h-3.5 w-3.5" />
            <span>Simpan</span>
          </button>
        </div>

        <div className="inline-flex items-center gap-1.5 rounded-xl border border-slate-200 bg-white px-3.5 py-2 text-xs font-bold text-slate-700 shadow-sm">
          <CheckSquare className="h-4 w-4 text-indigo-600" />
          <span>
            {rekap.totalGroups} Materi &middot; {rekap.totalJp} JP &middot;{" "}
            {rekap.totalIndikator} Indikator
          </span>
        </div>
      </div>

      {pendingAksi && !kuotaHabis && (
        <div className="flex flex-wrap items-center justify-between gap-3 rounded-xl border border-indigo-200 bg-indigo-50 px-4 py-3 text-xs text-indigo-950 print:hidden">
          <div>
            <strong>Tab sponsor dibuka.</strong> Lanjutkan{" "}
            <strong>
              {pendingAksi === "docx" ? "Unduh Word (.docx)" : "Cetak / PDF"}
            </strong>{" "}
            (memakai 1 kuota FREE).
          </div>
          <div className="flex flex-wrap items-center gap-2">
            <button
              type="button"
              onClick={bukaSponsor}
              className="rounded-lg border border-indigo-300 bg-white px-3 py-1.5 font-semibold text-indigo-700"
            >
              Buka Ulang Sponsor
            </button>
            <a
              href={PRO_CHECKOUT_URL}
              target="_blank"
              rel="noopener noreferrer"
              className="rounded-lg border border-slate-300 bg-white px-3 py-1.5 font-semibold text-slate-800"
            >
              Upgrade ke PRO
            </a>
            <button
              type="button"
              onClick={lanjutkanPendingAksi}
              className="rounded-lg bg-indigo-600 px-3 py-1.5 font-semibold text-white hover:bg-indigo-700"
            >
              Lanjutkan {pendingAksi === "docx" ? "Unduh" : "Cetak"}
            </button>
          </div>
        </div>
      )}

      {kuotaHabis && (
        <div className="flex flex-wrap items-center justify-between gap-2 rounded-xl border border-amber-300 bg-amber-50 px-4 py-3 text-xs font-medium text-amber-950 print:hidden">
          <span>
            Kuota uji coba FREE habis. Klaim bonus sponsor (+1) atau upgrade ke
            PRO untuk ekspor tanpa batas &amp; tanpa watermark.
          </span>
          <a
            href={PRO_CHECKOUT_URL}
            target="_blank"
            rel="noopener noreferrer"
            className="rounded-lg bg-slate-900 px-3 py-1.5 font-semibold text-white"
          >
            Upgrade ke PRO
          </a>
        </div>
      )}

      {errorGate && (
        <div className="flex items-center gap-2 rounded-xl border border-rose-200 bg-rose-50 px-4 py-2.5 text-xs font-semibold text-rose-800 print:hidden">
          <AlertCircle className="h-4 w-4 shrink-0" />
          <span>{errorGate}</span>
        </div>
      )}

      <div className="grid grid-cols-1 gap-3 md:grid-cols-3 print:hidden">
        <div className="rounded-2xl border border-slate-200 bg-white px-5 py-4 shadow-sm">
          <div className="text-[11px] font-bold uppercase tracking-wider text-slate-500">
            Materi Minggu Efektif
          </div>
          <div className="mt-1 text-base font-extrabold text-slate-900">
            {rekap.totalGroups} Materi &middot; {rekap.totalJp} JP
          </div>
        </div>
        <div className="rounded-2xl border border-slate-200 bg-white px-5 py-4 shadow-sm">
          <div className="text-[11px] font-bold uppercase tracking-wider text-slate-500">
            Cakupan TP
          </div>
          <div className="mt-1 text-base font-extrabold text-slate-900">
            Sem 1: {rekap.sem1Count} TP &middot; Sem 2: {rekap.sem2Count} TP
          </div>
        </div>
        <div className="rounded-2xl border border-indigo-200 bg-white px-5 py-4 shadow-sm">
          <div className="text-[11px] font-bold uppercase tracking-wider text-indigo-600">
            Total Indikator
          </div>
          <div className="mt-1 text-base font-extrabold text-slate-900">
            {rekap.totalIndikator} Indikator Operasional
          </div>
        </div>
      </div>

      {pesan && (
        <div className="flex items-center gap-2 rounded-xl border border-emerald-200 bg-emerald-50 px-4 py-2.5 text-xs font-semibold text-emerald-800 print:hidden">
          <CheckCircle2 className="h-4 w-4 shrink-0" />
          <span>{pesan}</span>
        </div>
      )}

      <div className="rounded-2xl border border-slate-200 bg-slate-100/70 p-4 md:p-8 print:bg-white print:p-0 print:border-0">
        <div
          className="mx-auto max-w-[960px] bg-white px-8 py-10 shadow-md border border-slate-200 print:shadow-none print:border-0"
          style={{ fontFamily: '"Times New Roman", Times, serif' }}
        >
          <div className="mb-3 rounded border border-amber-300 bg-amber-50 px-3 py-1 text-center text-[11px] font-bold text-amber-800">
            AJARPRO AI FREE — Watermark Aktif
          </div>
          <div className="flex items-center gap-5 pb-3 border-b-4 border-double border-slate-900">
            {logoSekolah ? (
              <img
                src={logoSekolah}
                alt="Logo Sekolah"
                className="h-20 w-20 object-contain shrink-0"
              />
            ) : (
              <div className="flex h-20 w-20 shrink-0 items-center justify-center rounded-full border-2 border-slate-800 text-[10px] font-bold text-slate-700 text-center">
                LOGO
              </div>
            )}
            <div className="flex-1 text-center pr-10">
              <p className="text-xs font-bold text-slate-800">{yayasan}</p>
              <h2 className="text-2xl font-bold tracking-wide text-slate-900">
                {namaSekolah}
              </h2>
              <p className="text-xs text-slate-700">
                NPSN: {npsn} | {akreditasi}
              </p>
              <p className="text-sm text-slate-700">{alamatSekolah}</p>
            </div>
          </div>

          <h3 className="mt-6 mb-4 text-center text-lg font-bold tracking-wider text-slate-900">
            INDIKATOR KETERCAPAIAN TUJUAN PEMBELAJARAN (IKTP)
          </h3>

          <table className="mb-5 text-[15px] text-slate-900">
            <tbody>
              <tr>
                <td className="w-40 py-0.5 font-bold">Nama Sekolah</td>
                <td className="w-5 text-center font-bold">:</td>
                <td>{namaSekolah}</td>
              </tr>
              <tr>
                <td className="py-0.5 font-bold">Mata Pelajaran</td>
                <td className="text-center font-bold">:</td>
                <td>{mataPelajaran}</td>
              </tr>
              <tr>
                <td className="py-0.5 font-bold">Kelas / Fase</td>
                <td className="text-center font-bold">:</td>
                <td>{kelasFase}</td>
              </tr>
              <tr>
                <td className="py-0.5 font-bold">Tahun Pelajaran</td>
                <td className="text-center font-bold">:</td>
                <td>{tahunAjaran}</td>
              </tr>
              <tr>
                <td className="py-0.5 font-bold">Total Alokasi</td>
                <td className="text-center font-bold">:</td>
                <td>
                  {rekap.totalGroups} Materi &middot; {rekap.totalJp} JP &middot;{" "}
                  {rekap.totalIndikator} Indikator
                </td>
              </tr>
            </tbody>
          </table>

          {viewMode === "preview" ? (
            <table className="w-full border-collapse border border-slate-900 text-[13px] text-slate-900">
              <thead>
                <tr className="bg-slate-100">
                  <th className="border border-slate-900 px-2 py-2 w-11 text-center">
                    NO
                  </th>
                  <th className="border border-slate-900 px-2.5 py-2 w-60 text-left">
                    MATERI &amp; TP (BERBAGIAN)
                  </th>
                  <th className="border border-slate-900 px-2 py-2 w-24 text-center">
                    JP
                  </th>
                  <th className="border border-slate-900 px-2.5 py-2 text-left">
                    INDIKATOR KETERCAPAIAN (IKTP)
                  </th>
                  <th className="border border-slate-900 px-2.5 py-2 w-40 text-left">
                    KETERANGAN
                  </th>
                </tr>
              </thead>
              <tbody>
                {groups.length === 0 ? (
                  <tr>
                    <td
                      colSpan={5}
                      className="border border-slate-900 px-4 py-6 text-center text-slate-500"
                    >
                      Belum ada materi di Minggu Efektif. Input materi di Minggu
                      Efektif lalu klik Sinkron Minggu Efektif.
                    </td>
                  </tr>
                ) : (
                  groups.map((g) => {
                    const minTuntas = Math.max(
                      1,
                      Math.ceil(g.totalIndikator * 0.75)
                    );
                    return (
                      <tr key={g.key}>
                        <td className="border border-slate-900 px-2 py-2 text-center align-top">
                          {g.no}
                        </td>
                        <td className="border border-slate-900 px-2.5 py-2 align-top space-y-2">
                          <div className="font-bold">
                            {g.materi}{" "}
                            <span className="font-normal text-slate-600">
                              (Sem {g.semester})
                            </span>
                          </div>
                          {g.bagian.map((bag) => (
                            <div key={bag.judul}>
                              <div className="text-[12px] font-bold">
                                {bag.judul}
                              </div>
                              <ul className="list-disc pl-4 space-y-0.5 mt-0.5">
                                {bag.items.map((it) => (
                                  <li key={it.id}>
                                    <span className="font-semibold">
                                      {it.kodeTp} ({it.jp} JP):
                                    </span>{" "}
                                    {it.tp}
                                  </li>
                                ))}
                              </ul>
                            </div>
                          ))}
                        </td>
                        <td className="border border-slate-900 px-2 py-2 text-center font-bold align-top">
                          {g.totalJp} JP
                          <div className="text-[11px] font-normal text-slate-600">
                            ({g.totalPertemuan}x pert.)
                          </div>
                        </td>
                        <td className="border border-slate-900 px-2.5 py-2 align-top space-y-2">
                          {g.bagian.map((bag) => (
                            <div key={bag.judul}>
                              <div className="text-[12px] font-bold">
                                {bag.judul}
                              </div>
                              {bag.items.map((it) => (
                                <div key={it.id} className="mt-1">
                                  <div className="text-[11px] font-bold text-indigo-900">
                                    [{it.kodeTp}]
                                  </div>
                                  <ol className="list-decimal pl-5 space-y-0.5">
                                    {(it.kriteria || []).map((k, ki) => (
                                      <li key={ki}>{k}</li>
                                    ))}
                                  </ol>
                                </div>
                              ))}
                            </div>
                          ))}
                        </td>
                        <td className="border border-slate-900 px-2.5 py-2 align-top">
                          Tuntas jika memenuhi minimal{" "}
                          <strong>{minTuntas}</strong> dari{" "}
                          <strong>{g.totalIndikator}</strong> indikator (75%).
                        </td>
                      </tr>
                    );
                  })
                )}
                <tr className="bg-slate-100 font-bold">
                  <td
                    colSpan={2}
                    className="border border-slate-900 px-3 py-2 text-right"
                  >
                    TOTAL ({rekap.totalGroups} MATERI &middot;{" "}
                    {rekap.totalIndikator} INDIKATOR)
                  </td>
                  <td className="border border-slate-900 px-2 py-2 text-center">
                    {rekap.totalJp} JP
                  </td>
                  <td
                    colSpan={2}
                    className="border border-slate-900 px-3 py-2"
                  />
                </tr>
              </tbody>
            </table>
          ) : (
            <div className="space-y-3 font-sans">
              <div className="flex justify-end">
                <button
                  type="button"
                  onClick={() =>
                    setRows((prev) => [
                      ...prev,
                      {
                        id: `iktp-${Date.now()}`,
                        kodeTp: `TP.${prev.length + 1}`,
                        semester: "1",
                        materi: "Materi Baru",
                        tp: "Peserta didik mampu menjelaskan konsep secara tepat.",
                        jp: jpPerMinggu,
                        kriteria: buatIndikatorOperasional(
                          "Peserta didik mampu menjelaskan konsep secara tepat.",
                          "Materi Baru"
                        ),
                        skorKetercapaian:
                          "Tuntas jika memenuhi ≥ 4/5 indikator (75%)",
                      },
                    ])
                  }
                  className="inline-flex items-center gap-1 rounded-xl bg-indigo-600 px-3 py-1.5 text-xs font-semibold text-white"
                >
                  <Plus className="h-3.5 w-3.5" />
                  <span>Tambah Baris IKTP</span>
                </button>
              </div>
              {rows.map((r, idx) => (
                <div
                  key={r.id}
                  className="rounded-xl border border-slate-200 bg-slate-50 p-3 space-y-2"
                >
                  <div className="flex flex-wrap gap-2 items-center">
                    <input
                      type="text"
                      value={r.kodeTp}
                      onChange={(e) => {
                        const next = [...rows];
                        next[idx] = { ...next[idx], kodeTp: e.target.value };
                        setRows(next);
                      }}
                      className="w-24 rounded-lg border border-slate-200 bg-white px-2.5 py-1.5 text-xs font-semibold"
                    />
                    <select
                      value={r.semester}
                      onChange={(e) => {
                        const next = [...rows];
                        next[idx] = {
                          ...next[idx],
                          semester: e.target.value === "2" ? "2" : "1",
                        };
                        setRows(next);
                      }}
                      className="rounded-lg border border-slate-200 bg-white px-2.5 py-1.5 text-xs"
                    >
                      <option value="1">Sem 1</option>
                      <option value="2">Sem 2</option>
                    </select>
                    <input
                      type="text"
                      value={r.materi}
                      onChange={(e) => {
                        const next = [...rows];
                        next[idx] = { ...next[idx], materi: e.target.value };
                        setRows(next);
                      }}
                      className="flex-1 min-w-[180px] rounded-lg border border-slate-200 bg-white px-2.5 py-1.5 text-xs"
                    />
                    <input
                      type="number"
                      min={0}
                      value={r.jp}
                      onChange={(e) => {
                        const next = [...rows];
                        next[idx] = {
                          ...next[idx],
                          jp: Math.max(0, Number(e.target.value) || 0),
                        };
                        setRows(next);
                      }}
                      className="w-20 rounded-lg border border-slate-200 bg-white px-2 py-1.5 text-xs text-center font-semibold"
                    />
                    <button
                      type="button"
                      onClick={() => setRows(rows.filter((_, i) => i !== idx))}
                      className="inline-flex items-center gap-1 rounded-lg border border-rose-200 bg-white px-2.5 py-1.5 text-xs font-semibold text-rose-600"
                    >
                      <Trash2 className="h-3.5 w-3.5" />
                      <span>Hapus</span>
                    </button>
                  </div>
                  <textarea
                    rows={4}
                    value={(r.kriteria || []).join("\n")}
                    onChange={(e) => {
                      const next = [...rows];
                      next[idx] = {
                        ...next[idx],
                        kriteria: e.target.value.split("\n"),
                      };
                      setRows(next);
                    }}
                    placeholder="Satu indikator per baris..."
                    className="w-full rounded-lg border border-slate-200 bg-white px-3 py-2 text-xs"
                  />
                </div>
              ))}
            </div>
          )}

          <div className="mt-6">
            <div className="text-sm font-bold text-slate-900 mb-2">
              Keterangan Interval Ketercapaian
            </div>
            <table className="w-full border-collapse border border-slate-900 text-[13px] text-slate-900">
              <thead>
                <tr className="bg-slate-100">
                  <th className="border border-slate-900 px-3 py-1.5 text-left w-32">
                    Rentang
                  </th>
                  <th className="border border-slate-900 px-3 py-1.5 text-left w-52">
                    Kriteria
                  </th>
                  <th className="border border-slate-900 px-3 py-1.5 text-left">
                    Tindak Lanjut
                  </th>
                </tr>
              </thead>
              <tbody>
                <tr>
                  <td className="border border-slate-900 px-3 py-1 font-bold">
                    0% - 40%
                  </td>
                  <td className="border border-slate-900 px-3 py-1">
                    Belum Mencapai Tujuan
                  </td>
                  <td className="border border-slate-900 px-3 py-1">
                    Intervensi penuh dan remedial di seluruh bagian.
                  </td>
                </tr>
                <tr>
                  <td className="border border-slate-900 px-3 py-1 font-bold">
                    41% - 65%
                  </td>
                  <td className="border border-slate-900 px-3 py-1">
                    Belum Mencapai Tujuan
                  </td>
                  <td className="border border-slate-900 px-3 py-1">
                    Remedial atau perbaikan pada indikator yang belum dikuasai.
                  </td>
                </tr>
                <tr>
                  <td className="border border-slate-900 px-3 py-1 font-bold">
                    66% - 85%
                  </td>
                  <td className="border border-slate-900 px-3 py-1">
                    Sudah Mencapai Tujuan
                  </td>
                  <td className="border border-slate-900 px-3 py-1">
                    Tuntas dan dapat melanjutkan ke TP berikutnya.
                  </td>
                </tr>
                <tr>
                  <td className="border border-slate-900 px-3 py-1 font-bold">
                    86% - 100%
                  </td>
                  <td className="border border-slate-900 px-3 py-1">
                    Sudah Mencapai Tujuan
                  </td>
                  <td className="border border-slate-900 px-3 py-1">
                    Tuntas dan diberikan pengayaan/tantangan lanjutan.
                  </td>
                </tr>
              </tbody>
            </table>
          </div>

          <div className="mt-10 grid grid-cols-2 gap-8 text-center text-[15px] text-slate-900">
            <div>
              <p>Mengetahui,</p>
              <p className="font-bold">Kepala Sekolah</p>
              <div className="h-16" />
              <p className="font-bold underline">{namaKepsek}</p>
              <p>NIP. {nipKepsek}</p>
            </div>
            <div>
              <p>{kotaTanggal}</p>
              <p className="font-bold">Guru Mata Pelajaran</p>
              <div className="h-16" />
              <p className="font-bold underline">{namaGuru}</p>
              <p>NIP. {nipGuru}</p>
            </div>
          </div>
        </div>
      </div>
    </div>
  );
}