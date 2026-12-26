"use client";

import { useState, useEffect, useCallback, useMemo, useRef } from "react";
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
  Layers,
  Search,
  ChevronDown,
  ChevronUp,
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
import { EVENT_CP_CHANGED } from "../lib/cpTpSync";
import MonetagExportGateBar, { type AksiGate } from "./MonetagExportGateBar";
import {
  consumeFreeQuota,
  getFreeQuotaRemaining,
  openMonetagGate,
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
  cpHash?: string;
  sumberHash?: string;
  generationId?: string;
}

interface ProtaRawItem {
  id: string;
  kelas: "XI" | "XII";
  kodeTp: string;
  tp: string;
  semester: "1" | "2";
  materi: string;
  jp: number;
}

interface ProtaMergedGroup {
  key: string;
  no: number;
  kelas: "XI" | "XII";
  semester: "1" | "2";
  materi: string;
  kodeRentang: string;
  jumlahTp: number;
  totalJp: number;
  items: ProtaRawItem[];
}

const STORAGE_PROTA = "ajarpro_prota_rows_v2";
const STORAGE_PROTA_LEGACY = "ajarpro_prota_rows_v1";
const STORAGE_PROTA_HASH = "ajarpro_prota_source_hash_v1";
const LOCK_KEY = "ajarpro_prota_locked";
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
  return replaced.replace(/\b([a-z])([a-z]*)/g, (_, first: string, rest: string) => {
    const lower = `${first}${rest}`.toLowerCase();
    if (lower === "jl." || lower === "npsn" || lower === "rt" || lower === "rw") {
      return lower === "jl." ? "Jl." : lower.toUpperCase();
    }
    return `${first.toUpperCase()}${rest}`;
  });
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
  return "";
}

function deteksiKelas(kode: string, fallback: "XI" | "XII"): "XI" | "XII" {
  if (/^12\.|^xii\b/i.test(kode.trim())) return "XII";
  if (/^11\.|^xi\b/i.test(kode.trim())) return "XI";
  return fallback;
}

function bangunProtaDariAnalisis(
  ana: AnalisisAiData,
  kelasDefault: "XI" | "XII"
): ProtaRawItem[] {
  const seen = new Set<string>();
  const hasil: ProtaRawItem[] = [];

  (ana.tpList || []).forEach((item, idx) => {
    const kode = bersihkanTeks(item.kode) || `11.${idx + 1}.1`;
    const materi = bersihkanTeks(item.materi) || `Materi ${idx + 1}`;
    const tp = bersihkanTeks(item.tp) || "";
    const semester: "1" | "2" = item.semester === "2" ? "2" : "1";
    const kelas = deteksiKelas(kode, kelasDefault);
    const dedupKey = `${kelas}::${semester}::${materi.toLowerCase()}::${kode.toLowerCase()}::${tp.toLowerCase()}`;
    if (seen.has(dedupKey)) return;
    seen.add(dedupKey);

    hasil.push({
      id: `prota-${idx + 1}-${Date.now().toString(36)}`,
      kelas,
      kodeTp: kode,
      tp,
      semester,
      materi,
      jp: Math.max(1, Number(item.jp) || 2),
    });
  });

  return hasil;
}

function hitungSignatureSumber(
  kur: KurikulumSnapshot,
  ana: AnalisisAiData | null
): string {
  const tpRingkas = (ana?.tpList || [])
    .map((t) => `${t.kode || ""}|${t.materi || ""}|${t.semester || "1"}|${t.jp || 2}`)
    .join(";");
  return [
    kur.cpHash || "",
    kur.sumberHash || "",
    kur.generationId || "",
    kur.mataPelajaran || "",
    kur.kelas || "",
    kur.fase || "",
    tpRingkas,
  ].join("::");
}

function bacaProtaTersimpan(): ProtaRawItem[] {
  const v2 = bacaJsonAman<ProtaRawItem[]>(STORAGE_PROTA, []);
  if (Array.isArray(v2) && v2.length > 0) {
    return v2.map((r) => ({
      ...r,
      kelas: r.kelas === "XII" ? "XII" : "XI",
      semester: r.semester === "2" ? "2" : "1",
      jp: Math.max(1, Number(r.jp) || 2),
    }));
  }
  const legacy = bacaJsonAman<Partial<ProtaRawItem>[]>(STORAGE_PROTA_LEGACY, []);
  if (Array.isArray(legacy) && legacy.length > 0) {
    return legacy.map((r, i) => {
      const kode = bersihkanTeks(r.kodeTp) || `11.${i + 1}.1`;
      return {
        id: r.id || `prota-leg-${i + 1}`,
        kelas: r.kelas === "XII" ? "XII" : deteksiKelas(kode, "XI"),
        kodeTp: kode,
        tp: bersihkanTeks(r.tp) || "",
        semester: r.semester === "2" ? "2" : "1",
        materi: bersihkanTeks(r.materi) || `Materi ${i + 1}`,
        jp: Math.max(1, Number(r.jp) || 2),
      };
    });
  }
  return [];
}

function tulisProtaKeStorage(nextRows: ProtaRawItem[], lock = true, sig?: string) {
  try {
    localStorage.setItem(STORAGE_PROTA, JSON.stringify(nextRows));
    if (lock) localStorage.setItem(LOCK_KEY, "1");
    if (sig) localStorage.setItem(STORAGE_PROTA_HASH, sig);
  } catch {
    // Abaikan error kuota penyimpanan
  }
}

function gabungkanProtaPerMateri(rows: ProtaRawItem[]): ProtaMergedGroup[] {
  const map = new Map<string, ProtaRawItem[]>();
  rows.forEach((r) => {
    const materiClean = bersihkanTeks(r.materi) || "Materi Pokok";
    const kelas = r.kelas === "XII" ? "XII" : "XI";
    const key = `${kelas}::${r.semester}::${materiClean.toLowerCase()}`;
    const arr = map.get(key) || [];
    arr.push({ ...r, kelas, materi: materiClean });
    map.set(key, arr);
  });

  const groups: ProtaMergedGroup[] = [];
  let no = 1;
  map.forEach((items, key) => {
    const first = items[0];
    const last = items[items.length - 1];
    const kodeRentang =
      items.length > 1 && first.kodeTp !== last.kodeTp
        ? `${first.kodeTp} – ${last.kodeTp}`
        : first.kodeTp;
    const totalJp = items.reduce((s, it) => s + (Number(it.jp) || 0), 0);

    groups.push({
      key,
      no: no++,
      kelas: first.kelas,
      semester: first.semester,
      materi: first.materi,
      kodeRentang,
      jumlahTp: items.length,
      totalJp,
      items,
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

export default function Prota() {
  const [viewMode, setViewMode] = useState<"preview" | "edit">("preview");
  const [kelasFilter, setKelasFilter] = useState<"XI" | "XII" | "SEMUA">("XI");
  const [semFilter, setSemFilter] = useState<"SEMUA" | "1" | "2">("SEMUA");
  const [searchMateri, setSearchMateri] = useState("");
  const [showDaftarInput, setShowDaftarInput] = useState(true);
  const [isExporting, setIsExporting] = useState(false);
  const [pesan, setPesan] = useState<string | null>(null);
  const [kuotaHabis, setKuotaHabis] = useState(false);
  const [pendingAksi, setPendingAksi] = useState<AksiGate | null>(null);
  const [errorGate, setErrorGate] = useState<string | null>(null);

  const [inputKelas, setInputKelas] = useState<"XI" | "XII">("XI");
  const [inputSemester, setInputSemester] = useState<"1" | "2">("1");
  const [inputMateri, setInputMateri] = useState("");
  const [inputKode, setInputKode] = useState("11.1.1");
  const [inputJp, setInputJp] = useState<number>(6);
  const [inputTp, setInputTp] = useState(
    "Peserta didik mampu memahami konsep dan menerapkan prinsip pada materi ini."
  );

  const [identitas, setIdentitas] = useState<IdentitasSnapshot>({});
  const [kurikulum, setKurikulum] = useState<KurikulumSnapshot>({});
  const [rows, setRows] = useState<ProtaRawItem[]>([]);
  const hydratedRef = useRef(false);
  const autoSaveTimerRef = useRef<ReturnType<typeof setTimeout> | null>(null);

  const sinkronKuota = useCallback(() => {
    setKuotaHabis(getFreeQuotaRemaining() <= 0);
  }, []);

  const muatData = useCallback((forceAi = false) => {
    const id = bacaJsonAman<IdentitasSnapshot>(AJARPRO_KEYS.identitas, {});
    const kur = bacaJsonAman<KurikulumSnapshot>(AJARPRO_KEYS.kurikulum, {});
    setIdentitas(id);
    setKurikulum(kur);

    const kelasDefault: "XI" | "XII" = /xii|12/i.test(String(kur.kelas || ""))
      ? "XII"
      : "XI";

    const saved = bacaProtaTersimpan();
    const isLocked = localStorage.getItem(LOCK_KEY) === "1";
    const ana = bacaAnalisisAi();
    const sigSekarang = hitungSignatureSumber(kur, ana);
    const sigTersimpan = localStorage.getItem(STORAGE_PROTA_HASH) || "";
    const sumberBerubah =
      Boolean(ana && (ana.tpList || []).length > 0) &&
      sigSekarang !== "" &&
      sigSekarang !== sigTersimpan;

    if ((forceAi || sumberBerubah) && ana && (ana.tpList || []).length > 0) {
      const mapped = bangunProtaDariAnalisis(ana, kelasDefault);
      setRows(mapped);
      tulisProtaKeStorage(mapped, true, sigSekarang);
      if (forceAi) {
        siarkanSync("prota");
        setPesan(`Prota diganti penuh sesuai Generate AI (${mapped.length} TP).`);
        setTimeout(() => setPesan(null), 3000);
      }
      return;
    }

    if (saved.length > 0) {
      setRows(saved);
      if (!isLocked) tulisProtaKeStorage(saved, true, sigSekarang);
      return;
    }

    if (ana && (ana.tpList || []).length > 0) {
      const mapped = bangunProtaDariAnalisis(ana, kelasDefault);
      setRows(mapped);
      tulisProtaKeStorage(mapped, true, sigSekarang);
      return;
    }

    setRows([]);
  }, []);

  useEffect(() => {
    muatData(false);
    sinkronKuota();
    hydratedRef.current = true;

    const onSync = (ev: Event) => {
      const detail = (ev as CustomEvent<{ source?: string; sourceTab?: string }>)
        .detail;
      const src = detail?.source || detail?.sourceTab;
      if (src === "prota") return;
      if (src === "kurikulum" || src === "ai" || src === "analisis") {
        muatData(true);
        return;
      }
      muatData(false);
    };

    const onCpChanged = () => {
      muatData(true);
    };

    const onStorage = (ev: StorageEvent) => {
      if (
        ev.key === STORAGE_PROTA ||
        ev.key === STORAGE_PROTA_LEGACY ||
        ev.key === AJARPRO_KEYS.kurikulum ||
        ev.key === AJARPRO_KEYS.analisisAi
      ) {
        muatData(false);
      }
      sinkronKuota();
    };

    window.addEventListener("ajarpro:sync", onSync);
    window.addEventListener("ajarpro:kurikulum-updated", onCpChanged);
    window.addEventListener(EVENT_CP_CHANGED, onCpChanged);
    window.addEventListener("storage", onStorage);
    window.addEventListener(QUOTA_EVENT, sinkronKuota);
    return () => {
      window.removeEventListener("ajarpro:sync", onSync);
      window.removeEventListener("ajarpro:kurikulum-updated", onCpChanged);
      window.removeEventListener(EVENT_CP_CHANGED, onCpChanged);
      window.removeEventListener("storage", onStorage);
      window.removeEventListener(QUOTA_EVENT, sinkronKuota);
      if (autoSaveTimerRef.current) clearTimeout(autoSaveTimerRef.current);
    };
  }, [muatData, sinkronKuota]);

  useEffect(() => {
    if (!hydratedRef.current) return;
    if (autoSaveTimerRef.current) clearTimeout(autoSaveTimerRef.current);
    autoSaveTimerRef.current = setTimeout(() => {
      tulisProtaKeStorage(rows, true);
    }, 250);
  }, [rows]);

  const filteredRows = useMemo(() => {
    const q = searchMateri.trim().toLowerCase();
    return rows.filter((r) => {
      const cocokKelas =
        kelasFilter === "SEMUA" || (r.kelas || "XI") === kelasFilter;
      const cocokSem = semFilter === "SEMUA" || r.semester === semFilter;
      const cocokCari =
        !q ||
        r.materi.toLowerCase().includes(q) ||
        r.kodeTp.toLowerCase().includes(q) ||
        r.tp.toLowerCase().includes(q);
      return cocokKelas && cocokSem && cocokCari;
    });
  }, [rows, kelasFilter, semFilter, searchMateri]);

  const groups = useMemo(
    () => gabungkanProtaPerMateri(filteredRows),
    [filteredRows]
  );

  const rekap = useMemo(() => {
    const g1 = groups.filter((g) => g.semester !== "2");
    const g2 = groups.filter((g) => g.semester === "2");
    const jp1 = g1.reduce((s, g) => s + g.totalJp, 0);
    const jp2 = g2.reduce((s, g) => s + g.totalJp, 0);
    const tp1 = g1.reduce((s, g) => s + g.jumlahTp, 0);
    const tp2 = g2.reduce((s, g) => s + g.jumlahTp, 0);
    return {
      g1Count: g1.length,
      g2Count: g2.length,
      tp1,
      tp2,
      jp1,
      jp2,
      totalMateri: groups.length,
      totalTp: tp1 + tp2,
      totalJp: jp1 + jp2,
    };
  }, [groups]);

  const tambahMateri = () => {
    const nama = bersihkanTeks(inputMateri);
    if (!nama) {
      setPesan("Isi nama materi terlebih dahulu.");
      setTimeout(() => setPesan(null), 2500);
      return;
    }
    const newItem: ProtaRawItem = {
      id: `prota-${Date.now()}`,
      kelas: inputKelas,
      semester: inputSemester,
      materi: nama,
      kodeTp:
        bersihkanTeks(inputKode) ||
        (inputKelas === "XII" ? "12.1.1" : "11.1.1"),
      jp: Math.max(1, Number(inputJp) || 2),
      tp:
        bersihkanTeks(inputTp) ||
        `Peserta didik mampu memahami dan menerapkan ${nama}.`,
    };
    const nextRows = [...rows, newItem];
    setRows(nextRows);
    tulisProtaKeStorage(nextRows, true);
    siarkanSync("prota");
    setInputMateri("");
    setKelasFilter(inputKelas);
    setSemFilter(inputSemester);
    setShowDaftarInput(true);
    setPesan(
      `Materi "${nama}" tersimpan ke Kelas ${inputKelas} Semester ${inputSemester}.`
    );
    setTimeout(() => setPesan(null), 3000);
  };

  const hapusBaris = (id: string) => {
    const nextRows = rows.filter((x) => x.id !== id);
    setRows(nextRows);
    tulisProtaKeStorage(nextRows, true);
    siarkanSync("prota");
  };

  const hapusGrupMateri = (g: ProtaMergedGroup) => {
    const idSet = new Set(g.items.map((it) => it.id));
    const nextRows = rows.filter((x) => !idSet.has(x.id));
    setRows(nextRows);
    tulisProtaKeStorage(nextRows, true);
    siarkanSync("prota");
    setPesan(`Materi "${g.materi}" (${g.jumlahTp} TP) dihapus.`);
    setTimeout(() => setPesan(null), 2500);
  };

  const pindahKelasGrup = (g: ProtaMergedGroup, targetKelas: "XI" | "XII") => {
    const idSet = new Set(g.items.map((it) => it.id));
    const nextRows = rows.map((x) =>
      idSet.has(x.id) ? { ...x, kelas: targetKelas } : x
    );
    setRows(nextRows);
    tulisProtaKeStorage(nextRows, true);
    siarkanSync("prota");
    setPesan(`Materi "${g.materi}" dipindahkan ke Kelas ${targetKelas}.`);
    setTimeout(() => setPesan(null), 2500);
  };

  const simpan = () => {
    tulisProtaKeStorage(rows, true);
    siarkanSync("prota");
    setPesan("Program Tahunan tersimpan.");
    setTimeout(() => setPesan(null), 3000);
  };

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
  const labelKelas = kelasFilter === "SEMUA" ? "XI & XII" : kelasFilter;
  const kelasFase = `${labelKelas}/${(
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
    if (!consumeFreeQuota()) {
      sinkronKuota();
      setErrorGate("Kuota uji coba FREE (3/3) sudah habis. Silakan upgrade ke PRO.");
      return;
    }
    sinkronKuota();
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
                      : [new TextRun({ text: "[LOGO]", bold: true, font: "Times New Roman", size: 18 })],
                  }),
                ],
              }),
              new TableCell({
                width: { size: 8792, type: WidthType.DXA },
                borders: KOP_BORDERS,
                verticalAlign: VerticalAlign.CENTER,
                children: [
                  new Paragraph({ alignment: AlignmentType.CENTER, spacing: { after: 20 }, children: [new TextRun({ text: yayasan, bold: true, font: "Times New Roman", size: 20 })] }),
                  new Paragraph({ alignment: AlignmentType.CENTER, spacing: { after: 20 }, children: [new TextRun({ text: namaSekolah, bold: true, font: "Times New Roman", size: 28 })] }),
                  new Paragraph({ alignment: AlignmentType.CENTER, spacing: { after: 20 }, children: [new TextRun({ text: `NPSN: ${npsn} | ${akreditasi}`, font: "Times New Roman", size: 18 })] }),
                  new Paragraph({ alignment: AlignmentType.CENTER, spacing: { after: 80 }, children: [new TextRun({ text: alamatSekolah, font: "Times New Roman", size: 18 })] }),
                ],
              }),
            ],
          }),
        ],
      });

      const identitasTable = new Table({
        width: { size: CONTENT_WIDTH_DXA, type: WidthType.DXA },
        layout: TableLayoutType.FIXED,
        columnWidths: [2200, 350, 7916],
        borders: TABLE_NO_BORDERS,
        rows: [
          ...[
            ["Nama Sekolah", namaSekolah],
            ["Mata Pelajaran", mataPelajaran],
            ["Kelas / Fase", kelasFase],
            ["Tahun Pelajaran", tahunAjaran],
            [
              "Total Alokasi",
              `${rekap.totalMateri} Materi · ${rekap.totalTp} TP · ${rekap.totalJp} JP`,
            ],
          ].map(
            ([label, val]) =>
              new TableRow({
                cantSplit: true,
                children: [
                  new TableCell({
                    width: { size: 2200, type: WidthType.DXA },
                    borders: NO_BORDERS,
                    children: [
                      new Paragraph({
                        spacing: { before: 20, after: 20 },
                        children: [
                          new TextRun({
                            text: label,
                            bold: true,
                            font: "Times New Roman",
                            size: 20,
                          }),
                        ],
                      }),
                    ],
                  }),
                  new TableCell({
                    width: { size: 350, type: WidthType.DXA },
                    borders: NO_BORDERS,
                    children: [
                      new Paragraph({
                        alignment: AlignmentType.CENTER,
                        spacing: { before: 20, after: 20 },
                        children: [
                          new TextRun({
                            text: ":",
                            bold: true,
                            font: "Times New Roman",
                            size: 20,
                          }),
                        ],
                      }),
                    ],
                  }),
                  new TableCell({
                    width: { size: 7916, type: WidthType.DXA },
                    borders: NO_BORDERS,
                    children: [
                      new Paragraph({
                        spacing: { before: 20, after: 20 },
                        children: [
                          new TextRun({
                            text: val,
                            font: "Times New Roman",
                            size: 20,
                          }),
                        ],
                      }),
                    ],
                  }),
                ],
              })
          ),
        ],
      });

      const colWidths = [560, 1260, 1600, 5646, 1400];

      const table = new Table({
        width: { size: CONTENT_WIDTH_DXA, type: WidthType.DXA },
        layout: TableLayoutType.FIXED,
        columnWidths: colWidths,
        rows: [
          new TableRow({
            tableHeader: true,
            cantSplit: true,
            children: [
              makeCell("NO", { bold: true, align: AlignmentType.CENTER, fill: "E8EEF5", widthDxa: colWidths[0] }),
              makeCell("KLS/SEM", { bold: true, align: AlignmentType.CENTER, fill: "E8EEF5", widthDxa: colWidths[1] }),
              makeCell("KODE TP", { bold: true, align: AlignmentType.CENTER, fill: "E8EEF5", widthDxa: colWidths[2] }),
              makeCell("MATERI & RINCIAN TP", { bold: true, align: AlignmentType.CENTER, fill: "E8EEF5", widthDxa: colWidths[3] }),
              makeCell("ALOKASI", { bold: true, align: AlignmentType.CENTER, fill: "E8EEF5", widthDxa: colWidths[4] }),
            ],
          }),
          ...groups.map((g) => {
            const detailParagraphs: Paragraph[] = [
              new Paragraph({
                spacing: { before: 20, after: 30 },
                children: [
                  new TextRun({
                    text: `${g.materi} (${g.jumlahTp} TP)`,
                    bold: true,
                    font: "Times New Roman",
                    size: 19,
                  }),
                ],
              }),
              ...g.items.map(
                (it) =>
                  new Paragraph({
                    spacing: { before: 10, after: 15 },
                    indent: { left: 160 },
                    children: [
                      new TextRun({ text: `${it.kodeTp} (${it.jp} JP): `, bold: true, font: "Times New Roman", size: 18 }),
                      new TextRun({ text: it.tp, font: "Times New Roman", size: 18 }),
                    ],
                  })
              ),
            ];

            return new TableRow({
              cantSplit: true,
              children: [
                makeCell(String(g.no), { align: AlignmentType.CENTER, widthDxa: colWidths[0] }),
                makeCell(`${g.kelas} · S${g.semester}`, { align: AlignmentType.CENTER, widthDxa: colWidths[1] }),
                makeCell(g.kodeRentang, { align: AlignmentType.CENTER, widthDxa: colWidths[2] }),
                makeCell(detailParagraphs, { widthDxa: colWidths[3] }),
                makeCell(`${g.totalJp} JP`, { bold: true, align: AlignmentType.CENTER, widthDxa: colWidths[4] }),
              ],
            });
          }),
          new TableRow({
            cantSplit: true,
            children: [
              makeCell(`SUBTOTAL SEMESTER 1 (${rekap.g1Count} Materi · ${rekap.tp1} TP)`, { bold: true, align: AlignmentType.RIGHT, fill: "F1F5F9", columnSpan: 4 }),
              makeCell(`${rekap.jp1} JP`, { bold: true, align: AlignmentType.CENTER, fill: "F1F5F9", widthDxa: colWidths[4] }),
            ],
          }),
          new TableRow({
            cantSplit: true,
            children: [
              makeCell(`SUBTOTAL SEMESTER 2 (${rekap.g2Count} Materi · ${rekap.tp2} TP)`, { bold: true, align: AlignmentType.RIGHT, fill: "F1F5F9", columnSpan: 4 }),
              makeCell(`${rekap.jp2} JP`, { bold: true, align: AlignmentType.CENTER, fill: "F1F5F9", widthDxa: colWidths[4] }),
            ],
          }),
          new TableRow({
            cantSplit: true,
            children: [
              makeCell(`TOTAL KELAS ${labelKelas} (${rekap.totalMateri} Materi · ${rekap.totalTp} TP)`, { bold: true, align: AlignmentType.RIGHT, fill: "E2E8F0", columnSpan: 4 }),
              makeCell(`${rekap.totalJp} JP`, { bold: true, align: AlignmentType.CENTER, fill: "E2E8F0", widthDxa: colWidths[4] }),
            ],
          }),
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
                  new Paragraph({ alignment: AlignmentType.CENTER, children: [new TextRun({ text: "Mengetahui,", font: "Times New Roman", size: 21 })] }),
                  new Paragraph({ alignment: AlignmentType.CENTER, children: [new TextRun({ text: "Kepala Sekolah", bold: true, font: "Times New Roman", size: 21 })] }),
                  new Paragraph({ alignment: AlignmentType.CENTER, spacing: { before: 640 }, children: [new TextRun({ text: namaKepsek, bold: true, underline: {}, font: "Times New Roman", size: 21 })] }),
                  new Paragraph({ alignment: AlignmentType.CENTER, spacing: { before: 20 }, children: [new TextRun({ text: `NIP. ${nipKepsek}`, font: "Times New Roman", size: 20 })] }),
                ],
              }),
              new TableCell({
                width: { size: 5233, type: WidthType.DXA },
                borders: NO_BORDERS,
                margins: { top: 260, bottom: 40, left: 120, right: 120 },
                children: [
                  new Paragraph({ alignment: AlignmentType.CENTER, children: [new TextRun({ text: kotaTanggal, font: "Times New Roman", size: 21 })] }),
                  new Paragraph({ alignment: AlignmentType.CENTER, children: [new TextRun({ text: "Guru Mata Pelajaran", bold: true, font: "Times New Roman", size: 21 })] }),
                  new Paragraph({ alignment: AlignmentType.CENTER, spacing: { before: 640 }, children: [new TextRun({ text: namaGuru, bold: true, underline: {}, font: "Times New Roman", size: 21 })] }),
                  new Paragraph({ alignment: AlignmentType.CENTER, spacing: { before: 20 }, children: [new TextRun({ text: `NIP. ${nipGuru}`, font: "Times New Roman", size: 20 })] }),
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
                    text: "AJARPRO AI FREE — WATERMARK AKTIF (UPGRADE KE PRO UNTUK MENGHAPUS)",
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
                children: [new TextRun({ text: `PROGRAM TAHUNAN — KELAS ${labelKelas}`, bold: true, font: "Times New Roman", size: 25 })],
              }),
              identitasTable,
              new Paragraph({ spacing: { before: 80, after: 80 } }),
              table,
              new Paragraph({ spacing: { before: 220, after: 0 } }),
              ttdTable,
            ],
          },
        ],
      });

      const blob = await Packer.toBlob(doc);
      triggerDownload(
        new Blob([blob], { type: DOCX_MIME }),
        `PROGRAM_TAHUNAN_Kelas_${labelKelas.replace(/\s+/g, "_")}_${tahunAjaran.replace("/", "-")}_FREE.docx`
      );
      setPesan("File Program Tahunan (.docx) edisi FREE berhasil diunduh.");
      setTimeout(() => setPesan(null), 3000);
    } finally {
      setIsExporting(false);
    }
  };

  const mulaiAlurEkspor = (aksi: "print" | "docx") => {
    setErrorGate(null);
    const gate = openMonetagGate();
    if (!gate.allowed) {
      sinkronKuota();
      setErrorGate("Kuota uji coba FREE (3/3) sudah habis. Silakan upgrade ke PRO.");
      return;
    }
    setPendingAksi(aksi);
    if (!gate.popupOpened) {
      setErrorGate(
        "Tab sponsor diblokir browser. Izinkan pop-up lalu klik Buka Ulang Sponsor sebelum melanjutkan."
      );
    }
  };

  const lanjutkanPendingAksi = async () => {
    if (!pendingAksi) return;
    const aksi = pendingAksi;
    setPendingAksi(null);
    if (aksi === "docx") {
      await downloadWord();
      return;
    }
    if (!consumeFreeQuota()) {
      sinkronKuota();
      setErrorGate("Kuota uji coba FREE (3/3) sudah habis. Silakan upgrade ke PRO.");
      return;
    }
    sinkronKuota();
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
              viewMode === "preview" ? "bg-slate-900 text-white" : "text-slate-700 hover:bg-slate-100"
            }`}
          >
            <Eye className="h-3.5 w-3.5" />
            <span>Pratinjau</span>
          </button>
          <button
            type="button"
            onClick={() => setViewMode("edit")}
            className={`inline-flex items-center gap-1.5 rounded-xl px-3.5 py-2 text-xs font-bold ${
              viewMode === "edit" ? "bg-indigo-600 text-white" : "text-slate-700 hover:bg-slate-100"
            }`}
          >
            <Pencil className="h-3.5 w-3.5" />
            <span>Kelola TP</span>
          </button>
          <button
            type="button"
            onClick={() => muatData(true)}
            className="inline-flex items-center gap-1.5 rounded-xl px-3.5 py-2 text-xs font-bold text-slate-700 hover:bg-slate-100"
          >
            <RefreshCw className="h-3.5 w-3.5" />
            <span>Sinkron AI</span>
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

        <div className="inline-flex items-center gap-1.5 rounded-xl border border-slate-200 bg-white p-1 shadow-sm">
          {(["XI", "XII", "SEMUA"] as const).map((k) => (
            <button
              key={k}
              type="button"
              onClick={() => setKelasFilter(k)}
              className={`rounded-lg px-3 py-1.5 text-xs font-bold ${
                kelasFilter === k ? "bg-indigo-600 text-white" : "text-slate-600 hover:bg-slate-100"
              }`}
            >
              {k === "SEMUA" ? "Semua" : `Kelas ${k}`}
            </button>
          ))}
        </div>
      </div>

      <MonetagExportGateBar
        pendingAksi={pendingAksi}
        kuotaHabis={kuotaHabis}
        errorGate={errorGate}
        onLanjutkan={lanjutkanPendingAksi}
      />

      {/* Panel Input + Daftar Materi Terinput (gaya Minggu Efektif) */}
      <div className="rounded-2xl border border-indigo-200 bg-white p-4 shadow-sm print:hidden space-y-3">
        <div className="flex flex-wrap items-center justify-between gap-2">
          <div className="flex items-center gap-2 text-xs font-extrabold uppercase tracking-wider text-indigo-700">
            <Layers className="h-4 w-4" />
            <span>Input &amp; Daftar Materi Per Kelas &amp; Semester</span>
          </div>
          <div className="flex items-center gap-2">
            <span className="text-[11px] font-semibold text-slate-500">
              {groups.length} materi tergabung · {filteredRows.length} baris ({rows.length} total)
            </span>
            <button
              type="button"
              onClick={() => setShowDaftarInput((v) => !v)}
              className="inline-flex items-center gap-1 rounded-lg border border-slate-200 bg-slate-50 px-2.5 py-1 text-[11px] font-bold text-slate-700 hover:bg-slate-100"
            >
              {showDaftarInput ? <ChevronUp className="h-3.5 w-3.5" /> : <ChevronDown className="h-3.5 w-3.5" />}
              <span>{showDaftarInput ? "Sembunyikan Daftar" : "Lihat Daftar"}</span>
            </button>
          </div>
        </div>

        <div className="grid grid-cols-1 gap-2 md:grid-cols-12">
          <select
            value={inputKelas}
            onChange={(e) => {
              const k = e.target.value === "XII" ? "XII" : "XI";
              setInputKelas(k);
              setInputKode(k === "XII" ? "12.1.1" : "11.1.1");
            }}
            className="md:col-span-2 rounded-xl border border-slate-200 bg-slate-50 px-3 py-2 text-xs font-semibold"
          >
            <option value="XI">Kelas XI</option>
            <option value="XII">Kelas XII</option>
          </select>
          <select
            value={inputSemester}
            onChange={(e) => setInputSemester(e.target.value === "2" ? "2" : "1")}
            className="md:col-span-2 rounded-xl border border-slate-200 bg-slate-50 px-3 py-2 text-xs font-semibold"
          >
            <option value="1">Semester 1 (Ganjil)</option>
            <option value="2">Semester 2 (Genap)</option>
          </select>
          <input
            type="text"
            value={inputKode}
            onChange={(e) => setInputKode(e.target.value)}
            placeholder="Kode TP"
            className="md:col-span-2 rounded-xl border border-slate-200 bg-slate-50 px-3 py-2 text-xs"
          />
          <input
            type="text"
            value={inputMateri}
            onChange={(e) => setInputMateri(e.target.value)}
            placeholder="Nama Materi (mis. Vektor & Kinematika)"
            className="md:col-span-4 rounded-xl border border-slate-200 bg-slate-50 px-3 py-2 text-xs"
          />
          <input
            type="number"
            min={1}
            value={inputJp}
            onChange={(e) => setInputJp(Math.max(1, Number(e.target.value) || 1))}
            className="md:col-span-1 rounded-xl border border-slate-200 bg-slate-50 px-2 py-2 text-xs text-center font-semibold"
          />
          <button
            type="button"
            onClick={tambahMateri}
            className="md:col-span-1 inline-flex items-center justify-center gap-1 rounded-xl bg-indigo-600 px-3 py-2 text-xs font-bold text-white hover:bg-indigo-700"
          >
            <Plus className="h-4 w-4" />
            <span>Add</span>
          </button>
        </div>

        <input
          type="text"
          value={inputTp}
          onChange={(e) => setInputTp(e.target.value)}
          placeholder="Rumusan Tujuan Pembelajaran (TP)"
          className="w-full rounded-xl border border-slate-200 bg-slate-50 px-3 py-2 text-xs"
        />

        {showDaftarInput && (
          <div className="pt-2 border-t border-slate-100 space-y-2.5">
            <div className="flex flex-wrap items-center gap-2">
              <div className="relative flex-1 min-w-[200px]">
                <Search className="h-3.5 w-3.5 text-slate-400 absolute left-3 top-1/2 -translate-y-1/2" />
                <input
                  type="text"
                  value={searchMateri}
                  onChange={(e) => setSearchMateri(e.target.value)}
                  placeholder="Cari materi atau kode TP..."
                  className="w-full rounded-xl border border-slate-200 bg-slate-50 pl-8 pr-3 py-1.5 text-xs"
                />
              </div>
              {(["SEMUA", "1", "2"] as const).map((s) => (
                <button
                  key={s}
                  type="button"
                  onClick={() => setSemFilter(s)}
                  className={`rounded-lg px-2.5 py-1.5 text-[11px] font-bold ${
                    semFilter === s
                      ? "bg-slate-900 text-white"
                      : "border border-slate-200 bg-white text-slate-600 hover:bg-slate-50"
                  }`}
                >
                  {s === "SEMUA" ? "Semua Sem" : `Sem ${s}`}
                </button>
              ))}
            </div>

            <div className="max-h-60 overflow-y-auto grid grid-cols-1 gap-2 md:grid-cols-2 pr-1">
              {groups.length === 0 ? (
                <div className="col-span-2 rounded-xl border border-dashed border-slate-200 py-4 text-center text-xs text-slate-500">
                  Tidak ada materi yang cocok dengan filter saat ini.
                </div>
              ) : (
                groups.map((g) => (
                  <div
                    key={g.key}
                    className="flex items-start justify-between gap-2 rounded-xl border border-slate-200 bg-slate-50/80 px-3 py-2 text-xs"
                  >
                    <div className="min-w-0">
                      <div className="flex flex-wrap items-center gap-1.5">
                        <span className="rounded bg-indigo-100 px-1.5 py-0.5 text-[10px] font-bold text-indigo-800">
                          Kls {g.kelas} · S{g.semester}
                        </span>
                        <span className="rounded bg-emerald-100 px-1.5 py-0.5 text-[10px] font-bold text-emerald-800">
                          {g.totalJp} JP
                        </span>
                        <span className="text-[10px] font-semibold text-slate-500">
                          {g.kodeRentang} ({g.jumlahTp} TP)
                        </span>
                      </div>
                      <div className="mt-1 font-bold text-slate-900 truncate">
                        {g.no}. {g.materi}
                      </div>
                    </div>
                    <div className="flex items-center gap-1 shrink-0">
                      <button
                        type="button"
                        onClick={() =>
                          pindahKelasGrup(g, g.kelas === "XI" ? "XII" : "XI")
                        }
                        title={`Pindah ke Kelas ${g.kelas === "XI" ? "XII" : "XI"}`}
                        className="rounded-lg border border-slate-200 bg-white px-2 py-1 text-[10px] font-bold text-slate-700 hover:bg-slate-100"
                      >
                        → {g.kelas === "XI" ? "XII" : "XI"}
                      </button>
                      <button
                        type="button"
                        onClick={() => hapusGrupMateri(g)}
                        title={`Hapus materi (target dropdown: Kelas ${inputKelas})`}
                        className="inline-flex items-center gap-1 rounded-lg border border-rose-200 bg-rose-50/70 px-2 py-1 text-[10px] font-extrabold text-rose-700 hover:bg-rose-100"
                      >
                        <span>{inputKelas}</span>
                        <Trash2 className="h-3.5 w-3.5" />
                      </button>
                    </div>
                  </div>
                ))
              )}
            </div>
          </div>
        )}
      </div>

      <div className="grid grid-cols-1 gap-3 md:grid-cols-3 print:hidden">
        <div className="rounded-2xl border border-slate-200 bg-white px-5 py-4 shadow-sm">
          <div className="text-[11px] font-bold uppercase tracking-wider text-slate-500">
            Kelas {labelKelas} · Semester 1
          </div>
          <div className="mt-1 text-base font-extrabold text-slate-900">
            {rekap.g1Count} Materi &middot; {rekap.tp1} TP &middot; {rekap.jp1} JP
          </div>
        </div>
        <div className="rounded-2xl border border-slate-200 bg-white px-5 py-4 shadow-sm">
          <div className="text-[11px] font-bold uppercase tracking-wider text-slate-500">
            Kelas {labelKelas} · Semester 2
          </div>
          <div className="mt-1 text-base font-extrabold text-slate-900">
            {rekap.g2Count} Materi &middot; {rekap.tp2} TP &middot; {rekap.jp2} JP
          </div>
        </div>
        <div className="rounded-2xl border border-indigo-200 bg-white px-5 py-4 shadow-sm">
          <div className="text-[11px] font-bold uppercase tracking-wider text-indigo-600">
            Total Ditampilkan
          </div>
          <div className="mt-1 text-base font-extrabold text-slate-900">
            {rekap.totalMateri} Materi &middot; {rekap.totalTp} TP &middot; {rekap.totalJp} JP
          </div>
        </div>
      </div>

      {pesan && (
        <div className="flex items-center gap-2 rounded-xl border border-emerald-200 bg-emerald-50 px-4 py-2.5 text-xs font-semibold text-emerald-800 print:hidden">
          <CheckCircle2 className="h-4 w-4" />
          <span>{pesan}</span>
        </div>
      )}

      <div className="rounded-2xl border border-slate-200 bg-slate-100/70 p-4 md:p-8 print:bg-white print:p-0 print:border-0">
        <div
          className="mx-auto max-w-[960px] bg-white px-8 py-10 shadow-md border border-slate-200 print:shadow-none print:border-0"
          style={{ fontFamily: '"Times New Roman", Times, serif' }}
        >
          <div className="mb-4 rounded border border-amber-300 bg-amber-50 px-3 py-1 text-center text-xs font-bold text-amber-800">
            AJARPRO AI FREE — Watermark Aktif
          </div>

          <div className="flex items-center gap-5 pb-3 border-b-4 border-double border-slate-900">
            {logoSekolah ? (
              <img src={logoSekolah} alt="Logo Sekolah" className="h-20 w-20 object-contain shrink-0" />
            ) : (
              <div className="flex h-20 w-20 shrink-0 items-center justify-center rounded-full border-2 border-slate-800 text-[10px] font-bold text-slate-700 text-center">
                LOGO
              </div>
            )}
            <div className="flex-1 text-center pr-10">
              <p className="text-xs font-bold text-slate-800">{yayasan}</p>
              <h2 className="text-2xl font-bold tracking-wide text-slate-900">{namaSekolah}</h2>
              <p className="text-xs text-slate-700">NPSN: {npsn} | {akreditasi}</p>
              <p className="text-sm text-slate-700">{alamatSekolah}</p>
            </div>
          </div>

          <h3 className="mt-6 mb-4 text-center text-lg font-bold tracking-wider text-slate-900">
            PROGRAM TAHUNAN — KELAS {labelKelas}
          </h3>

          <table className="mb-5 text-[15px] text-slate-900">
            <tbody>
              <tr><td className="w-40 py-0.5 font-bold">Nama Sekolah</td><td className="w-5 text-center font-bold">:</td><td>{namaSekolah}</td></tr>
              <tr><td className="py-0.5 font-bold">Mata Pelajaran</td><td className="text-center font-bold">:</td><td>{mataPelajaran}</td></tr>
              <tr><td className="py-0.5 font-bold">Kelas / Fase</td><td className="text-center font-bold">:</td><td>{kelasFase}</td></tr>
              <tr><td className="py-0.5 font-bold">Tahun Pelajaran</td><td className="text-center font-bold">:</td><td>{tahunAjaran}</td></tr>
            </tbody>
          </table>

          {viewMode === "preview" ? (
            <table className="w-full border-collapse border border-slate-900 text-[13px] text-slate-900">
              <thead>
                <tr className="bg-slate-100">
                  <th className="border border-slate-900 px-2 py-2 w-11 text-center">NO</th>
                  <th className="border border-slate-900 px-2 py-2 w-24 text-center">KLS/SEM</th>
                  <th className="border border-slate-900 px-2 py-2 w-32 text-center">KODE TP</th>
                  <th className="border border-slate-900 px-2.5 py-2 text-left">MATERI &amp; RINCIAN TP</th>
                  <th className="border border-slate-900 px-2 py-2 w-24 text-center">ALOKASI</th>
                </tr>
              </thead>
              <tbody>
                {groups.length === 0 ? (
                  <tr>
                    <td colSpan={5} className="border border-slate-900 px-4 py-6 text-center text-slate-500">
                      Belum ada materi untuk filter yang dipilih.
                    </td>
                  </tr>
                ) : (
                  groups.map((g) => (
                    <tr key={g.key}>
                      <td className="border border-slate-900 px-2 py-2 text-center align-top">{g.no}</td>
                      <td className="border border-slate-900 px-2 py-2 text-center align-top">{g.kelas} · Sem {g.semester}</td>
                      <td className="border border-slate-900 px-2 py-2 text-center font-semibold align-top">{g.kodeRentang}</td>
                      <td className="border border-slate-900 px-2.5 py-2 align-top">
                        <div className="font-bold">{g.materi} <span className="font-normal text-slate-600">({g.jumlahTp} TP)</span></div>
                        <ul className="list-disc pl-4 mt-1 space-y-0.5">
                          {g.items.map((it) => (
                            <li key={it.id}>
                              <span className="font-semibold">{it.kodeTp} ({it.jp} JP):</span> {it.tp}
                            </li>
                          ))}
                        </ul>
                      </td>
                      <td className="border border-slate-900 px-2 py-2 text-center font-bold align-top">{g.totalJp} JP</td>
                    </tr>
                  ))
                )}
                <tr className="bg-slate-50 font-bold">
                  <td colSpan={4} className="border border-slate-900 px-3 py-2 text-right">
                    SUBTOTAL SEMESTER 1 ({rekap.g1Count} Materi &middot; {rekap.tp1} TP)
                  </td>
                  <td className="border border-slate-900 px-2 py-2 text-center">{rekap.jp1} JP</td>
                </tr>
                <tr className="bg-slate-50 font-bold">
                  <td colSpan={4} className="border border-slate-900 px-3 py-2 text-right">
                    SUBTOTAL SEMESTER 2 ({rekap.g2Count} Materi &middot; {rekap.tp2} TP)
                  </td>
                  <td className="border border-slate-900 px-2 py-2 text-center">{rekap.jp2} JP</td>
                </tr>
                <tr className="bg-slate-100 font-bold">
                  <td colSpan={4} className="border border-slate-900 px-3 py-2 text-right">
                    TOTAL KELAS {labelKelas} ({rekap.totalMateri} Materi &middot; {rekap.totalTp} TP)
                  </td>
                  <td className="border border-slate-900 px-2 py-2 text-center">{rekap.totalJp} JP</td>
                </tr>
              </tbody>
            </table>
          ) : (
            <div className="space-y-2 font-sans">
              {filteredRows.map((r) => (
                <div key={r.id} className="grid grid-cols-1 gap-2 rounded-xl border border-slate-200 bg-slate-50 p-3 md:grid-cols-12 items-center">
                  <select
                    value={r.kelas || "XI"}
                    onChange={(e) => {
                      const k = e.target.value === "XII" ? "XII" : "XI";
                      setRows((prev) => prev.map((x) => (x.id === r.id ? { ...x, kelas: k } : x)));
                    }}
                    className="md:col-span-2 rounded-lg border border-slate-200 bg-white px-2 py-1.5 text-xs font-semibold"
                  >
                    <option value="XI">Kelas XI</option>
                    <option value="XII">Kelas XII</option>
                  </select>
                  <select
                    value={r.semester}
                    onChange={(e) => {
                      const s = e.target.value === "2" ? "2" : "1";
                      setRows((prev) => prev.map((x) => (x.id === r.id ? { ...x, semester: s } : x)));
                    }}
                    className="md:col-span-2 rounded-lg border border-slate-200 bg-white px-2 py-1.5 text-xs"
                  >
                    <option value="1">Sem 1</option>
                    <option value="2">Sem 2</option>
                  </select>
                  <input
                    type="text"
                    value={r.materi}
                    onChange={(e) => {
                      const val = e.target.value;
                      setRows((prev) => prev.map((x) => (x.id === r.id ? { ...x, materi: val } : x)));
                    }}
                    className="md:col-span-5 rounded-lg border border-slate-200 bg-white px-2.5 py-1.5 text-xs"
                  />
                  <input
                    type="number"
                    min={1}
                    value={r.jp}
                    onChange={(e) => {
                      const jp = Math.max(1, Number(e.target.value) || 1);
                      setRows((prev) => prev.map((x) => (x.id === r.id ? { ...x, jp } : x)));
                    }}
                    className="md:col-span-1 rounded-lg border border-slate-200 bg-white px-2 py-1.5 text-xs text-center font-semibold"
                  />
                  <button
                    type="button"
                    onClick={() => hapusBaris(r.id)}
                    className="md:col-span-2 inline-flex items-center justify-center gap-1 rounded-lg border border-rose-200 bg-white px-2 py-1.5 text-xs font-semibold text-rose-600"
                  >
                    <Trash2 className="h-3.5 w-3.5" />
                    <span>Hapus</span>
                  </button>
                </div>
              ))}
            </div>
          )}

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