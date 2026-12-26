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
  Calculator,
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
  bangunAlokasiDariAnalisis,
  siarkanSync,
  type AlokasiWaktuBaris,
  type AnalisisAiData,
} from "../lib/ajarproStore";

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
  keterangan?: string;
  semester?: "1" | "2" | "Ganjil" | "Genap" | number;
  jp?: number;
  alokasiJp?: number;
  jumlahJp?: number;
  jumlahTp?: number;
  pertemuan?: number;
  perkiraanPertemuan?: number;
}

interface KalenderBulanItem {
  mingguTotal?: number;
  mingguTidakEfektif?: number;
  keterangan?: string;
}

interface BulanDef {
  key: string;
  nama: string;
  mingguTotal: number;
  mingguTidakEfektif: number;
  keterangan: string;
}

interface AlokasiDocxMingguSnapshot {
  semesterAktif?: "1" | "2";
  jpPerMinggu?: number;
  mingguEfektifSemester?: number;
  totalJpDidapatSemester?: number;
  kalenderSemester?: Record<string, KalenderBulanItem>;
  materiRows?: MateriMingguEfektifInput[];
  catatanSemester?: string;
}

const DOCX_MIME =
  "application/vnd.openxmlformats-officedocument.wordprocessingml.document";

const LOCK_KEY = "ajarpro_alokasi_locked";
const STORAGE_ALOKASI_DOCX = "ajarpro_alokasi_waktu_docx";
const EVENT_MINGGU_EFEKTIF = "ajarpro:minggu-efektif-updated";
const EVENT_KURIKULUM = "ajarpro:kurikulum-updated";

// Lebar konten A4 (11906 twips) - margin kiri/kanan (2 * 720 = 1440) = 10466 twips
const CONTENT_WIDTH_DXA = 10466;

const BULAN_GANJIL: BulanDef[] = [
  { key: "juli", nama: "Juli", mingguTotal: 4, mingguTidakEfektif: 2, keterangan: "MPLS & awal masuk" },
  { key: "agustus", nama: "Agustus", mingguTotal: 4, mingguTidakEfektif: 0, keterangan: "" },
  { key: "september", nama: "September", mingguTotal: 4, mingguTidakEfektif: 0, keterangan: "" },
  { key: "oktober", nama: "Oktober", mingguTotal: 5, mingguTidakEfektif: 0, keterangan: "" },
  { key: "november", nama: "November", mingguTotal: 4, mingguTidakEfektif: 0, keterangan: "" },
  { key: "desember", nama: "Desember", mingguTotal: 4, mingguTidakEfektif: 3, keterangan: "SAS & libur semester" },
];

const BULAN_GENAP: BulanDef[] = [
  { key: "januari", nama: "Januari", mingguTotal: 4, mingguTidakEfektif: 1, keterangan: "Awal semester genap" },
  { key: "februari", nama: "Februari", mingguTotal: 4, mingguTidakEfektif: 0, keterangan: "" },
  { key: "maret", nama: "Maret", mingguTotal: 5, mingguTidakEfektif: 1, keterangan: "Libur/kegiatan" },
  { key: "april", nama: "April", mingguTotal: 4, mingguTidakEfektif: 0, keterangan: "" },
  { key: "mei", nama: "Mei", mingguTotal: 4, mingguTidakEfektif: 0, keterangan: "" },
  { key: "juni", nama: "Juni", mingguTotal: 5, mingguTidakEfektif: 3, keterangan: "SAT & pembagian rapor" },
];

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

function petakanMateriUntukSemester(
  rawRows: MateriMingguEfektifInput[],
  sem: "1" | "2",
  jpMgg: number
): AlokasiWaktuBaris[] {
  const filtered = rawRows.filter(
    (r) => normalisasiSemester(r?.semester, sem) === sem
  );
  const list = filtered.length > 0 ? filtered : rawRows;

  return list
    .map((item, idx) => {
      const materi = String(
        item?.materi ?? item?.nama ?? item?.judul ?? item?.topik ?? ""
      ).trim();
      if (!materi) return null;
      const jp = Math.max(0, Number(item?.jp ?? item?.alokasiJp ?? 0) || 0);
      return {
        id: item?.id || `mat-${sem}-${idx + 1}`,
        materi,
        semester: normalisasiSemester(item?.semester, sem),
        jumlahTp: Math.max(1, Number(item?.jumlahTp) || 1),
        jp,
        perkiraanPertemuan: Math.max(1, Math.ceil(Math.max(1, jp) / jpMgg)),
      } satisfies AlokasiWaktuBaris;
    })
    .filter((r): r is AlokasiWaktuBaris => r !== null);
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
  text: string,
  opts?: {
    bold?: boolean;
    align?: (typeof AlignmentType)[keyof typeof AlignmentType];
    fill?: string;
    columnSpan?: number;
  }
) {
  return new TableCell({
    columnSpan: opts?.columnSpan,
    borders: CELL_BORDERS,
    shading: opts?.fill
      ? { type: ShadingType.CLEAR, color: "auto", fill: opts.fill }
      : undefined,
    children: [
      new Paragraph({
        alignment: opts?.align ?? AlignmentType.LEFT,
        spacing: { before: 40, after: 40 },
        children: [
          new TextRun({
            text,
            bold: opts?.bold,
            font: "Times New Roman",
            size: 20,
          }),
        ],
      }),
    ],
  });
}

export default function AnalisisAlokasiWaktu() {
  const [viewMode, setViewMode] = useState<"preview" | "edit">("preview");
  const [isExporting, setIsExporting] = useState(false);
  const [pesan, setPesan] = useState<string | null>(null);

  const [identitas, setIdentitas] = useState<IdentitasSnapshot>({});
  const [kurikulum, setKurikulum] = useState<KurikulumSnapshot>({});
  const [semesterAktif, setSemesterAktif] = useState<"1" | "2">("2");
  const [jpPerMinggu, setJpPerMinggu] = useState<number>(4);
  const [catatanSemester, setCatatanSemester] = useState<string>("");
  const [kalender, setKalender] = useState<Record<string, KalenderBulanItem>>({});
  const [rows, setRows] = useState<AlokasiWaktuBaris[]>([]);

  const muatData = useCallback((forceSync = false, overrideSem?: "1" | "2") => {
    const id = bacaJsonAman<IdentitasSnapshot>(AJARPRO_KEYS.identitas, {});
    const kur = bacaJsonAman<KurikulumSnapshot>(AJARPRO_KEYS.kurikulum, {});
    const docx = bacaJsonAman<AlokasiDocxMingguSnapshot>(STORAGE_ALOKASI_DOCX, {});
    const ana = bacaAnalisisAi();

    setIdentitas(id);
    setKurikulum(kur);

    const sem: "1" | "2" =
      overrideSem ??
      (docx.semesterAktif === "1" || docx.semesterAktif === "2"
        ? docx.semesterAktif
        : /genap/i.test(String(kur.semester || "")) || kur.semester === "2"
        ? "2"
        : "1");

    const jpMgg = Math.max(1, Number(docx.jpPerMinggu ?? kur.jpPerMinggu ?? 4) || 4);
    setSemesterAktif(sem);
    setJpPerMinggu(jpMgg);
    setCatatanSemester(String(docx.catatanSemester || ""));
    setKalender(docx.kalenderSemester || {});

    if (forceSync) {
      localStorage.removeItem(LOCK_KEY);
    }

    const rawRows =
      Array.isArray(docx.materiRows) && docx.materiRows.length > 0
        ? docx.materiRows
        : Array.isArray(kur.materiList) && kur.materiList.length > 0
        ? kur.materiList
        : [];

    if (rawRows.length > 0) {
      setRows(petakanMateriUntukSemester(rawRows, sem, jpMgg));
      if (forceSync) {
        setPesan("Disinkronkan penuh dari Minggu Efektif.");
        setTimeout(() => setPesan(null), 3000);
      }
      return;
    }

    const saved = bacaJsonAman<AlokasiWaktuBaris[]>(AJARPRO_KEYS.alokasiWaktu, []);
    if (saved.length > 0) {
      const filteredSaved = saved.filter(
        (r) => normalisasiSemester(r?.semester, sem) === sem
      );
      setRows(filteredSaved.length > 0 ? filteredSaved : saved);
      return;
    }
    if (ana?.tpList?.length) {
      setRows(bangunAlokasiDariAnalisis(ana.tpList));
    }
  }, []);

  const gantiSemesterAktif = (semBaru: "1" | "2") => {
    const labelSemester = semBaru === "2" ? "Genap (2)" : "Ganjil (1)";
    setKurikulum((prev) => ({ ...prev, semester: labelSemester }));
    localStorage.removeItem(LOCK_KEY);

    let alokasiBaru: Record<string, unknown> = {};
    try {
      const rawAlokasi = localStorage.getItem(STORAGE_ALOKASI_DOCX);
      const alokasiLama = rawAlokasi
        ? (JSON.parse(rawAlokasi) as Record<string, unknown>)
        : {};
      alokasiBaru = {
        ...alokasiLama,
        semesterAktif: semBaru,
        updatedAt: Date.now(),
      };
      localStorage.setItem(STORAGE_ALOKASI_DOCX, JSON.stringify(alokasiBaru));
    } catch {
      // Abaikan error penyimpanan alokasi
    }

    try {
      const rawKur = localStorage.getItem(AJARPRO_KEYS.kurikulum);
      const kurLama = rawKur ? (JSON.parse(rawKur) as Record<string, unknown>) : {};
      const kurBaru = {
        ...kurLama,
        semester: labelSemester,
        updatedAt: Date.now(),
      };
      localStorage.setItem(AJARPRO_KEYS.kurikulum, JSON.stringify(kurBaru));
      window.dispatchEvent(new CustomEvent(EVENT_KURIKULUM, { detail: kurBaru }));
    } catch {
      // Abaikan error penyimpanan kurikulum
    }

    window.dispatchEvent(
      new CustomEvent(EVENT_MINGGU_EFEKTIF, { detail: alokasiBaru })
    );
    muatData(false, semBaru);
    setPesan(`Semester diubah ke ${labelSemester}. Bulan & materi ikut diperbarui.`);
    setTimeout(() => setPesan(null), 3000);
  };

  useEffect(() => {
    muatData(false);
    const onSync = (ev: Event) => {
      const detail = (ev as CustomEvent<{ source?: string; sourceTab?: string }>)
        .detail;
      const src = detail?.source || detail?.sourceTab;
      if (src === "alokasi-waktu") return;
      localStorage.removeItem(LOCK_KEY);
      muatData(false);
    };
    const onStorage = () => {
      localStorage.removeItem(LOCK_KEY);
      muatData(false);
    };
    window.addEventListener("storage", onStorage);
    window.addEventListener("ajarpro:sync", onSync);
    window.addEventListener(EVENT_MINGGU_EFEKTIF, onSync);
    window.addEventListener(EVENT_KURIKULUM, onSync);
    return () => {
      window.removeEventListener("storage", onStorage);
      window.removeEventListener("ajarpro:sync", onSync);
      window.removeEventListener(EVENT_MINGGU_EFEKTIF, onSync);
      window.removeEventListener(EVENT_KURIKULUM, onSync);
    };
  }, [muatData]);

  const daftarBulan = semesterAktif === "1" ? BULAN_GANJIL : BULAN_GENAP;

  const rincianBulan = useMemo(
    () =>
      daftarBulan.map((b) => {
        const item = kalender[b.key];
        const mingguTotal = Number(item?.mingguTotal ?? b.mingguTotal) || 0;
        const mingguTidakEfektif =
          Number(item?.mingguTidakEfektif ?? b.mingguTidakEfektif) || 0;
        const mingguEfektif = Math.max(0, mingguTotal - mingguTidakEfektif);
        const keterangan =
          item?.keterangan !== undefined ? item.keterangan : b.keterangan;
        return {
          key: b.key,
          nama: b.nama,
          mingguTotal,
          mingguTidakEfektif,
          mingguEfektif,
          keterangan,
        };
      }),
    [daftarBulan, kalender]
  );

  const ringkasan = useMemo(() => {
    const totalMinggu = rincianBulan.reduce((s, b) => s + b.mingguTotal, 0);
    const totalTidakEfektif = rincianBulan.reduce(
      (s, b) => s + b.mingguTidakEfektif,
      0
    );
    const totalEfektif = rincianBulan.reduce((s, b) => s + b.mingguEfektif, 0);
    const totalJpDidapat = totalEfektif * Math.max(1, jpPerMinggu);
    const totalJpMateri = rows.reduce((s, r) => s + (Number(r.jp) || 0), 0);
    const selisihJp = totalJpDidapat - totalJpMateri;
    return {
      totalMinggu,
      totalTidakEfektif,
      totalEfektif,
      totalJpDidapat,
      totalJpMateri,
      selisihJp,
    };
  }, [rincianBulan, jpPerMinggu, rows]);

  const sesuaikanDenganMingguEfektif = () => {
    if (rows.length === 0) return;
    const targetJp = ringkasan.totalJpDidapat;
    const currentTotal = rows.reduce((s, r) => s + (Number(r.jp) || 0), 0);
    if (currentTotal <= 0) return;

    let allocated = 0;
    const next = rows.map((r, idx) => {
      const jpBaru =
        idx === rows.length - 1
          ? Math.max(1, targetJp - allocated)
          : Math.max(1, Math.round(((Number(r.jp) || 0) / currentTotal) * targetJp));
      if (idx < rows.length - 1) allocated += jpBaru;
      return {
        ...r,
        jp: jpBaru,
        perkiraanPertemuan: Math.max(1, Math.ceil(jpBaru / Math.max(1, jpPerMinggu))),
      };
    });

    setRows(next);
    setPesan(`JP disesuaikan ke ${targetJp} JP. Klik Simpan untuk mengunci.`);
    setTimeout(() => setPesan(null), 4000);
  };

  const simpan = () => {
    localStorage.setItem(AJARPRO_KEYS.alokasiWaktu, JSON.stringify(rows));
    localStorage.setItem(LOCK_KEY, "1");
    siarkanSync("alokasi-waktu");
    setPesan("Analisis Alokasi Waktu disimpan.");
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
  const labelSemester =
    semesterAktif === "2" ? "Genap (2)" : "Ganjil (1)";

  const downloadWord = async () => {
    if (isExporting) return;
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

      const tabelBulan = new Table({
        width: { size: 100, type: WidthType.PERCENTAGE },
        rows: [
          new TableRow({
            children: [
              makeCell("BULAN", { bold: true, align: AlignmentType.CENTER, fill: "E8EEF5" }),
              makeCell("JML MGG", { bold: true, align: AlignmentType.CENTER, fill: "E8EEF5" }),
              makeCell("TDK EFEKTIF", { bold: true, align: AlignmentType.CENTER, fill: "E8EEF5" }),
              makeCell("EFEKTIF", { bold: true, align: AlignmentType.CENTER, fill: "E8EEF5" }),
              makeCell("KETERANGAN", { bold: true, fill: "E8EEF5" }),
            ],
          }),
          ...rincianBulan.map((b) =>
            new TableRow({
              children: [
                makeCell(b.nama),
                makeCell(`${b.mingguTotal} mgg`, { align: AlignmentType.CENTER }),
                makeCell(`${b.mingguTidakEfektif} mgg`, { align: AlignmentType.CENTER }),
                makeCell(`${b.mingguEfektif} mgg`, { bold: true, align: AlignmentType.CENTER }),
                makeCell(b.keterangan || "-"),
              ],
            })
          ),
          new TableRow({
            children: [
              makeCell("Total (1 Semester)", { bold: true, fill: "E2E8F0" }),
              makeCell(`${ringkasan.totalMinggu} mgg`, { bold: true, align: AlignmentType.CENTER, fill: "E2E8F0" }),
              makeCell(`${ringkasan.totalTidakEfektif} mgg`, { bold: true, align: AlignmentType.CENTER, fill: "E2E8F0" }),
              makeCell(`${ringkasan.totalEfektif} mgg`, { bold: true, align: AlignmentType.CENTER, fill: "E2E8F0" }),
              makeCell(`JP Didapat: ${ringkasan.totalJpDidapat} JP`, { bold: true, fill: "E2E8F0" }),
            ],
          }),
        ],
      });

      const tabelMateri = new Table({
        width: { size: 100, type: WidthType.PERCENTAGE },
        rows: [
          new TableRow({
            children: [
              makeCell("NO", { bold: true, align: AlignmentType.CENTER, fill: "E8EEF5" }),
              makeCell("MATERI / MODUL AJAR", { bold: true, fill: "E8EEF5" }),
              makeCell("ALOKASI JP", { bold: true, align: AlignmentType.CENTER, fill: "E8EEF5" }),
              makeCell("EST. MINGGU", { bold: true, align: AlignmentType.CENTER, fill: "E8EEF5" }),
            ],
          }),
          ...rows.map((r, i) =>
            new TableRow({
              children: [
                makeCell(String(i + 1), { align: AlignmentType.CENTER }),
                makeCell(r.materi),
                makeCell(`${r.jp} JP`, { bold: true, align: AlignmentType.CENTER }),
                makeCell(`≈ ${(r.jp / Math.max(1, jpPerMinggu)).toFixed(1)} mgg`, { align: AlignmentType.CENTER }),
              ],
            })
          ),
          new TableRow({
            children: [
              makeCell(`TOTAL (${rows.length} MATERI)`, { bold: true, align: AlignmentType.CENTER, fill: "E2E8F0", columnSpan: 2 }),
              makeCell(`${ringkasan.totalJpMateri} JP`, { bold: true, align: AlignmentType.CENTER, fill: "E2E8F0" }),
              makeCell(`${ringkasan.totalEfektif} mgg`, { bold: true, align: AlignmentType.CENTER, fill: "E2E8F0" }),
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
                  new Paragraph({
                    alignment: AlignmentType.CENTER,
                    spacing: { before: 0, after: 20 },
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
                    spacing: { before: 0, after: 0 },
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
                    spacing: { before: 640, after: 0 },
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
                    spacing: { before: 20, after: 0 },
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
                    spacing: { before: 0, after: 20 },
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
                    spacing: { before: 0, after: 0 },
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
                    spacing: { before: 640, after: 0 },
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
                    spacing: { before: 20, after: 0 },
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
                margin: {
                  top: 720,
                  right: 720,
                  bottom: 720,
                  left: 720,
                },
              },
            },
            children: [
              kopTable,
              new Paragraph({
                alignment: AlignmentType.CENTER,
                spacing: { before: 200, after: 140 },
                children: [new TextRun({ text: "ANALISIS ALOKASI WAKTU", bold: true, font: "Times New Roman", size: 26 })],
              }),
              new Paragraph({
                spacing: { after: 120 },
                children: [
                  new TextRun({
                    text: `Mapel: ${mataPelajaran} | Kelas/Fase: ${kelasFase} | Semester: ${labelSemester} | TP: ${tahunAjaran}`,
                    font: "Times New Roman",
                    size: 21,
                  }),
                ],
              }),
              new Paragraph({ spacing: { before: 120, after: 80 }, children: [new TextRun({ text: `1. Rincian Minggu Efektif Semester ${labelSemester}`, bold: true, font: "Times New Roman", size: 22 })] }),
              tabelBulan,
              new Paragraph({ spacing: { before: 160 }, children: [new TextRun({ text: `2. Jumlah minggu efektif = ${ringkasan.totalMinggu} − ${ringkasan.totalTidakEfektif} = ${ringkasan.totalEfektif} Minggu`, bold: true, font: "Times New Roman", size: 21 })] }),
              new Paragraph({ spacing: { after: 140 }, children: [new TextRun({ text: `3. Jumlah jam efektif = ${ringkasan.totalEfektif} minggu × ${jpPerMinggu} JP = ${ringkasan.totalJpDidapat} JP`, bold: true, font: "Times New Roman", size: 21 })] }),
              new Paragraph({ spacing: { before: 120, after: 80 }, children: [new TextRun({ text: "4. Daftar Materi & JP (Acuan Modul Ajar)", bold: true, font: "Times New Roman", size: 22 })] }),
              tabelMateri,
              new Paragraph({ spacing: { before: 240, after: 0 } }),
              ttdTable,
            ],
          },
        ],
      });

      const blob = await Packer.toBlob(doc);
      triggerDownload(
        new Blob([blob], { type: DOCX_MIME }),
        `ANALISIS_ALOKASI_WAKTU_${tahunAjaran.replace("/", "-")}.docx`
      );
    } finally {
      setIsExporting(false);
    }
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
            onClick={() => window.print()}
            className="inline-flex items-center gap-1.5 rounded-xl px-3.5 py-2 text-xs font-bold text-slate-700 hover:bg-slate-100"
          >
            <Printer className="h-3.5 w-3.5" />
            <span>Cetak / PDF</span>
          </button>
          <button
            type="button"
            disabled={isExporting}
            onClick={downloadWord}
            className="inline-flex items-center gap-1.5 rounded-xl bg-indigo-600 px-3.5 py-2 text-xs font-bold text-white hover:bg-indigo-700 disabled:opacity-60"
          >
            <FileText className="h-3.5 w-3.5" />
            <span>Word (.docx)</span>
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

        <div className="flex flex-wrap items-center gap-2">
          <select
            aria-label="Pilih Semester"
            value={semesterAktif}
            onChange={(e) =>
              gantiSemesterAktif(e.target.value === "2" ? "2" : "1")
            }
            className="rounded-xl border border-slate-200 bg-white px-3.5 py-2 text-xs font-bold text-slate-800 shadow-sm focus:border-indigo-500 focus:outline-none"
          >
            <option value="1">Semester Ganjil (1) — Juli–Desember</option>
            <option value="2">Semester Genap (2) — Januari–Juni</option>
          </select>

          <button
            type="button"
            onClick={sesuaikanDenganMingguEfektif}
            className="inline-flex items-center gap-1.5 rounded-xl border border-indigo-200 bg-white px-3.5 py-2 text-xs font-bold text-indigo-700 shadow-sm hover:bg-indigo-50"
          >
            <Calculator className="h-4 w-4" />
            <span>Samakan Minggu Efektif</span>
          </button>
        </div>
      </div>

      {/* 4 Kartu Ringkasan */}
      <div className="grid grid-cols-2 gap-3 lg:grid-cols-4 print:hidden">
        <div className="rounded-2xl border border-slate-200 bg-white p-4 shadow-sm">
          <div className="text-xl font-extrabold text-indigo-700">
            {ringkasan.totalEfektif} Minggu
          </div>
          <div className="mt-0.5 text-xs text-slate-500">
            Dari {ringkasan.totalMinggu} minggu ({ringkasan.totalTidakEfektif} tdk efektif)
          </div>
        </div>
        <div className="rounded-2xl border border-indigo-200 bg-indigo-50/40 p-4 shadow-sm">
          <div className="text-xl font-extrabold text-indigo-900">
            {ringkasan.totalJpDidapat} JP
          </div>
          <div className="mt-0.5 text-xs text-indigo-700">
            {ringkasan.totalEfektif} minggu &times; {jpPerMinggu} JP/minggu
          </div>
        </div>
        <div className="rounded-2xl border border-slate-200 bg-white p-4 shadow-sm">
          <div className="text-xl font-extrabold text-emerald-700">
            {ringkasan.totalJpMateri} JP
          </div>
          <div className="mt-0.5 text-xs text-slate-500">
            {rows.length} materi di semester ini
          </div>
        </div>
        <div className="rounded-2xl border border-slate-200 bg-white p-4 shadow-sm">
          <div
            className={`text-xl font-extrabold ${
              ringkasan.selisihJp >= 0 ? "text-slate-900" : "text-rose-600"
            }`}
          >
            {ringkasan.selisihJp >= 0
              ? `+${ringkasan.selisihJp} JP`
              : `${ringkasan.selisihJp} JP`}
          </div>
          <div className="mt-0.5 text-xs text-slate-500">
            {ringkasan.selisihJp >= 0
              ? "Cukup / ada cadangan"
              : "Melebihi JP didapat"}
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
          className="mx-auto max-w-[880px] bg-white px-8 py-10 shadow-md border border-slate-200 print:shadow-none print:border-0 space-y-6"
          style={{ fontFamily: '"Times New Roman", Times, serif' }}
        >
          {/* Kop Sekolah */}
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

          <h3 className="text-center text-lg font-bold tracking-wider text-slate-900">
            ANALISIS ALOKASI WAKTU
          </h3>

          <table className="text-[15px] text-slate-900">
            <tbody>
              <tr>
                <td className="w-40 py-0.5 font-bold">Mata Pelajaran</td>
                <td className="w-5 text-center font-bold">:</td>
                <td>{mataPelajaran}</td>
              </tr>
              <tr>
                <td className="py-0.5 font-bold">Kelas / Fase</td>
                <td className="text-center font-bold">:</td>
                <td>{kelasFase}</td>
              </tr>
              <tr>
                <td className="py-0.5 font-bold">Semester</td>
                <td className="text-center font-bold">:</td>
                <td>{labelSemester}</td>
              </tr>
              <tr>
                <td className="py-0.5 font-bold">Tahun Pelajaran</td>
                <td className="text-center font-bold">:</td>
                <td>{tahunAjaran}</td>
              </tr>
              {catatanSemester && (
                <tr>
                  <td className="py-0.5 font-bold">Catatan</td>
                  <td className="text-center font-bold">:</td>
                  <td>{catatanSemester}</td>
                </tr>
              )}
            </tbody>
          </table>

          {/* 1. Rincian Minggu Efektif */}
          <div className="space-y-2">
            <h4 className="text-[15px] font-bold text-slate-900">
              1. Rincian Minggu Efektif Semester {labelSemester}
            </h4>
            <table className="w-full border-collapse border border-slate-900 text-[14px] text-slate-900">
              <thead>
                <tr className="bg-slate-100">
                  <th className="border border-slate-900 px-3 py-2 text-left">Bulan</th>
                  <th className="border border-slate-900 px-2.5 py-2 w-28 text-center">Jumlah Minggu</th>
                  <th className="border border-slate-900 px-2.5 py-2 w-28 text-center">Tidak Efektif</th>
                  <th className="border border-slate-900 px-2.5 py-2 w-28 text-center">Minggu Efektif</th>
                  <th className="border border-slate-900 px-3 py-2 text-left">Keterangan</th>
                </tr>
              </thead>
              <tbody>
                {rincianBulan.map((b) => (
                  <tr key={b.key}>
                    <td className="border border-slate-900 px-3 py-1.5 font-medium">{b.nama}</td>
                    <td className="border border-slate-900 px-2.5 py-1.5 text-center">{b.mingguTotal} minggu</td>
                    <td className="border border-slate-900 px-2.5 py-1.5 text-center text-rose-700">{b.mingguTidakEfektif} minggu</td>
                    <td className="border border-slate-900 px-2.5 py-1.5 text-center font-bold text-indigo-800">{b.mingguEfektif} minggu</td>
                    <td className="border border-slate-900 px-3 py-1.5">{b.keterangan || "-"}</td>
                  </tr>
                ))}
              </tbody>
              <tfoot>
                <tr className="bg-slate-100 font-bold">
                  <td className="border border-slate-900 px-3 py-2">Total (1 Semester)</td>
                  <td className="border border-slate-900 px-2.5 py-2 text-center">{ringkasan.totalMinggu} minggu</td>
                  <td className="border border-slate-900 px-2.5 py-2 text-center text-rose-700">{ringkasan.totalTidakEfektif} minggu</td>
                  <td className="border border-slate-900 px-2.5 py-2 text-center text-indigo-800">{ringkasan.totalEfektif} minggu</td>
                  <td className="border border-slate-900 px-3 py-2 text-emerald-800">Total JP Didapat: {ringkasan.totalJpDidapat} JP</td>
                </tr>
              </tfoot>
            </table>
          </div>

          {/* 2 & 3. Rumus */}
          <div className="space-y-3">
            <div className="space-y-1">
              <h4 className="text-[15px] font-bold text-slate-900">2. Jumlah minggu efektif</h4>
              <table className="w-full border-collapse border border-slate-900 text-[14px] text-slate-900">
                <tbody>
                  <tr>
                    <td className="border border-slate-900 w-56 px-3 py-1.5 font-medium">Jumlah minggu efektif</td>
                    <td className="border border-slate-900 w-10 px-2 py-1.5 text-center font-bold">=</td>
                    <td className="border border-slate-900 px-3 py-1.5">Jumlah Minggu Total &minus; Jumlah Minggu Tidak Efektif</td>
                  </tr>
                  <tr>
                    <td className="border border-slate-900 px-3 py-1.5 font-medium">Jumlah minggu efektif</td>
                    <td className="border border-slate-900 px-2 py-1.5 text-center font-bold">=</td>
                    <td className="border border-slate-900 px-3 py-1.5 font-bold text-indigo-800">
                      {ringkasan.totalMinggu} &minus; {ringkasan.totalTidakEfektif} = {ringkasan.totalEfektif} Minggu
                    </td>
                  </tr>
                </tbody>
              </table>
            </div>

            <div className="space-y-1">
              <h4 className="text-[15px] font-bold text-slate-900">3. Jumlah jam efektif</h4>
              <table className="w-full border-collapse border border-slate-900 text-[14px] text-slate-900">
                <tbody>
                  <tr>
                    <td className="border border-slate-900 w-56 px-3 py-1.5 font-medium">Jumlah jam efektif</td>
                    <td className="border border-slate-900 w-10 px-2 py-1.5 text-center font-bold">=</td>
                    <td className="border border-slate-900 px-3 py-1.5">Jumlah minggu efektif &times; Jumlah JP per minggu</td>
                  </tr>
                  <tr>
                    <td className="border border-slate-900 px-3 py-1.5 font-medium">Jumlah jam efektif</td>
                    <td className="border border-slate-900 px-2 py-1.5 text-center font-bold">=</td>
                    <td className="border border-slate-900 px-3 py-1.5 font-bold text-emerald-800">
                      {ringkasan.totalEfektif} minggu &times; {jpPerMinggu} JP = {ringkasan.totalJpDidapat} JP (Semester {labelSemester})
                    </td>
                  </tr>
                </tbody>
              </table>
            </div>
          </div>

          {/* 4. Daftar Materi & JP (Acuan Modul Ajar) */}
          <div className="space-y-2">
            <h4 className="text-[15px] font-bold text-slate-900">
              4. Daftar Materi &amp; JP (Acuan {rows.length} Modul Ajar)
            </h4>
            {viewMode === "preview" ? (
              <table className="w-full border-collapse border border-slate-900 text-[14px] text-slate-900">
                <thead>
                  <tr className="bg-slate-100">
                    <th className="border border-slate-900 px-2.5 py-2 w-12 text-center">NO</th>
                    <th className="border border-slate-900 px-3 py-2 text-left">Materi Pokok</th>
                    <th className="border border-slate-900 px-2.5 py-2 w-24 text-center">Alokasi JP</th>
                    <th className="border border-slate-900 px-2.5 py-2 w-28 text-center">Estimasi Mgg</th>
                  </tr>
                </thead>
                <tbody>
                  {rows.length === 0 ? (
                    <tr>
                      <td colSpan={4} className="border border-slate-900 px-4 py-5 text-center text-slate-500">
                        Belum ada materi diinput di Minggu Efektif.
                      </td>
                    </tr>
                  ) : (
                    rows.map((r, i) => (
                      <tr key={r.id}>
                        <td className="border border-slate-900 px-2.5 py-1.5 text-center">{i + 1}</td>
                        <td className="border border-slate-900 px-3 py-1.5 font-semibold">{r.materi}</td>
                        <td className="border border-slate-900 px-2.5 py-1.5 text-center font-bold">{r.jp} JP</td>
                        <td className="border border-slate-900 px-2.5 py-1.5 text-center">
                          &approx; {(r.jp / Math.max(1, jpPerMinggu)).toFixed(1)} mgg
                        </td>
                      </tr>
                    ))
                  )}
                </tbody>
                <tfoot>
                  <tr className="bg-slate-100 font-bold">
                    <td colSpan={2} className="border border-slate-900 px-3 py-2 text-right">
                      TOTAL ({rows.length} MATERI / MODUL AJAR)
                    </td>
                    <td className="border border-slate-900 px-2.5 py-2 text-center">{ringkasan.totalJpMateri} JP</td>
                    <td className="border border-slate-900 px-2.5 py-2 text-center">{ringkasan.totalEfektif} mgg</td>
                  </tr>
                </tfoot>
              </table>
            ) : (
              <div className="space-y-2 font-sans">
                <div className="flex justify-end">
                  <button
                    type="button"
                    onClick={() =>
                      setRows((prev) => [
                        ...prev,
                        {
                          id: `mat-${Date.now()}`,
                          materi: "Materi Baru",
                          semester: semesterAktif,
                          jumlahTp: 1,
                          jp: jpPerMinggu,
                          perkiraanPertemuan: 1,
                        },
                      ])
                    }
                    className="inline-flex items-center gap-1 rounded-xl bg-indigo-600 px-3 py-1.5 text-xs font-semibold text-white"
                  >
                    <Plus className="h-3.5 w-3.5" />
                    <span>Tambah Materi</span>
                  </button>
                </div>
                {rows.map((r, idx) => (
                  <div key={r.id} className="grid grid-cols-1 gap-2 rounded-xl border border-slate-200 bg-slate-50 p-2.5 md:grid-cols-12 items-center">
                    <input
                      type="text"
                      value={r.materi}
                      onChange={(e) => {
                        const next = [...rows];
                        next[idx] = { ...next[idx], materi: e.target.value };
                        setRows(next);
                      }}
                      className="md:col-span-7 rounded-lg border border-slate-200 bg-white px-2.5 py-1.5 text-xs"
                    />
                    <input
                      type="number"
                      min={0}
                      value={r.jp}
                      onChange={(e) => {
                        const jp = Math.max(0, Number(e.target.value) || 0);
                        const next = [...rows];
                        next[idx] = { ...next[idx], jp, perkiraanPertemuan: Math.max(1, Math.ceil(Math.max(1, jp) / Math.max(1, jpPerMinggu))) };
                        setRows(next);
                      }}
                      className="md:col-span-3 rounded-lg border border-slate-200 bg-white px-2 py-1.5 text-xs text-center"
                    />
                    <button
                      type="button"
                      onClick={() => setRows(rows.filter((_, i) => i !== idx))}
                      className="md:col-span-2 inline-flex items-center justify-center gap-1 rounded-lg border border-rose-200 bg-white px-2 py-1.5 text-xs font-semibold text-rose-600"
                    >
                      <Trash2 className="h-3.5 w-3.5" />
                      <span>Hapus</span>
                    </button>
                  </div>
                ))}
              </div>
            )}
          </div>

          {/* Blok Tanda Tangan */}
          <div className="pt-6 grid grid-cols-2 gap-8 text-[15px] text-slate-900">
            <div>
              <p>Mengetahui,</p>
              <p className="font-bold">Kepala Sekolah</p>
              <div className="h-16" />
              <p className="font-bold underline">{namaKepsek}</p>
              <p>NIP. {nipKepsek}</p>
            </div>
            <div className="text-right">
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