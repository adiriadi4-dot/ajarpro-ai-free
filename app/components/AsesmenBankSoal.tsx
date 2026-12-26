"use client";

import { useState, useEffect, useCallback, useMemo, useRef } from "react";
import {
  Save,
  RefreshCw,
  Printer,
  FileText,
  Database,
  FileSpreadsheet,
  Eye,
  Pencil,
  CheckCircle2,
  Wand2,
  Plus,
  Trash2,
  Copy,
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
  AlignmentType,
  BorderStyle,
  ShadingType,
  PageBreak,
  type ITableCellBorders,
} from "docx";

type JenisSoal = "pg" | "bs" | "jodoh" | "uraian";
type ModeJenisSoal =
  | "bloom_berjenjang"
  | "campuran"
  | "pg_only"
  | "bs_only"
  | "jodoh_only"
  | "uraian_only"
  | "pg_uraian"
  | "pg_bs";
type LevelKognitif = "L1 (C1-C2)" | "L2 (C3)" | "L3 (C4-C6)";
type BloomLevel = "C1" | "C2" | "C3" | "C4" | "C5" | "C6";
type JenjangSekolah = "sd" | "smp" | "sma";

interface TpItem {
  kode: string;
  materi: string;
  semester: "1" | "2";
  tp: string;
  jp: number;
  iktp: string[];
  urutanAtp: number;
}

interface AtpV1Record {
  id?: string;
  urutan?: number;
  kodeTp?: string;
  materi?: string;
  semester?: string | number;
  tp?: string;
  jp?: number;
}

interface IdentitasSnapshot {
  logoSekolah?: string;
  namaSekolah?: string;
  npsn?: string;
  alamatSekolah?: string;
  namaKepalaSekolah?: string;
  nipKepalaSekolah?: string;
  namaGuru?: string;
  nipGuru?: string;
  kotaTanggal?: string;
  tahunAjaran?: string;
}

interface KurikulumSnapshot {
  jenisKurikulum?: string;
  mataPelajaran?: string;
  kelas?: string;
  fase?: string;
  semester?: string;
  tahunAjaran?: string;
  materiList?: Array<{
    id: string;
    materi: string;
    semester: "1" | "2";
  }>;
}

interface AlokasiSnapshot {
  jpPerMinggu?: number;
  materiRows?: Array<{
    id: string;
    materi: string;
    semester: "1" | "2";
    jp: number;
  }>;
}

interface SoalItem {
  id: string;
  nomor: number;
  jenis: JenisSoal;
  level: LevelKognitif;
  bloom?: BloomLevel;
  tpKode: string;
  pertanyaan: string;
  opsi: string[];
  kunci: string;
  pembahasan: string;
  bobot: number;
}

interface PaketAsesmen {
  judulUjian: string;
  jenisAsesmen: "Formatif" | "Sumatif Lingkup Materi" | "STS / SAS";
  modeJenisSoal: ModeJenisSoal;
  hariTanggal: string;
  alokasiWaktu: string;
  semesterUjian: "Ganjil" | "Genap";
  jumlahSoal: number;
  tampilkanKunci: boolean;
  tampilkanLabelGuru: boolean;
  petunjukUmum: string[];
  soal: SoalItem[];
}

const STORAGE_IDENTITAS = "ajarpro_identitas";
const STORAGE_KURIKULUM = "ajarpro_kurikulum";
const STORAGE_ALOKASI = "ajarpro_alokasi_waktu_docx";
const STORAGE_ANALISIS = "ajarpro_analisis_ai";
const STORAGE_ATP_V1 = "ajarpro_atp_v1";
const STORAGE_ASESMEN = "ajarpro_asesmen_bank_soal_v3";

const DOCX_MIME =
  "application/vnd.openxmlformats-officedocument.wordprocessingml.document";

const LABEL_JENIS: Record<JenisSoal, string> = {
  pg: "Pilihan Ganda",
  bs: "Benar / Salah",
  jodoh: "Menjodohkan",
  uraian: "Uraian / Esai",
};

const BLOOM_VERBS: Record<BloomLevel, string[]> = {
  C1: ["mengingat", "menyebutkan", "mengidentifikasi", "mendefinisikan", "mendaftar"],
  C2: ["memahami", "menjelaskan", "mengklasifikasikan", "menguraikan", "membedakan", "meringkas"],
  C3: ["menerapkan", "menghitung", "menentukan", "menggunakan", "memecahkan"],
  C4: ["menganalisis", "membandingkan", "menghubungkan", "menyelidiki", "menguji"],
  C5: ["mengevaluasi", "menilai", "menyimpulkan", "membuktikan", "mengkritisi"],
  C6: ["mencipta", "merancang", "merumuskan", "membuat", "mengembangkan", "menyusun"],
};

function deteksiBloom(tpTeks: string, materi: string, indexFallback: number): BloomLevel {
  const gabungan = `${tpTeks} ${materi}`.toLowerCase();
  for (const b of ["C6", "C5", "C4", "C3", "C2", "C1"] as BloomLevel[]) {
    if (BLOOM_VERBS[b].some((v) => new RegExp(`\\b${v}`, "i").test(gabungan))) {
      return b;
    }
  }
  const siklus: BloomLevel[] = ["C1", "C2", "C3", "C4", "C5", "C6"];
  return siklus[indexFallback % siklus.length];
}

function jenisSoalDariBloom(bloom: BloomLevel, seq: number): JenisSoal {
  if (bloom === "C1") return seq % 3 === 0 ? "bs" : "pg";
  if (bloom === "C2") return seq % 4 === 0 ? "jodoh" : "pg";
  if (bloom === "C3") return seq % 3 === 0 ? "jodoh" : seq % 2 === 0 ? "uraian" : "pg";
  if (bloom === "C4" || bloom === "C5" || bloom === "C6") return "uraian";
  return "pg";
}

function levelDariBloom(bloom: BloomLevel): LevelKognitif {
  if (bloom === "C1" || bloom === "C2") return "L1 (C1-C2)";
  if (bloom === "C3") return "L2 (C3)";
  return "L3 (C4-C6)";
}

const MODE_JENIS_OPTIONS: Array<{ value: ModeJenisSoal; label: string; types: JenisSoal[] }> = [
  {
    value: "bloom_berjenjang",
    label: "Mengikuti Taksonomi Bloom (C1–C6 Otomatis)",
    types: ["pg", "bs", "jodoh", "uraian"],
  },
  {
    value: "campuran",
    label: "Campuran (PG + B/S + Jodoh + Uraian)",
    types: ["pg", "bs", "jodoh", "uraian"],
  },
  { value: "pg_only", label: "Pilihan Ganda Saja", types: ["pg"] },
  { value: "bs_only", label: "Benar / Salah Saja", types: ["bs"] },
  { value: "jodoh_only", label: "Menjodohkan Saja", types: ["jodoh"] },
  { value: "uraian_only", label: "Uraian / Esai Saja", types: ["uraian"] },
  { value: "pg_uraian", label: "PG + Uraian", types: ["pg", "uraian"] },
  { value: "pg_bs", label: "PG + Benar / Salah", types: ["pg", "bs"] },
];

const JUMLAH_SOAL_OPTIONS = [5, 10, 12, 15, 20, 25, 30, 40, 50];

const FASE_BY_JENJANG: Record<JenjangSekolah, string[]> = {
  sd: ["Fase A", "Fase B", "Fase C", "Fase D"],
  smp: ["Fase D"],
  sma: ["Fase E"],
};

const URUTAN_BAGIAN: JenisSoal[] = ["pg", "bs", "jodoh", "uraian"];
const ROMAWI = ["I", "II", "III", "IV"];

const CELL_BORDERS: ITableCellBorders = {
  top: { style: BorderStyle.SINGLE, size: 4, color: "000000" },
  bottom: { style: BorderStyle.SINGLE, size: 4, color: "000000" },
  left: { style: BorderStyle.SINGLE, size: 4, color: "000000" },
  right: { style: BorderStyle.SINGLE, size: 4, color: "000000" },
};

const NO_CELL_BORDERS: ITableCellBorders = {
  top: { style: BorderStyle.NONE, size: 0, color: "auto" },
  bottom: { style: BorderStyle.NONE, size: 0, color: "auto" },
  left: { style: BorderStyle.NONE, size: 0, color: "auto" },
  right: { style: BorderStyle.NONE, size: 0, color: "auto" },
};

const DEFAULT_PETUNJUK = [
  "Berdoalah terlebih dahulu sebelum mulai mengerjakan soal.",
  "Tuliskan Nama, Kelas, dan Nomor Absen pada kolom yang tersedia.",
  "Bacalah setiap butir soal dengan cermat sebelum memilih atau menuliskan jawaban.",
  "Kerjakan soal yang dianggap lebih mudah terlebih dahulu dengan jujur dan mandiri.",
  "Periksa kembali seluruh jawaban Anda sebelum dikumpulkan kepada pengawas.",
];

const TOPIK_FISIKA_FALLBACK = [
  "Kinematika, Dinamika, dan Besaran Fisis",
  "Vektor dan Analisis Gerak",
  "Usaha, Energi, dan Momentum",
  "Fluida, Kalor, dan Termodinamika",
  "Gelombang, Optik, dan Kelistrikan",
];

const SET_JODOH_VARIASI = [
  [
    "Besaran Vektor | A. Memiliki nilai dan arah (mis. gaya & kecepatan)",
    "Besaran Skalar | B. Hanya memiliki nilai & satuan (mis. massa & waktu)",
    "Analisis Dimensi | C. Uji konsistensi satuan persamaan fisis",
  ],
  [
    "Hukum Newton I | D. Kecenderungan mempertahankan keadaan gerak",
    "Hukum Newton II | E. Percepatan sebanding gaya & berbanding terbalik massa",
    "Hukum Newton III | F. Pasangan gaya aksi-reaksi pada dua benda berbeda",
  ],
  [
    "Kalibrasi Alat Ukur | G. Meminimalkan kesalahan sistematis pengukuran",
    "Ketidakpastian Relatif | H. Rasio ketelitian alat terhadap hasil ukur",
    "Evaluasi Eksperimen | I. Membandingkan data percobaan dengan model teori",
  ],
];

function keTeksAman(val: unknown): string {
  if (typeof val === "string") return val.trim();
  if (typeof val === "number" || typeof val === "boolean") return String(val);
  if (val && typeof val === "object") {
    const obj = val as Record<string, unknown>;
    for (const k of ["teks", "tp", "materi", "label", "nama", "kode"]) {
      if (typeof obj[k] === "string" && obj[k].trim()) return obj[k].trim();
    }
  }
  return "";
}

function bersihkanMateriAman(materi: unknown, mapel: string, idx: number): string {
  const raw = keTeksAman(materi);
  if (!raw || /konsep dkk\.?$/i.test(raw)) {
    if (/fisika/i.test(mapel)) {
      return TOPIK_FISIKA_FALLBACK[idx % TOPIK_FISIKA_FALLBACK.length];
    }
    return `Topik Inti ${mapel} Bagian ${(idx % 4) + 1}`;
  }
  return raw.replace(/\s*dkk\.?$/i, "").trim() || raw;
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

function csvEscape(val: string | number) {
  const str = String(val ?? "").replace(/"/g, '""');
  return `"${str}"`;
}

function parseDataUrlImage(src?: string): { data: Uint8Array; type: "png" | "jpg" } | null {
  if (!src || !src.startsWith("data:image/")) return null;
  const match = src.match(/^data:image\/(png|jpeg|jpg);base64,(.+)$/i);
  if (!match) return null;
  try {
    const ext = match[1].toLowerCase() === "png" ? "png" : "jpg";
    const binary = atob(match[2]);
    const bytes = new Uint8Array(binary.length);
    for (let i = 0; i < binary.length; i++) {
      bytes[i] = binary.charCodeAt(i);
    }
    return { data: bytes, type: ext };
  } catch {
    return null;
  }
}

function normalizeIdentitas(raw: Record<string, unknown>): IdentitasSnapshot {
  const pick = (...keys: string[]) => {
    for (const k of keys) {
      const val = raw[k];
      if (typeof val === "string" && val.trim()) return val.trim();
    }
    return undefined;
  };

  return {
    logoSekolah: pick("logoSekolah", "logo", "logoUrl", "logo_sekolah"),
    namaSekolah: pick("namaSekolah", "nama_sekolah", "sekolah"),
    npsn: pick("npsn", "NPSN"),
    alamatSekolah: pick("alamatSekolah", "alamat_sekolah", "alamat"),
    namaKepalaSekolah: pick(
      "namaKepalaSekolah",
      "kepalaSekolah",
      "nama_kepala_sekolah",
      "kepsek"
    ),
    nipKepalaSekolah: pick("nipKepalaSekolah", "nipKepsek", "nip_kepala_sekolah"),
    namaGuru: pick("namaGuru", "guruMapel", "nama_guru", "guru"),
    nipGuru: pick("nipGuru", "nip_guru"),
    kotaTanggal: pick("kotaTanggal", "kota_tanggal", "tanggalCetak", "tempatTanggal"),
    tahunAjaran: pick("tahunAjaran", "tahun_ajaran", "tp"),
  };
}

function getKurikulumLabel(jenisKurikulum?: string) {
  const raw = (jenisKurikulum || "Kurikulum Merdeka").trim();
  const low = raw.toLowerCase();
  if (low.includes("k13") || low.includes("2013")) return "Kurikulum 2013";
  if (low.includes("cinta") || low.includes("kbc") || low.includes("kemenag")) {
    return "Kurikulum Berbasis Cinta (KBC) / Deep Learning";
  }
  return raw.toLowerCase().includes("deep") ? raw : `${raw} — Deep Learning`;
}

function urutkanDanNomori(soalList: SoalItem[]): SoalItem[] {
  const sorted = [...soalList].sort(
    (a, b) => URUTAN_BAGIAN.indexOf(a.jenis) - URUTAN_BAGIAN.indexOf(b.jenis)
  );
  return sorted.map((s, idx) => ({ ...s, nomor: idx + 1 }));
}

function getTypesByMode(mode: ModeJenisSoal): JenisSoal[] {
  return MODE_JENIS_OPTIONS.find((m) => m.value === mode)?.types ?? ["pg"];
}

function generateSoalBank(
  tpList: TpItem[],
  mapel: string,
  mode: ModeJenisSoal,
  jumlahSoal: number
): SoalItem[] {
  const aktifJenis = getTypesByMode(mode);
  const sumberTp: TpItem[] =
    tpList.length > 0
      ? tpList
      : TOPIK_FISIKA_FALLBACK.map((materi, idx) => ({
          kode: `TP-${idx + 1}`,
          materi,
          semester: idx < 3 ? "1" : "2",
          tp: `Memahami dan menerapkan ${materi}.`,
          jp: 8,
          iktp: ["Mengidentifikasi konsep", "Menganalisis data", "Menyelesaikan masalah"],
          urutanAtp: idx + 1,
        }));

  const pgTemplates = [
    (materi: string, iktp: string, kode: string) => ({
      q: `Pada kajian ${materi} (${mapel}, acuan ${kode}), indikator "${iktp}" paling tepat ditunjukkan oleh ....`,
      opsi: [
        `Penjelasan yang didukung satuan baku serta bukti pengamatan ${materi}`,
        `Dugaan sepihak tanpa menguji syarat berlakunya`,
        `Kesimpulan yang bertolak belakang dengan hukum dasar ${materi}`,
        `Angka acak yang tidak berkaitan dengan variabel percobaan`,
      ],
      kunci: "A",
      bahas: `Sesuai ${kode}, ketepatan ${materi} menuntut kesesuaian bukti, satuan, dan konteks.`,
    }),
    (materi: string, iktp: string, kode: string) => ({
      q: `Seorang siswa menafsirkan grafik hasil percobaan ${materi} untuk memenuhi indikator "${iktp}". Langkah paling kritis agar tidak keliru adalah ....`,
      opsi: [
        `Mengabaikan kemiringan kurva dan langsung menyalin kesimpulan buku`,
        `Memeriksa perubahan variabel, satuan sumbu, dan batas ketelitian alat`,
        `Menghapus titik data yang menyimpang tanpa catatan verifikasi`,
        `Mengganti satuan SI menjadi satuan tidak baku di tengah perhitungan`,
      ],
      kunci: "B",
      bahas: `Analisis grafik pada ${materi} (${kode}) wajib memverifikasi variabel, satuan, dan ketelitian.`,
    }),
    (materi: string, iktp: string, kode: string) => ({
      q: `Dalam penerapan teknologi berbasis ${materi}, manakah keputusan rekayasa yang paling mencerminkan indikator "${iktp}"?`,
      opsi: [
        `Menggunakan asumsi ideal tanpa memperhitungkan rugi-rugi sistem`,
        `Menukar komponen utama tanpa mengecek kesesuaian spesifikasi`,
        `Menyesuaikan model ${materi} dengan kondisi nyata lalu menguji ulang hasilnya`,
        `Menghentikan pengukuran saat satu uji awal belum stabil`,
      ],
      kunci: "C",
      bahas: `Penerapan ${kode} menuntut validasi model terhadap kondisi nyata dan uji ulang.`,
    }),
  ];

  const bsTemplates = [
    (materi: string, iktp: string, benar: boolean) =>
      benar
        ? `Uji ketelitian pada ${materi} memerlukan pencatatan satuan dan kondisi awal agar indikator "${iktp}" dapat diverifikasi.`
        : `Dalam ${materi}, indikator "${iktp}" tetap sah meskipun seluruh variabel kontrol diabaikan saat pengukuran.`,
    (materi: string, iktp: string, benar: boolean) =>
      benar
        ? `Perbandingan dua hasil percobaan ${materi} sebaiknya mempertimbangkan ketidakpastian alat sebelum menarik kesimpulan.`
        : `Hasil perhitungan tunggal tanpa pemeriksaan dimensi sudah cukup membuktikan penguasaan "${iktp}" pada ${materi}.`,
  ];

  const uraianByBloom: Record<
    "C3" | "C4" | "C5" | "C6",
    (materi: string, iktp: string, kode: string) => string
  > = {
    C3: (materi, iktp, kode) =>
      `Hitung dan terapkan konsep ${materi} (${kode}) untuk menyelesaikan kasus "${iktp}" secara runtut beserta satuannya.`,
    C4: (materi, iktp, kode) =>
      `Bandingkan dua kondisi berbeda pada ${materi} (${kode}) dan uraikan pola perubahan yang memengaruhi "${iktp}".`,
    C5: (materi, iktp, kode) =>
      `Nilai kelayakan kesimpulan percobaan pada ${materi} (${kode}) terkait "${iktp}", lalu jelaskan dasar pertimbangannya.`,
    C6: (materi, iktp, kode) =>
      `Rancang langkah percobaan atau model solusi sederhana pada ${materi} (${kode}) untuk memenuhi "${iktp}" secara terukur.`,
  };

  const hasil: SoalItem[] = [];
  const counterJenis: Record<JenisSoal, number> = {
    pg: 0,
    bs: 0,
    jodoh: 0,
    uraian: 0,
  };

  for (let i = 0; i < jumlahSoal; i++) {
    const tpItem = sumberTp[i % sumberTp.length];
    const materi = bersihkanMateriAman(tpItem.materi, mapel, i);
    const kode = keTeksAman(tpItem.kode) || `TP-${(i % 6) + 1}`;
    const bloom = deteksiBloom(tpItem.tp || "", materi, i);
    const level = levelDariBloom(bloom);

    const jenis: JenisSoal =
      mode === "bloom_berjenjang"
        ? jenisSoalDariBloom(bloom, counterJenis.pg + counterJenis.uraian + i)
        : aktifJenis[i % aktifJenis.length];

    const iktpList = Array.isArray(tpItem.iktp) ? tpItem.iktp.map(keTeksAman).filter(Boolean) : [];
    const iktp =
      iktpList.length > 0
        ? iktpList[i % iktpList.length]
        : i % 2 === 0
        ? `Menganalisis ${materi}`
        : `Mengevaluasi penerapan ${materi}`;
    const nomor = i + 1;
    const seq = counterJenis[jenis]++;

    if (jenis === "pg") {
      const tpl = pgTemplates[seq % pgTemplates.length](materi, iktp, kode);
      hasil.push({
        id: `soal-${Date.now()}-${nomor}`,
        nomor,
        jenis,
        level,
        bloom,
        tpKode: kode,
        pertanyaan: tpl.q,
        opsi: tpl.opsi,
        kunci: tpl.kunci,
        pembahasan: tpl.bahas,
        bobot: 5,
      });
    } else if (jenis === "bs") {
      const benar = seq % 2 === 0;
      const pernyataan = bsTemplates[seq % bsTemplates.length](materi, iktp, benar);
      hasil.push({
        id: `soal-${Date.now()}-${nomor}`,
        nomor,
        jenis,
        level,
        bloom,
        tpKode: kode,
        pertanyaan: pernyataan,
        opsi: ["Benar", "Salah"],
        kunci: benar ? "Benar" : "Salah",
        pembahasan: benar
          ? `Benar: selaras dengan ${kode} (${materi}) dan prinsip verifikasi data.`
          : `Salah: kesimpulan ${materi} (${kode}) tidak boleh mengabaikan variabel kontrol atau bukti.`,
        bobot: 5,
      });
    } else if (jenis === "jodoh") {
      const setPairs = SET_JODOH_VARIASI[seq % SET_JODOH_VARIASI.length];
      const kunciMap =
        seq % 3 === 0 ? "1-A, 2-B, 3-C" : seq % 3 === 1 ? "1-D, 2-E, 3-F" : "1-G, 2-H, 3-I";
      hasil.push({
        id: `soal-${Date.now()}-${nomor}`,
        nomor,
        jenis,
        level,
        bloom,
        tpKode: kode,
        pertanyaan: `Pasangkan konsep pada paket ${seq + 1} (terkait ${materi}, ${kode}) dengan keterangan yang paling tepat.`,
        opsi: setPairs,
        kunci: kunciMap,
        pembahasan: `Cocokkan setiap konsep dengan karakteristik utamanya (${kunciMap}) pada ${kode}.`,
        bobot: 5,
      });
    } else {
      const bloomUraian: "C3" | "C4" | "C5" | "C6" =
        bloom === "C3" || bloom === "C4" || bloom === "C5" || bloom === "C6" ? bloom : "C4";
      const qUraian = uraianByBloom[bloomUraian](materi, iktp, kode);
      hasil.push({
        id: `soal-${Date.now()}-${nomor}`,
        nomor,
        jenis,
        level,
        bloom,
        tpKode: kode,
        pertanyaan: qUraian,
        opsi: [],
        kunci: `Memuat definisi akurat, langkah/analisis logis sesuai ${kode}, dan contoh kontekstual yang relevan.`,
        pembahasan: `Rubrik (10 poin): 4 poin ketepatan konsep ${materi}, 4 poin analisis/argumen, 2 poin contoh & satuan.`,
        bobot: 10,
      });
    }
  }

  return urutkanDanNomori(hasil);
}

function makeCell(
  text: string,
  opts?: {
    bold?: boolean;
    align?: (typeof AlignmentType)[keyof typeof AlignmentType];
    fill?: string;
    widthPct?: number;
    borders?: ITableCellBorders;
    size?: number;
  }
) {
  const lines = String(text ?? "").split("\n");
  return new TableCell({
    borders: opts?.borders ?? CELL_BORDERS,
    width: opts?.widthPct ? { size: opts.widthPct, type: WidthType.PERCENTAGE } : undefined,
    shading: opts?.fill
      ? { type: ShadingType.CLEAR, color: "auto", fill: opts.fill }
      : undefined,
    children: [
      new Paragraph({
        alignment: opts?.align ?? AlignmentType.LEFT,
        spacing: { before: 35, after: 35 },
        children: lines.map(
          (line, idx) =>
            new TextRun({
              text: line,
              break: idx > 0 ? 1 : 0,
              bold: opts?.bold,
              font: "Times New Roman",
              size: opts?.size ?? 20,
            })
        ),
      }),
    ],
  });
}

export default function AsesmenBankSoal() {
  const [viewMode, setViewMode] = useState<"preview" | "edit">("preview");
  const [isExporting, setIsExporting] = useState(false);
  const [pesan, setPesan] = useState<string | null>(null);
  const [faseOverride, setFaseOverride] = useState<string>("");
  const skipSyncRef = useRef(false);

  const [identitas, setIdentitas] = useState<IdentitasSnapshot>({});
  const [kurikulum, setKurikulum] = useState<KurikulumSnapshot>({});
  const [tpList, setTpList] = useState<TpItem[]>([]);

  const [paket, setPaket] = useState<PaketAsesmen>({
    judulUjian: "SUMATIF LINGKUP MATERI",
    jenisAsesmen: "Sumatif Lingkup Materi",
    modeJenisSoal: "bloom_berjenjang",
    hariTanggal: "............................",
    alokasiWaktu: "90 Menit",
    semesterUjian: "Ganjil",
    jumlahSoal: 12,
    tampilkanKunci: true,
    tampilkanLabelGuru: false,
    petunjukUmum: DEFAULT_PETUNJUK,
    soal: [],
  });

  const muatSumber = useCallback(() => {
    try {
      const rawId = JSON.parse(localStorage.getItem(STORAGE_IDENTITAS) || "{}") as Record<
        string,
        unknown
      >;
      const id = normalizeIdentitas(rawId);
      const kur = JSON.parse(localStorage.getItem(STORAGE_KURIKULUM) || "{}") as KurikulumSnapshot;
      const alo = JSON.parse(localStorage.getItem(STORAGE_ALOKASI) || "{}") as AlokasiSnapshot;
      const ana = JSON.parse(localStorage.getItem(STORAGE_ANALISIS) || "{}") as {
        tpList?: TpItem[];
      };
      const atpV1 = JSON.parse(localStorage.getItem(STORAGE_ATP_V1) || "[]") as AtpV1Record[];

      const mapelAktif = keTeksAman(kur.mataPelajaran) || "Fisika";
      setIdentitas(id);
      setKurikulum(kur);

      let tps: TpItem[] = [];
      if (Array.isArray(atpV1) && atpV1.length > 0) {
        tps = atpV1.map((item, i) => ({
          kode: keTeksAman(item.kodeTp) || `TP-${i + 1}`,
          materi: bersihkanMateriAman(item.materi, mapelAktif, i),
          semester: String(item.semester) === "2" ? "2" : "1",
          tp: keTeksAman(item.tp),
          jp: Number(item.jp) || 8,
          iktp: [],
          urutanAtp: Number(item.urutan) || i + 1,
        }));
      } else if (Array.isArray(ana.tpList) && ana.tpList.length > 0) {
        tps = ana.tpList.map((item, i) => ({
          ...item,
          kode: keTeksAman(item.kode) || `TP-${i + 1}`,
          materi: bersihkanMateriAman(item.materi, mapelAktif, i),
          tp: keTeksAman(item.tp),
          iktp: Array.isArray(item.iktp) ? item.iktp.map(keTeksAman).filter(Boolean) : [],
        }));
      } else if (Array.isArray(alo.materiRows) && alo.materiRows.length > 0) {
        tps = alo.materiRows
          .filter((r) => keTeksAman(r.materi))
          .map((r, i) => ({
            kode: `TP-${i + 1}`,
            materi: bersihkanMateriAman(r.materi, mapelAktif, i),
            semester: r.semester === "2" ? "2" : "1",
            tp: "",
            jp: Number(r.jp) || 8,
            iktp: [],
            urutanAtp: i + 1,
          }));
      } else if (Array.isArray(kur.materiList) && kur.materiList.length > 0) {
        tps = kur.materiList
          .filter((m) => keTeksAman(m.materi))
          .map((m, i) => ({
            kode: `TP-${i + 1}`,
            materi: bersihkanMateriAman(m.materi, mapelAktif, i),
            semester: m.semester === "2" ? "2" : "1",
            tp: "",
            jp: 8,
            iktp: [],
            urutanAtp: i + 1,
          }));
      }
      setTpList(tps);

      const savedPaket = JSON.parse(
        localStorage.getItem(STORAGE_ASESMEN) || "null"
      ) as PaketAsesmen | null;

      const adaDuplikatLama =
        Array.isArray(savedPaket?.soal) &&
        savedPaket.soal.some((s) => /konsep dkk\.?/i.test(keTeksAman(s.pertanyaan)));

      if (
        savedPaket &&
        Array.isArray(savedPaket.soal) &&
        savedPaket.soal.length > 0 &&
        !adaDuplikatLama
      ) {
        setPaket({
          ...savedPaket,
          modeJenisSoal: savedPaket.modeJenisSoal || "bloom_berjenjang",
          petunjukUmum:
            Array.isArray(savedPaket.petunjukUmum) && savedPaket.petunjukUmum.length > 0
              ? savedPaket.petunjukUmum
              : DEFAULT_PETUNJUK,
          soal: urutkanDanNomori(savedPaket.soal),
        });
      } else {
        const modeAwal = savedPaket?.modeJenisSoal || "bloom_berjenjang";
        const jumlahAwal = savedPaket?.jumlahSoal || 12;
        setPaket((prev) => ({
          ...prev,
          modeJenisSoal: modeAwal,
          jumlahSoal: jumlahAwal,
          judulUjian: `SUMATIF LINGKUP MATERI — ${mapelAktif.toUpperCase()}`,
          semesterUjian: kur.semester === "2" || kur.semester === "Genap" ? "Genap" : "Ganjil",
          soal: generateSoalBank(tps, mapelAktif, modeAwal, jumlahAwal),
        }));
      }
    } catch {
      // Abaikan error localStorage
    }
  }, []);

  useEffect(() => {
    muatSumber();
    const onSync = () => {
      if (skipSyncRef.current) {
        skipSyncRef.current = false;
        return;
      }
      muatSumber();
    };
    window.addEventListener("storage", onSync);
    window.addEventListener("ajarpro:identitas-updated", onSync);
    window.addEventListener("ajarpro:sync", onSync);
    return () => {
      window.removeEventListener("storage", onSync);
      window.removeEventListener("ajarpro:identitas-updated", onSync);
      window.removeEventListener("ajarpro:sync", onSync);
    };
  }, [muatSumber]);

  const mapel = kurikulum.mataPelajaran || "Fisika";
  const kelas = kurikulum.kelas || "XI";
  const jenjangAktif: JenjangSekolah = useMemo(() => {
    const nama = identitas.namaSekolah || "";
    if (/\b(sd|mi)\b/i.test(nama)) return "sd";
    if (/\b(smp|mts)\b/i.test(nama)) return "smp";
    return "sma";
  }, [identitas.namaSekolah]);

  const opsiFase = useMemo(() => {
    const dasar = FASE_BY_JENJANG[jenjangAktif];
    const faseKurikulum = (kurikulum.fase || "").trim();
    return faseKurikulum && !dasar.includes(faseKurikulum)
      ? [...dasar, faseKurikulum]
      : dasar;
  }, [jenjangAktif, kurikulum.fase]);

  const fase = faseOverride || kurikulum.fase || opsiFase[0] || "Fase E";
  const tahunAjaran = identitas.tahunAjaran || kurikulum.tahunAjaran || "2026/2027";
  const kurLabel = useMemo(
    () => getKurikulumLabel(kurikulum.jenisKurikulum),
    [kurikulum.jenisKurikulum]
  );

  const grupSoal = useMemo(() => {
    return URUTAN_BAGIAN.map((jenis) => ({
      jenis,
      label: LABEL_JENIS[jenis],
      items: paket.soal.filter((s) => s.jenis === jenis),
    })).filter((g) => g.items.length > 0);
  }, [paket.soal]);

  const totalBobot = useMemo(
    () => paket.soal.reduce((acc, s) => acc + (Number(s.bobot) || 0), 0),
    [paket.soal]
  );

  const applyGenerator = (nextMode: ModeJenisSoal, nextJumlah: number) => {
    const soalBaru = generateSoalBank(tpList, mapel, nextMode, nextJumlah);
    setPaket((prev) => ({
      ...prev,
      modeJenisSoal: nextMode,
      jumlahSoal: nextJumlah,
      soal: soalBaru,
    }));
  };

  const simpanPaket = () => {
    skipSyncRef.current = true;
    localStorage.setItem(STORAGE_ASESMEN, JSON.stringify(paket));
    setPesan(`Tersimpan ${paket.soal.length} soal ke Bank Soal (localStorage).`);
    setTimeout(() => setPesan(null), 3000);
  };

  const exportCbtJson = () => {
    const payload = {
      platform: "ajarpro-cbt-v1",
      exportedAt: new Date().toISOString(),
      sekolah: {
        nama: identitas.namaSekolah || "SMA Islam Plus Musthofa Kamal",
        npsn: identitas.npsn || "70014086",
        tahunAjaran,
      },
      kurikulum: kurLabel,
      mataPelajaran: mapel,
      kelas,
      fase,
      ujian: {
        judul: paket.judulUjian,
        jenis: paket.jenisAsesmen,
        modeJenisSoal: paket.modeJenisSoal,
        hariTanggal: paket.hariTanggal,
        alokasiWaktu: paket.alokasiWaktu,
        semester: paket.semesterUjian,
        totalSoal: paket.soal.length,
        totalBobot,
      },
      items: paket.soal.map((s) => ({
        id: s.id,
        number: s.nomor,
        type: s.jenis,
        level: s.level,
        bloom: s.bloom || "",
        tp_code: s.tpKode,
        question: s.pertanyaan,
        options: s.opsi,
        answer_key: s.kunci,
        explanation: s.pembahasan,
        points: s.bobot,
      })),
    };
    const safeName = mapel.replace(/[^a-zA-Z0-9_-]+/g, "_");
    triggerDownload(
      new Blob([JSON.stringify(payload, null, 2)], { type: "application/json" }),
      `CBT_${safeName}_${paket.soal.length}_SOAL.json`
    );
  };

  const exportGoogleFormsCsv = () => {
    const rows = [
      [
        "No",
        "Bagian",
        "Tipe_Google_Forms",
        "Level",
        "Kode_TP",
        "Pertanyaan",
        "Opsi_A",
        "Opsi_B",
        "Opsi_C",
        "Opsi_D",
        "Kunci_Jawaban",
        "Poin",
        "Pembahasan",
      ].map(csvEscape),
      ...paket.soal.map((s) => {
        const gType =
          s.jenis === "pg" || s.jenis === "bs"
            ? "MULTIPLE_CHOICE"
            : s.jenis === "jodoh"
            ? "CHECKBOX_GRID"
            : "PARAGRAPH_TEXT";
        return [
          s.nomor,
          LABEL_JENIS[s.jenis],
          gType,
          s.level,
          s.tpKode,
          s.pertanyaan,
          s.opsi[0] || "",
          s.opsi[1] || "",
          s.opsi[2] || "",
          s.opsi[3] || "",
          s.kunci,
          s.bobot,
          s.pembahasan,
        ].map(csvEscape);
      }),
    ];
    const csv = "\uFEFF" + rows.map((r) => r.join(",")).join("\r\n");
    const safeName = mapel.replace(/[^a-zA-Z0-9_-]+/g, "_");
    triggerDownload(
      new Blob([csv], { type: "text/csv;charset=utf-8" }),
      `GOOGLE_FORMS_${safeName}_${paket.soal.length}_SOAL.csv`
    );
  };

  const copyAppsScript = async () => {
    const script = `function buatFormDariBankSoal() {
  const form = FormApp.create("${paket.judulUjian.replace(/"/g, '\\"')}");
  form.setIsQuiz(true);
  form.addTextItem().setTitle("Nama Lengkap").setRequired(true);
  form.addTextItem().setTitle("Kelas").setRequired(true);
  form.addTextItem().setTitle("Nomor Absen").setRequired(true);
  const data = ${JSON.stringify(
    paket.soal.map((s) => ({
      jenis: s.jenis,
      pertanyaan: s.pertanyaan,
      opsi: s.opsi,
      kunci: s.kunci,
      bobot: s.bobot,
    }))
  )};
  data.forEach((item, idx) => {
    if (item.jenis === "pg" || item.jenis === "bs") {
      const q = form.addMultipleChoiceItem();
      q.setTitle((idx + 1) + ". " + item.pertanyaan);
      const opts = item.opsi.length ? item.opsi : ["Benar", "Salah"];
      q.setChoices(opts.map((o, i) => q.createChoice(o, String.fromCharCode(65 + i) === item.kunci || o === item.kunci)));
      q.setPoints(item.bobot || 4);
    } else {
      const q = form.addParagraphTextItem();
      q.setTitle((idx + 1) + ". " + item.pertanyaan);
      q.setPoints(item.bobot || 10);
    }
  });
  Logger.log("URL Edit Form: " + form.getEditUrl());
}`;
    try {
      await navigator.clipboard.writeText(script);
      setPesan("Apps Script Google Forms tersalin. Tempel di script.google.com lalu jalankan.");
    } catch {
      setPesan("Gagal menyalin otomatis; gunakan ekspor CSV Google Forms.");
    }
    setTimeout(() => setPesan(null), 4000);
  };

  const downloadWordSoal = async () => {
    if (isExporting || paket.soal.length === 0) return;
    setIsExporting(true);
    try {
      const namaSekolah = identitas.namaSekolah || "SMA Islam Plus Musthofa Kamal";
      const namaKepsek = identitas.namaKepalaSekolah || "M. Irwan, S.Pd., Gr.";
      const namaGuru = identitas.namaGuru || "M. Riadi, S.Pd., Gr.";
      const kotaTanggal = identitas.kotaTanggal || "Montong Baik, 13 Juli 2026";
      const logoParsed = parseDataUrlImage(identitas.logoSekolah);

      const kopTable = new Table({
        width: { size: 100, type: WidthType.PERCENTAGE },
        rows: [
          new TableRow({
            children: [
              new TableCell({
                borders: NO_CELL_BORDERS,
                width: { size: logoParsed ? 18 : 1, type: WidthType.PERCENTAGE },
                children: logoParsed
                  ? [
                      new Paragraph({
                        alignment: AlignmentType.CENTER,
                        children: [
                          new ImageRun({
                            data: logoParsed.data,
                            type: logoParsed.type,
                            transformation: { width: 70, height: 70 },
                          }),
                        ],
                      }),
                    ]
                  : [new Paragraph("")],
              }),
              new TableCell({
                borders: NO_CELL_BORDERS,
                width: { size: logoParsed ? 82 : 99, type: WidthType.PERCENTAGE },
                children: [
                  new Paragraph({
                    alignment: AlignmentType.CENTER,
                    children: [
                      new TextRun({
                        text: "YAYASAN PENDIDIKAN ISLAM MUSTHOFA KAMAL",
                        bold: true,
                        font: "Times New Roman",
                        size: 21,
                      }),
                    ],
                  }),
                  new Paragraph({
                    alignment: AlignmentType.CENTER,
                    children: [
                      new TextRun({
                        text: namaSekolah.toUpperCase(),
                        bold: true,
                        font: "Times New Roman",
                        size: 26,
                      }),
                    ],
                  }),
                  new Paragraph({
                    alignment: AlignmentType.CENTER,
                    children: [
                      new TextRun({
                        text: `NPSN: ${identitas.npsn || "70014086"} "TERAKREDITASI A"`,
                        font: "Times New Roman",
                        size: 18,
                      }),
                    ],
                  }),
                  new Paragraph({
                    alignment: AlignmentType.CENTER,
                    border: {
                      bottom: { style: BorderStyle.DOUBLE, size: 12, color: "000000", space: 4 },
                    },
                    children: [
                      new TextRun({
                        text:
                          identitas.alamatSekolah ||
                          "Jl. Montong Gading-Perian Desa Montong Betok Kec. Montong Gading Kab. Lombok Timur",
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

      const identitasUjianTable = new Table({
        width: { size: 100, type: WidthType.PERCENTAGE },
        rows: [
          new TableRow({
            children: [
              makeCell("Mata Pelajaran", { bold: true, widthPct: 20, borders: NO_CELL_BORDERS, size: 19 }),
              makeCell(`: ${mapel}`, { widthPct: 30, borders: NO_CELL_BORDERS, size: 19 }),
              makeCell("Hari / Tanggal", { bold: true, widthPct: 20, borders: NO_CELL_BORDERS, size: 19 }),
              makeCell(`: ${paket.hariTanggal}`, { widthPct: 30, borders: NO_CELL_BORDERS, size: 19 }),
            ],
          }),
          new TableRow({
            children: [
              makeCell("Kelas / Fase", { bold: true, widthPct: 20, borders: NO_CELL_BORDERS, size: 19 }),
              makeCell(`: ${kelas} / ${fase}`, { widthPct: 30, borders: NO_CELL_BORDERS, size: 19 }),
              makeCell("Alokasi Waktu", { bold: true, widthPct: 20, borders: NO_CELL_BORDERS, size: 19 }),
              makeCell(`: ${paket.alokasiWaktu}`, { widthPct: 30, borders: NO_CELL_BORDERS, size: 19 }),
            ],
          }),
          new TableRow({
            children: [
              makeCell("Semester / TA", { bold: true, widthPct: 20, borders: NO_CELL_BORDERS, size: 19 }),
              makeCell(`: ${paket.semesterUjian} / ${tahunAjaran}`, {
                widthPct: 30,
                borders: NO_CELL_BORDERS,
                size: 19,
              }),
              makeCell("Nama / Absen", { bold: true, widthPct: 20, borders: NO_CELL_BORDERS, size: 19 }),
              makeCell(": ............................ / ......", {
                widthPct: 30,
                borders: NO_CELL_BORDERS,
                size: 19,
              }),
            ],
          }),
        ],
      });

      const bodyElements: (Paragraph | Table)[] = [
        kopTable,
        new Paragraph({
          alignment: AlignmentType.CENTER,
          spacing: { before: 120, after: 40 },
          children: [
            new TextRun({
              text: paket.judulUjian.toUpperCase(),
              bold: true,
              font: "Times New Roman",
              size: 24,
            }),
          ],
        }),
        new Paragraph({
          alignment: AlignmentType.CENTER,
          spacing: { after: 100 },
          children: [
            new TextRun({
              text: `${paket.jenisAsesmen} • ${kurLabel}`,
              font: "Times New Roman",
              size: 19,
            }),
          ],
        }),
        identitasUjianTable,
        new Paragraph({
          spacing: { before: 100, after: 40 },
          border: {
            top: { style: BorderStyle.SINGLE, size: 6, color: "000000", space: 4 },
          },
          children: [
            new TextRun({
              text: "PETUNJUK UMUM:",
              bold: true,
              font: "Times New Roman",
              size: 20,
            }),
          ],
        }),
        ...paket.petunjukUmum.map(
          (p, i) =>
            new Paragraph({
              indent: { left: 260 },
              spacing: { before: 15, after: 15 },
              children: [
                new TextRun({
                  text: `${i + 1}. ${p}`,
                  font: "Times New Roman",
                  size: 19,
                }),
              ],
            })
        ),
      ];

      grupSoal.forEach((grup, gIdx) => {
        bodyElements.push(
          new Paragraph({
            spacing: { before: 160, after: 60 },
            shading: { type: ShadingType.CLEAR, color: "auto", fill: "E8EEF5" },
            children: [
              new TextRun({
                text: ` ${ROMAWI[gIdx] || gIdx + 1}. ${grup.label.toUpperCase()}`,
                bold: true,
                font: "Times New Roman",
                size: 21,
              }),
            ],
          })
        );

        if (grup.jenis === "bs") {
          bodyElements.push(
            new Table({
              width: { size: 100, type: WidthType.PERCENTAGE },
              rows: [
                new TableRow({
                  children: [
                    makeCell("No", { bold: true, fill: "F1F5F9", align: AlignmentType.CENTER, widthPct: 8 }),
                    makeCell("Pernyataan", { bold: true, fill: "F1F5F9", widthPct: 72 }),
                    makeCell("Benar", { bold: true, fill: "F1F5F9", align: AlignmentType.CENTER, widthPct: 10 }),
                    makeCell("Salah", { bold: true, fill: "F1F5F9", align: AlignmentType.CENTER, widthPct: 10 }),
                  ],
                }),
                ...grup.items.map(
                  (s) =>
                    new TableRow({
                      children: [
                        makeCell(String(s.nomor), { align: AlignmentType.CENTER, widthPct: 8 }),
                        makeCell(s.pertanyaan, { widthPct: 72 }),
                        makeCell("☐", { align: AlignmentType.CENTER, widthPct: 10 }),
                        makeCell("☐", { align: AlignmentType.CENTER, widthPct: 10 }),
                      ],
                    })
                ),
              ],
            })
          );
          return;
        }

        grup.items.forEach((s) => {
          bodyElements.push(
            new Paragraph({
              spacing: { before: 90, after: 30 },
              children: [
                new TextRun({
                  text: `${s.nomor}. ${s.pertanyaan}`,
                  font: "Times New Roman",
                  size: 20,
                }),
              ],
            })
          );
          if (s.jenis === "pg") {
            s.opsi.forEach((o, idx) => {
              bodyElements.push(
                new Paragraph({
                  indent: { left: 320 },
                  spacing: { before: 15, after: 15 },
                  children: [
                    new TextRun({
                      text: `${String.fromCharCode(65 + idx)}. ${o}`,
                      font: "Times New Roman",
                      size: 20,
                    }),
                  ],
                })
              );
            });
          } else if (s.jenis === "jodoh") {
            const rows = s.opsi.map((line, idx) => {
              const [kiri = "", kanan = ""] = line.split("|").map((x) => x.trim());
              return new TableRow({
                children: [
                  makeCell(`${idx + 1}. ${kiri}`, { widthPct: 48 }),
                  makeCell(kanan, { widthPct: 52 }),
                ],
              });
            });
            bodyElements.push(
              new Table({
                width: { size: 100, type: WidthType.PERCENTAGE },
                rows: [
                  new TableRow({
                    children: [
                      makeCell("Premis", { bold: true, fill: "F1F5F9", widthPct: 48 }),
                      makeCell("Pilihan Pasangan", { bold: true, fill: "F1F5F9", widthPct: 52 }),
                    ],
                  }),
                  ...rows,
                ],
              })
            );
          } else {
            bodyElements.push(
              new Paragraph({
                indent: { left: 320 },
                spacing: { before: 40, after: 60 },
                children: [
                  new TextRun({
                    text: "Jawab:\n........................................................................................................................\n........................................................................................................................",
                    font: "Times New Roman",
                    size: 19,
                  }),
                ],
              })
            );
          }
        });
      });

      if (paket.tampilkanKunci) {
        bodyElements.push(new Paragraph({ children: [new PageBreak()] }));
        bodyElements.push(
          new Paragraph({
            alignment: AlignmentType.CENTER,
            spacing: { after: 100 },
            children: [
              new TextRun({
                text: `KUNCI JAWABAN, PEMBAHASAN & PEDOMAN PENSKORAN (TOTAL SKOR: ${totalBobot})`,
                bold: true,
                font: "Times New Roman",
                size: 22,
              }),
            ],
          })
        );
        bodyElements.push(
          new Table({
            width: { size: 100, type: WidthType.PERCENTAGE },
            rows: [
              new TableRow({
                children: [
                  makeCell("No", { bold: true, fill: "E8EEF5", align: AlignmentType.CENTER, widthPct: 7 }),
                  makeCell("Bagian", { bold: true, fill: "E8EEF5", widthPct: 16 }),
                  makeCell("Kunci", { bold: true, fill: "E8EEF5", widthPct: 20 }),
                  makeCell("Pembahasan / Rubrik", { bold: true, fill: "E8EEF5", widthPct: 47 }),
                  makeCell("Skor", { bold: true, fill: "E8EEF5", align: AlignmentType.CENTER, widthPct: 10 }),
                ],
              }),
              ...paket.soal.map(
                (s) =>
                  new TableRow({
                    children: [
                      makeCell(String(s.nomor), { align: AlignmentType.CENTER, widthPct: 7 }),
                      makeCell(LABEL_JENIS[s.jenis], { widthPct: 16 }),
                      makeCell(s.kunci, { bold: true, widthPct: 20 }),
                      makeCell(s.pembahasan, { widthPct: 47 }),
                      makeCell(String(s.bobot), { align: AlignmentType.CENTER, widthPct: 10 }),
                    ],
                  })
              ),
            ],
          })
        );
      }

      bodyElements.push(new Paragraph({ spacing: { before: 280 } }));
      bodyElements.push(
        new Table({
          width: { size: 100, type: WidthType.PERCENTAGE },
          rows: [
            new TableRow({
              children: [
                makeCell(
                  `Mengetahui,\nKepala Sekolah\n\n\n\n${namaKepsek}${
                    identitas.nipKepalaSekolah ? `\nNIP. ${identitas.nipKepalaSekolah}` : ""
                  }`,
                  { align: AlignmentType.CENTER, widthPct: 47, borders: NO_CELL_BORDERS }
                ),
                makeCell("", { widthPct: 6, borders: NO_CELL_BORDERS }),
                makeCell(
                  `${kotaTanggal}\nGuru Mata Pelajaran\n\n\n\n${namaGuru}${
                    identitas.nipGuru ? `\nNIP. ${identitas.nipGuru}` : ""
                  }`,
                  { align: AlignmentType.CENTER, widthPct: 47, borders: NO_CELL_BORDERS }
                ),
              ],
            }),
          ],
        })
      );

      const doc = new Document({
        sections: [
          {
            properties: {
              page: {
                size: { width: 12240, height: 18720 },
                margin: { top: 820, bottom: 820, left: 960, right: 960 },
              },
            },
            children: bodyElements,
          },
        ],
      });

      const blob = await Packer.toBlob(doc);
      const buf = await blob.arrayBuffer();
      const safeName = mapel.replace(/[^a-zA-Z0-9_-]+/g, "_");
      triggerDownload(
        new Blob([new Uint8Array(buf)], { type: DOCX_MIME }),
        `NASKAH_SOAL_${safeName}_${paket.soal.length}_SOAL.docx`
      );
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
              <Database className="h-5 w-5" />
            </div>
            <div>
              <h3 className="text-lg font-bold text-slate-800">
                Asesmen &amp; Bank Soal ({paket.soal.length} Butir &middot; Skor {totalBobot})
              </h3>
              <p className="text-xs text-slate-500">
                {identitas.namaSekolah || "SMA Islam Plus Musthofa Kamal"} &middot; {mapel} &middot;{" "}
                {kurLabel}
              </p>
            </div>
          </div>

          <div className="flex flex-wrap items-center gap-2">
            <div className="inline-flex rounded-xl border border-slate-200 bg-slate-50 p-1">
              <button
                type="button"
                onClick={() => setViewMode("preview")}
                className={`inline-flex items-center gap-1.5 rounded-lg px-3 py-1.5 text-xs font-semibold ${
                  viewMode === "preview" ? "bg-slate-900 text-white" : "text-slate-700"
                }`}
              >
                <Eye className="h-3.5 w-3.5" />
                <span>Naskah Soal</span>
              </button>
              <button
                type="button"
                onClick={() => setViewMode("edit")}
                className={`inline-flex items-center gap-1.5 rounded-lg px-3 py-1.5 text-xs font-semibold ${
                  viewMode === "edit" ? "bg-indigo-600 text-white" : "text-slate-700"
                }`}
              >
                <Pencil className="h-3.5 w-3.5" />
                <span>Edit Butir</span>
              </button>
            </div>

            <button
              type="button"
              onClick={muatSumber}
              className="inline-flex items-center gap-1.5 rounded-xl border border-slate-200 px-3 py-2 text-xs font-semibold text-slate-700 hover:bg-slate-50"
            >
              <RefreshCw className="h-4 w-4" />
              <span>Sinkron ATP</span>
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
              onClick={downloadWordSoal}
              className="inline-flex items-center gap-1.5 rounded-xl bg-indigo-600 px-3.5 py-2 text-xs font-semibold text-white hover:bg-indigo-700 disabled:opacity-60"
            >
              <FileText className="h-4 w-4" />
              <span>Word (.docx)</span>
            </button>
            <button
              type="button"
              onClick={exportCbtJson}
              className="inline-flex items-center gap-1.5 rounded-xl bg-slate-900 px-3.5 py-2 text-xs font-semibold text-white hover:bg-slate-800"
            >
              <Database className="h-4 w-4" />
              <span>CBT (.json)</span>
            </button>
            <button
              type="button"
              onClick={exportGoogleFormsCsv}
              className="inline-flex items-center gap-1.5 rounded-xl bg-amber-600 px-3.5 py-2 text-xs font-semibold text-white hover:bg-amber-700"
            >
              <FileSpreadsheet className="h-4 w-4" />
              <span>Google Forms (.csv)</span>
            </button>
            <button
              type="button"
              onClick={copyAppsScript}
              className="inline-flex items-center gap-1.5 rounded-xl border border-indigo-200 bg-indigo-50 px-3 py-2 text-xs font-semibold text-indigo-800 hover:bg-indigo-100"
            >
              <Copy className="h-4 w-4" />
              <span>Script Form</span>
            </button>
            <button
              type="button"
              onClick={simpanPaket}
              className="inline-flex items-center gap-1.5 rounded-xl bg-emerald-600 px-4 py-2 text-xs font-semibold text-white hover:bg-emerald-700"
            >
              <Save className="h-4 w-4" />
              <span>Simpan</span>
            </button>
          </div>
        </div>

        <div className="space-y-3 rounded-xl border border-slate-200 bg-slate-50 p-4 print:hidden">
          <div className="grid grid-cols-1 gap-3 md:grid-cols-6">
            <div>
              <label className="mb-1 block text-xs font-bold text-slate-700">Jenis Asesmen</label>
              <select
                value={paket.jenisAsesmen}
                onChange={(e) =>
                  setPaket((p) => ({
                    ...p,
                    jenisAsesmen: e.target.value as PaketAsesmen["jenisAsesmen"],
                  }))
                }
                className="w-full rounded-xl border border-slate-200 bg-white px-3 py-2 text-xs font-semibold"
              >
                <option value="Formatif">Formatif</option>
                <option value="Sumatif Lingkup Materi">Sumatif Lingkup Materi</option>
                <option value="STS / SAS">STS / SAS</option>
              </select>
            </div>

            <div>
              <label className="mb-1 block text-xs font-bold text-slate-700">Fase Jenjang</label>
              <select
                value={fase}
                onChange={(e) => setFaseOverride(e.target.value)}
                className="w-full rounded-xl border border-slate-200 bg-white px-3 py-2 text-xs font-semibold"
              >
                {opsiFase.map((f) => (
                  <option key={f} value={f}>
                    {f}
                  </option>
                ))}
              </select>
            </div>

            <div className="md:col-span-2">
              <label className="mb-1 block text-xs font-bold text-slate-700">Jenis Soal</label>
              <select
                value={paket.modeJenisSoal}
                onChange={(e) => {
                  const nextMode = e.target.value as ModeJenisSoal;
                  applyGenerator(nextMode, paket.jumlahSoal);
                }}
                className="w-full rounded-xl border border-slate-200 bg-white px-3 py-2 text-xs font-semibold"
              >
                {MODE_JENIS_OPTIONS.map((opt) => (
                  <option key={opt.value} value={opt.value}>
                    {opt.label}
                  </option>
                ))}
              </select>
            </div>

            <div>
              <label className="mb-1 block text-xs font-bold text-slate-700">Jumlah Soal</label>
              <select
                value={paket.jumlahSoal}
                onChange={(e) => {
                  const nextJumlah = Number(e.target.value) || 12;
                  applyGenerator(paket.modeJenisSoal, nextJumlah);
                }}
                className="w-full rounded-xl border border-slate-200 bg-white px-3 py-2 text-xs font-semibold"
              >
                {JUMLAH_SOAL_OPTIONS.map((n) => (
                  <option key={n} value={n}>
                    {n} Soal
                  </option>
                ))}
              </select>
            </div>

            <div className="flex items-end">
              <button
                type="button"
                onClick={() => applyGenerator(paket.modeJenisSoal, paket.jumlahSoal)}
                className="w-full inline-flex items-center justify-center gap-1.5 rounded-xl bg-slate-900 px-3 py-2 text-xs font-bold text-white hover:bg-slate-800"
              >
                <Wand2 className="h-3.5 w-3.5" />
                <span>Generate Ulang</span>
              </button>
            </div>
          </div>

          <div className="grid grid-cols-1 gap-3 md:grid-cols-3">
            <div>
              <label className="mb-1 block text-xs font-bold text-slate-700">Judul Naskah</label>
              <input
                type="text"
                value={paket.judulUjian}
                onChange={(e) => setPaket((p) => ({ ...p, judulUjian: e.target.value }))}
                className="w-full rounded-xl border border-slate-200 bg-white px-3 py-2 text-xs font-semibold"
              />
            </div>
            <div>
              <label className="mb-1 block text-xs font-bold text-slate-700">Hari / Tanggal</label>
              <input
                type="text"
                value={paket.hariTanggal}
                onChange={(e) => setPaket((p) => ({ ...p, hariTanggal: e.target.value }))}
                className="w-full rounded-xl border border-slate-200 bg-white px-3 py-2 text-xs font-semibold"
              />
            </div>
            <div>
              <label className="mb-1 block text-xs font-bold text-slate-700">Alokasi Waktu</label>
              <input
                type="text"
                value={paket.alokasiWaktu}
                onChange={(e) => setPaket((p) => ({ ...p, alokasiWaktu: e.target.value }))}
                className="w-full rounded-xl border border-slate-200 bg-white px-3 py-2 text-xs font-semibold"
              />
            </div>
          </div>

          <div className="flex flex-wrap items-center gap-4 text-xs font-semibold text-slate-700">
            <label className="inline-flex items-center gap-1.5 cursor-pointer">
              <input
                type="checkbox"
                checked={paket.tampilkanLabelGuru}
                onChange={(e) =>
                  setPaket((p) => ({ ...p, tampilkanLabelGuru: e.target.checked }))
                }
              />
              <span>Tampilkan kode TP/Level (Guru)</span>
            </label>
            <label className="inline-flex items-center gap-1.5 cursor-pointer">
              <input
                type="checkbox"
                checked={paket.tampilkanKunci}
                onChange={(e) => setPaket((p) => ({ ...p, tampilkanKunci: e.target.checked }))}
              />
              <span>Sertakan Kunci Jawaban</span>
            </label>
          </div>
        </div>

        {pesan && (
          <div className="flex items-center gap-2 rounded-xl border border-emerald-200 bg-emerald-50 px-4 py-3 text-xs font-semibold text-emerald-800 print:hidden">
            <CheckCircle2 className="h-4 w-4" />
            <span>{pesan}</span>
          </div>
        )}

        {viewMode === "preview" && (
          <div className="overflow-x-auto rounded-xl bg-slate-100/80 p-4 print:bg-white print:p-0">
            <div className="mx-auto w-full max-w-[215.9mm] border border-slate-300 bg-white px-[18mm] py-[16mm] font-serif text-[11pt] leading-[1.3] text-black shadow-md space-y-4">
              <div className="flex items-center gap-4 border-b-[3px] border-double border-black pb-2 text-center">
                {identitas.logoSekolah && (
                  <img
                    src={identitas.logoSekolah}
                    alt="Logo Sekolah"
                    onError={(e) => {
                      e.currentTarget.style.display = "none";
                    }}
                    className="h-16 w-16 object-contain shrink-0"
                  />
                )}
                <div className="flex-1">
                  <p className="text-[10.5pt] font-bold uppercase">
                    YAYASAN PENDIDIKAN ISLAM MUSTHOFA KAMAL
                  </p>
                  <p className="text-[14pt] font-bold uppercase">
                    {identitas.namaSekolah || "SMA ISLAM PLUS MUSTHOFA KAMAL"}
                  </p>
                  <p className="text-[9.5pt]">
                    NPSN: {identitas.npsn || "70014086"} &quot;TERAKREDITASI A&quot;
                  </p>
                  <p className="text-[9.5pt]">
                    {identitas.alamatSekolah ||
                      "Jl. Montong Gading-Perian Desa Montong Betok Kec. Montong Gading Kab. Lombok Timur"}
                  </p>
                </div>
              </div>

              <div className="text-center">
                <h2 className="text-[13pt] font-bold uppercase">{paket.judulUjian}</h2>
                <p className="text-[10pt]">
                  {paket.jenisAsesmen} &middot; {kurLabel}
                </p>
              </div>

              <table className="w-full text-[10pt] border-b border-black pb-2">
                <tbody>
                  <tr>
                    <td className="font-bold w-[18%] py-0.5">Mata Pelajaran</td>
                    <td className="w-[32%]">: {mapel}</td>
                    <td className="font-bold w-[18%]">Hari / Tanggal</td>
                    <td className="w-[32%]">: {paket.hariTanggal}</td>
                  </tr>
                  <tr>
                    <td className="font-bold py-0.5">Kelas / Fase</td>
                    <td>
                      : {kelas} / {fase}
                    </td>
                    <td className="font-bold">Alokasi Waktu</td>
                    <td>: {paket.alokasiWaktu}</td>
                  </tr>
                  <tr>
                    <td className="font-bold py-0.5">Semester / TA</td>
                    <td>
                      : {paket.semesterUjian} / {tahunAjaran}
                    </td>
                    <td className="font-bold">Nama / Absen</td>
                    <td>: .............................. / ......</td>
                  </tr>
                </tbody>
              </table>

              <div className="rounded border border-slate-300 bg-slate-50/60 px-3 py-2 text-[9.5pt]">
                <p className="font-bold uppercase mb-1">Petunjuk Umum:</p>
                <ol className="list-decimal pl-5 space-y-0.5">
                  {paket.petunjukUmum.map((pt, i) => (
                    <li key={i}>{pt}</li>
                  ))}
                </ol>
              </div>

              <div className="space-y-4">
                {grupSoal.map((grup, gIdx) => (
                  <div key={grup.jenis} className="space-y-2.5">
                    <h3 className="bg-[#e8eef5] px-2.5 py-1 font-bold uppercase text-[10.5pt]">
                      {ROMAWI[gIdx] || gIdx + 1}. {grup.label}
                    </h3>

                    {grup.jenis === "bs" ? (
                      <table className="w-full border-collapse border border-black text-[10pt]">
                        <thead>
                          <tr className="bg-slate-50">
                            <th className="border border-black px-2 py-1 w-[7%]">No</th>
                            <th className="border border-black px-2 py-1 text-left">Pernyataan</th>
                            <th className="border border-black px-2 py-1 w-[10%]">Benar</th>
                            <th className="border border-black px-2 py-1 w-[10%]">Salah</th>
                          </tr>
                        </thead>
                        <tbody>
                          {grup.items.map((s) => (
                            <tr key={s.id}>
                              <td className="border border-black px-2 py-1.5 text-center">
                                {s.nomor}
                              </td>
                              <td className="border border-black px-2 py-1.5">
                                {keTeksAman(s.pertanyaan)}
                                {paket.tampilkanLabelGuru && (
                                  <span className="ml-1.5 text-[8.5pt] font-sans text-indigo-700 print:hidden">
                                    [{s.level} &middot; {s.tpKode} &middot; Bobot {s.bobot}]
                                  </span>
                                )}
                              </td>
                              <td className="border border-black px-2 py-1.5 text-center">☐</td>
                              <td className="border border-black px-2 py-1.5 text-center">☐</td>
                            </tr>
                          ))}
                        </tbody>
                      </table>
                    ) : (
                      <div className="space-y-3">
                        {grup.items.map((s) => (
                          <div key={s.id} className="text-[10.5pt]">
                            <p className="font-normal">
                              <span className="font-bold mr-1.5">{s.nomor}.</span>
                              {keTeksAman(s.pertanyaan)}
                              {paket.tampilkanLabelGuru && (
                                <span className="ml-1.5 text-[8.5pt] font-sans text-indigo-700 print:hidden">
                                  [{s.level} &middot; {s.tpKode} &middot; Bobot {s.bobot}]
                                </span>
                              )}
                            </p>
                            {s.jenis === "pg" && s.opsi.length > 0 && (
                              <div className="pl-6 mt-1 space-y-0.5 text-[10pt]">
                                {s.opsi.map((o, idx) => (
                                  <p key={idx}>
                                    <span className="font-semibold">
                                      {String.fromCharCode(65 + idx)}.
                                    </span>{" "}
                                    {keTeksAman(o)}
                                  </p>
                                ))}
                              </div>
                            )}
                            {s.jenis === "jodoh" && s.opsi.length > 0 && (
                              <table className="w-full border-collapse border border-black text-[9.5pt] mt-1.5">
                                <thead>
                                  <tr className="bg-slate-50">
                                    <th className="border border-black px-2 py-1 w-1/2 text-left">
                                      Premis
                                    </th>
                                    <th className="border border-black px-2 py-1 w-1/2 text-left">
                                      Pilihan Pasangan
                                    </th>
                                  </tr>
                                </thead>
                                <tbody>
                                  {s.opsi.map((line, idx) => {
                                    const [kiri = "", kanan = ""] = keTeksAman(line)
                                      .split("|")
                                      .map((x) => x.trim());
                                    return (
                                      <tr key={idx}>
                                        <td className="border border-black px-2 py-1">
                                          {idx + 1}. {kiri}
                                        </td>
                                        <td className="border border-black px-2 py-1">{kanan}</td>
                                      </tr>
                                    );
                                  })}
                                </tbody>
                              </table>
                            )}
                            {s.jenis === "uraian" && (
                              <div className="pl-6 mt-1.5 space-y-2 text-[9.5pt] text-slate-400">
                                <p>Jawab:</p>
                                <div className="border-b border-dotted border-slate-500 h-4" />
                                <div className="border-b border-dotted border-slate-500 h-4" />
                              </div>
                            )}
                          </div>
                        ))}
                      </div>
                    )}
                  </div>
                ))}
              </div>

              {paket.tampilkanKunci && (
                <div className="pt-4 mt-4 border-t-2 border-dashed border-slate-400">
                  <p className="font-bold uppercase text-center bg-[#e8eef5] py-1 mb-2">
                    Kunci Jawaban, Pembahasan &amp; Pedoman Penskoran (Total Skor: {totalBobot})
                  </p>
                  <table className="w-full border-collapse border border-black text-[9.5pt]">
                    <thead>
                      <tr className="bg-slate-50">
                        <th className="border border-black px-2 py-1 w-[7%]">No</th>
                        <th className="border border-black px-2 py-1 w-[16%]">Bagian</th>
                        <th className="border border-black px-2 py-1 w-[18%]">Kunci</th>
                        <th className="border border-black px-2 py-1">Pembahasan / Rubrik</th>
                        <th className="border border-black px-2 py-1 w-[9%]">Skor</th>
                      </tr>
                    </thead>
                    <tbody>
                      {paket.soal.map((s) => (
                        <tr key={s.id}>
                          <td className="border border-black px-2 py-1 text-center">{s.nomor}</td>
                          <td className="border border-black px-2 py-1">{LABEL_JENIS[s.jenis]}</td>
                          <td className="border border-black px-2 py-1 font-bold">{s.kunci}</td>
                          <td className="border border-black px-2 py-1">{s.pembahasan}</td>
                          <td className="border border-black px-2 py-1 text-center">{s.bobot}</td>
                        </tr>
                      ))}
                    </tbody>
                  </table>
                </div>
              )}

              <table className="w-full border-collapse text-center text-[10.5pt] mt-6">
                <tbody>
                  <tr>
                    <td className="w-[46%]">Mengetahui,</td>
                    <td className="w-[8%]" />
                    <td className="w-[46%]">
                      {identitas.kotaTanggal || "Montong Baik, 13 Juli 2026"}
                    </td>
                  </tr>
                  <tr>
                    <td className="pb-14">Kepala Sekolah</td>
                    <td />
                    <td className="pb-14">Guru Mata Pelajaran</td>
                  </tr>
                  <tr>
                    <td className="font-bold underline">
                      {identitas.namaKepalaSekolah || "M. Irwan, S.Pd., Gr."}
                      {identitas.nipKepalaSekolah ? (
                        <div className="font-normal no-underline text-[9.5pt]">
                          NIP. {identitas.nipKepalaSekolah}
                        </div>
                      ) : null}
                    </td>
                    <td />
                    <td className="font-bold underline">
                      {identitas.namaGuru || "M. Riadi, S.Pd., Gr."}
                      {identitas.nipGuru ? (
                        <div className="font-normal no-underline text-[9.5pt]">
                          NIP. {identitas.nipGuru}
                        </div>
                      ) : null}
                    </td>
                  </tr>
                </tbody>
              </table>
            </div>
          </div>
        )}

        {viewMode === "edit" && (
          <div className="space-y-3">
            <div className="flex flex-wrap items-center justify-between gap-2">
              <p className="text-xs font-semibold text-slate-600">
                Ubah teks soal, opsi, kunci, bobot, atau jenis soal. Nomor otomatis diurutkan per
                bagian.
              </p>
              <button
                type="button"
                onClick={() => {
                  const jenis = getTypesByMode(paket.modeJenisSoal)[0] || "pg";
                  const baru = urutkanDanNomori([
                    ...paket.soal,
                    {
                      id: `soal-${Date.now()}`,
                      nomor: paket.soal.length + 1,
                      jenis,
                      level: "L2 (C3)",
                      bloom: "C3",
                      tpKode: tpList[0]?.kode || "TP-1",
                      pertanyaan: "Tulis butir soal baru di sini...",
                      opsi:
                        jenis === "pg"
                          ? ["Opsi A", "Opsi B", "Opsi C", "Opsi D"]
                          : jenis === "bs"
                          ? ["Benar", "Salah"]
                          : [],
                      kunci: jenis === "pg" ? "A" : "Jawaban",
                      pembahasan: "Pembahasan singkat.",
                      bobot: 5,
                    },
                  ]);
                  setPaket((p) => ({ ...p, jumlahSoal: baru.length, soal: baru }));
                }}
                className="inline-flex items-center gap-1 rounded-xl bg-indigo-600 px-3 py-2 text-xs font-semibold text-white"
              >
                <Plus className="h-4 w-4" />
                <span>Tambah Soal</span>
              </button>
            </div>

            {paket.soal.map((s, idx) => (
              <div
                key={s.id}
                className="rounded-xl border border-slate-200 bg-slate-50 p-3 space-y-2"
              >
                <div className="flex flex-wrap items-center justify-between gap-2">
                  <span className="text-xs font-bold text-slate-700">
                    No. {s.nomor} ({LABEL_JENIS[s.jenis]})
                  </span>
                  <div className="flex items-center gap-2">
                    <select
                      value={s.jenis}
                      onChange={(e) => {
                        const next = [...paket.soal];
                        next[idx] = { ...next[idx], jenis: e.target.value as JenisSoal };
                        setPaket((p) => ({ ...p, soal: urutkanDanNomori(next) }));
                      }}
                      className="rounded-lg border border-slate-200 bg-white px-2 py-1 text-xs font-semibold"
                    >
                      {(Object.keys(LABEL_JENIS) as JenisSoal[]).map((j) => (
                        <option key={j} value={j}>
                          {LABEL_JENIS[j]}
                        </option>
                      ))}
                    </select>
                    <input
                      type="number"
                      min={1}
                      value={s.bobot}
                      onChange={(e) => {
                        const next = [...paket.soal];
                        next[idx] = {
                          ...next[idx],
                          bobot: Math.max(1, Number(e.target.value) || 1),
                        };
                        setPaket((p) => ({ ...p, soal: next }));
                      }}
                      className="w-16 rounded-lg border border-slate-200 bg-white px-2 py-1 text-xs text-center"
                    />
                    <button
                      type="button"
                      onClick={() => {
                        const next = urutkanDanNomori(paket.soal.filter((_, i) => i !== idx));
                        setPaket((p) => ({ ...p, jumlahSoal: next.length, soal: next }));
                      }}
                      className="inline-flex items-center gap-1 rounded-lg border border-rose-200 bg-white px-2 py-1 text-xs font-semibold text-rose-600"
                    >
                      <Trash2 className="h-3.5 w-3.5" />
                      <span>Hapus</span>
                    </button>
                  </div>
                </div>
                <textarea
                  rows={2}
                  value={s.pertanyaan}
                  onChange={(e) => {
                    const next = [...paket.soal];
                    next[idx] = { ...next[idx], pertanyaan: e.target.value };
                    setPaket((p) => ({ ...p, soal: next }));
                  }}
                  className="w-full rounded-lg border border-slate-200 bg-white px-2.5 py-1.5 text-sm"
                />
                <div className="grid grid-cols-1 gap-2 md:grid-cols-2">
                  <input
                    type="text"
                    value={s.kunci}
                    onChange={(e) => {
                      const next = [...paket.soal];
                      next[idx] = { ...next[idx], kunci: e.target.value };
                      setPaket((p) => ({ ...p, soal: next }));
                    }}
                    placeholder="Kunci jawaban"
                    className="rounded-lg border border-slate-200 bg-white px-2.5 py-1.5 text-xs font-semibold"
                  />
                  <input
                    type="text"
                    value={s.pembahasan}
                    onChange={(e) => {
                      const next = [...paket.soal];
                      next[idx] = { ...next[idx], pembahasan: e.target.value };
                      setPaket((p) => ({ ...p, soal: next }));
                    }}
                    placeholder="Pembahasan"
                    className="rounded-lg border border-slate-200 bg-white px-2.5 py-1.5 text-xs"
                  />
                </div>
              </div>
            ))}
          </div>
        )}
      </div>
    </div>
  );
}