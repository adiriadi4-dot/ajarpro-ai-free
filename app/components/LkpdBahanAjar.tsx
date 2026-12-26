"use client";

import { useState, useEffect, useCallback, useMemo, useRef } from "react";
import {
  Save,
  RefreshCw,
  Printer,
  FileText,
  ClipboardList,
  Eye,
  Pencil,
  CheckCircle2,
  Plus,
  Trash2,
  Sparkles,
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
  type ITableCellBorders,
} from "docx";
import MonetagExportGateBar, { type AksiGate } from "./MonetagExportGateBar";
import {
  consumeFreeQuota,
  getFreeQuotaRemaining,
  openMonetagGate,
  QUOTA_EVENT,
} from "../lib/freeDownloadGate";

interface TpItem {
  kode: string;
  materi: string;
  semester: "1" | "2";
  tp: string;
  jp: number;
  iktp: string[];
  urutanAtp: number;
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
  cp?: string;
  materiList?: Array<{
    id: string;
    materi: string;
    semester: "1" | "2";
    keterangan?: string;
  }>;
}

interface AlokasiSnapshot {
  semesterAktif?: "1" | "2";
  jpPerMinggu?: number;
  materiRows?: Array<{
    id: string;
    materi: string;
    semester: "1" | "2";
    jp: number;
  }>;
}

interface AktivitasLkpd {
  nomor: number;
  judul: string;
  instruksi: string;
  kolomIsian: string;
  skorMaks: number;
}

interface LkpdLengkap {
  judulLkpd: string;
  alokasiWaktuMenit: number;
  stimulusPemantik: string;
  alatBahan: string;
  ringkasanBahanAjar: string;
  konsepKunci: Array<{ istilah: string; penjelasan: string }>;
  petunjukKerja: string[];
  aktivitas: AktivitasLkpd[];
  pertanyaanRefleksi: string[];
  rubrikPenilaian: Array<{
    aspek: string;
    sangatBaik: string;
    baik: string;
    cukup: string;
    perluBimbingan: string;
  }>;
  kunciSingkatGuru: string;
}

type TemaVisual = "fisika" | "seni" | "bahasa" | "pjok" | "umum";

const STORAGE_IDENTITAS = "ajarpro_identitas";
const STORAGE_KURIKULUM = "ajarpro_kurikulum";
const STORAGE_ALOKASI = "ajarpro_alokasi_waktu_docx";
const STORAGE_ANALISIS = "ajarpro_analisis_ai";
const STORAGE_LKPD = "ajarpro_lkpd_bahan_ajar_v1";

const DOCX_MIME =
  "application/vnd.openxmlformats-officedocument.wordprocessingml.document";

const GARIS_JAWAB =
  "..................................................................................";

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

function deteksiTemaVisual(mapel: string, materi: string): TemaVisual {
  const teks = `${mapel} ${materi}`.toLowerCase();
  if (
    teks.includes("fisika") ||
    teks.includes("vektor") ||
    teks.includes("gerak") ||
    teks.includes("listrik") ||
    teks.includes("ukur")
  ) {
    return "fisika";
  }
  if (
    teks.includes("seni") ||
    teks.includes("rupa") ||
    teks.includes("musik") ||
    teks.includes("tari") ||
    teks.includes("teater")
  ) {
    return "seni";
  }
  if (
    teks.includes("inggris") ||
    teks.includes("english") ||
    teks.includes("bahasa") ||
    teks.includes("literasi")
  ) {
    return "bahasa";
  }
  if (teks.includes("pjok") || teks.includes("olahraga") || teks.includes("jasmani")) {
    return "pjok";
  }
  return "umum";
}

function buildIlustrasiSvgMarkup(tema: TemaVisual, judul: string): string {
  const safeJudul = judul.slice(0, 42).replace(/[<>&"]/g, "");
  const palette: Record<
    TemaVisual,
    { bg1: string; bg2: string; accent: string; badge: string }
  > = {
    fisika: { bg1: "#0f172a", bg2: "#1d4ed8", accent: "#38bdf8", badge: "LABORATORIUM & SAINS" },
    seni: { bg1: "#311042", bg2: "#be185d", accent: "#fbbf24", badge: "STUDIO KARYA & KREASI" },
    bahasa: { bg1: "#064e3b", bg2: "#0d9488", accent: "#a7f3d0", badge: "LITERASI & KOMUNIKASI" },
    pjok: { bg1: "#7c2d12", bg2: "#ea580c", accent: "#fde047", badge: "AKTIVITAS & KEBUGARAN" },
    umum: { bg1: "#1e1b4b", bg2: "#4f46e5", accent: "#a5b4fc", badge: "PEMBELAJARAN MENDALAM" },
  };
  const p = palette[tema];

  const motif =
    tema === "fisika"
      ? `<circle cx="620" cy="95" r="44" fill="none" stroke="${p.accent}" stroke-width="3" stroke-dasharray="6 4"/>
         <line x1="560" y1="145" x2="685" y2="52" stroke="#f8fafc" stroke-width="3"/>
         <polygon points="685,52 670,54 680,67" fill="#f8fafc"/>`
      : tema === "seni"
      ? `<circle cx="600" cy="82" r="24" fill="#fb7185"/>
         <circle cx="655" cy="112" r="20" fill="#fbbf24"/>
         <path d="M565 135 Q625 45 695 132 Z" fill="${p.accent}" fill-opacity="0.35"/>`
      : tema === "bahasa"
      ? `<rect x="565" y="48" width="56" height="82" rx="6" fill="#ecfdf5" fill-opacity="0.9"/>
         <rect x="632" y="56" width="56" height="82" rx="6" fill="${p.accent}"/>`
      : tema === "pjok"
      ? `<circle cx="635" cy="54" r="14" fill="#fde047"/>
         <path d="M580 130 L620 92 L655 106 L690 74" fill="none" stroke="#ffffff" stroke-width="5" stroke-linecap="round"/>`
      : `<rect x="575" y="52" width="110" height="80" rx="14" fill="none" stroke="${p.accent}" stroke-width="3"/>
         <circle cx="630" cy="92" r="22" fill="${p.accent}" fill-opacity="0.35"/>`;

  return `<svg xmlns="http://www.w3.org/2000/svg" width="760" height="180" viewBox="0 0 760 180">
    <defs>
      <linearGradient id="g" x1="0" y1="0" x2="1" y2="1">
        <stop offset="0%" stop-color="${p.bg1}"/>
        <stop offset="100%" stop-color="${p.bg2}"/>
      </linearGradient>
    </defs>
    <rect width="760" height="180" rx="16" fill="url(#g)"/>
    <circle cx="720" cy="24" r="90" fill="#ffffff" fill-opacity="0.06"/>
    <rect x="28" y="26" width="230" height="26" rx="13" fill="#ffffff" fill-opacity="0.16"/>
    <text x="143" y="44" text-anchor="middle" fill="#ffffff" font-family="Arial, sans-serif" font-size="11" font-weight="bold">${p.badge}</text>
    <text x="28" y="96" fill="#ffffff" font-family="Arial, sans-serif" font-size="24" font-weight="bold">${safeJudul}</text>
    <text x="28" y="132" fill="${p.accent}" font-family="Arial, sans-serif" font-size="14">Observasi • Eksplorasi • Bukti Ilmiah • Refleksi</text>
    ${motif}
  </svg>`;
}

async function svgToPngBytes(svgMarkup: string): Promise<Uint8Array | null> {
  try {
    const svgBlob = new Blob([svgMarkup], { type: "image/svg+xml;charset=utf-8" });
    const url = URL.createObjectURL(svgBlob);
    const img = new Image();
    img.decoding = "async";
    await new Promise<void>((resolve, reject) => {
      img.onload = () => resolve();
      img.onerror = () => reject(new Error("SVG load failed"));
      img.src = url;
    });
    const canvas = document.createElement("canvas");
    canvas.width = 760;
    canvas.height = 180;
    const ctx = canvas.getContext("2d");
    if (!ctx) {
      URL.revokeObjectURL(url);
      return null;
    }
    ctx.drawImage(img, 0, 0, 760, 180);
    URL.revokeObjectURL(url);
    const pngBlob = await new Promise<Blob | null>((resolve) =>
      canvas.toBlob((b) => resolve(b), "image/png")
    );
    if (!pngBlob) return null;
    return new Uint8Array(await pngBlob.arrayBuffer());
  } catch {
    return null;
  }
}

function IlustrasiLkpdBanner({ tema, judul }: { tema: TemaVisual; judul: string }) {
  const safeJudul = judul.slice(0, 42);
  const palette: Record<
    TemaVisual,
    { from: string; to: string; accent: string; badge: string }
  > = {
    fisika: { from: "#0f172a", to: "#1d4ed8", accent: "#38bdf8", badge: "LABORATORIUM & SAINS" },
    seni: { from: "#311042", to: "#be185d", accent: "#fbbf24", badge: "STUDIO KARYA & KREASI" },
    bahasa: { from: "#064e3b", to: "#0d9488", accent: "#a7f3d0", badge: "LITERASI & KOMUNIKASI" },
    pjok: { from: "#7c2d12", to: "#ea580c", accent: "#fde047", badge: "AKTIVITAS & KEBUGARAN" },
    umum: { from: "#1e1b4b", to: "#4f46e5", accent: "#a5b4fc", badge: "PEMBELAJARAN MENDALAM" },
  };
  const p = palette[tema];
  const gradId = `lkpd-grad-${tema}`;

  return (
    <div className="lkpd-float-card overflow-hidden rounded-xl border border-slate-300 shadow-sm">
      <svg
        viewBox="0 0 760 180"
        className="block h-auto w-full"
        role="img"
        aria-label={`Ilustrasi ${safeJudul}`}
      >
        <defs>
          <linearGradient id={gradId} x1="0%" y1="0%" x2="100%" y2="100%">
            <stop offset="0%" stopColor={p.from} />
            <stop offset="100%" stopColor={p.to} />
          </linearGradient>
        </defs>
        <rect width="760" height="180" rx="16" fill={`url(#${gradId})`} />
        <circle cx="720" cy="24" r="90" fill="#ffffff" fillOpacity="0.06" />
        <rect x="28" y="26" width="230" height="26" rx="13" fill="#ffffff" fillOpacity="0.16" />
        <text
          x="143"
          y="44"
          textAnchor="middle"
          fill="#ffffff"
          fontSize="11"
          fontWeight="bold"
          fontFamily="Arial, sans-serif"
        >
          {p.badge}
        </text>
        <text
          x="28"
          y="96"
          fill="#ffffff"
          fontSize="24"
          fontWeight="bold"
          fontFamily="Arial, sans-serif"
        >
          {safeJudul}
        </text>
        <text x="28" y="132" fill={p.accent} fontSize="14" fontFamily="Arial, sans-serif">
          Observasi • Eksplorasi • Bukti Ilmiah • Refleksi
        </text>

        {tema === "fisika" && (
          <g>
            <circle
              cx="620"
              cy="95"
              r="44"
              fill="none"
              stroke={p.accent}
              strokeWidth="3"
              strokeDasharray="6 4"
            />
            <line x1="560" y1="145" x2="685" y2="52" stroke="#f8fafc" strokeWidth="3" />
            <polygon points="685,52 670,54 680,67" fill="#f8fafc" />
          </g>
        )}
        {tema === "seni" && (
          <g>
            <circle cx="600" cy="82" r="24" fill="#fb7185" />
            <circle cx="655" cy="112" r="20" fill="#fbbf24" />
            <path d="M565 135 Q625 45 695 132 Z" fill={p.accent} fillOpacity="0.35" />
          </g>
        )}
        {tema === "bahasa" && (
          <g>
            <rect x="565" y="48" width="56" height="82" rx="6" fill="#ecfdf5" fillOpacity="0.9" />
            <rect x="632" y="56" width="56" height="82" rx="6" fill={p.accent} />
          </g>
        )}
        {tema === "pjok" && (
          <g>
            <circle cx="635" cy="54" r="14" fill="#fde047" />
            <path
              d="M580 130 L620 92 L655 106 L690 74"
              fill="none"
              stroke="#ffffff"
              strokeWidth="5"
              strokeLinecap="round"
            />
          </g>
        )}
        {tema === "umum" && (
          <g>
            <rect
              x="575"
              y="52"
              width="110"
              height="80"
              rx="14"
              fill="none"
              stroke={p.accent}
              strokeWidth="3"
            />
            <circle cx="630" cy="92" r="22" fill={p.accent} fillOpacity="0.35" />
          </g>
        )}
      </svg>
    </div>
  );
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
  if (low.includes("k13") || low.includes("2013")) {
    return "Kurikulum 2013 (KI/KD & IPK)";
  }
  if (low.includes("cinta") || low.includes("kbc") || low.includes("kemenag")) {
    return "Kurikulum Berbasis Cinta (KBC) / Deep Learning";
  }
  return raw.toLowerCase().includes("deep") ? raw : `${raw} — Deep Learning`;
}

function makeCell(
  text: string,
  opts?: {
    bold?: boolean;
    align?: (typeof AlignmentType)[keyof typeof AlignmentType];
    fill?: string;
    columnSpan?: number;
    widthPct?: number;
    borders?: ITableCellBorders;
    size?: number;
  }
) {
  const lines = String(text ?? "").split("\n");
  return new TableCell({
    borders: opts?.borders ?? CELL_BORDERS,
    columnSpan: opts?.columnSpan,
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

function makeHeadingDocx(title: string) {
  return new Paragraph({
    spacing: { before: 170, after: 55 },
    shading: { type: ShadingType.CLEAR, color: "auto", fill: "E8EEF5" },
    children: [
      new TextRun({
        text: ` ${title.toUpperCase()}`,
        bold: true,
        font: "Times New Roman",
        size: 22,
      }),
    ],
  });
}

function buildDefaultLkpd(
  item: TpItem,
  jpPerMinggu: number,
  mapel: string,
  kelas: string,
  fase: string,
  jenisKurikulum?: string
): LkpdLengkap {
  const materi = item.materi || "Materi Pembelajaran";
  const kurLabel = getKurikulumLabel(jenisKurikulum);
  const tpText =
    item.tp ||
    `Peserta didik mampu memahami dan menerapkan konsep ${materi} sesuai ${kurLabel}.`;
  const iktpList =
    item.iktp && item.iktp.length > 0
      ? item.iktp
      : [
          `Mengidentifikasi konsep dan istilah utama pada ${materi}.`,
          `Menganalisis data/kasus ${materi} secara teliti dan jujur.`,
          `Menyimpulkan hasil penyelidikan sesuai TP (${item.kode}).`,
        ];

  const menit = Math.max(45, Math.min(180, (Number(item.jp) || jpPerMinggu * 2) * 22));
  const isKbc =
    (jenisKurikulum || "").toLowerCase().includes("cinta") ||
    (jenisKurikulum || "").toLowerCase().includes("kbc");

  const aktivitas: AktivitasLkpd[] = iktpList.map((iktp, i) => {
    if (i === 0) {
      return {
        nomor: 1,
        judul: "Ayo Amati & Pahami Masalah!",
        instruksi:
          `1. Baca kembali kotak "Ayo Mengamati!" di atas bersama kelompokmu.\n` +
          `2. Fokus tugas: ${iktp}.\n` +
          `3. Tuliskan 2 hal penting yang kamu temukan dan 1 pertanyaan yang ingin kamu selidiki tentang ${materi}.`,
        kolomIsian:
          `1. Hal penting yang ditemukan:\n${GARIS_JAWAB}\n${GARIS_JAWAB}\n\n2. Pertanyaan penyelidikan:\n${GARIS_JAWAB}`,
        skorMaks: 25,
      };
    }
    if (i === iktpList.length - 1) {
      return {
        nomor: i + 1,
        judul: "Ayo Analisis & Simpulkan!",
        instruksi:
          `1. Periksa kembali seluruh data/jawaban yang sudah kamu catat.\n` +
          `2. Fokus tugas: ${iktp}.\n` +
          `3. Jawab pertanyaan analisis secara singkat dan jelas, lalu tulis 1 kesimpulan utama yang menjawab TP (${item.kode}).`,
        kolomIsian:
          `1. Analisis / Alasan Ilmiah:\n${GARIS_JAWAB}\n${GARIS_JAWAB}\n\n2. Kesimpulan Kelompok:\n${GARIS_JAWAB}\n${GARIS_JAWAB}`,
        skorMaks: 30,
      };
    }
    return {
      nomor: i + 1,
      judul: "Ayo Lakukan & Catat Data!",
      instruksi:
        `1. Kerjakan langkah penyelidikan/latihan soal tentang ${materi} sesuai arahan guru.\n` +
        `2. Fokus tugas: ${iktp}.\n` +
        `3. Catat setiap hasil pengamatan, satuan, atau langkah penyelesaianmu dengan rapi pada ruang jawaban di bawah.`,
      kolomIsian:
        `1. Data / Hasil Pengamatan:\n${GARIS_JAWAB}\n${GARIS_JAWAB}\n\n2. Langkah / Perhitungan:\n${GARIS_JAWAB}\n${GARIS_JAWAB}\n\n3. Pengecekan ketelitian:\n${GARIS_JAWAB}`,
      skorMaks: 30,
    };
  });

  aktivitas.push({
    nomor: aktivitas.length + 1,
    judul: isKbc
      ? "Aksi Nyata, Nilai Cinta & Presentasi"
      : "Tantangan Kontekstual & Presentasi Singkat",
    instruksi:
      `1. Sebutkan 1 contoh penerapan nyata ${materi} di rumah, sekolah, atau lingkungan sekitar.\n` +
      `2. Jelaskan manfaatnya dengan bahasa yang sopan dan mudah dipahami.\n` +
      `3. Tentukan 1 perwakilan kelompok untuk mempresentasikan hasilnya selama 1–2 menit.`,
    kolomIsian:
      `1. Contoh nyata:\n${GARIS_JAWAB}\n\n2. Manfaat bagi sekitar:\n${GARIS_JAWAB}\n\n3. Nama penyaji:\n${GARIS_JAWAB}`,
    skorMaks: 15,
  });

  return {
    judulLkpd: `LKPD & BAHAN AJAR — ${materi.toUpperCase()}`,
    alokasiWaktuMenit: menit,
    stimulusPemantik: `Bayangkan kamu menemukan kejadian sehari-hari di sekitar sekolah atau rumah yang berkaitan langsung dengan ${materi}. Mengapa hal tersebut bisa terjadi, dan bukti apa yang perlu diamati agar kita dapat menjelaskannya secara tepat? Diskusikan sejenak bersama kelompokmu sebelum mengerjakan Tugas 1!`,
    alatBahan: `Buku teks / catatan ${mapel} Kelas ${kelas}, alat tulis, lembar LKPD ini, dan perangkat/alat peraga pendukung sesuai arahan guru.`,
    ringkasanBahanAjar: `${materi} pada mata pelajaran ${mapel} Kelas ${kelas} (${fase}) dirancang sesuai ${kurLabel}. Bahan ajar ini menekankan pemahaman konsep, ketelitian langkah kerja, serta keterkaitan langsung dengan TP (${item.kode}): "${tpText}".`,
    konsepKunci: [
      {
        istilah: materi,
        penjelasan: `Pokok bahasan utama sesuai ATP (${item.kode}) dengan alokasi ${item.jp || jpPerMinggu * 2} JP.`,
      },
      {
        istilah: "IKTP",
        penjelasan: "Indikator Ketercapaian Tujuan Pembelajaran sebagai tolok ukur bukti belajar.",
      },
      {
        istilah: "Bukti Ilmiah",
        penjelasan: "Data, observasi, atau argumen terukur yang mendukung kesimpulan peserta didik.",
      },
    ],
    petunjukKerja: [
      "Berdoalah sebelum memulai dan tuliskan nama anggota kelompok serta nomor absen secara lengkap.",
      "Baca kotak 'Ayo Mengamati!' dan Ringkasan Bahan Ajar agar memahami alur materi.",
      "Kerjakan setiap aktivitas berurutan dari Nomor 1 hingga selesai sesuai perintah bernomor.",
      "Diskusikan dengan jujur, bagi peran secara adil, dan tulis jawaban rapi di tempat menjawab yang tersedia.",
      "Siapkan satu perwakilan kelompok untuk menyampaikan hasil dan menerima umpan balik guru.",
    ],
    aktivitas,
    pertanyaanRefleksi: [
      `Hal baru apa yang paling menarik dari ${materi} hari ini?`,
      `Bagian mana dari ${materi} yang masih terasa sulit dan perlu kamu tanyakan lagi?`,
      "Bagaimana kamu menilai kekompakan dan kejujuran kelompokmu saat mengerjakan LKPD ini?",
    ],
    rubrikPenilaian: [
      {
        aspek: "Ketepatan Konsep & IKTP",
        sangatBaik: "Seluruh indikator terpenuhi akurat dan berdasar.",
        baik: "Sebagian besar indikator tepat, sedikit koreksi.",
        cukup: "Konsep dasar ada namun masih kurang rinci.",
        perluBimbingan: "Belum mampu mengaitkan konsep dengan TP.",
      },
      {
        aspek: "Kolaborasi & Kejujuran Data",
        sangatBaik: "Aktif, jujur mencatat data, saling menghargai.",
        baik: "Cukup aktif dan menjaga ketertiban kelompok.",
        cukup: "Perlu diingatkan untuk berbagi peran.",
        perluBimbingan: "Pasif atau menyalin tanpa verifikasi.",
      },
    ],
    kunciSingkatGuru: `Pastikan jawaban peserta didik selaras dengan TP (${item.kode}) dan memuat minimal 1 bukti/contoh nyata dari ${materi}.`,
  };
}

export default function LkpdBahanAjar() {
  const [viewMode, setViewMode] = useState<"preview" | "edit">("preview");
  const [activeIdx, setActiveIdx] = useState(0);
  const [animEnabled, setAnimEnabled] = useState(true);
  const [isExporting, setIsExporting] = useState(false);
  const [pesan, setPesan] = useState<string | null>(null);
  const [kuotaHabis, setKuotaHabis] = useState(false);
  const [pendingAksi, setPendingAksi] = useState<AksiGate | null>(null);
  const [pendingAllDocx, setPendingAllDocx] = useState(false);
  const [errorGate, setErrorGate] = useState<string | null>(null);
  const skipSyncRef = useRef(false);

  const [identitas, setIdentitas] = useState<IdentitasSnapshot>({});
  const [kurikulum, setKurikulum] = useState<KurikulumSnapshot>({});
  const [alokasi, setAlokasi] = useState<AlokasiSnapshot>({});
  const [tpList, setTpList] = useState<TpItem[]>([]);
  const [overrides, setOverrides] = useState<Record<string, Partial<LkpdLengkap>>>({});

  const sinkronKuota = useCallback(() => {
    setKuotaHabis(getFreeQuotaRemaining() <= 0);
  }, []);

  const muatData = useCallback(() => {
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
      const ov = JSON.parse(localStorage.getItem(STORAGE_LKPD) || "{}") as Record<
        string,
        Partial<LkpdLengkap>
      >;

      setIdentitas(id);
      setKurikulum(kur);
      setAlokasi(alo);
      setOverrides(ov);

      const jpDef = Math.max(1, Number(alo.jpPerMinggu) || 2) * 4;
      if (Array.isArray(ana.tpList) && ana.tpList.length > 0) {
        setTpList(ana.tpList);
      } else if (Array.isArray(alo.materiRows) && alo.materiRows.length > 0) {
        setTpList(
          alo.materiRows
            .filter((r) => r.materi.trim())
            .map((r, i) => ({
              kode: `TP-${i + 1}`,
              materi: r.materi.trim(),
              semester: r.semester === "2" ? "2" : "1",
              tp: "",
              jp: Number(r.jp) || jpDef,
              iktp: [],
              urutanAtp: i + 1,
            }))
        );
      } else if (Array.isArray(kur.materiList) && kur.materiList.length > 0) {
        setTpList(
          kur.materiList
            .filter((m) => m.materi.trim())
            .map((m, i) => ({
              kode: `TP-${i + 1}`,
              materi: m.materi.trim(),
              semester: m.semester === "2" ? "2" : "1",
              tp: "",
              jp: jpDef,
              iktp: [],
              urutanAtp: i + 1,
            }))
        );
      } else {
        setTpList([
          {
            kode: "TP-1",
            materi: "Besaran, Satuan, dan Pengukuran",
            semester: "1",
            tp: "Peserta didik mampu menggunakan alat ukur secara tepat dan teliti.",
            jp: 18,
            iktp: [
              "Menjelaskan perbedaan besaran pokok dan turunan",
              "Membaca skala alat ukur sesuai NST",
            ],
            urutanAtp: 1,
          },
        ]);
      }
    } catch {
      // Abaikan error localStorage
    }
  }, []);

  useEffect(() => {
    muatData();
    sinkronKuota();
    const onSync = () => {
      if (skipSyncRef.current) {
        skipSyncRef.current = false;
        return;
      }
      muatData();
    };
    const onStorage = () => {
      if (skipSyncRef.current) {
        skipSyncRef.current = false;
        return;
      }
      muatData();
      sinkronKuota();
    };
    window.addEventListener("storage", onStorage);
    window.addEventListener(QUOTA_EVENT, sinkronKuota);
    window.addEventListener("ajarpro:identitas-updated", onSync);
    window.addEventListener("ajarpro:sync", onSync);
    return () => {
      window.removeEventListener("storage", onStorage);
      window.removeEventListener(QUOTA_EVENT, sinkronKuota);
      window.removeEventListener("ajarpro:identitas-updated", onSync);
      window.removeEventListener("ajarpro:sync", onSync);
    };
  }, [muatData, sinkronKuota]);

  const jpPerMinggu = Math.max(1, Number(alokasi.jpPerMinggu) || 2);
  const mapel = kurikulum.mataPelajaran || "Fisika";
  const kelas = kurikulum.kelas || "X";
  const fase = kurikulum.fase || "Fase E";
  const tahunAjaran = identitas.tahunAjaran || kurikulum.tahunAjaran || "2026/2027";
  const kurLabel = useMemo(
    () => getKurikulumLabel(kurikulum.jenisKurikulum),
    [kurikulum.jenisKurikulum]
  );

  const lkpdItems = useMemo(() => {
    return tpList.map((item, idx) => {
      const key = `${item.kode || "TP"}-${idx}`;
      const base = buildDefaultLkpd(
        item,
        jpPerMinggu,
        mapel,
        kelas,
        fase,
        kurikulum.jenisKurikulum
      );
      const saved = overrides[key] || {};
      return {
        key,
        index: idx,
        item,
        lkpd: { ...base, ...saved },
      };
    });
  }, [tpList, overrides, jpPerMinggu, mapel, kelas, fase, kurikulum.jenisKurikulum]);

  const current = lkpdItems[Math.min(activeIdx, Math.max(0, lkpdItems.length - 1))];
  const temaVisual = useMemo(
    () => deteksiTemaVisual(mapel, current?.item.materi || ""),
    [mapel, current?.item.materi]
  );

  const updateCurrentLkpd = (patch: Partial<LkpdLengkap>) => {
    if (!current) return;
    setOverrides((prev) => ({
      ...prev,
      [current.key]: { ...current.lkpd, ...patch },
    }));
  };

  const simpanLkpd = () => {
    skipSyncRef.current = true;
    localStorage.setItem(STORAGE_LKPD, JSON.stringify(overrides));
    setPesan(`Tersimpan ${lkpdItems.length} LKPD & Bahan Ajar sesuai ATP & Identitas.`);
    setTimeout(() => setPesan(null), 3500);
  };

  const downloadWordLkpd = async (allItems = false) => {
    if (isExporting || lkpdItems.length === 0) return;
    if (!consumeFreeQuota()) {
      sinkronKuota();
      setErrorGate("Kuota uji coba FREE (3/3) sudah habis. Silakan upgrade ke PRO.");
      return;
    }
    sinkronKuota();
    setIsExporting(true);
    try {
      const targets = allItems ? lkpdItems : [current].filter(Boolean);
      const namaSekolah = identitas.namaSekolah || "SMA Islam Plus Musthofa Kamal";
      const namaKepsek = identitas.namaKepalaSekolah || "M. Irwan, S.Pd., Gr.";
      const namaGuru = identitas.namaGuru || "M. Riadi, S.Pd., Gr.";
      const kotaTanggal = identitas.kotaTanggal || "Montong Baik, 13 Juli 2026";
      const logoParsed = parseDataUrlImage(identitas.logoSekolah);

      const sections = await Promise.all(
        targets.map(async (entry) => {
          const { item, lkpd } = entry;
          const semLabel = item.semester === "2" ? "Genap" : "Ganjil";
          const faseLabel = fase.replace(/^Fase\s*/i, "") || "E";
          const tema = deteksiTemaVisual(mapel, item.materi);
          const bannerPng = await svgToPngBytes(
            buildIlustrasiSvgMarkup(tema, item.materi || lkpd.judulLkpd)
          );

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
                                transformation: { width: 72, height: 72 },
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
                            text: `NPSN: ${identitas.npsn || "70014086"} "TERAKREDITASI A" NOMOR: 036/BAN-PDM/SK/2023`,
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

          const kepsekTtd = identitas.nipKepalaSekolah
            ? `${namaKepsek}\nNIP. ${identitas.nipKepalaSekolah}`
            : namaKepsek;
          const guruTtd = identitas.nipGuru
            ? `${namaGuru}\nNIP. ${identitas.nipGuru}`
            : namaGuru;

          return {
            properties: {
              page: {
                size: { width: 12240, height: 18720 },
                margin: { top: 820, bottom: 820, left: 960, right: 960 },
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
                spacing: { before: 140, after: 80 },
                children: [
                  new TextRun({ text: lkpd.judulLkpd, bold: true, font: "Times New Roman", size: 24 }),
                ],
              }),
              ...(bannerPng
                ? [
                    new Paragraph({
                      alignment: AlignmentType.CENTER,
                      spacing: { before: 40, after: 100 },
                      children: [
                        new ImageRun({
                          data: bannerPng,
                          type: "png",
                          transformation: { width: 570, height: 135 },
                        }),
                      ],
                    }),
                  ]
                : []),
              new Table({
                width: { size: 100, type: WidthType.PERCENTAGE },
                rows: [
                  new TableRow({
                    children: [
                      makeCell("Satuan Pendidikan", { bold: true, widthPct: 26 }),
                      makeCell(`${namaSekolah} (NPSN: ${identitas.npsn || "70014086"})`, {
                        widthPct: 74,
                      }),
                    ],
                  }),
                  new TableRow({
                    children: [
                      makeCell("Mapel / Kurikulum", { bold: true, widthPct: 26 }),
                      makeCell(`${mapel} — ${kurLabel} (TA ${tahunAjaran})`, { widthPct: 74 }),
                    ],
                  }),
                  new TableRow({
                    children: [
                      makeCell("Fase / Kelas / Sem", { bold: true, widthPct: 26 }),
                      makeCell(
                        `${faseLabel} / ${kelas} / ${semLabel} (${lkpd.alokasiWaktuMenit} menit)`,
                        { widthPct: 74 }
                      ),
                    ],
                  }),
                  new TableRow({
                    children: [
                      makeCell("TP Acuan", { bold: true, widthPct: 26 }),
                      makeCell(`${item.kode}: ${item.tp || item.materi}`, { widthPct: 74 }),
                    ],
                  }),
                  new TableRow({
                    children: [
                      makeCell("Alat & Bahan", { bold: true, widthPct: 26 }),
                      makeCell(lkpd.alatBahan, { widthPct: 74 }),
                    ],
                  }),
                  new TableRow({
                    children: [
                      makeCell("Nama / Kelompok", { bold: true, widthPct: 26 }),
                      makeCell("....................................................   No. Absen: ........", {
                        widthPct: 74,
                      }),
                    ],
                  }),
                ],
              }),

              makeHeadingDocx("Ayo Mengamati! (Stimulus Kontekstual)"),
              new Table({
                width: { size: 100, type: WidthType.PERCENTAGE },
                rows: [
                  new TableRow({
                    children: [
                      makeCell(lkpd.stimulusPemantik, { fill: "FEF9C3", widthPct: 100 }),
                    ],
                  }),
                ],
              }),

              makeHeadingDocx("Ringkasan Bahan Ajar"),
              new Paragraph({
                children: [
                  new TextRun({ text: lkpd.ringkasanBahanAjar, font: "Times New Roman", size: 20 }),
                ],
              }),

              makeHeadingDocx("Konsep Kunci"),
              new Table({
                width: { size: 100, type: WidthType.PERCENTAGE },
                rows: lkpd.konsepKunci.map(
                  (k) =>
                    new TableRow({
                      children: [
                        makeCell(k.istilah, { bold: true, widthPct: 28 }),
                        makeCell(k.penjelasan, { widthPct: 72 }),
                      ],
                    })
                ),
              }),

              makeHeadingDocx("Petunjuk Kerja"),
              new Paragraph({
                children: [
                  new TextRun({
                    text: lkpd.petunjukKerja.map((p, i) => `${i + 1}. ${p}`).join("\n"),
                    font: "Times New Roman",
                    size: 20,
                  }),
                ],
              }),

              makeHeadingDocx("Aktivitas & Tugas Pembelajaran (Pertanyaan + Tempat Menjawab)"),
              new Table({
                width: { size: 100, type: WidthType.PERCENTAGE },
                rows: [
                  new TableRow({
                    children: [
                      makeCell("No", {
                        bold: true,
                        fill: "E8EEF5",
                        align: AlignmentType.CENTER,
                        widthPct: 7,
                      }),
                      makeCell("Pertanyaan / Tugas & Tempat Menjawab Siswa", {
                        bold: true,
                        fill: "E8EEF5",
                        widthPct: 83,
                      }),
                      makeCell("Skor", {
                        bold: true,
                        fill: "E8EEF5",
                        align: AlignmentType.CENTER,
                        widthPct: 10,
                      }),
                    ],
                  }),
                  ...lkpd.aktivitas.map((act) =>
                    new TableRow({
                      children: [
                        makeCell(String(act.nomor), {
                          bold: true,
                          align: AlignmentType.CENTER,
                          widthPct: 7,
                        }),
                        makeCell(
                          `${act.judul}\n${act.instruksi}\n\nTEMPAT MENJAWAB:\n${act.kolomIsian}\n`,
                          { widthPct: 83 }
                        ),
                        makeCell(`/ ${act.skorMaks}`, { align: AlignmentType.CENTER, widthPct: 10 }),
                      ],
                    })
                  ),
                ],
              }),

              makeHeadingDocx("Refleksi Singkat (Pertanyaan + Tempat Menjawab)"),
              new Table({
                width: { size: 100, type: WidthType.PERCENTAGE },
                rows: lkpd.pertanyaanRefleksi.map(
                  (r, i) =>
                    new TableRow({
                      children: [
                        makeCell(`${i + 1}`, {
                          bold: true,
                          align: AlignmentType.CENTER,
                          widthPct: 7,
                        }),
                        makeCell(`${r}\nJawaban:\n${GARIS_JAWAB}\n${GARIS_JAWAB}`, {
                          widthPct: 93,
                        }),
                      ],
                    })
                ),
              }),

              makeHeadingDocx("Rubrik Penilaian"),
              new Table({
                width: { size: 100, type: WidthType.PERCENTAGE },
                rows: [
                  new TableRow({
                    children: [
                      makeCell("Aspek", { bold: true, fill: "E8EEF5", widthPct: 22 }),
                      makeCell("Sangat Baik", { bold: true, fill: "E8EEF5", widthPct: 19.5 }),
                      makeCell("Baik", { bold: true, fill: "E8EEF5", widthPct: 19.5 }),
                      makeCell("Cukup", { bold: true, fill: "E8EEF5", widthPct: 19.5 }),
                      makeCell("Perlu Bimbingan", { bold: true, fill: "E8EEF5", widthPct: 19.5 }),
                    ],
                  }),
                  ...lkpd.rubrikPenilaian.map((rb) =>
                    new TableRow({
                      children: [
                        makeCell(rb.aspek, { bold: true, widthPct: 22 }),
                        makeCell(rb.sangatBaik, { widthPct: 19.5 }),
                        makeCell(rb.baik, { widthPct: 19.5 }),
                        makeCell(rb.cukup, { widthPct: 19.5 }),
                        makeCell(rb.perluBimbingan, { widthPct: 19.5 }),
                      ],
                    })
                  ),
                ],
              }),

              makeHeadingDocx("Catatan / Kunci Singkat Guru"),
              new Paragraph({
                children: [
                  new TextRun({
                    text: lkpd.kunciSingkatGuru,
                    italics: true,
                    font: "Times New Roman",
                    size: 19,
                  }),
                ],
              }),

              new Paragraph({ spacing: { before: 220 } }),
              new Table({
                width: { size: 100, type: WidthType.PERCENTAGE },
                rows: [
                  new TableRow({
                    children: [
                      makeCell("Mengetahui,\nKepala Sekolah\n\n\n", {
                        align: AlignmentType.CENTER,
                        widthPct: 50,
                        borders: NO_CELL_BORDERS,
                      }),
                      makeCell(`${kotaTanggal}\nGuru Mata Pelajaran\n\n\n`, {
                        align: AlignmentType.CENTER,
                        widthPct: 50,
                        borders: NO_CELL_BORDERS,
                      }),
                    ],
                  }),
                  new TableRow({
                    children: [
                      makeCell(kepsekTtd, {
                        bold: true,
                        align: AlignmentType.CENTER,
                        widthPct: 50,
                        borders: NO_CELL_BORDERS,
                      }),
                      makeCell(guruTtd, {
                        bold: true,
                        align: AlignmentType.CENTER,
                        widthPct: 50,
                        borders: NO_CELL_BORDERS,
                      }),
                    ],
                  }),
                ],
              }),
            ],
          };
        })
      );

      const doc = new Document({ sections });
      const blob = await Packer.toBlob(doc);
      const buf = await blob.arrayBuffer();
      const baseMapel = mapel.replace(/[^a-zA-Z0-9_-]+/g, "_");
      const filename = allItems
        ? `LKPD_BAHAN_AJAR_${baseMapel}_${lkpdItems.length}_SET_FREE.docx`
        : `LKPD_${baseMapel}_${(current?.item.materi || "Materi").replace(/[^a-zA-Z0-9_-]+/g, "_")}_FREE.docx`;
      triggerDownload(new Blob([new Uint8Array(buf)], { type: DOCX_MIME }), filename);
      setPesan("File LKPD (.docx) edisi FREE berhasil diunduh.");
      setTimeout(() => setPesan(null), 3000);
    } finally {
      setIsExporting(false);
    }
  };

  const mulaiAlurEkspor = (aksi: "print" | "docx", allDocx = false) => {
    setErrorGate(null);
    const gate = openMonetagGate();
    if (!gate.allowed) {
      sinkronKuota();
      setErrorGate("Kuota uji coba FREE (3/3) sudah habis. Silakan upgrade ke PRO.");
      return;
    }
    setPendingAllDocx(allDocx);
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
    const allDocx = pendingAllDocx;
    setPendingAksi(null);
    if (aksi === "docx") {
      await downloadWordLkpd(allDocx);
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
    <div className="space-y-5">
      <style>{`
        @keyframes lkpdFadeUp {
          from { opacity: 0; transform: translateY(8px); }
          to { opacity: 1; transform: translateY(0); }
        }
        @keyframes lkpdFloat {
          0%, 100% { transform: translateY(0px); }
          50% { transform: translateY(-3px); }
        }
        .lkpd-anim .lkpd-fade-up {
          animation: lkpdFadeUp 0.35s ease-out both;
        }
        .lkpd-anim .lkpd-float-card {
          animation: lkpdFloat 5s ease-in-out infinite;
        }
        .lkpd-aktivitas-row {
          transition: background-color 0.2s ease, transform 0.2s ease;
        }
        .lkpd-anim .lkpd-aktivitas-row:hover {
          background-color: #f8fafc;
          transform: translateX(2px);
        }
        @media print {
          .lkpd-float-card { animation: none !important; }
          .lkpd-aktivitas-row { transform: none !important; }
        }
      `}</style>

      <div
        className={`rounded-2xl border border-slate-200 bg-white p-6 shadow-sm space-y-4 ${
          animEnabled ? "lkpd-anim" : ""
        }`}
      >
        <div className="flex flex-wrap items-center justify-between gap-3 border-b border-slate-100 pb-4 print:hidden">
          <div className="flex items-center gap-3">
            <div className="lkpd-float-card flex h-10 w-10 items-center justify-center rounded-xl bg-amber-50 text-amber-700">
              <ClipboardList className="h-5 w-5" />
            </div>
            <div>
              <h3 className="text-lg font-bold text-slate-800">
                LKPD &amp; Bahan Ajar ({lkpdItems.length} Set dari ATP)
              </h3>
              <p className="text-xs text-slate-500">
                Sekolah: <strong>{identitas.namaSekolah || "SMA Islam Plus Musthofa Kamal"}</strong>{" "}
                &middot; Acuan: <strong>{kurLabel}</strong>
              </p>
            </div>
          </div>

          <div className="flex flex-wrap items-center gap-2">
            <button
              type="button"
              onClick={() => setAnimEnabled((prev) => !prev)}
              className={`inline-flex items-center gap-1.5 rounded-xl border px-3 py-2 text-xs font-semibold ${
                animEnabled
                  ? "border-amber-300 bg-amber-50 text-amber-800"
                  : "border-slate-200 bg-white text-slate-600"
              }`}
            >
              <Sparkles className="h-4 w-4" />
              <span>Animasi: {animEnabled ? "ON" : "OFF"}</span>
            </button>

            <div className="inline-flex rounded-xl border border-slate-200 bg-slate-50 p-1">
              <button
                type="button"
                onClick={() => setViewMode("preview")}
                className={`inline-flex items-center gap-1.5 rounded-lg px-3 py-1.5 text-xs font-semibold ${
                  viewMode === "preview" ? "bg-slate-900 text-white" : "text-slate-700"
                }`}
              >
                <Eye className="h-3.5 w-3.5" />
                <span>Print Layout</span>
              </button>
              <button
                type="button"
                onClick={() => setViewMode("edit")}
                className={`inline-flex items-center gap-1.5 rounded-lg px-3 py-1.5 text-xs font-semibold ${
                  viewMode === "edit" ? "bg-indigo-600 text-white" : "text-slate-700"
                }`}
              >
                <Pencil className="h-3.5 w-3.5" />
                <span>Edit Isi</span>
              </button>
            </div>

            <button
              type="button"
              onClick={muatData}
              className="inline-flex items-center gap-1.5 rounded-xl border border-slate-200 px-3 py-2 text-xs font-semibold text-slate-700 hover:bg-slate-50"
            >
              <RefreshCw className="h-4 w-4" />
              <span>Sinkron Identitas &amp; ATP</span>
            </button>
            <button
              type="button"
              disabled={kuotaHabis}
              onClick={() => mulaiAlurEkspor("print", false)}
              className="inline-flex items-center gap-1.5 rounded-xl border border-slate-200 px-3 py-2 text-xs font-semibold text-slate-700 hover:bg-slate-50 disabled:opacity-50"
            >
              <Printer className="h-4 w-4" />
              <span>{kuotaHabis ? "Cetak (PRO)" : "Cetak / PDF"}</span>
            </button>
            <button
              type="button"
              disabled={isExporting || kuotaHabis}
              onClick={() => mulaiAlurEkspor("docx", false)}
              className="inline-flex items-center gap-1.5 rounded-xl bg-indigo-600 px-3.5 py-2 text-xs font-semibold text-white hover:bg-indigo-700 disabled:opacity-60"
            >
              <FileText className="h-4 w-4" />
              <span>{kuotaHabis ? "Word (PRO)" : "Word LKPD Ini"}</span>
            </button>
            <button
              type="button"
              disabled={isExporting || kuotaHabis}
              onClick={() => mulaiAlurEkspor("docx", true)}
              className="inline-flex items-center gap-1.5 rounded-xl bg-slate-900 px-3.5 py-2 text-xs font-semibold text-white hover:bg-slate-800 disabled:opacity-60"
            >
              <FileText className="h-4 w-4" />
              <span>{kuotaHabis ? "Semua (PRO)" : `Word Semua (${lkpdItems.length})`}</span>
            </button>
            <button
              type="button"
              onClick={simpanLkpd}
              className="inline-flex items-center gap-1.5 rounded-xl bg-emerald-600 px-4 py-2 text-xs font-semibold text-white hover:bg-emerald-700"
            >
              <Save className="h-4 w-4" />
              <span>Simpan</span>
            </button>
          </div>
        </div>

        <MonetagExportGateBar
          pendingAksi={pendingAksi}
          kuotaHabis={kuotaHabis}
          errorGate={errorGate}
          onLanjutkan={lanjutkanPendingAksi}
        />

        <div className="flex flex-wrap gap-2 print:hidden">
          {lkpdItems.map((m, i) => (
            <button
              key={m.key}
              type="button"
              onClick={() => setActiveIdx(i)}
              className={`rounded-xl px-3.5 py-2 text-xs font-bold border transition-all ${
                i === activeIdx
                  ? "bg-indigo-600 text-white border-indigo-600 shadow-sm"
                  : "bg-slate-50 text-slate-700 border-slate-200 hover:bg-slate-100"
              }`}
            >
              LKPD {i + 1}: {m.item.materi || m.item.kode}
            </button>
          ))}
        </div>

        {pesan && (
          <div className="lkpd-fade-up flex items-center gap-2 rounded-xl border border-emerald-200 bg-emerald-50 px-4 py-3 text-xs font-semibold text-emerald-800 print:hidden">
            <CheckCircle2 className="h-4 w-4" />
            <span>{pesan}</span>
          </div>
        )}

        {current && viewMode === "preview" && (
          <div className="overflow-x-auto rounded-xl bg-slate-100/80 p-4 print:bg-white print:p-0">
            <div
              key={current.key}
              className="lkpd-fade-up mx-auto w-full max-w-[215.9mm] border border-slate-300 bg-white px-[18mm] py-[16mm] font-serif text-[11pt] leading-[1.25] text-black shadow-md space-y-3"
            >
              <div className="rounded border border-amber-300 bg-amber-50 px-3 py-1 text-center text-[10.5pt] font-bold text-amber-800">
                AJARPRO AI FREE — Watermark Aktif
              </div>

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
                    NPSN: {identitas.npsn || "70014086"} &quot;TERAKREDITASI A&quot; NOMOR:
                    036/BAN-PDM/SK/2023
                  </p>
                  <p className="text-[9.5pt]">
                    {identitas.alamatSekolah ||
                      "Jl. Montong Gading-Perian Desa Montong Betok Kec. Montong Gading Kab. Lombok Timur"}
                  </p>
                </div>
              </div>

              <h2 className="text-center text-[13pt] font-bold uppercase">
                {current.lkpd.judulLkpd}
              </h2>

              <IlustrasiLkpdBanner
                tema={temaVisual}
                judul={current.item.materi || current.lkpd.judulLkpd}
              />

              <table className="w-full border-collapse border border-black text-[10pt]">
                <tbody>
                  <tr>
                    <td className="border border-black px-2 py-1 font-bold w-[26%]">
                      Satuan Pendidikan
                    </td>
                    <td className="border border-black px-2 py-1">
                      {identitas.namaSekolah || "SMA Islam Plus Musthofa Kamal"} (NPSN:{" "}
                      {identitas.npsn || "70014086"})
                    </td>
                  </tr>
                  <tr>
                    <td className="border border-black px-2 py-1 font-bold">Mapel / Kurikulum</td>
                    <td className="border border-black px-2 py-1">
                      {mapel} — {kurLabel} (TA {tahunAjaran})
                    </td>
                  </tr>
                  <tr>
                    <td className="border border-black px-2 py-1 font-bold">Fase / Kelas / Sem</td>
                    <td className="border border-black px-2 py-1">
                      {fase.replace(/^Fase\s*/i, "") || "E"} / {kelas} /{" "}
                      {current.item.semester === "2" ? "Genap" : "Ganjil"} (
                      {current.lkpd.alokasiWaktuMenit} menit)
                    </td>
                  </tr>
                  <tr>
                    <td className="border border-black px-2 py-1 font-bold">TP Acuan</td>
                    <td className="border border-black px-2 py-1">
                      {current.item.kode}: {current.item.tp || current.item.materi}
                    </td>
                  </tr>
                  <tr>
                    <td className="border border-black px-2 py-1 font-bold">Alat &amp; Bahan</td>
                    <td className="border border-black px-2 py-1">{current.lkpd.alatBahan}</td>
                  </tr>
                  <tr>
                    <td className="border border-black px-2 py-1 font-bold">Nama / Kelompok</td>
                    <td className="border border-black px-2 py-1">
                      .................................................... &nbsp;&nbsp; No. Absen:
                      ........
                    </td>
                  </tr>
                </tbody>
              </table>

              <p className="font-bold bg-[#fef3c7] border-l-4 border-amber-500 px-2.5 py-1">
                AYO MENGAMATI! (STIMULUS KONTEKSTUAL)
              </p>
              <p className="text-[10.5pt] italic bg-amber-50/70 border border-amber-200 rounded px-3 py-2">
                {current.lkpd.stimulusPemantik}
              </p>

              <p className="font-bold bg-[#e8eef5] px-2 py-1">RINGKASAN BAHAN AJAR</p>
              <p className="text-[10.5pt]">{current.lkpd.ringkasanBahanAjar}</p>

              <p className="font-bold bg-[#e8eef5] px-2 py-1">KONSEP KUNCI</p>
              <table className="w-full border-collapse border border-black text-[10pt]">
                <tbody>
                  {current.lkpd.konsepKunci.map((k) => (
                    <tr key={k.istilah} className="lkpd-aktivitas-row">
                      <td className="border border-black px-2 py-1 font-bold w-[28%]">{k.istilah}</td>
                      <td className="border border-black px-2 py-1">{k.penjelasan}</td>
                    </tr>
                  ))}
                </tbody>
              </table>

              <p className="font-bold bg-[#e8eef5] px-2 py-1">PETUNJUK KERJA</p>
              <ol className="list-decimal pl-5 text-[10.5pt]">
                {current.lkpd.petunjukKerja.map((p, i) => (
                  <li key={i}>{p}</li>
                ))}
              </ol>

              <p className="font-bold bg-[#e8eef5] px-2 py-1">
                AKTIVITAS &amp; TUGAS PEMBELAJARAN (PERTANYAAN + TEMPAT MENJAWAB)
              </p>
              <div className="space-y-3">
                {current.lkpd.aktivitas.map((act) => (
                  <div
                    key={act.nomor}
                    className="lkpd-aktivitas-row border border-black rounded overflow-hidden text-[10pt]"
                  >
                    <div className="flex items-center justify-between bg-slate-100 border-b border-black px-3 py-1.5">
                      <p className="font-bold text-slate-900">
                        {act.nomor}. {act.judul}
                      </p>
                      <span className="text-[9.5pt] font-semibold">
                        Skor: ____ / {act.skorMaks}
                      </span>
                    </div>
                    <div className="px-3 py-2 border-b border-dashed border-slate-400">
                      <p className="font-bold text-[9.5pt] uppercase tracking-wide text-slate-700">
                        Pertanyaan / Perintah Tugas:
                      </p>
                      <p className="mt-1 whitespace-pre-line">{act.instruksi}</p>
                    </div>
                    <div className="px-3 py-2 bg-slate-50/40">
                      <p className="font-bold text-[9.5pt] uppercase tracking-wide text-slate-700 mb-1">
                        Tempat Menjawab:
                      </p>
                      <p className="whitespace-pre-line leading-7 text-slate-700">
                        {act.kolomIsian}
                      </p>
                    </div>
                  </div>
                ))}
              </div>

              <p className="font-bold bg-[#e8eef5] px-2 py-1">
                REFLEKSI SINGKAT (PERTANYAAN + TEMPAT MENJAWAB)
              </p>
              <div className="space-y-2.5 text-[10pt]">
                {current.lkpd.pertanyaanRefleksi.map((r, i) => (
                  <div key={i} className="border border-black rounded px-3 py-2">
                    <p className="font-bold">
                      {i + 1}. {r}
                    </p>
                    <p className="mt-1.5 text-slate-700 leading-7">
                      Jawaban: {GARIS_JAWAB}
                      <br />
                      {GARIS_JAWAB}
                    </p>
                  </div>
                ))}
              </div>

              <p className="font-bold bg-[#e8eef5] px-2 py-1">RUBRIK PENILAIAN</p>
              <table className="w-full border-collapse border border-black text-[9.5pt]">
                <thead>
                  <tr className="bg-slate-50">
                    <th className="border border-black px-2 py-1">Aspek</th>
                    <th className="border border-black px-2 py-1">Sangat Baik</th>
                    <th className="border border-black px-2 py-1">Baik</th>
                    <th className="border border-black px-2 py-1">Cukup</th>
                    <th className="border border-black px-2 py-1">Perlu Bimbingan</th>
                  </tr>
                </thead>
                <tbody>
                  {current.lkpd.rubrikPenilaian.map((rb) => (
                    <tr key={rb.aspek} className="lkpd-aktivitas-row">
                      <td className="border border-black px-2 py-1 font-bold">{rb.aspek}</td>
                      <td className="border border-black px-2 py-1">{rb.sangatBaik}</td>
                      <td className="border border-black px-2 py-1">{rb.baik}</td>
                      <td className="border border-black px-2 py-1">{rb.cukup}</td>
                      <td className="border border-black px-2 py-1">{rb.perluBimbingan}</td>
                    </tr>
                  ))}
                </tbody>
              </table>

              <p className="font-bold bg-[#e8eef5] px-2 py-1">CATATAN / KUNCI SINGKAT GURU</p>
              <p className="text-[10pt] italic">{current.lkpd.kunciSingkatGuru}</p>

              <table className="w-full border-collapse text-center text-[11pt] mt-6">
                <tbody>
                  <tr>
                    <td className="w-1/2">Mengetahui,</td>
                    <td className="w-1/2">
                      {identitas.kotaTanggal || "Montong Baik, 13 Juli 2026"}
                    </td>
                  </tr>
                  <tr>
                    <td className="pb-14">Kepala Sekolah</td>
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

        {current && viewMode === "edit" && (
          <div className="space-y-4">
            <div className="grid grid-cols-1 gap-4 md:grid-cols-2">
              <div>
                <label className="mb-1 block text-xs font-bold text-slate-700">Judul LKPD</label>
                <input
                  type="text"
                  value={current.lkpd.judulLkpd}
                  onChange={(e) => updateCurrentLkpd({ judulLkpd: e.target.value })}
                  className="w-full rounded-xl border border-slate-200 px-3 py-2 text-sm font-semibold"
                />
              </div>
              <div>
                <label className="mb-1 block text-xs font-bold text-slate-700">
                  Alokasi Waktu (Menit)
                </label>
                <input
                  type="number"
                  min={15}
                  value={current.lkpd.alokasiWaktuMenit}
                  onChange={(e) =>
                    updateCurrentLkpd({
                      alokasiWaktuMenit: Math.max(15, Number(e.target.value) || 45),
                    })
                  }
                  className="w-full rounded-xl border border-slate-200 px-3 py-2 text-sm font-semibold"
                />
              </div>
            </div>

            <div>
              <label className="mb-1 block text-xs font-bold text-slate-700">
                Stimulus / Pemantik (&quot;Ayo Mengamati!&quot;)
              </label>
              <textarea
                rows={2}
                value={current.lkpd.stimulusPemantik}
                onChange={(e) => updateCurrentLkpd({ stimulusPemantik: e.target.value })}
                className="w-full rounded-xl border border-slate-200 px-3 py-2 text-sm"
              />
            </div>

            <div>
              <label className="mb-1 block text-xs font-bold text-slate-700">
                Alat &amp; Bahan
              </label>
              <input
                type="text"
                value={current.lkpd.alatBahan}
                onChange={(e) => updateCurrentLkpd({ alatBahan: e.target.value })}
                className="w-full rounded-xl border border-slate-200 px-3 py-2 text-sm"
              />
            </div>

            <div>
              <label className="mb-1 block text-xs font-bold text-slate-700">
                Ringkasan Bahan Ajar
              </label>
              <textarea
                rows={3}
                value={current.lkpd.ringkasanBahanAjar}
                onChange={(e) => updateCurrentLkpd({ ringkasanBahanAjar: e.target.value })}
                className="w-full rounded-xl border border-slate-200 px-3 py-2 text-sm"
              />
            </div>

            <div className="flex items-center justify-between">
              <h4 className="text-sm font-bold text-slate-800">Aktivitas &amp; Tugas LKPD</h4>
              <button
                type="button"
                onClick={() =>
                  updateCurrentLkpd({
                    aktivitas: [
                      ...current.lkpd.aktivitas,
                      {
                        nomor: current.lkpd.aktivitas.length + 1,
                        judul: "Aktivitas Tambahan",
                        instruksi:
                          "1. Baca instruksi dengan saksama.\n2. Diskusikan bersama kelompok.\n3. Tuliskan jawaban akhir pada tempat menjawab di bawah.",
                        kolomIsian: `Jawaban:\n${GARIS_JAWAB}\n${GARIS_JAWAB}`,
                        skorMaks: 20,
                      },
                    ],
                  })
                }
                className="inline-flex items-center gap-1 rounded-xl bg-indigo-600 px-3 py-1.5 text-xs font-semibold text-white"
              >
                <Plus className="h-3.5 w-3.5" />
                <span>Tambah Aktivitas</span>
              </button>
            </div>

            <div className="space-y-2.5">
              {current.lkpd.aktivitas.map((act, idx) => (
                <div
                  key={act.nomor}
                  className="rounded-xl border border-slate-200 bg-slate-50 p-3 space-y-2"
                >
                  <div className="flex items-center justify-between gap-2">
                    <input
                      type="text"
                      value={act.judul}
                      onChange={(e) => {
                        const next = [...current.lkpd.aktivitas];
                        next[idx] = { ...next[idx], judul: e.target.value };
                        updateCurrentLkpd({ aktivitas: next });
                      }}
                      className="flex-1 rounded-lg border border-slate-200 bg-white px-2.5 py-1.5 text-sm font-semibold"
                    />
                    <input
                      type="number"
                      min={1}
                      value={act.skorMaks}
                      onChange={(e) => {
                        const next = [...current.lkpd.aktivitas];
                        next[idx] = {
                          ...next[idx],
                          skorMaks: Math.max(1, Number(e.target.value) || 10),
                        };
                        updateCurrentLkpd({ aktivitas: next });
                      }}
                      className="w-20 rounded-lg border border-slate-200 bg-white px-2 py-1.5 text-sm text-center"
                    />
                    <button
                      type="button"
                      onClick={() => {
                        const next = current.lkpd.aktivitas
                          .filter((_, i) => i !== idx)
                          .map((itemAct, i) => ({ ...itemAct, nomor: i + 1 }));
                        updateCurrentLkpd({ aktivitas: next });
                      }}
                      className="inline-flex items-center gap-1 rounded-lg border border-rose-200 bg-white px-2.5 py-1.5 text-xs font-semibold text-rose-600"
                    >
                      <Trash2 className="h-3.5 w-3.5" />
                      <span>Hapus</span>
                    </button>
                  </div>
                  <textarea
                    rows={3}
                    value={act.instruksi}
                    onChange={(e) => {
                      const next = [...current.lkpd.aktivitas];
                      next[idx] = { ...next[idx], instruksi: e.target.value };
                      updateCurrentLkpd({ aktivitas: next });
                    }}
                    className="w-full rounded-lg border border-slate-200 bg-white px-2.5 py-1.5 text-sm"
                  />
                  <textarea
                    rows={3}
                    value={act.kolomIsian}
                    onChange={(e) => {
                      const next = [...current.lkpd.aktivitas];
                      next[idx] = { ...next[idx], kolomIsian: e.target.value };
                      updateCurrentLkpd({ aktivitas: next });
                    }}
                    placeholder="Tempat menjawab (bisa edit garis titik-titik atau poin isian)"
                    className="w-full rounded-lg border border-slate-200 bg-white px-2.5 py-1.5 text-sm font-mono"
                  />
                </div>
              ))}
            </div>
          </div>
        )}
      </div>
    </div>
  );
}