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
  ListOrdered,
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
}

interface AtpRow {
  id: string;
  urutan: number;
  kodeTp: string;
  semester: "1" | "2";
  materi: string;
  tp: string;
  jp: number;
  alokasiPertemuan: number;
  profilLulusan: string;
}

interface AtpGroup {
  key: string;
  no: number;
  semester: "1" | "2";
  materi: string;
  profilLulusan: string;
  totalJp: number;
  totalPertemuan: number;
  totalTp: number;
  bagian: {
    judul: string;
    items: AtpRow[];
  }[];
}

const STORAGE_ATP = "ajarpro_atp_rows_v1";
const LOCK_KEY = "ajarpro_atp_locked";
const DOCX_MIME =
  "application/vnd.openxmlformats-officedocument.wordprocessingml.document";

// Lebar konten A4 (11906 twips) - margin kiri/kanan (2 * 720 = 1440) = 10466 twips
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
  if (raw && typeof raw === "object") {
    const obj = raw as Record<string, unknown>;
    return bersihkanTeks(obj.teks ?? obj.tp ?? obj.materi ?? "");
  }
  return "";
}

function bangunAtpDariAnalisis(ana: AnalisisAiData): AtpRow[] {
  const list = [...(ana.tpList || [])].sort(
    (a, b) => (a.urutanAtp || 999) - (b.urutanAtp || 999)
  );
  return list.map((item, idx) => {
    const jp = Math.max(2, Number(item.jp) || 4);
    return {
      id: `atp-${idx + 1}`,
      urutan: item.urutanAtp || idx + 1,
      kodeTp: bersihkanTeks(item.kode) || `TP.${idx + 1}`,
      semester: item.semester === "2" ? "2" : "1",
      materi: bersihkanTeks(item.materi) || `Materi ${idx + 1}`,
      tp: bersihkanTeks(item.tp) || "",
      jp,
      alokasiPertemuan: Math.max(1, Math.ceil(jp / 2)),
      profilLulusan: "Bernalar Kritis, Mandiri, Kolaboratif",
    };
  });
}

function kelompokkanAtpPerMateri(rows: AtpRow[]): AtpGroup[] {
  const map = new Map<string, AtpRow[]>();
  rows.forEach((r) => {
    const materiClean = bersihkanTeks(r.materi) || "Materi Pokok";
    const key = `${r.semester}::${materiClean.toLowerCase()}`;
    const arr = map.get(key) || [];
    arr.push({ ...r, materi: materiClean });
    map.set(key, arr);
  });

  const groups: AtpGroup[] = [];
  let no = 1;
  map.forEach((items, key) => {
    const first = items[0];
    const totalJp = items.reduce((s, x) => s + (Number(x.jp) || 0), 0);
    const totalPertemuan = items.reduce(
      (s, x) => s + (Number(x.alokasiPertemuan) || 1),
      0
    );

    const bagian: AtpGroup["bagian"] = [];
    if (items.length <= 2) {
      bagian.push({
        judul: "Bagian 1 — Pemahaman & Penerapan",
        items,
      });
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
        { judul: "Bagian 2 — Analisis & Perhitungan", items: items.slice(cut1, cut2) },
        { judul: "Bagian 3 — Penerapan & Penguatan", items: items.slice(cut2) }
      );
    }

    groups.push({
      key,
      no: no++,
      semester: first.semester,
      materi: first.materi,
      profilLulusan: first.profilLulusan || "Bernalar Kritis, Mandiri, Kolaboratif",
      totalJp,
      totalPertemuan,
      totalTp: items.length,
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

export default function Atp() {
  const [viewMode, setViewMode] = useState<"preview" | "edit">("preview");
  const [isExporting, setIsExporting] = useState(false);
  const [pesan, setPesan] = useState<string | null>(null);
  const [kuotaHabis, setKuotaHabis] = useState(false);
  const [pendingAksi, setPendingAksi] = useState<AksiGate | null>(null);
  const [errorGate, setErrorGate] = useState<string | null>(null);

  const [identitas, setIdentitas] = useState<IdentitasSnapshot>({});
  const [kurikulum, setKurikulum] = useState<KurikulumSnapshot>({});
  const [rows, setRows] = useState<AtpRow[]>([]);

  const sinkronKuota = useCallback(() => {
    setKuotaHabis(getFreeQuotaRemaining() <= 0);
  }, []);

  const muatData = useCallback((forceAi = false) => {
    const id = bacaJsonAman<IdentitasSnapshot>(AJARPRO_KEYS.identitas, {});
    const kur = bacaJsonAman<KurikulumSnapshot>(AJARPRO_KEYS.kurikulum, {});
    setIdentitas(id);
    setKurikulum(kur);

    const ana = bacaAnalisisAi();
    const isLocked = localStorage.getItem(LOCK_KEY) === "1";

    if (ana && (forceAi || !isLocked)) {
      const mapped = bangunAtpDariAnalisis(ana);
      setRows(mapped);
      if (forceAi) {
        localStorage.removeItem(LOCK_KEY);
        setPesan(`ATP disinkronkan dari Analisis AI (${mapped.length} TP).`);
        setTimeout(() => setPesan(null), 3000);
      }
      return;
    }

    const saved = bacaJsonAman<AtpRow[]>(STORAGE_ATP, []);
    if (saved.length > 0) {
      setRows(saved);
      return;
    }

    setRows(ana ? bangunAtpDariAnalisis(ana) : []);
  }, []);

  useEffect(() => {
    muatData(false);
    sinkronKuota();
    const onSync = (ev: Event) => {
      const detail = (ev as CustomEvent<{ source?: string; sourceTab?: string }>)
        .detail;
      const src = detail?.source || detail?.sourceTab;
      if (src === "atp") return;
      if (ev.type === "ajarpro:identitas-updated") {
        muatData(false);
        return;
      }
      muatData(src === "analisis-ai" || src === "cp-tp");
    };
    const onStorage = () => {
      muatData(false);
      sinkronKuota();
    };
    window.addEventListener("storage", onStorage);
    window.addEventListener(QUOTA_EVENT, sinkronKuota);
    window.addEventListener("ajarpro:sync", onSync);
    window.addEventListener("ajarpro:identitas-updated", onSync);
    return () => {
      window.removeEventListener("storage", onStorage);
      window.removeEventListener(QUOTA_EVENT, sinkronKuota);
      window.removeEventListener("ajarpro:sync", onSync);
      window.removeEventListener("ajarpro:identitas-updated", onSync);
    };
  }, [muatData, sinkronKuota]);

  const simpan = () => {
    const normalized = rows.map((r, i) => ({
      ...r,
      urutan: i + 1,
      materi: bersihkanTeks(r.materi),
      tp: bersihkanTeks(r.tp),
    }));
    localStorage.setItem(STORAGE_ATP, JSON.stringify(normalized));
    localStorage.setItem(LOCK_KEY, "1");
    setRows(normalized);
    siarkanSync("atp");
    setPesan("Alur Tujuan Pembelajaran (ATP) disimpan.");
    setTimeout(() => setPesan(null), 3000);
  };

  const groups = useMemo(() => kelompokkanAtpPerMateri(rows), [rows]);

  const rekap = useMemo(() => {
    const sem1 = rows.filter((r) => r.semester !== "2");
    const sem2 = rows.filter((r) => r.semester === "2");
    const sem1Jp = sem1.reduce((s, r) => s + (Number(r.jp) || 0), 0);
    const sem2Jp = sem2.reduce((s, r) => s + (Number(r.jp) || 0), 0);
    return {
      sem1Count: sem1.length,
      sem2Count: sem2.length,
      sem1Jp,
      sem2Jp,
      totalCount: rows.length,
      totalGroups: groups.length,
      totalJp: sem1Jp + sem2Jp,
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

      const colWidths = [620, 960, 2350, 4936, 1600];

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
              makeCell("SEM", { bold: true, align: AlignmentType.CENTER, fill: "E8EEF5", widthDxa: colWidths[1] }),
              makeCell("MATERI POKOK", { bold: true, align: AlignmentType.CENTER, fill: "E8EEF5", widthDxa: colWidths[2] }),
              makeCell("ALUR TUJUAN PEMBELAJARAN (BERBAGIAN)", { bold: true, align: AlignmentType.CENTER, fill: "E8EEF5", widthDxa: colWidths[3] }),
              makeCell("ALOKASI", { bold: true, align: AlignmentType.CENTER, fill: "E8EEF5", widthDxa: colWidths[4] }),
            ],
          }),
          ...groups.map((g) => {
            const tpParagraphs: Paragraph[] = [];
            g.bagian.forEach((bag) => {
              tpParagraphs.push(
                new Paragraph({
                  spacing: { before: 50, after: 20 },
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
                    indent: { left: 160 },
                    children: [
                      new TextRun({
                        text: `• ${it.kodeTp}: `,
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
              });
            });

            return new TableRow({
              cantSplit: true,
              children: [
                makeCell(String(g.no), { align: AlignmentType.CENTER, widthDxa: colWidths[0] }),
                makeCell(`Sem ${g.semester}`, { align: AlignmentType.CENTER, widthDxa: colWidths[1] }),
                makeCell(
                  [
                    new Paragraph({
                      spacing: { before: 30, after: 20 },
                      children: [
                        new TextRun({ text: g.materi, bold: true, font: "Times New Roman", size: 19 }),
                      ],
                    }),
                    new Paragraph({
                      spacing: { before: 0, after: 20 },
                      children: [
                        new TextRun({ text: `${g.totalTp} TP · ${g.profilLulusan}`, font: "Times New Roman", size: 17 }),
                      ],
                    }),
                  ],
                  { widthDxa: colWidths[2] }
                ),
                makeCell(tpParagraphs, { widthDxa: colWidths[3] }),
                makeCell(
                  [
                    new Paragraph({
                      alignment: AlignmentType.CENTER,
                      spacing: { before: 30, after: 15 },
                      children: [
                        new TextRun({ text: `${g.totalJp} JP`, bold: true, font: "Times New Roman", size: 19 }),
                      ],
                    }),
                    new Paragraph({
                      alignment: AlignmentType.CENTER,
                      spacing: { before: 0, after: 20 },
                      children: [
                        new TextRun({ text: `(${g.totalPertemuan}x pert.)`, font: "Times New Roman", size: 17 }),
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
              makeCell(`TOTAL (${rekap.totalGroups} MATERI · ${rekap.totalCount} TP)`, {
                bold: true,
                align: AlignmentType.RIGHT,
                fill: "E2E8F0",
                columnSpan: 4,
              }),
              makeCell(`${rekap.totalJp} JP`, {
                bold: true,
                align: AlignmentType.CENTER,
                fill: "E2E8F0",
                widthDxa: colWidths[4],
              }),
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
                    children: [new TextRun({ text: "Mengetahui,", font: "Times New Roman", size: 21 })],
                  }),
                  new Paragraph({
                    alignment: AlignmentType.CENTER,
                    spacing: { before: 0, after: 0 },
                    children: [new TextRun({ text: "Kepala Sekolah", bold: true, font: "Times New Roman", size: 21 })],
                  }),
                  new Paragraph({
                    alignment: AlignmentType.CENTER,
                    spacing: { before: 640, after: 0 },
                    children: [new TextRun({ text: namaKepsek, bold: true, underline: {}, font: "Times New Roman", size: 21 })],
                  }),
                  new Paragraph({
                    alignment: AlignmentType.CENTER,
                    spacing: { before: 20, after: 0 },
                    children: [new TextRun({ text: `NIP. ${nipKepsek}`, font: "Times New Roman", size: 20 })],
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
                    children: [new TextRun({ text: kotaTanggal, font: "Times New Roman", size: 21 })],
                  }),
                  new Paragraph({
                    alignment: AlignmentType.CENTER,
                    spacing: { before: 0, after: 0 },
                    children: [new TextRun({ text: "Guru Mata Pelajaran", bold: true, font: "Times New Roman", size: 21 })],
                  }),
                  new Paragraph({
                    alignment: AlignmentType.CENTER,
                    spacing: { before: 640, after: 0 },
                    children: [new TextRun({ text: namaGuru, bold: true, underline: {}, font: "Times New Roman", size: 21 })],
                  }),
                  new Paragraph({
                    alignment: AlignmentType.CENTER,
                    spacing: { before: 20, after: 0 },
                    children: [new TextRun({ text: `NIP. ${nipGuru}`, font: "Times New Roman", size: 20 })],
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
                children: [
                  new TextRun({
                    text: "ALUR TUJUAN PEMBELAJARAN (ATP)",
                    bold: true,
                    font: "Times New Roman",
                    size: 26,
                  }),
                ],
              }),
              new Paragraph({
                spacing: { after: 120 },
                children: [
                  new TextRun({
                    text: `Mata Pelajaran: ${mataPelajaran} | Kelas/Fase: ${kelasFase} | Tahun Pelajaran: ${tahunAjaran} | Total: ${rekap.totalGroups} Materi · ${rekap.totalCount} TP (${rekap.totalJp} JP)`,
                    font: "Times New Roman",
                    size: 21,
                  }),
                ],
              }),
              table,
              new Paragraph({ spacing: { before: 240, after: 0 } }),
              ttdTable,
            ],
          },
        ],
      });

      const blob = await Packer.toBlob(doc);
      triggerDownload(
        new Blob([blob], { type: DOCX_MIME }),
        `ATP_${mataPelajaran.replace(/\s+/g, "_")}_${tahunAjaran.replace("/", "-")}_FREE.docx`
      );
      setPesan("File ATP (.docx) edisi FREE berhasil diunduh.");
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

        <div className="inline-flex items-center gap-1.5 rounded-xl border border-slate-200 bg-white px-3.5 py-2 text-xs font-bold text-slate-700 shadow-sm">
          <ListOrdered className="h-4 w-4 text-indigo-600" />
          <span>{rekap.totalGroups} Materi &middot; {rekap.totalCount} TP</span>
        </div>
      </div>

      <MonetagExportGateBar
        pendingAksi={pendingAksi}
        kuotaHabis={kuotaHabis}
        errorGate={errorGate}
        onLanjutkan={lanjutkanPendingAksi}
      />

      <div className="grid grid-cols-1 gap-3 md:grid-cols-3 print:hidden">
        <div className="rounded-2xl border border-slate-200 bg-white px-5 py-4 shadow-sm">
          <div className="text-[11px] font-bold uppercase tracking-wider text-slate-500">
            Semester 1 (Ganjil)
          </div>
          <div className="mt-1 text-base font-extrabold text-slate-900">
            {rekap.sem1Count} TP &middot; {rekap.sem1Jp} JP
          </div>
        </div>
        <div className="rounded-2xl border border-slate-200 bg-white px-5 py-4 shadow-sm">
          <div className="text-[11px] font-bold uppercase tracking-wider text-slate-500">
            Semester 2 (Genap)
          </div>
          <div className="mt-1 text-base font-extrabold text-slate-900">
            {rekap.sem2Count} TP &middot; {rekap.sem2Jp} JP
          </div>
        </div>
        <div className="rounded-2xl border border-indigo-200 bg-white px-5 py-4 shadow-sm">
          <div className="text-[11px] font-bold uppercase tracking-wider text-indigo-600">
            Total 1 Tahun
          </div>
          <div className="mt-1 text-base font-extrabold text-slate-900">
            {rekap.totalGroups} Materi &middot; {rekap.totalCount} TP &middot; {rekap.totalJp} JP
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
          className="mx-auto max-w-[920px] bg-white px-8 py-10 shadow-md border border-slate-200 print:shadow-none print:border-0"
          style={{ fontFamily: '"Times New Roman", Times, serif' }}
        >
          <div className="mb-4 rounded border border-amber-300 bg-amber-50 px-3 py-1 text-center text-xs font-bold text-amber-800">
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
            ALUR TUJUAN PEMBELAJARAN (ATP)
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
                <td className="py-0.5 font-bold">Cakupan</td>
                <td className="text-center font-bold">:</td>
                <td>Satu Tahun (Semester 1 &amp; Semester 2)</td>
              </tr>
              <tr>
                <td className="py-0.5 font-bold">Tahun Pelajaran</td>
                <td className="text-center font-bold">:</td>
                <td>{tahunAjaran}</td>
              </tr>
            </tbody>
          </table>

          {viewMode === "preview" ? (
            <table className="w-full border-collapse border border-slate-900 text-[13px] text-slate-900">
              <thead>
                <tr className="bg-slate-100">
                  <th className="border border-slate-900 px-2 py-2 w-11 text-center">NO</th>
                  <th className="border border-slate-900 px-2 py-2 w-20 text-center">SEM</th>
                  <th className="border border-slate-900 px-2.5 py-2 w-44 text-left">MATERI POKOK</th>
                  <th className="border border-slate-900 px-2.5 py-2 text-left">ALUR TUJUAN PEMBELAJARAN (BERBAGIAN)</th>
                  <th className="border border-slate-900 px-2 py-2 w-24 text-center">ALOKASI</th>
                </tr>
              </thead>
              <tbody>
                {groups.length === 0 ? (
                  <tr>
                    <td colSpan={5} className="border border-slate-900 px-4 py-6 text-center text-slate-500">
                      Belum ada data ATP. Jalankan Analisis AI lalu klik Sinkron AI.
                    </td>
                  </tr>
                ) : (
                  groups.map((g) => (
                    <tr key={g.key}>
                      <td className="border border-slate-900 px-2 py-2 text-center align-top">{g.no}</td>
                      <td className="border border-slate-900 px-2 py-2 text-center align-top">Sem {g.semester}</td>
                      <td className="border border-slate-900 px-2.5 py-2 align-top">
                        <div className="font-bold">{g.materi}</div>
                        <div className="text-[11px] text-slate-600 mt-0.5">
                          {g.totalTp} TP &middot; {g.profilLulusan}
                        </div>
                      </td>
                      <td className="border border-slate-900 px-2.5 py-2 align-top space-y-2">
                        {g.bagian.map((bag) => (
                          <div key={bag.judul}>
                            <div className="text-[12px] font-bold text-slate-900">{bag.judul}</div>
                            <ul className="list-disc pl-4 space-y-0.5 mt-0.5">
                              {bag.items.map((it) => (
                                <li key={it.id}>
                                  <span className="font-semibold">{it.kodeTp}:</span> {it.tp}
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
                    </tr>
                  ))
                )}
                <tr className="bg-slate-100 font-bold">
                  <td colSpan={4} className="border border-slate-900 px-3 py-2 text-right">
                    TOTAL ({rekap.totalGroups} MATERI &middot; {rekap.totalCount} TP)
                  </td>
                  <td className="border border-slate-900 px-2 py-2 text-center">
                    {rekap.totalJp} JP
                  </td>
                </tr>
              </tbody>
            </table>
          ) : (
            <div className="space-y-2.5 font-sans">
              <div className="flex justify-end">
                <button
                  type="button"
                  onClick={() =>
                    setRows((prev) => [
                      ...prev,
                      {
                        id: `atp-${Date.now()}`,
                        urutan: prev.length + 1,
                        kodeTp: `TP.${prev.length + 1}`,
                        semester: "1",
                        materi: "Materi Baru",
                        tp: "Peserta didik mampu menjelaskan konsep dengan tepat.",
                        jp: 4,
                        alokasiPertemuan: 2,
                        profilLulusan: "Bernalar Kritis, Mandiri",
                      },
                    ])
                  }
                  className="inline-flex items-center gap-1 rounded-xl bg-indigo-600 px-3 py-1.5 text-xs font-semibold text-white"
                >
                  <Plus className="h-3.5 w-3.5" />
                  <span>Tambah Baris ATP</span>
                </button>
              </div>
              {rows.map((r, idx) => (
                <div
                  key={r.id}
                  className="grid grid-cols-1 gap-2 rounded-xl border border-slate-200 bg-slate-50 p-3 md:grid-cols-12 items-start"
                >
                  <input
                    type="text"
                    value={r.kodeTp}
                    onChange={(e) => {
                      const next = [...rows];
                      next[idx] = { ...next[idx], kodeTp: e.target.value };
                      setRows(next);
                    }}
                    className="md:col-span-2 rounded-lg border border-slate-200 bg-white px-2 py-1.5 text-xs font-semibold"
                  />
                  <select
                    value={r.semester}
                    onChange={(e) => {
                      const next = [...rows];
                      next[idx] = { ...next[idx], semester: e.target.value === "2" ? "2" : "1" };
                      setRows(next);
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
                      const next = [...rows];
                      next[idx] = { ...next[idx], materi: e.target.value };
                      setRows(next);
                    }}
                    className="md:col-span-3 rounded-lg border border-slate-200 bg-white px-2.5 py-1.5 text-xs"
                  />
                  <input
                    type="number"
                    min={1}
                    value={r.jp}
                    onChange={(e) => {
                      const jp = Math.max(1, Number(e.target.value) || 1);
                      const next = [...rows];
                      next[idx] = {
                        ...next[idx],
                        jp,
                        alokasiPertemuan: Math.max(1, Math.ceil(jp / 2)),
                      };
                      setRows(next);
                    }}
                    className="md:col-span-2 rounded-lg border border-slate-200 bg-white px-2 py-1.5 text-xs text-center"
                  />
                  <button
                    type="button"
                    onClick={() => setRows(rows.filter((_, i) => i !== idx))}
                    className="md:col-span-3 inline-flex items-center justify-center gap-1 rounded-lg border border-rose-200 bg-white px-2 py-1.5 text-xs font-semibold text-rose-600"
                  >
                    <Trash2 className="h-3.5 w-3.5" />
                    <span>Hapus</span>
                  </button>
                  <textarea
                    rows={2}
                    value={r.tp}
                    onChange={(e) => {
                      const next = [...rows];
                      next[idx] = { ...next[idx], tp: e.target.value };
                      setRows(next);
                    }}
                    className="md:col-span-12 rounded-lg border border-slate-200 bg-white px-3 py-1.5 text-xs"
                  />
                </div>
              ))}
            </div>
          )}

          <div className="mt-10 grid grid-cols-2 gap-8 text-[15px] text-slate-900">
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