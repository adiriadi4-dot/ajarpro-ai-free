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
  BookOpen,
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
  LineRuleType,
  ShadingType,
  VerticalAlign,
  type ITableCellBorders,
} from "docx";
import {
  AJARPRO_KEYS,
  bacaAnalisisAi,
  bacaJsonAman,
  sebarkanAnalisisAiKeSemuaModul,
  siarkanSync,
  type AnalisisAiData,
  type AnalisisTpItem,
} from "../lib/ajarproStore";
import type { CpAnalisisBaris, CpTpPoint } from "./AnalisisAI";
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
  npsn?: string;
  logoSekolah?: string;
  namaGuru?: string;
  nipGuru?: string;
  namaKepalaSekolah?: string;
  nipKepalaSekolah?: string;
  kotaTanggal?: string;
  tahunAjaran?: string;
}

interface KurikulumSnapshot {
  mataPelajaran?: string;
  kelas?: string;
  fase?: string;
  semester?: string;
  tahunAjaran?: string;
  cp?: string;
}

const STORAGE_CP_ANALISIS = "ajarpro_cp_analisis_matriks_v2";
const LOCK_KEY = "ajarpro_cptp_locked";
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
      .replace(/[()]/g, "")
      .replace(/\s+/g, " ")
      .trim();
  }
  if (raw && typeof raw === "object") {
    const obj = raw as Record<string, unknown>;
    return bersihkanTeks(obj.teks ?? obj.tp ?? obj.materi ?? "");
  }
  return "";
}

function getPrefixKelas(kelas?: string, fase?: string): string {
  const k = (kelas || "").toUpperCase();
  if (k.includes("XII") || k.includes("12")) return "12";
  if (k.includes("XI") || k.includes("11")) return "11";
  if (k.includes("X") || k.includes("10")) return "10";
  const f = (fase || "").toUpperCase();
  if (f.includes("F")) return "11";
  if (f.includes("E")) return "10";
  return "11";
}

function bangunMatriksDariAnalisisAi(
  ana: AnalisisAiData,
  prefix: string
): CpAnalisisBaris[] {
  const groups = new Map<string, CpAnalisisBaris>();

  (ana.tpList || []).forEach((item: AnalisisTpItem, idx: number) => {
    const materi = bersihkanTeks(item.materi) || `Lingkup Materi ${idx + 1}`;
    const sem: "1" | "2" = item.semester === "2" ? "2" : "1";
    const key = `${sem}::${materi.toLowerCase()}`;

    if (!groups.has(key)) {
      const no = groups.size + 1;
      groups.set(key, {
        id: `cptp-${sem}-${no}`,
        no,
        elemen: materi,
        konten: [materi],
        kompetensi:
          Array.isArray(item.iktp) && item.iktp.length > 0
            ? item.iktp.map((k) => bersihkanTeks(k)).filter(Boolean)
            : ["Menerapkan", "Menganalisis"],
        tpPoints: [],
        tpAcuan: `Diturunkan dari Analisis AI (${materi}).`,
        semester: sem,
        jp: 0,
      });
    }

    const g = groups.get(key)!;
    const teksTp = bersihkanTeks(item.tp);
    if (teksTp) {
      g.tpPoints.push({
        kode:
          bersihkanTeks(item.kode) ||
          `${prefix}.${g.no}.${g.tpPoints.length + 1}`,
        teks: teksTp,
      });
    }
    g.jp += Math.max(2, Number(item.jp) || 2);
  });

  return Array.from(groups.values()).map((g, i) => ({ ...g, no: i + 1 }));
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

function makeBulletParagraphs(items: string[], prefix = "• "): Paragraph[] {
  const clean = items.map((x) => bersihkanTeks(x)).filter(Boolean);
  if (clean.length === 0) {
    return [
      new Paragraph({
        spacing: { before: 30, after: 30 },
        children: [
          new TextRun({ text: "-", font: "Times New Roman", size: 19 }),
        ],
      }),
    ];
  }
  return clean.map(
    (item) =>
      new Paragraph({
        spacing: { before: 25, after: 25 },
        children: [
          new TextRun({
            text: `${prefix}${item}`,
            font: "Times New Roman",
            size: 19,
          }),
        ],
      })
  );
}

export default function CpMenjadiTp() {
  const [viewMode, setViewMode] = useState<"preview" | "edit">("preview");
  const [isExporting, setIsExporting] = useState(false);
  const [pesan, setPesan] = useState<string | null>(null);
  const [kuotaHabis, setKuotaHabis] = useState(false);
  const [pendingAksi, setPendingAksi] = useState<AksiGate | null>(null);
  const [errorGate, setErrorGate] = useState<string | null>(null);

  const [identitas, setIdentitas] = useState<IdentitasSnapshot>({});
  const [kurikulum, setKurikulum] = useState<KurikulumSnapshot>({});
  const [rows, setRows] = useState<CpAnalisisBaris[]>([]);

  const sinkronKuota = useCallback(() => {
    setKuotaHabis(getFreeQuotaRemaining() <= 0);
  }, []);

  const muatData = useCallback((forceAi = false) => {
    const id = bacaJsonAman<IdentitasSnapshot>(AJARPRO_KEYS.identitas, {});
    const kur = bacaJsonAman<KurikulumSnapshot>(AJARPRO_KEYS.kurikulum, {});
    setIdentitas(id);
    setKurikulum(kur);

    const prefix = getPrefixKelas(kur.kelas, kur.fase);
    const isLocked = localStorage.getItem(LOCK_KEY) === "1";
    const savedMatriks = bacaJsonAman<CpAnalisisBaris[]>(STORAGE_CP_ANALISIS, []);
    const ana = bacaAnalisisAi();

    if (forceAi) {
      localStorage.removeItem(LOCK_KEY);
      if (savedMatriks.length > 0) {
        setRows(savedMatriks.map((r, i) => ({ ...r, no: i + 1 })));
        setPesan(`Disinkronkan dari Analisis AI (${savedMatriks.length} elemen).`);
      } else if (ana?.tpList?.length) {
        const mapped = bangunMatriksDariAnalisisAi(ana, prefix);
        setRows(mapped);
        setPesan(`Disinkronkan dari tpList (${mapped.length} elemen).`);
      }
      setTimeout(() => setPesan(null), 3000);
      return;
    }

    if (!isLocked && savedMatriks.length > 0) {
      setRows(savedMatriks.map((r, i) => ({ ...r, no: i + 1 })));
      return;
    }

    if (savedMatriks.length > 0) {
      setRows(savedMatriks.map((r, i) => ({ ...r, no: i + 1 })));
      return;
    }

    if (ana?.tpList?.length) {
      setRows(bangunMatriksDariAnalisisAi(ana, prefix));
      return;
    }

    setRows([]);
  }, []);

  useEffect(() => {
    muatData(false);
    sinkronKuota();
    const onSync = (ev: Event) => {
      const detail = (ev as CustomEvent<{ source?: string; sourceTab?: string }>)
        .detail;
      const src = detail?.source || detail?.sourceTab;
      if (src === "cp-tp") return;
      muatData(src === "analisis-ai");
    };
    const onStorage = () => {
      muatData(false);
      sinkronKuota();
    };
    window.addEventListener("storage", onStorage);
    window.addEventListener(QUOTA_EVENT, sinkronKuota);
    window.addEventListener("ajarpro:sync", onSync);
    return () => {
      window.removeEventListener("storage", onStorage);
      window.removeEventListener(QUOTA_EVENT, sinkronKuota);
      window.removeEventListener("ajarpro:sync", onSync);
    };
  }, [muatData, sinkronKuota]);

  const simpan = () => {
    const normalized = rows.map((r, idx) => ({
      ...r,
      no: idx + 1,
      elemen: bersihkanTeks(r.elemen) || `Lingkup Materi ${idx + 1}`,
      konten: (r.konten || []).map((k) => bersihkanTeks(k)).filter(Boolean),
      kompetensi: (r.kompetensi || [])
        .map((k) => bersihkanTeks(k))
        .filter(Boolean),
      tpPoints: (r.tpPoints || [])
        .map((p, pIdx) => ({
          kode:
            bersihkanTeks(p.kode) ||
            `${getPrefixKelas(kurikulum.kelas, kurikulum.fase)}.${idx + 1}.${pIdx + 1}`,
          teks: bersihkanTeks(p.teks),
        }))
        .filter((p) => p.teks.length > 0),
    }));

    localStorage.setItem(STORAGE_CP_ANALISIS, JSON.stringify(normalized));
    localStorage.setItem(LOCK_KEY, "1");

    const tpList: AnalisisTpItem[] = [];
    let urut = 1;
    normalized.forEach((m) => {
      const jpPerPoint = Math.max(
        2,
        Math.round((Number(m.jp) || 4) / Math.max(1, m.tpPoints.length))
      );
      m.tpPoints.forEach((pt: CpTpPoint) => {
        tpList.push({
          kode: pt.kode,
          materi: m.elemen,
          semester: m.semester,
          tp: pt.teks,
          jp: jpPerPoint,
          iktp: m.kompetensi,
          urutanAtp: urut++,
        });
      });
    });

    const payload: AnalisisAiData = {
      updatedAt: new Date().toISOString(),
      ringkasan: `${kurikulum.mataPelajaran || "Fisika"} ${kurikulum.kelas || "XI"} — ${tpList.length} TP dari ${normalized.length} elemen.`,
      pendekatan: "Kurikulum Merdeka - Deep Learning",
      mataPelajaran: kurikulum.mataPelajaran || "Fisika",
      kelas: kurikulum.kelas || "XI",
      fase: (kurikulum.fase || "Fase F").trim(),
      tahunAjaran: identitas.tahunAjaran || kurikulum.tahunAjaran || "2026/2027",
      semesterAktif:
        kurikulum.semester === "2" ||
        /genap/i.test(String(kurikulum.semester || ""))
          ? "2"
          : "1",
      mingguEfektifSem1: 21,
      mingguEfektifSem2: 19,
      totalJpTarget: tpList.reduce((s, t) => s + (Number(t.jp) || 0), 0),
      tpList,
    };

    sebarkanAnalisisAiKeSemuaModul(payload);
    siarkanSync("cp-tp");
    setRows(normalized);
    setPesan("Matriks CP menjadi TP disimpan & disinkronkan.");
    setTimeout(() => setPesan(null), 3000);
  };

  const rekap = useMemo(() => {
    const sem1Rows = rows.filter((r) => r.semester !== "2");
    const sem2Rows = rows.filter((r) => r.semester === "2");
    const sem1Tp = sem1Rows.reduce((s, r) => s + (r.tpPoints?.length || 0), 0);
    const sem2Tp = sem2Rows.reduce((s, r) => s + (r.tpPoints?.length || 0), 0);
    const sem1Jp = sem1Rows.reduce((s, r) => s + (Number(r.jp) || 0), 0);
    const sem2Jp = sem2Rows.reduce((s, r) => s + (Number(r.jp) || 0), 0);
    return {
      sem1Tp,
      sem2Tp,
      sem1Jp,
      sem2Jp,
      totalTp: sem1Tp + sem2Tp,
      totalJp: sem1Jp + sem2Jp,
    };
  }, [rows]);

  const namaSekolah = (
    identitas.namaSekolah || "SMA ISLAM PLUS MUSTHOFA KAMAL"
  ).toUpperCase();
  const yayasan = (
    identitas.yayasan || "YAYASAN PENDIDIKAN ISLAM MUSTHOFA KAMAL"
  ).toUpperCase();
  const akreditasi =
    identitas.akreditasi || 'TERAKREDITASI "A" — NOMOR: 036/BAN-PDM/SK/2023';
  const alamatSekolah = normalisasiAlamat(identitas.alamatSekolah);
  const npsn = identitas.npsn || "70014086";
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
    identitas.namaKepalaSekolah || "M. Irwan, S.Pd., M.Pd., Gr";
  const nipKepsek = identitas.nipKepalaSekolah || "-";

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
      const parsedLogo = parseLogoBase64(identitas.logoSekolah);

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

      const identitasRows: [string, string][] = [
        ["Nama Sekolah", namaSekolah],
        ["Mata Pelajaran", mataPelajaran],
        ["Kelas / Fase", kelasFase],
        ["Cakupan", "Satu Tahun (Semester 1 & Semester 2)"],
        ["Tahun Pelajaran", tahunAjaran],
      ];

      const identitasTable = new Table({
        width: { size: CONTENT_WIDTH_DXA, type: WidthType.DXA },
        layout: TableLayoutType.FIXED,
        columnWidths: [2400, 320, 7746],
        borders: TABLE_NO_BORDERS,
        rows: identitasRows.map(
          ([label, val]) =>
            new TableRow({
              cantSplit: true,
              children: [
                new TableCell({
                  width: { size: 2400, type: WidthType.DXA },
                  borders: NO_BORDERS,
                  margins: { top: 30, bottom: 30, left: 20, right: 20 },
                  children: [
                    new Paragraph({
                      spacing: { before: 0, after: 0, line: 240 },
                      children: [
                        new TextRun({
                          text: label,
                          bold: true,
                          font: "Times New Roman",
                          size: 21,
                        }),
                      ],
                    }),
                  ],
                }),
                new TableCell({
                  width: { size: 320, type: WidthType.DXA },
                  borders: NO_BORDERS,
                  margins: { top: 30, bottom: 30, left: 10, right: 10 },
                  children: [
                    new Paragraph({
                      alignment: AlignmentType.CENTER,
                      spacing: { before: 0, after: 0, line: 240 },
                      children: [
                        new TextRun({
                          text: ":",
                          bold: true,
                          font: "Times New Roman",
                          size: 21,
                        }),
                      ],
                    }),
                  ],
                }),
                new TableCell({
                  width: { size: 7746, type: WidthType.DXA },
                  borders: NO_BORDERS,
                  margins: { top: 30, bottom: 30, left: 20, right: 20 },
                  children: [
                    new Paragraph({
                      spacing: { before: 0, after: 0, line: 240 },
                      children: [
                        new TextRun({
                          text: val,
                          font: "Times New Roman",
                          size: 21,
                        }),
                      ],
                    }),
                  ],
                }),
              ],
            })
        ),
      });

      const cpClean = (kurikulum.cp || "").replace(/\s+/g, " ").trim();
      const cpBoxTable = cpClean
        ? [
            new Paragraph({ spacing: { before: 120, after: 0 } }),
            new Table({
              width: { size: CONTENT_WIDTH_DXA, type: WidthType.DXA },
              layout: TableLayoutType.FIXED,
              columnWidths: [CONTENT_WIDTH_DXA],
              borders: {
                top: { style: BorderStyle.SINGLE, size: 6, color: "94A3B8" },
                bottom: { style: BorderStyle.SINGLE, size: 6, color: "94A3B8" },
                left: { style: BorderStyle.SINGLE, size: 6, color: "94A3B8" },
                right: { style: BorderStyle.SINGLE, size: 6, color: "94A3B8" },
                insideHorizontal: {
                  style: BorderStyle.NONE,
                  size: 0,
                  color: "FFFFFF",
                },
                insideVertical: {
                  style: BorderStyle.NONE,
                  size: 0,
                  color: "FFFFFF",
                },
              },
              rows: [
                new TableRow({
                  cantSplit: true,
                  children: [
                    new TableCell({
                      width: { size: CONTENT_WIDTH_DXA, type: WidthType.DXA },
                      shading: {
                        type: ShadingType.CLEAR,
                        color: "auto",
                        fill: "F8FAFC",
                      },
                      margins: {
                        top: 120,
                        bottom: 120,
                        left: 180,
                        right: 180,
                      },
                      children: [
                        new Paragraph({
                          spacing: { before: 0, after: 60 },
                          children: [
                            new TextRun({
                              text: "A. Rumusan Capaian Pembelajaran (CP)",
                              bold: true,
                              font: "Times New Roman",
                              size: 20,
                            }),
                          ],
                        }),
                        new Paragraph({
                          alignment: AlignmentType.JUSTIFIED,
                          spacing: {
                            before: 0,
                            after: 0,
                            line: 276,
                            lineRule: LineRuleType.AUTO,
                          },
                          children: [
                            new TextRun({
                              text: cpClean,
                              font: "Times New Roman",
                              size: 19,
                            }),
                          ],
                        }),
                      ],
                    }),
                  ],
                }),
              ],
            }),
          ]
        : [];

      const colWidths = [628, 2302, 2093, 1884, 3559];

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
              makeCell("ELEMEN / LINGKUP CP", {
                bold: true,
                align: AlignmentType.CENTER,
                fill: "E8EEF5",
                widthDxa: colWidths[1],
              }),
              makeCell("KONTEN", {
                bold: true,
                align: AlignmentType.CENTER,
                fill: "E8EEF5",
                widthDxa: colWidths[2],
              }),
              makeCell("KOMPETENSI", {
                bold: true,
                align: AlignmentType.CENTER,
                fill: "E8EEF5",
                widthDxa: colWidths[3],
              }),
              makeCell("TUJUAN PEMBELAJARAN (TP)", {
                bold: true,
                align: AlignmentType.CENTER,
                fill: "E8EEF5",
                widthDxa: colWidths[4],
              }),
            ],
          }),
          ...rows.map((r, i) =>
            new TableRow({
              cantSplit: true,
              children: [
                makeCell(String(i + 1), {
                  align: AlignmentType.CENTER,
                  widthDxa: colWidths[0],
                }),
                makeCell(
                  [
                    new Paragraph({
                      spacing: { before: 30, after: 20 },
                      children: [
                        new TextRun({
                          text: bersihkanTeks(r.elemen),
                          bold: true,
                          font: "Times New Roman",
                          size: 19,
                        }),
                      ],
                    }),
                    new Paragraph({
                      spacing: { before: 0, after: 30 },
                      children: [
                        new TextRun({
                          text: `Sem ${r.semester} · ${r.jp} JP`,
                          font: "Times New Roman",
                          size: 17,
                        }),
                      ],
                    }),
                  ],
                  { widthDxa: colWidths[1] }
                ),
                makeCell(makeBulletParagraphs(r.konten || []), {
                  widthDxa: colWidths[2],
                }),
                makeCell(makeBulletParagraphs(r.kompetensi || []), {
                  widthDxa: colWidths[3],
                }),
                makeCell(
                  (r.tpPoints || []).map(
                    (p) =>
                      new Paragraph({
                        spacing: { before: 30, after: 40 },
                        children: [
                          new TextRun({
                            text: `${bersihkanTeks(p.kode)} `,
                            bold: true,
                            font: "Times New Roman",
                            size: 19,
                          }),
                          new TextRun({
                            text: bersihkanTeks(p.teks),
                            font: "Times New Roman",
                            size: 19,
                          }),
                        ],
                      })
                  ),
                  { widthDxa: colWidths[4] }
                ),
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
                    text: "ANALISIS CP MENJADI TUJUAN PEMBELAJARAN (TP)",
                    bold: true,
                    font: "Times New Roman",
                    size: 26,
                  }),
                ],
              }),
              identitasTable,
              ...cpBoxTable,
              new Paragraph({
                spacing: { before: 120, after: 120 },
                children: [
                  new TextRun({
                    text: `Rekapitulasi: ${rows.length} Elemen | ${rekap.totalTp} TP | ${rekap.totalJp} JP`,
                    italics: true,
                    font: "Times New Roman",
                    size: 19,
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
        `ANALISIS_CP_MENJADI_TP_${tahunAjaran.replace("/", "-")}_FREE.docx`
      );
      setPesan("File Analisis CP menjadi TP (.docx) edisi FREE berhasil diunduh.");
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
          <BookOpen className="h-4 w-4 text-indigo-600" />
          <span>{rows.length} Elemen</span>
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
            {rekap.sem1Tp} TP &middot; {rekap.sem1Jp} JP
          </div>
        </div>
        <div className="rounded-2xl border border-slate-200 bg-white px-5 py-4 shadow-sm">
          <div className="text-[11px] font-bold uppercase tracking-wider text-slate-500">
            Semester 2 (Genap)
          </div>
          <div className="mt-1 text-base font-extrabold text-slate-900">
            {rekap.sem2Tp} TP &middot; {rekap.sem2Jp} JP
          </div>
        </div>
        <div className="rounded-2xl border border-indigo-200 bg-white px-5 py-4 shadow-sm">
          <div className="text-[11px] font-bold uppercase tracking-wider text-indigo-600">
            Total 1 Tahun
          </div>
          <div className="mt-1 text-base font-extrabold text-slate-900">
            {rekap.totalTp} TP &middot; {rekap.totalJp} JP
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
            {identitas.logoSekolah ? (
              <img
                src={identitas.logoSekolah}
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
            ANALISIS CP MENJADI TUJUAN PEMBELAJARAN (TP)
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

          {kurikulum.cp && (
            <div className="mb-5 rounded border border-slate-400 bg-slate-50/60 p-3 text-[13px] leading-relaxed text-slate-800">
              <div className="font-bold mb-1">
                A. Rumusan Capaian Pembelajaran (CP)
              </div>
              <p>{kurikulum.cp}</p>
            </div>
          )}

          {viewMode === "preview" ? (
            <table className="w-full border-collapse border border-slate-900 text-[13px] text-slate-900">
              <thead>
                <tr className="bg-slate-100">
                  <th className="border border-slate-900 px-2 py-2 w-11 text-center">
                    NO
                  </th>
                  <th className="border border-slate-900 px-2.5 py-2 w-40 text-left">
                    ELEMEN / LINGKUP CP
                  </th>
                  <th className="border border-slate-900 px-2.5 py-2 w-40 text-left">
                    KONTEN
                  </th>
                  <th className="border border-slate-900 px-2.5 py-2 w-36 text-left">
                    KOMPETENSI
                  </th>
                  <th className="border border-slate-900 px-2.5 py-2 text-left">
                    TUJUAN PEMBELAJARAN (TP)
                  </th>
                </tr>
              </thead>
              <tbody>
                {rows.length === 0 ? (
                  <tr>
                    <td
                      colSpan={5}
                      className="border border-slate-900 px-4 py-6 text-center text-slate-500"
                    >
                      Belum ada data TP. Jalankan Analisis AI lalu klik Sinkron AI.
                    </td>
                  </tr>
                ) : (
                  rows.map((r, i) => (
                    <tr key={r.id}>
                      <td className="border border-slate-900 px-2 py-2 text-center align-top">
                        {i + 1}
                      </td>
                      <td className="border border-slate-900 px-2.5 py-2 align-top">
                        <div className="font-bold">
                          {bersihkanTeks(r.elemen)}
                        </div>
                        <div className="text-[11px] text-slate-600 mt-0.5">
                          Sem {r.semester} &middot; {r.jp} JP
                        </div>
                      </td>
                      <td className="border border-slate-900 px-2.5 py-2 align-top">
                        <ul className="list-disc pl-4 space-y-0.5">
                          {(r.konten || []).map((k, ki) => (
                            <li key={ki}>{bersihkanTeks(k)}</li>
                          ))}
                        </ul>
                      </td>
                      <td className="border border-slate-900 px-2.5 py-2 align-top">
                        <ul className="list-disc pl-4 space-y-0.5">
                          {(r.kompetensi || []).map((k, ki) => (
                            <li key={ki}>{bersihkanTeks(k)}</li>
                          ))}
                        </ul>
                      </td>
                      <td className="border border-slate-900 px-2.5 py-2 align-top">
                        <div className="space-y-1.5">
                          {(r.tpPoints || []).map((pt, pi) => (
                            <div key={pi}>
                              <span className="font-bold mr-1.5">
                                {bersihkanTeks(pt.kode)}
                              </span>
                              <span>{bersihkanTeks(pt.teks)}</span>
                            </div>
                          ))}
                        </div>
                      </td>
                    </tr>
                  ))
                )}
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
                        id: `cptp-${Date.now()}`,
                        no: prev.length + 1,
                        elemen: "Elemen Baru",
                        konten: ["Topik baru"],
                        kompetensi: ["Menerapkan", "Menganalisis"],
                        tpPoints: [
                          {
                            kode: `${getPrefixKelas(kurikulum.kelas, kurikulum.fase)}.${prev.length + 1}.1`,
                            teks: "Peserta didik mampu menjelaskan konsep dasar secara tepat.",
                          },
                        ],
                        tpAcuan: "Input manual.",
                        semester: "1",
                        jp: 4,
                      },
                    ])
                  }
                  className="inline-flex items-center gap-1 rounded-xl bg-indigo-600 px-3 py-1.5 text-xs font-semibold text-white"
                >
                  <Plus className="h-3.5 w-3.5" />
                  <span>Tambah Elemen</span>
                </button>
              </div>
              {rows.map((r, idx) => (
                <div
                  key={r.id}
                  className="rounded-xl border border-slate-200 bg-slate-50 p-4 space-y-2.5"
                >
                  <div className="flex flex-wrap gap-2 items-center">
                    <input
                      type="text"
                      value={r.elemen}
                      onChange={(e) => {
                        const next = [...rows];
                        next[idx] = { ...next[idx], elemen: e.target.value };
                        setRows(next);
                      }}
                      className="flex-1 min-w-[200px] rounded-lg border border-slate-200 bg-white px-3 py-1.5 text-xs font-semibold"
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
                      type="number"
                      min={2}
                      value={r.jp}
                      onChange={(e) => {
                        const next = [...rows];
                        next[idx] = {
                          ...next[idx],
                          jp: Math.max(2, Number(e.target.value) || 2),
                        };
                        setRows(next);
                      }}
                      className="w-20 rounded-lg border border-slate-200 bg-white px-2.5 py-1.5 text-xs text-center"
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
                    rows={3}
                    value={(r.tpPoints || [])
                      .map((p) => `${p.kode} | ${p.teks}`)
                      .join("\n")}
                    onChange={(e) => {
                      const lines = e.target.value
                        .split("\n")
                        .filter((l) => l.trim());
                      const nextTp: CpTpPoint[] = lines.map((l, pi) => {
                        const [kodeRaw, ...rest] = l.split("|");
                        const teks = (
                          rest.length > 0 ? rest.join("|") : kodeRaw
                        ).trim();
                        const kode =
                          rest.length > 0
                            ? kodeRaw.trim()
                            : `${getPrefixKelas(kurikulum.kelas, kurikulum.fase)}.${idx + 1}.${pi + 1}`;
                        return { kode, teks };
                      });
                      const next = [...rows];
                      next[idx] = { ...next[idx], tpPoints: nextTp };
                      setRows(next);
                    }}
                    className="w-full rounded-lg border border-slate-200 bg-white px-3 py-2 font-mono text-xs"
                  />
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