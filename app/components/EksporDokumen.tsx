"use client";

import { useState, useEffect } from "react";
import {
  FileText,
  Download,
  CheckCircle2,
  FileSpreadsheet,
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
  WidthType,
  AlignmentType,
  HeadingLevel,
  BorderStyle,
} from "docx";
import jsPDF from "jspdf";
import autoTable from "jspdf-autotable";

const QUOTA_KEY = "ajarpro_free_quota_v1";
const MAX_QUOTA = 3;
const MONETAG_DOWNLOAD_URL = "https://uplcm.com/4/12443458";
const PRO_CHECKOUT_URL =
  "https://winme.id/jayaraya1/ajarpro-ai-smart-teaching-document-generator";

interface Identitas {
  namaSekolah?: string;
  mataPelajaran?: string;
  faseKelas?: string;
  semester?: string;
  tahunPelajaran?: string;
  namaGuru?: string;
  namaKepalaSekolah?: string;
}

interface ItemTP {
  id?: string;
  kode?: string;
  elemen?: string;
  konten?: string | string[];
  kompetensi?: string | string[];
  tp?: string;
  tpTurunan?: string;
  materi?: string;
  jp?: number;
}

interface ModulItem {
  id?: string;
  tpKode?: string;
  materi?: string;
  jp?: number;
  pertemuan?: number;
  model?: string;
  pemahamanBermakna?: string;
  pertanyaanPemantik?: string;
  memahami?: string;
  mengaplikasi?: string;
  merefleksi?: string;
}

interface LkpdItem {
  id?: string;
  tpKode?: string;
  pertemuan?: number;
  judul?: string;
  tujuan?: string;
  materiRingkas?: string;
  aktivitas?: string;
  soalHots?: string;
}

interface SoalItem {
  id?: string;
  tpKode?: string;
  bentuk?: string;
  level?: string;
  pertanyaan?: string;
  opsi?: string[] | string;
  kunci?: string;
  rubrik?: string;
}

type JenisDokumen = "cp_tp" | "modul" | "lkpd" | "asesmen" | "paket";
type FormatEkspor = "docx" | "pdf";

interface PendingDownload {
  jenis: JenisDokumen;
  format: FormatEkspor;
}

const toLines = (v?: string | string[]): string => {
  if (Array.isArray(v)) {
    const out = v.map((s) => String(s ?? "").trim()).filter(Boolean).join("\n");
    return out || "-";
  }
  const out = String(v ?? "").trim();
  return out || "-";
};

const sanitizeFileName = (name: string) =>
  name
    .replace(/[\\/:*?"<>|]+/g, "_")
    .replace(/\s+/g, "_")
    .replace(/_+/g, "_")
    .replace(/^_|_$/g, "") || "Dokumen_AJARPRO";

const borderSel = {
  top: { style: BorderStyle.SINGLE, size: 4, color: "0F172A" },
  bottom: { style: BorderStyle.SINGLE, size: 4, color: "0F172A" },
  left: { style: BorderStyle.SINGLE, size: 4, color: "0F172A" },
  right: { style: BorderStyle.SINGLE, size: 4, color: "0F172A" },
};

const selDocx = (
  teks: string,
  bold = false,
  align: (typeof AlignmentType)[keyof typeof AlignmentType] = AlignmentType.LEFT
) => {
  const lines = (teks || "-").split(/\r?\n/).filter((l) => l.length > 0);
  const safeLines = lines.length > 0 ? lines : ["-"];
  return new TableCell({
    borders: borderSel,
    children: safeLines.map(
      (baris) =>
        new Paragraph({
          alignment: align,
          spacing: { before: 40, after: 40 },
          children: [new TextRun({ text: baris, bold, size: 20, font: "Calibri" })],
        })
    ),
  });
};

const simpanBlob = (blob: Blob, namaFile: string) => {
  const url = URL.createObjectURL(blob);
  const a = document.createElement("a");
  a.href = url;
  a.download = namaFile;
  a.rel = "noopener";
  a.style.display = "none";
  document.body.appendChild(a);
  a.click();
  document.body.removeChild(a);
  window.setTimeout(() => URL.revokeObjectURL(url), 5000);
};

export default function EksporDokumen() {
  const [identitas, setIdentitas] = useState<Identitas>({});
  const [cp, setCp] = useState("");
  const [daftarTP, setDaftarTP] = useState<ItemTP[]>([]);
  const [modulList, setModulList] = useState<ModulItem[]>([]);
  const [lkpdList, setLkpdList] = useState<LkpdItem[]>([]);
  const [soalList, setSoalList] = useState<SoalItem[]>([]);
  const [busy, setBusy] = useState(false);
  const [status, setStatus] = useState("");
  const [error, setError] = useState("");
  const [kuotaHabis, setKuotaHabis] = useState(false);
  const [pendingDownload, setPendingDownload] = useState<PendingDownload | null>(null);

  const bacaKuotaTersisa = () => {
    try {
      const saved = Number(localStorage.getItem(QUOTA_KEY) || "0");
      const used = Number.isFinite(saved) ? Math.max(0, saved) : 0;
      const sisa = Math.max(0, MAX_QUOTA - used);
      setKuotaHabis(sisa <= 0);
      return sisa;
    } catch {
      return MAX_QUOTA;
    }
  };

  const pakaiSatuKuota = (): boolean => {
    const sisa = bacaKuotaTersisa();
    if (sisa <= 0) {
      setKuotaHabis(true);
      setPendingDownload(null);
      setError("Kuota uji coba FREE (3/3) sudah habis. Silakan upgrade ke PRO.");
      window.open(PRO_CHECKOUT_URL, "_blank", "noopener,noreferrer");
      return false;
    }

    try {
      const saved = Number(localStorage.getItem(QUOTA_KEY) || "0");
      const used = Number.isFinite(saved) ? Math.max(0, saved) : 0;
      const nextUsed = Math.min(MAX_QUOTA, used + 1);
      localStorage.setItem(QUOTA_KEY, String(nextUsed));
      setKuotaHabis(MAX_QUOTA - nextUsed <= 0);
      window.dispatchEvent(new Event("ajarpro:quota-updated"));
    } catch {
      // Abaikan error penyimpanan lokal
    }

    return true;
  };

  const mulaiAlurDownload = (jenis: JenisDokumen, format: FormatEkspor) => {
    setError("");
    setStatus("");
    const sisa = bacaKuotaTersisa();
    if (sisa <= 0) {
      setError("Kuota uji coba FREE (3/3) sudah habis. Silakan upgrade ke PRO.");
      window.open(PRO_CHECKOUT_URL, "_blank", "noopener,noreferrer");
      return;
    }

    const popup = window.open(MONETAG_DOWNLOAD_URL, "_blank", "noopener,noreferrer");
    setPendingDownload({ jenis, format });
    if (!popup) {
      setError(
        "Tab sponsor/iklan diblokir browser. Izinkan pop-up lalu klik tautan sponsor di bawah sebelum melanjutkan unduh."
      );
    }
  };

  useEffect(() => {
    bacaKuotaTersisa();
    const onQuotaSync = () => bacaKuotaTersisa();
    window.addEventListener("ajarpro:quota-updated", onQuotaSync);
    window.addEventListener("storage", onQuotaSync);

    try {
      const id = localStorage.getItem("ajarpro_identitas");
      if (id) setIdentitas(JSON.parse(id) as Identitas);

      const kur = localStorage.getItem("ajarpro_kurikulum");
      if (kur) {
        const parsed = JSON.parse(kur) as {
          cp?: string;
          daftarTP?: ItemTP[];
          tpList?: ItemTP[];
          items?: ItemTP[];
        };
        if (parsed.cp) setCp(parsed.cp);
        const listTP = Array.isArray(parsed.daftarTP)
          ? parsed.daftarTP
          : Array.isArray(parsed.tpList)
          ? parsed.tpList
          : Array.isArray(parsed.items)
          ? parsed.items
          : Array.isArray(parsed)
          ? (parsed as unknown as ItemTP[])
          : [];
        setDaftarTP(listTP);
      }

      const mod = localStorage.getItem("ajarpro_modul");
      if (mod) {
        const parsed = JSON.parse(mod);
        if (Array.isArray(parsed)) setModulList(parsed);
      }

      const lk = localStorage.getItem("ajarpro_lkpd");
      if (lk) {
        const parsed = JSON.parse(lk);
        if (Array.isArray(parsed)) setLkpdList(parsed);
      }

      const as = localStorage.getItem("ajarpro_asesmen");
      if (as) {
        const parsed = JSON.parse(as);
        if (Array.isArray(parsed)) setSoalList(parsed);
      }
    } catch {
      setError("Gagal membaca sebagian data dari localStorage.");
    }

    return () => {
      window.removeEventListener("ajarpro:quota-updated", onQuotaSync);
      window.removeEventListener("storage", onQuotaSync);
    };
  }, []);

  const sekolah = identitas.namaSekolah || "SMA Islam Plus Musthofa Kamal";
  const mapel = identitas.mataPelajaran || "Fisika";
  const faseKelas = identitas.faseKelas || "X/E";
  const semester = identitas.semester || "Ganjil (1)";
  const tahun = identitas.tahunPelajaran || "2026/2027";
  const guru = identitas.namaGuru || "M. Riadi, S.Pd,. Gr";
  const kepsek = identitas.namaKepalaSekolah || "M. Irwan, S.Pd,. Gr";

  const namaDasar = (jenis: JenisDokumen) => {
    const labelMap: Record<JenisDokumen, string> = {
      cp_tp: "Analisis_CP_TP",
      modul: "Modul_Ajar",
      lkpd: "LKPD_Bahan_Ajar",
      asesmen: "Asesmen_Bank_Soal",
      paket: "Paket_Perangkat_Ajar",
    };
    return sanitizeFileName(`${labelMap[jenis]}_${mapel}_${faseKelas}`);
  };

  const downloadDocx = async (jenis: JenisDokumen) => {
    setError("");
    setStatus("");
    if (!pakaiSatuKuota()) return;

    setBusy(true);

    try {
      const children: (Paragraph | Table)[] = [
        new Paragraph({
          alignment: AlignmentType.CENTER,
          spacing: { after: 80 },
          children: [
            new TextRun({
              text: "AJARPRO AI FREE — WATERMARK AKTIF (UPGRADE KE PRO UNTUK MENGHAPUS)",
              bold: true,
              size: 16,
              color: "B45309",
              font: "Calibri",
            }),
          ],
        }),
        new Paragraph({
          text: sekolah.toUpperCase(),
          heading: HeadingLevel.HEADING_2,
          alignment: AlignmentType.CENTER,
        }),
        new Paragraph({
          alignment: AlignmentType.CENTER,
          spacing: { after: 200 },
          children: [
            new TextRun({
              text: `${mapel} · Kelas/Fase ${faseKelas} · Semester ${semester} · Tahun Pelajaran ${tahun}`,
              size: 20,
              font: "Calibri",
            }),
          ],
        }),
      ];

      if (jenis === "cp_tp" || jenis === "paket") {
        const tpRows =
          daftarTP.length > 0
            ? daftarTP.map(
                (t, idx) =>
                  new TableRow({
                    children: [
                      selDocx(String(idx + 1), false, AlignmentType.CENTER),
                      selDocx(toLines(t.elemen)),
                      selDocx(toLines(t.konten)),
                      selDocx(toLines(t.kompetensi)),
                      selDocx(
                        t.tpTurunan
                          ? `${toLines(t.tp)}\n\n${toLines(t.tpTurunan)}`
                          : toLines(t.tp)
                      ),
                    ],
                  })
              )
            : [
                new TableRow({
                  children: [selDocx("-"), selDocx("Belum ada data"), selDocx("-"), selDocx("-"), selDocx("-")],
                }),
              ];

        children.push(
          new Paragraph({
            text: "ANALISIS CAPAIAN PEMBELAJARAN (CP) MENJADI TP",
            heading: HeadingLevel.HEADING_3,
            spacing: { before: 160, after: 100 },
          }),
          new Paragraph({
            spacing: { after: 120 },
            children: [
              new TextRun({ text: "CP: ", bold: true, size: 20, font: "Calibri" }),
              new TextRun({ text: cp || "-", size: 20, font: "Calibri" }),
            ],
          }),
          new Table({
            width: { size: 100, type: WidthType.PERCENTAGE },
            rows: [
              new TableRow({
                children: [
                  selDocx("No", true, AlignmentType.CENTER),
                  selDocx("Elemen CP", true),
                  selDocx("Konten", true),
                  selDocx("Kompetensi", true),
                  selDocx("Tujuan Pembelajaran (TP)", true),
                ],
              }),
              ...tpRows,
            ],
          })
        );
      }

      if (jenis === "modul" || jenis === "paket") {
        children.push(
          new Paragraph({
            text: "MODUL AJAR",
            heading: HeadingLevel.HEADING_3,
            spacing: { before: 240, after: 100 },
          })
        );
        if (modulList.length === 0) {
          children.push(new Paragraph({ text: "Belum ada data Modul Ajar." }));
        } else {
          modulList.forEach((m, idx) => {
            children.push(
              new Paragraph({
                spacing: { before: 140, after: 60 },
                children: [
                  new TextRun({
                    text: `MODUL ${idx + 1}: ${m.materi || "-"} (${m.tpKode || "-"} · ${m.jp || 0} JP)`,
                    bold: true,
                    size: 22,
                    font: "Calibri",
                  }),
                ],
              }),
              new Table({
                width: { size: 100, type: WidthType.PERCENTAGE },
                rows: [
                  new TableRow({ children: [selDocx("Model", true), selDocx(toLines(m.model))] }),
                  new TableRow({ children: [selDocx("Pemahaman Bermakna", true), selDocx(toLines(m.pemahamanBermakna))] }),
                  new TableRow({ children: [selDocx("Pertanyaan Pemantik", true), selDocx(toLines(m.pertanyaanPemantik))] }),
                  new TableRow({ children: [selDocx("Memahami", true), selDocx(toLines(m.memahami))] }),
                  new TableRow({ children: [selDocx("Mengaplikasi", true), selDocx(toLines(m.mengaplikasi))] }),
                  new TableRow({ children: [selDocx("Merefleksi", true), selDocx(toLines(m.merefleksi))] }),
                ],
              })
            );
          });
        }
      }

      if (jenis === "lkpd" || jenis === "paket") {
        children.push(
          new Paragraph({
            text: "LKPD DAN BAHAN AJAR",
            heading: HeadingLevel.HEADING_3,
            spacing: { before: 240, after: 100 },
          })
        );
        if (lkpdList.length === 0) {
          children.push(new Paragraph({ text: "Belum ada data LKPD & Bahan Ajar." }));
        } else {
          lkpdList.forEach((l, idx) => {
            children.push(
              new Paragraph({
                spacing: { before: 140, after: 60 },
                children: [
                  new TextRun({
                    text: `LKPD ${idx + 1}: ${l.judul || "-"} (${l.tpKode || "-"} · P${l.pertemuan || 1})`,
                    bold: true,
                    size: 22,
                    font: "Calibri",
                  }),
                ],
              }),
              new Table({
                width: { size: 100, type: WidthType.PERCENTAGE },
                rows: [
                  new TableRow({ children: [selDocx("Tujuan", true), selDocx(toLines(l.tujuan))] }),
                  new TableRow({ children: [selDocx("Materi Ringkas", true), selDocx(toLines(l.materiRingkas))] }),
                  new TableRow({ children: [selDocx("Aktivitas", true), selDocx(toLines(l.aktivitas))] }),
                  new TableRow({ children: [selDocx("Soal HOTS", true), selDocx(toLines(l.soalHots))] }),
                ],
              })
            );
          });
        }
      }

      if (jenis === "asesmen" || jenis === "paket") {
        const soalRows =
          soalList.length > 0
            ? soalList.map((s, idx) => {
                const opsi = Array.isArray(s.opsi) ? s.opsi.join("\n") : String(s.opsi ?? "");
                return new TableRow({
                  children: [
                    selDocx(String(idx + 1), false, AlignmentType.CENTER),
                    selDocx(`${s.tpKode || "-"}\n${s.bentuk || "-"}\n${s.level || "-"}`),
                    selDocx(opsi ? `${toLines(s.pertanyaan)}\n${opsi}` : toLines(s.pertanyaan)),
                    selDocx(`Kunci: ${toLines(s.kunci)}\nRubrik: ${toLines(s.rubrik)}`),
                  ],
                });
              })
            : [
                new TableRow({
                  children: [selDocx("-"), selDocx("-"), selDocx("Belum ada data soal"), selDocx("-")],
                }),
              ];

        children.push(
          new Paragraph({
            text: "ASESMEN DAN BANK SOAL",
            heading: HeadingLevel.HEADING_3,
            spacing: { before: 240, after: 100 },
          }),
          new Table({
            width: { size: 100, type: WidthType.PERCENTAGE },
            rows: [
              new TableRow({
                children: [
                  selDocx("No", true, AlignmentType.CENTER),
                  selDocx("Kode / Level", true),
                  selDocx("Pertanyaan & Opsi", true),
                  selDocx("Kunci & Rubrik", true),
                ],
              }),
              ...soalRows,
            ],
          })
        );
      }

      children.push(
        new Paragraph({ spacing: { before: 360 }, text: " " }),
        new Table({
          width: { size: 100, type: WidthType.PERCENTAGE },
          rows: [
            new TableRow({
              children: [
                new TableCell({
                  borders: {
                    top: { style: BorderStyle.NONE },
                    bottom: { style: BorderStyle.NONE },
                    left: { style: BorderStyle.NONE },
                    right: { style: BorderStyle.NONE },
                  },
                  children: [
                    new Paragraph({ alignment: AlignmentType.CENTER, text: "Mengetahui," }),
                    new Paragraph({ alignment: AlignmentType.CENTER, text: "Kepala Sekolah" }),
                    new Paragraph({ alignment: AlignmentType.CENTER, text: " " }),
                    new Paragraph({ alignment: AlignmentType.CENTER, text: " " }),
                    new Paragraph({
                      alignment: AlignmentType.CENTER,
                      children: [new TextRun({ text: kepsek, bold: true, underline: {} })],
                    }),
                  ],
                }),
                new TableCell({
                  borders: {
                    top: { style: BorderStyle.NONE },
                    bottom: { style: BorderStyle.NONE },
                    left: { style: BorderStyle.NONE },
                    right: { style: BorderStyle.NONE },
                  },
                  children: [
                    new Paragraph({ alignment: AlignmentType.CENTER, text: " " }),
                    new Paragraph({ alignment: AlignmentType.CENTER, text: "Guru Mata Pelajaran" }),
                    new Paragraph({ alignment: AlignmentType.CENTER, text: " " }),
                    new Paragraph({ alignment: AlignmentType.CENTER, text: " " }),
                    new Paragraph({
                      alignment: AlignmentType.CENTER,
                      children: [new TextRun({ text: guru, bold: true, underline: {} })],
                    }),
                  ],
                }),
              ],
            }),
          ],
        })
      );

      const doc = new Document({ sections: [{ properties: {}, children }] });
      const blob = await Packer.toBlob(doc);
      const file = `${namaDasar(jenis)}.docx`;
      simpanBlob(blob, file);
      setStatus(`File Word (.docx) dipicu ke Downloads: ${file} (${Math.max(1, Math.round(blob.size / 1024))} KB)`);
    } catch (e) {
      const msg = e instanceof Error ? e.message : "Kesalahan tidak diketahui";
      setError(`Gagal membuat file .docx: ${msg}`);
    } finally {
      setBusy(false);
    }
  };

  const downloadPdfAsli = (jenis: JenisDokumen) => {
    setError("");
    setStatus("");
    if (!pakaiSatuKuota()) return;

    setBusy(true);

    try {
      const pdf = new jsPDF({ orientation: "portrait", unit: "mm", format: "a4" });
      pdf.setFont("helvetica", "bold");
      pdf.setFontSize(13);
      pdf.text(sekolah.toUpperCase(), 105, 16, { align: "center" });
      pdf.setFont("helvetica", "normal");
      pdf.setFontSize(9.5);
      pdf.text(
        `${mapel} · Kelas/Fase ${faseKelas} · Semester ${semester} · Tahun Pelajaran ${tahun}`,
        105,
        22,
        { align: "center" }
      );
      pdf.line(14, 25, 196, 25);

      let y = 32;

      if (jenis === "cp_tp" || jenis === "paket") {
        pdf.setFont("helvetica", "bold");
        pdf.setFontSize(10.5);
        pdf.text("ANALISIS CAPAIAN PEMBELAJARAN (CP) MENJADI TP", 14, y);
        y += 5;
        pdf.setFont("helvetica", "normal");
        pdf.setFontSize(9);
        const cpLines = pdf.splitTextToSize(`CP: ${cp || "-"}`, 182);
        pdf.text(cpLines, 14, y);
        y += cpLines.length * 4.2 + 3;

        const bodyTP =
          daftarTP.length > 0
            ? daftarTP.map((t, i) => [
                i + 1,
                toLines(t.elemen),
                toLines(t.konten),
                toLines(t.kompetensi),
                t.tpTurunan ? `${toLines(t.tp)}\n\n${toLines(t.tpTurunan)}` : toLines(t.tp),
              ])
            : [["-", "Belum ada data", "-", "-", "-"]];

        autoTable(pdf, {
          startY: y,
          head: [["No", "Elemen CP", "Konten", "Kompetensi", "TP"]],
          body: bodyTP,
          styles: { fontSize: 8, cellPadding: 2.5, valign: "top", lineColor: [15, 23, 42], lineWidth: 0.15 },
          headStyles: { fillColor: [241, 245, 249], textColor: [15, 23, 42] },
        });
        y = ((pdf as unknown as { lastAutoTable?: { finalY: number } }).lastAutoTable?.finalY ?? y) + 9;
      }

      if (jenis === "modul" || jenis === "paket") {
        if (y > 240) { pdf.addPage(); y = 18; }
        pdf.setFont("helvetica", "bold");
        pdf.setFontSize(10.5);
        pdf.text("MODUL AJAR", 14, y);
        y += 4;
        const bodyModul =
          modulList.length > 0
            ? modulList.map((m) => [
                `${m.tpKode || "-"}\n${m.materi || "-"} (${m.jp || 0} JP)`,
                toLines(m.model),
                `Memahami: ${toLines(m.memahami)}\nMengaplikasi: ${toLines(m.mengaplikasi)}\nMerefleksi: ${toLines(m.merefleksi)}`,
              ])
            : [["-", "-", "Belum ada data Modul Ajar"]];

        autoTable(pdf, {
          startY: y,
          head: [["Materi / TP", "Model", "Memahami / Mengaplikasi / Merefleksi"]],
          body: bodyModul,
          styles: { fontSize: 8, cellPadding: 2.5, valign: "top", lineColor: [15, 23, 42], lineWidth: 0.15 },
          headStyles: { fillColor: [241, 245, 249], textColor: [15, 23, 42] },
        });
        y = ((pdf as unknown as { lastAutoTable?: { finalY: number } }).lastAutoTable?.finalY ?? y) + 9;
      }

      if (jenis === "lkpd" || jenis === "paket") {
        if (y > 240) { pdf.addPage(); y = 18; }
        pdf.setFont("helvetica", "bold");
        pdf.setFontSize(10.5);
        pdf.text("LKPD DAN BAHAN AJAR", 14, y);
        y += 4;
        const bodyLkpd =
          lkpdList.length > 0
            ? lkpdList.map((l) => [
                `${l.judul || "-"}\n(${l.tpKode || "-"} · P${l.pertemuan || 1})`,
                toLines(l.tujuan),
                `Aktivitas: ${toLines(l.aktivitas)}\nSoal HOTS: ${toLines(l.soalHots)}`,
              ])
            : [["-", "-", "Belum ada data LKPD"]];

        autoTable(pdf, {
          startY: y,
          head: [["LKPD", "Tujuan", "Aktivitas & Soal HOTS"]],
          body: bodyLkpd,
          styles: { fontSize: 8, cellPadding: 2.5, valign: "top", lineColor: [15, 23, 42], lineWidth: 0.15 },
          headStyles: { fillColor: [241, 245, 249], textColor: [15, 23, 42] },
        });
        y = ((pdf as unknown as { lastAutoTable?: { finalY: number } }).lastAutoTable?.finalY ?? y) + 9;
      }

      if (jenis === "asesmen" || jenis === "paket") {
        if (y > 240) { pdf.addPage(); y = 18; }
        pdf.setFont("helvetica", "bold");
        pdf.setFontSize(10.5);
        pdf.text("ASESMEN DAN BANK SOAL", 14, y);
        y += 4;
        const bodySoal =
          soalList.length > 0
            ? soalList.map((s, i) => {
                const opsi = Array.isArray(s.opsi) ? s.opsi.join("\n") : String(s.opsi ?? "");
                return [
                  i + 1,
                  `${s.tpKode || "-"}\n${s.bentuk || "-"}\n${s.level || "-"}`,
                  opsi ? `${toLines(s.pertanyaan)}\n${opsi}` : toLines(s.pertanyaan),
                  `Kunci: ${toLines(s.kunci)}\nRubrik: ${toLines(s.rubrik)}`,
                ];
              })
            : [["-", "-", "Belum ada data soal", "-"]];

        autoTable(pdf, {
          startY: y,
          head: [["No", "Kode / Bentuk", "Pertanyaan", "Kunci & Rubrik"]],
          body: bodySoal,
          styles: { fontSize: 8, cellPadding: 2.5, valign: "top", lineColor: [15, 23, 42], lineWidth: 0.15 },
          headStyles: { fillColor: [241, 245, 249], textColor: [15, 23, 42] },
        });
        y = ((pdf as unknown as { lastAutoTable?: { finalY: number } }).lastAutoTable?.finalY ?? y) + 12;
      }

      if (y > 250) { pdf.addPage(); y = 20; }
      pdf.setFont("helvetica", "normal");
      pdf.setFontSize(9.5);
      pdf.text("Mengetahui,", 45, y, { align: "center" });
      pdf.text("Kepala Sekolah", 45, y + 5, { align: "center" });
      pdf.text("Guru Mata Pelajaran", 160, y + 5, { align: "center" });
      pdf.setFont("helvetica", "bold");
      pdf.text(kepsek, 45, y + 24, { align: "center" });
      pdf.text(guru, 160, y + 24, { align: "center" });

      const totalPages = pdf.getNumberOfPages();
      for (let p = 1; p <= totalPages; p += 1) {
        pdf.setPage(p);
        pdf.setFont("helvetica", "bold");
        pdf.setFontSize(8);
        pdf.setTextColor(180, 83, 9);
        pdf.text(
          `AJARPRO AI FREE — Watermark Aktif (${p}/${totalPages})`,
          105,
          292,
          { align: "center" }
        );
      }

      const file = `${namaDasar(jenis)}.pdf`;
      const pdfArrayBuffer = pdf.output("arraybuffer");
      const blob = new Blob([pdfArrayBuffer], { type: "application/pdf" });
      simpanBlob(blob, file);
      setStatus(`File PDF dipicu ke Downloads: ${file} (${Math.max(1, Math.round(blob.size / 1024))} KB)`);
    } catch (e) {
      const msg = e instanceof Error ? e.message : "Kesalahan tidak diketahui";
      setError(`Gagal membuat PDF: ${msg}`);
    } finally {
      setBusy(false);
    }
  };

  const lanjutkanPendingDownload = async () => {
    if (!pendingDownload) return;
    const { jenis, format } = pendingDownload;
    setPendingDownload(null);
    if (format === "docx") {
      await downloadDocx(jenis);
    } else {
      downloadPdfAsli(jenis);
    }
  };

  const kartu: { id: JenisDokumen; judul: string; ket: string }[] = [
    { id: "cp_tp", judul: "Analisis CP Menjadi TP", ket: `${daftarTP.length} baris TP` },
    { id: "modul", judul: "Modul Ajar", ket: `${modulList.length} modul` },
    { id: "lkpd", judul: "LKPD Dan Bahan Ajar", ket: `${lkpdList.length} lembar kerja` },
    { id: "asesmen", judul: "Asesmen Dan Bank Soal", ket: `${soalList.length} butir soal` },
    { id: "paket", judul: "Paket Lengkap Perangkat Ajar", ket: "Gabungan semua dokumen" },
  ];

  return (
    <div className="rounded-2xl border border-slate-200 bg-white p-6 shadow-sm">
      <div className="flex flex-wrap items-center gap-3 border-b border-slate-100 pb-4">
        <div className="rounded-xl bg-indigo-50 p-3 text-indigo-600">
          <FileSpreadsheet className="h-5 w-5 shrink-0" size={22} />
        </div>
        <div>
          <h3 className="text-lg font-bold text-slate-800">Ekspor Dokumen (Word &amp; PDF)</h3>
          <p className="text-xs text-slate-500">
            {sekolah} · {mapel} · {faseKelas} · {semester} ({tahun})
          </p>
        </div>
      </div>

      {pendingDownload && (
        <div className="mt-4 flex flex-wrap items-center justify-between gap-3 rounded-xl border border-indigo-200 bg-indigo-50 px-4 py-3 text-xs text-indigo-950">
          <div>
            <strong>Halaman sponsor dibuka di tab baru.</strong> Klik tombol di kanan untuk mengunduh{" "}
            <strong>{pendingDownload.format.toUpperCase()}</strong> (memakai 1 kuota FREE).
          </div>
          <div className="flex items-center gap-2">
            <a
              href={MONETAG_DOWNLOAD_URL}
              target="_blank"
              rel="noopener noreferrer"
              className="rounded-lg border border-indigo-300 bg-white px-3 py-1.5 font-semibold text-indigo-700"
            >
              Buka Ulang Sponsor
            </a>
            <button
              type="button"
              onClick={lanjutkanPendingDownload}
              className="rounded-lg bg-indigo-600 px-3 py-1.5 font-semibold text-white hover:bg-indigo-700"
            >
              Lanjutkan Unduh File
            </button>
          </div>
        </div>
      )}

      {kuotaHabis && (
        <div className="mt-4 flex flex-wrap items-center justify-between gap-2 rounded-xl border border-amber-300 bg-amber-50 px-4 py-3 text-xs font-medium text-amber-950">
          <span>Kuota uji coba FREE (3/3) sudah habis. Upgrade ke PRO untuk ekspor tanpa batas &amp; tanpa watermark.</span>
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

      {error && (
        <div className="mt-4 flex items-center gap-2 rounded-xl border border-rose-200 bg-rose-50 px-4 py-3 text-xs font-medium text-rose-700">
          <AlertCircle className="h-4 w-4 shrink-0" size={16} />
          <span>{error}</span>
        </div>
      )}

      {status && (
        <div className="mt-4 flex items-center gap-2 rounded-xl border border-emerald-200 bg-emerald-50 px-4 py-3 text-xs font-medium text-emerald-700">
          <CheckCircle2 className="h-4 w-4 shrink-0" size={16} />
          <span>{status}</span>
        </div>
      )}

      <div className="mt-6 grid grid-cols-1 gap-4 md:grid-cols-2">
        {kartu.map((item) => (
          <div key={item.id} className="flex flex-col justify-between rounded-2xl border border-slate-200 p-5">
            <div>
              <h4 className="font-bold text-slate-800">{item.judul}</h4>
              <p className="mt-1 text-xs text-slate-500">{item.ket}</p>
            </div>
            <div className="mt-4 space-y-2">
              <div className="flex flex-wrap gap-2">
                <button
                  type="button"
                  disabled={busy || kuotaHabis}
                  onClick={() => mulaiAlurDownload(item.id, "docx")}
                  className="inline-flex shrink-0 items-center gap-2 rounded-xl bg-blue-600 px-4 py-2 text-xs font-semibold text-white hover:bg-blue-700 disabled:opacity-50"
                >
                  <FileText className="h-4 w-4 shrink-0" size={15} />
                  <span>{kuotaHabis ? "Kuota Habis (PRO)" : "Download Word (.docx)"}</span>
                </button>
                <button
                  type="button"
                  disabled={busy || kuotaHabis}
                  onClick={() => mulaiAlurDownload(item.id, "pdf")}
                  className="inline-flex shrink-0 items-center gap-2 rounded-xl bg-rose-600 px-4 py-2 text-xs font-semibold text-white hover:bg-rose-700 disabled:opacity-50"
                >
                  <Download className="h-4 w-4 shrink-0" size={15} />
                  <span>{kuotaHabis ? "Kuota Habis (PRO)" : "Download PDF (.pdf)"}</span>
                </button>
              </div>
              <div className="flex flex-wrap items-center gap-3 text-[11px] text-slate-500">
                <a
                  href={MONETAG_DOWNLOAD_URL}
                  target="_blank"
                  rel="noopener noreferrer"
                  onClick={() =>
                    setPendingDownload((prev) => prev ?? { jenis: item.id, format: "pdf" })
                  }
                  className="underline hover:text-indigo-600"
                >
                  Link Sponsor Word/PDF (Monetag)
                </a>
              </div>
            </div>
          </div>
        ))}
      </div>
    </div>
  );
}