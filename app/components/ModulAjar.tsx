"use client";

import { useState, useEffect, useCallback, useMemo, useRef } from "react";
import {
  BookOpen,
  RefreshCw,
  Printer,
  FileText,
  Eye,
  Pencil,
  Save,
  CheckCircle2,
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
  WidthType,
  AlignmentType,
  BorderStyle,
  ImageRun,
  type ITableCellBorders,
} from "docx";
import { AJARPRO_KEYS, bacaJsonAman, siarkanSync } from "../lib/ajarproStore";
import { buatSumberHash } from "../lib/cpTpSync";
import {
  bangunKontenModulGenerik,
  bangunRencanaPertemuanGenerik,
  type KonteksKurikulumModul,
  type PertemuanRencanaGenerik,
} from "../lib/modulAjarGenerator";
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

interface MateriInputItem {
  id?: string;
  materi?: string;
  nama?: string;
  judul?: string;
  topik?: string;
  semester?: "1" | "2" | "Ganjil" | "Genap" | number;
  jp?: number;
  alokasiJp?: number;
  keterangan?: string;
}

interface KurikulumSnapshot {
  jenisKurikulum?: string;
  kurikulum?: string;
  jenjang?: string;
  mataPelajaran?: string;
  kelas?: string;
  fase?: string;
  semester?: string;
  tahunAjaran?: string;
  jpPerMinggu?: number;
  menitPerJp?: number;
  capaianPembelajaran?: string;
  materiList?: MateriInputItem[];
}

interface AlokasiDocxSnapshot {
  semesterAktif?: "1" | "2";
  jpPerMinggu?: number;
  materiRows?: MateriInputItem[];
}

interface ModulAjarItem {
  id: string;
  nomor: number;
  materi: string;
  semester: "1" | "2";
  jp: number;
  jpPerMinggu: number;
  menitPerJp: number;
  pertemuan: number;
  tpTerkait: string[];
  dimensiProfil: string;
  identifikasiPeserta: string;
  modelPendekatanMetode: string;
  saranaPrasarana: string;
  kondisiAwal: string;
  capaianPembelajaran: string;
  interdisipliner: string;
  pemahamanBermakna: string;
  pertanyaanPemantik: string;
  asesmen: string;
  atpDanIkpt: string;
  deepLearning: string;
  rencanaPertemuan: PertemuanRencanaGenerik[];
  diferensiasi: string;
  pengayaan: string;
  remedial: string;
  refleksi: string;
  glosarium: string;
  daftarPustaka: string;
}

interface TpKandidatItem {
  teks: string;
  materiHint: string;
  urutan: number;
  sumberKey: string;
}

const STORAGE_ATP_V1 = "ajarpro_atp_v1";
const STORAGE_ALOKASI_DOCX = "ajarpro_alokasi_waktu_docx";
const STORAGE_MODUL_AJAR = "ajarpro_modul_ajar_list_v3";
const STORAGE_MODUL_SUMBER_HASH = "ajarpro_modul_sumber_hash_v1";
const EVENT_MINGGU_EFEKTIF = "ajarpro:minggu-efektif-updated";
const EVENT_KURIKULUM = "ajarpro:kurikulum-updated";
const DOCX_MIME =
  "application/vnd.openxmlformats-officedocument.wordprocessingml.document";

const BORDER_THIN: ITableCellBorders = {
  top: { style: BorderStyle.SINGLE, size: 4, color: "000000" },
  bottom: { style: BorderStyle.SINGLE, size: 4, color: "000000" },
  left: { style: BorderStyle.SINGLE, size: 4, color: "000000" },
  right: { style: BorderStyle.SINGLE, size: 4, color: "000000" },
};

const BORDER_NONE: ITableCellBorders = {
  top: { style: BorderStyle.NONE, size: 0, color: "FFFFFF" },
  bottom: { style: BorderStyle.NONE, size: 0, color: "FFFFFF" },
  left: { style: BorderStyle.NONE, size: 0, color: "FFFFFF" },
  right: { style: BorderStyle.NONE, size: 0, color: "FFFFFF" },
};

const STOPWORDS_TP = new Set([
  "dan",
  "atau",
  "yang",
  "pada",
  "dalam",
  "untuk",
  "dengan",
  "dari",
  "ke",
  "di",
  "peserta",
  "didik",
  "mampu",
  "materi",
  "dasar",
  "konsep",
]);

const SINONIM_MATERI: Record<string, string[]> = {
  perubahan: [
    "iklim",
    "pemanasan",
    "global",
    "emisi",
    "karbon",
    "rumah",
    "kaca",
    "suhu",
    "cuaca",
  ],
  iklim: [
    "perubahan",
    "pemanasan",
    "global",
    "emisi",
    "karbon",
    "rumah",
    "kaca",
    "suhu",
    "cuaca",
  ],
  energi: [
    "alternatif",
    "terbarukan",
    "daya",
    "usaha",
    "listrik",
    "kalor",
    "bahan",
    "bakar",
    "biomassa",
    "surya",
    "angin",
    "biofuel",
    "biogas",
    "hidro",
    "panas",
    "bumi",
    "limbah",
  ],
  alternatif: [
    "energi",
    "terbarukan",
    "biomassa",
    "surya",
    "angin",
    "biofuel",
    "biogas",
    "hidro",
    "panas",
    "bumi",
    "limbah",
  ],
};

function rapikanParagraf(teks?: string): string {
  if (!teks) return "";
  return teks
    .replace(/\r\n/g, "\n")
    .split(/\n\s*\n/)
    .map((paragraf) =>
      paragraf
        .replace(/\n+/g, " ")
        .replace(/\s+/g, " ")
        .trim()
    )
    .filter(Boolean)
    .join("\n\n");
}

function hitungPertemuan(jp: number, jpPerMinggu: number): number {
  return Math.max(
    1,
    Math.round(
      Math.max(1, Number(jp) || 1) / Math.max(1, Number(jpPerMinggu) || 1)
    )
  );
}

function normalisasiSemester(
  raw: MateriInputItem["semester"] | unknown,
  fallback: "1" | "2"
): "1" | "2" {
  if (raw === 2 || raw === "2") return "2";
  if (raw === 1 || raw === "1") return "1";
  if (typeof raw === "string" && /genap/i.test(raw)) return "2";
  if (typeof raw === "string" && /ganjil/i.test(raw)) return "1";
  return fallback;
}

function parseJsonBersarang(raw: unknown, kedalaman = 0): unknown {
  if (kedalaman > 3) return raw;
  if (typeof raw === "string") {
    const trimmed = raw.trim();
    if (
      (trimmed.startsWith("{") && trimmed.endsWith("}")) ||
      (trimmed.startsWith("[") && trimmed.endsWith("]"))
    ) {
      try {
        return parseJsonBersarang(JSON.parse(trimmed), kedalaman + 1);
      } catch {
        return raw;
      }
    }
  }
  return raw;
}

function kumpulkanSemuaKandidatAtp(): { key: string; nilai: unknown }[] {
  if (typeof window === "undefined") return [];
  const rawAtp = bacaJsonAman<unknown>(STORAGE_ATP_V1, null);
  const parsed = parseJsonBersarang(rawAtp);
  if (parsed !== null && parsed !== undefined) {
    return [{ key: STORAGE_ATP_V1, nilai: parsed }];
  }

  const hasil: { key: string; nilai: unknown }[] = [];
  const keysDipertimbangkan = new Set<string>();

  Object.entries(AJARPRO_KEYS).forEach(([k, storageKey]) => {
    if (/atp|tp|cp/i.test(k) || /atp|tp|cp/i.test(storageKey)) {
      keysDipertimbangkan.add(storageKey);
    }
  });

  try {
    for (let i = 0; i < localStorage.length; i += 1) {
      const key = localStorage.key(i);
      if (!key) continue;
      if (/(atp|tp_list|tujuan|cp_tp)/i.test(key) && !/modul/i.test(key)) {
        keysDipertimbangkan.add(key);
      }
    }
  } catch {
    // Abaikan jika localStorage tidak dapat diakses
  }

  keysDipertimbangkan.forEach((key) => {
    const val = parseJsonBersarang(bacaJsonAman<unknown>(key, null));
    if (val !== null && val !== undefined) {
      hasil.push({ key, nilai: val });
    }
  });

  return hasil;
}

function ekstrakTpListDariKandidat(
  kandidatList: { key: string; nilai: unknown }[],
  sem: "1" | "2"
): TpKandidatItem[] {
  const out: TpKandidatItem[] = [];

  kandidatList.forEach(({ key, nilai }) => {
    const parsed = parseJsonBersarang(nilai);
    if (!Array.isArray(parsed)) return;

    parsed.forEach((item, idx) => {
      const obj = parseJsonBersarang(item);
      if (!obj || typeof obj !== "object") return;
      const rec = obj as Record<string, unknown>;

      if (rec.semester !== undefined && normalisasiSemester(rec.semester, sem) !== sem) {
        return;
      }

      const tpTeks = String(
        rec.tp ??
          rec.tujuanPembelajaran ??
          rec.tujuan_pembelajaran ??
          rec.tujuan ??
          rec.uraian ??
          ""
      ).trim();
      if (!tpTeks) return;

      const kode = String(rec.kodeTp ?? rec.kode ?? "").trim();
      const materi = String(rec.materi ?? rec.materiPokok ?? "").trim();
      const urutan = Number(rec.urutan ?? idx + 1);

      out.push({
        teks: kode && !tpTeks.startsWith(kode) ? `${kode} — ${tpTeks}` : tpTeks,
        materiHint: materi,
        urutan: Number.isFinite(urutan) ? urutan : idx + 1,
        sumberKey: key,
      });
    });
  });

  const dedup = new Map<string, TpKandidatItem>();
  out.forEach((item) => {
    const k = item.teks.toLowerCase();
    const existing = dedup.get(k);
    if (!existing || (!existing.materiHint && item.materiHint)) {
      dedup.set(k, item);
    }
  });

  return Array.from(dedup.values()).sort((a, b) => a.urutan - b.urutan);
}

function cocokkanTpDenganMateri(
  materi: string,
  semuaTp: TpKandidatItem[],
  indexModul = 0,
  totalModul = 1
): string[] {
  if (semuaTp.length === 0) return [];
  const materiLower = materi.toLowerCase().trim();
  const kata = materiLower
    .replace(/[^a-z0-9\s]/g, " ")
    .split(/\s+/)
    .filter((k) => k.length >= 3 && !STOPWORDS_TP.has(k));

  const kataSinonim = new Set<string>();
  kata.forEach((k) => {
    (SINONIM_MATERI[k] || []).forEach((s) => kataSinonim.add(s));
  });

  const scored = semuaTp.map((item, idx) => {
    const hint = item.materiHint.toLowerCase();
    const lower = item.teks.toLowerCase();
    const gabungan = `${hint} ${lower}`;
    let skor = 0;

    if (hint) {
      if (hint === materiLower) skor += 120;
      else if (hint.includes(materiLower) || materiLower.includes(hint)) {
        skor += 85;
      }
      kata.forEach((k) => {
        if (hint.includes(k)) skor += 30;
      });
    }

    kata.forEach((k) => {
      if (lower.includes(k)) skor += 25;
    });

    kataSinonim.forEach((s) => {
      if (gabungan.includes(s)) skor += 12;
    });

    return { item, skor, idx };
  });

  const terpilih = scored
    .filter((s) => s.skor >= 12)
    .sort(
      (a, b) =>
        b.skor - a.skor || a.item.urutan - b.item.urutan || a.idx - b.idx
    )
    .map((s) => s.item.teks);

  const hasilSet = new Set<string>(terpilih);

  const targetMinimal = Math.min(3, semuaTp.length);
  if (hasilSet.size < targetMinimal) {
    if (totalModul > 1) {
      const ukuranChunk = Math.max(1, Math.ceil(semuaTp.length / totalModul));
      const mulai = indexModul * ukuranChunk;
      semuaTp.slice(mulai, mulai + ukuranChunk).forEach((x) => {
        if (hasilSet.size < Math.max(targetMinimal, ukuranChunk)) {
          hasilSet.add(x.teks);
        }
      });
    }
    for (
      let i = 0;
      i < semuaTp.length && hasilSet.size < targetMinimal;
      i += 1
    ) {
      const candidate = semuaTp[(indexModul + i) % semuaTp.length].teks;
      hasilSet.add(candidate);
    }
  }

  return Array.from(hasilSet);
}

function sinkronkanTpKeRencanaPertemuan(
  rencanaLama: PertemuanRencanaGenerik[],
  konteks: KonteksKurikulumModul,
  tpAktif: string[]
): PertemuanRencanaGenerik[] {
  const rencanaDasar = bangunRencanaPertemuanGenerik({
    ...konteks,
    tpTerkait: tpAktif,
  });
  if (tpAktif.length === 0) return rencanaDasar;

  return rencanaDasar.map((item, idx) => {
    const lama = rencanaLama[idx];
    const tpDipakai = tpAktif[idx % tpAktif.length];
    return {
      ...item,
      tp: tpDipakai,
      judul: lama?.judul || item.judul,
      pendekatan: lama?.pendekatan || item.pendekatan,
      langkahPendahuluan: lama?.langkahPendahuluan?.length
        ? lama.langkahPendahuluan
        : item.langkahPendahuluan,
      langkahInti: lama?.langkahInti?.length
        ? lama.langkahInti
        : item.langkahInti,
      langkahPenutup: lama?.langkahPenutup?.length
        ? lama.langkahPenutup
        : item.langkahPenutup,
    };
  });
}

function formatAtpDanIkptDariTp(tpList: string[], fallback: string): string {
  if (tpList.length === 0) return fallback;
  const daftar = tpList.map((t, i) => `${i + 1}. ${t}`).join("\n");
  return `Acuan TP dari ATP (hasil analisis CP):\n${daftar}\nIKTP/KKM: Peserta didik dinyatakan tuntas apabila memenuhi indikator pemahaman, penerapan, dan sikap kerja pada setiap TP.`;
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

function parseLogoDataUrl(
  dataUrl: string
): { buffer: Uint8Array; type: "png" | "jpg" } | null {
  const match = dataUrl.match(/^data:image\/(png|jpeg|jpg);base64,(.+)$/i);
  if (!match) return null;
  const type = match[1].toLowerCase() === "png" ? "png" : "jpg";
  try {
    const binary = atob(match[2]);
    const buffer = new Uint8Array(binary.length);
    for (let i = 0; i < binary.length; i += 1) {
      buffer[i] = binary.charCodeAt(i);
    }
    return { buffer, type };
  } catch {
    return null;
  }
}

function docxCell(
  text: string,
  bold = false,
  widthPct?: number,
  align: (typeof AlignmentType)[keyof typeof AlignmentType] = AlignmentType.LEFT
) {
  const lines = rapikanParagraf(String(text || "")).split("\n\n");
  return new TableCell({
    borders: BORDER_THIN,
    width: widthPct ? { size: widthPct, type: WidthType.PERCENTAGE } : undefined,
    children: (lines.length ? lines : [""]).map(
      (line) =>
        new Paragraph({
          alignment: align,
          spacing: { before: 40, after: 40, line: 276 },
          children: [
            new TextRun({ text: line, bold, font: "Times New Roman", size: 24 }),
          ],
        })
    ),
  });
}

export default function ModulAjar() {
  const [viewMode, setViewMode] = useState<"preview" | "edit">("preview");
  const [moduls, setModuls] = useState<ModulAjarItem[]>([]);
  const [aktifIdx, setAktifIdx] = useState<number>(0);
  const [isExporting, setIsExporting] = useState(false);
  const [pesan, setPesan] = useState<string | null>(null);
  const [kuotaHabis, setKuotaHabis] = useState(false);
  const [pendingAksi, setPendingAksi] = useState<AksiGate | null>(null);
  const [errorGate, setErrorGate] = useState<string | null>(null);

  const [identitas, setIdentitas] = useState<IdentitasSnapshot>({});
  const [kurikulum, setKurikulum] = useState<KurikulumSnapshot>({});
  const sedangAutoSyncRef = useRef(false);

  const sinkronKuota = useCallback(() => {
    setKuotaHabis(getFreeQuotaRemaining() <= 0);
  }, []);

  const muatModul = useCallback((forceRefreshDefault = false) => {
    const id = bacaJsonAman<IdentitasSnapshot>(AJARPRO_KEYS.identitas, {});
    const kur = bacaJsonAman<KurikulumSnapshot>(AJARPRO_KEYS.kurikulum, {});
    const docx = bacaJsonAman<AlokasiDocxSnapshot>(STORAGE_ALOKASI_DOCX, {});

    setIdentitas(id);
    setKurikulum(kur);

    const sem: "1" | "2" =
      docx.semesterAktif === "1" || docx.semesterAktif === "2"
        ? docx.semesterAktif
        : /genap/i.test(String(kur.semester || "")) || kur.semester === "2"
        ? "2"
        : "1";

    const jpMgg = Math.max(
      1,
      Number(docx.jpPerMinggu ?? kur.jpPerMinggu ?? 4) || 4
    );
    const menitPerJp = Math.max(25, Number(kur.menitPerJp) || 45);
    const namaKur = String(
      kur.jenisKurikulum || kur.kurikulum || "Kurikulum Merdeka"
    );
    const jenjang = String(kur.jenjang || id.akreditasi || "Satuan Pendidikan");
    const mapel = String(kur.mataPelajaran || "Mata Pelajaran");
    const kelas = String(kur.kelas || "-");
    const fase = String(kur.fase || "");

    const sumberMateri =
      Array.isArray(docx.materiRows) && docx.materiRows.length > 0
        ? docx.materiRows
        : Array.isArray(kur.materiList)
        ? kur.materiList
        : [];

    const totalJpSumber = sumberMateri.reduce(
      (s, x) => s + (Number(x?.jp ?? x?.alokasiJp ?? 0) || 0),
      0
    );
    const materiRingkas = sumberMateri
      .map((x) =>
        String(x?.materi ?? x?.nama ?? x?.judul ?? x?.topik ?? "").trim()
      )
      .filter(Boolean)
      .join("|");

    const sumberHashSekarang = buatSumberHash({
      capaianPembelajaran: kur.capaianPembelajaran,
      mataPelajaran: mapel,
      fase,
      kelas,
      jenisKurikulum: namaKur,
      jpPerMinggu: jpMgg,
      menitPerJp,
      totalJp: totalJpSumber,
      materiRingkas,
    });

    if (typeof window !== "undefined") {
      const hashLama = localStorage.getItem(STORAGE_MODUL_SUMBER_HASH);
      if (
        !forceRefreshDefault &&
        hashLama &&
        hashLama !== sumberHashSekarang &&
        !sedangAutoSyncRef.current
      ) {
        sedangAutoSyncRef.current = true;
        queueMicrotask(() => {
          try {
            muatModul(true);
          } finally {
            sedangAutoSyncRef.current = false;
          }
        });
        return;
      }
      localStorage.setItem(STORAGE_MODUL_SUMBER_HASH, sumberHashSekarang);
    }

    const filteredMateri = sumberMateri.filter(
      (m) => normalisasiSemester(m?.semester, sem) === sem
    );
    const materiDipakai =
      filteredMateri.length > 0 ? filteredMateri : sumberMateri;

    const kandidatAtp = kumpulkanSemuaKandidatAtp();
    const semuaTp = ekstrakTpListDariKandidat(kandidatAtp, sem);
    const sumberKeys = Array.from(new Set(semuaTp.map((x) => x.sumberKey)));

    const tersimpan = bacaJsonAman<ModulAjarItem[]>(STORAGE_MODUL_AJAR, []);
    const mapLama = new Map<string, ModulAjarItem>();
    if (!forceRefreshDefault && Array.isArray(tersimpan)) {
      tersimpan.forEach((item) => {
        if (item?.materi) {
          mapLama.set(`${item.semester}::${item.materi.toLowerCase()}`, item);
        }
      });
    }

    const hasil: ModulAjarItem[] = materiDipakai
      .map((m, idx) => {
        const namaMateri = String(
          m?.materi ?? m?.nama ?? m?.judul ?? m?.topik ?? ""
        ).trim();
        if (!namaMateri) return null;

        const lama = mapLama.get(`${sem}::${namaMateri.toLowerCase()}`);
        const jp = Math.max(
          1,
          Number(lama?.jp ?? m?.jp ?? m?.alokasiJp ?? jpMgg) || jpMgg
        );
        const pertemuan = hitungPertemuan(jp, jpMgg);

        const tpDariAtp = cocokkanTpDenganMateri(
          namaMateri,
          semuaTp,
          idx,
          materiDipakai.length
        );
        const tpTerkait =
          !forceRefreshDefault && lama?.tpTerkait && lama.tpTerkait.length > 0
            ? lama.tpTerkait
            : tpDariAtp.length > 0
            ? tpDariAtp
            : lama?.tpTerkait || [];

        const konteks: KonteksKurikulumModul = {
          jenisKurikulum: namaKur,
          jenjang,
          mataPelajaran: mapel,
          kelas,
          fase,
          semesterLabel: sem === "2" ? "Genap" : "Ganjil",
          capaianPembelajaran:
            lama?.capaianPembelajaran || kur.capaianPembelajaran,
          tpTerkait,
          materi: namaMateri,
          jp,
          jpPerMinggu: jpMgg,
          menitPerJp,
        };

        const generik = bangunKontenModulGenerik(konteks);
        const rencanaPertemuan =
          !forceRefreshDefault &&
          lama?.rencanaPertemuan &&
          lama.rencanaPertemuan.length === pertemuan
            ? sinkronkanTpKeRencanaPertemuan(
                lama.rencanaPertemuan,
                konteks,
                tpTerkait
              )
            : bangunRencanaPertemuanGenerik(konteks);

        const atpDanIkptSinkron =
          forceRefreshDefault || !lama?.atpDanIkpt
            ? formatAtpDanIkptDariTp(tpTerkait, generik.atpDanIkpt)
            : lama.atpDanIkpt;

        return {
          id: m?.id || lama?.id || `modul-${sem}-${idx + 1}`,
          nomor: idx + 1,
          materi: namaMateri,
          semester: normalisasiSemester(m?.semester, sem),
          jp,
          jpPerMinggu: jpMgg,
          menitPerJp,
          pertemuan,
          tpTerkait,
          dimensiProfil: lama?.dimensiProfil || generik.dimensiProfil,
          identifikasiPeserta:
            lama?.identifikasiPeserta || generik.identifikasiPeserta,
          modelPendekatanMetode:
            lama?.modelPendekatanMetode || generik.modelPendekatanMetode,
          saranaPrasarana: lama?.saranaPrasarana || generik.saranaPrasarana,
          kondisiAwal: lama?.kondisiAwal || generik.kondisiAwal,
          capaianPembelajaran:
            lama?.capaianPembelajaran || generik.capaianPembelajaran,
          interdisipliner: lama?.interdisipliner || generik.interdisipliner,
          pemahamanBermakna:
            lama?.pemahamanBermakna || generik.pemahamanBermakna,
          pertanyaanPemantik:
            lama?.pertanyaanPemantik || generik.pertanyaanPemantik,
          asesmen: lama?.asesmen || generik.asesmen,
          atpDanIkpt: atpDanIkptSinkron,
          deepLearning: lama?.deepLearning || generik.deepLearning,
          rencanaPertemuan,
          diferensiasi: lama?.diferensiasi || generik.diferensiasi,
          pengayaan: lama?.pengayaan || generik.pengayaan,
          remedial: lama?.remedial || generik.remedial,
          refleksi: lama?.refleksi || generik.refleksi,
          glosarium: lama?.glosarium || generik.glosarium,
          daftarPustaka: lama?.daftarPustaka || generik.daftarPustaka,
        } satisfies ModulAjarItem;
      })
      .filter((x): x is ModulAjarItem => x !== null);

    setModuls(hasil);
    setAktifIdx((prev) =>
      hasil.length === 0 ? 0 : Math.min(prev, hasil.length - 1)
    );
    if (forceRefreshDefault) {
      localStorage.setItem(STORAGE_MODUL_AJAR, JSON.stringify(hasil));
      setPesan(
        `Disinkronkan ${hasil.length} modul · ${semuaTp.length} TP terbaca dari ATP (${
          sumberKeys.length ? sumberKeys.join(", ") : "tidak ada key ATP"
        }).`
      );
      setTimeout(() => setPesan(null), 5000);
    }
  }, []);

  useEffect(() => {
    muatModul(false);
    sinkronKuota();
    const onSync = () => muatModul(false);
    const onStorage = () => {
      muatModul(false);
      sinkronKuota();
    };
    window.addEventListener("storage", onStorage);
    window.addEventListener(QUOTA_EVENT, sinkronKuota);
    window.addEventListener("ajarpro:sync", onSync);
    window.addEventListener(EVENT_MINGGU_EFEKTIF, onSync);
    window.addEventListener(EVENT_KURIKULUM, onSync);
    return () => {
      window.removeEventListener("storage", onStorage);
      window.removeEventListener(QUOTA_EVENT, sinkronKuota);
      window.removeEventListener("ajarpro:sync", onSync);
      window.removeEventListener(EVENT_MINGGU_EFEKTIF, onSync);
      window.removeEventListener(EVENT_KURIKULUM, onSync);
    };
  }, [muatModul, sinkronKuota]);

  const modulAktif = moduls[aktifIdx] || null;

  const namaSekolah = (
    identitas.namaSekolah || "NAMA SATUAN PENDIDIKAN"
  ).toUpperCase();
  const yayasan = (identitas.yayasan || "").toUpperCase();
  const akreditasi = identitas.akreditasi || "";
  const alamatSekolah = identitas.alamatSekolah || identitas.alamat || "";
  const logoSekolah = identitas.logoSekolah || identitas.logo || "";
  const mapel = kurikulum.mataPelajaran || "Mata Pelajaran";
  const namaKurikulum =
    kurikulum.jenisKurikulum || kurikulum.kurikulum || "Kurikulum Merdeka";
  const faseLabel = kurikulum.fase ? `${kurikulum.fase} / ` : "";
  const faseKelasSem = `${faseLabel}${kurikulum.kelas || "-"} / ${
    modulAktif?.semester === "2" ? "Genap" : "Ganjil"
  }`;
  const namaGuru = identitas.namaGuru || "Guru Mata Pelajaran";
  const nipGuru = identitas.nipGuru ? `NIP. ${identitas.nipGuru}` : "";
  const namaKepsek =
    identitas.namaKepalaSekolah ||
    identitas.kepalaSekolah ||
    "Kepala Sekolah";
  const nipKepsek =
    identitas.nipKepalaSekolah || identitas.nipKepsek
      ? `NIP. ${identitas.nipKepalaSekolah || identitas.nipKepsek}`
      : "";
  const kotaTanggal = identitas.kotaTanggal || "Tanggal, ............";

  const updateModul = (patch: Partial<ModulAjarItem>) => {
    if (!modulAktif) return;
    setModuls((prev) =>
      prev.map((m, i) => {
        if (i !== aktifIdx) return m;
        const next = { ...m, ...patch };
        if (patch.jp !== undefined || patch.jpPerMinggu !== undefined) {
          next.pertemuan = hitungPertemuan(next.jp, next.jpPerMinggu);
          next.rencanaPertemuan = bangunRencanaPertemuanGenerik({
            jenisKurikulum: namaKurikulum,
            jenjang: String(
              kurikulum.jenjang || identitas.akreditasi || "Satuan Pendidikan"
            ),
            mataPelajaran: mapel,
            kelas: String(kurikulum.kelas || "-"),
            fase: String(kurikulum.fase || ""),
            semesterLabel: next.semester === "2" ? "Genap" : "Ganjil",
            capaianPembelajaran: next.capaianPembelajaran,
            tpTerkait: next.tpTerkait,
            materi: next.materi,
            jp: next.jp,
            jpPerMinggu: next.jpPerMinggu,
            menitPerJp: next.menitPerJp,
          });
        }
        return next;
      })
    );
  };

  const simpan = () => {
    localStorage.setItem(STORAGE_MODUL_AJAR, JSON.stringify(moduls));
    siarkanSync("modul-ajar");
    setPesan("Modul Ajar tersimpan.");
    setTimeout(() => setPesan(null), 3000);
  };

  const totalPertemuan = useMemo(
    () => moduls.reduce((s, m) => s + m.pertemuan, 0),
    [moduls]
  );

  const downloadWord = async () => {
    if (!modulAktif || isExporting) return;
    if (!consumeFreeQuota()) {
      sinkronKuota();
      setErrorGate("Kuota uji coba FREE (3/3) sudah habis. Silakan upgrade ke PRO.");
      return;
    }
    sinkronKuota();
    setIsExporting(true);
    try {
      const infoUmumTable = new Table({
        width: { size: 100, type: WidthType.PERCENTAGE },
        rows: [
          new TableRow({
            children: [
              docxCell("Nama Sekolah", true, 30),
              docxCell(":", false, 5, AlignmentType.CENTER),
              docxCell(namaSekolah, false, 65),
            ],
          }),
          new TableRow({
            children: [
              docxCell("Mata Pelajaran", true, 30),
              docxCell(":", false, 5, AlignmentType.CENTER),
              docxCell(mapel, false, 65),
            ],
          }),
          new TableRow({
            children: [
              docxCell("Fase/Kelas/Semester", true, 30),
              docxCell(":", false, 5, AlignmentType.CENTER),
              docxCell(faseKelasSem, false, 65),
            ],
          }),
          new TableRow({
            children: [
              docxCell("Alokasi Waktu", true, 30),
              docxCell(":", false, 5, AlignmentType.CENTER),
              docxCell(
                `${modulAktif.pertemuan} Pertemuan (${modulAktif.jp} JP x ${modulAktif.menitPerJp} Menit)`,
                false,
                65
              ),
            ],
          }),
          new TableRow({
            children: [
              docxCell("Materi Pokok", true, 30),
              docxCell(":", false, 5, AlignmentType.CENTER),
              docxCell(modulAktif.materi, false, 65),
            ],
          }),
          new TableRow({
            children: [
              docxCell("Guru Mapel", true, 30),
              docxCell(":", false, 5, AlignmentType.CENTER),
              docxCell(namaGuru, false, 65),
            ],
          }),
        ],
      });

      const parsedLogo = logoSekolah ? parseLogoDataUrl(logoSekolah) : null;
      const kopChildren: Paragraph[] = [
        ...(yayasan
          ? [
              new Paragraph({
                alignment: AlignmentType.CENTER,
                children: [
                  new TextRun({
                    text: yayasan,
                    bold: true,
                    font: "Times New Roman",
                    size: 24,
                  }),
                ],
              }),
            ]
          : []),
        new Paragraph({
          alignment: AlignmentType.CENTER,
          children: [
            new TextRun({
              text: namaSekolah,
              bold: true,
              font: "Times New Roman",
              size: 28,
            }),
          ],
        }),
        ...(akreditasi
          ? [
              new Paragraph({
                alignment: AlignmentType.CENTER,
                children: [
                  new TextRun({
                    text: akreditasi,
                    font: "Times New Roman",
                    size: 20,
                  }),
                ],
              }),
            ]
          : []),
        ...(alamatSekolah
          ? [
              new Paragraph({
                alignment: AlignmentType.CENTER,
                spacing: { after: 120 },
                children: [
                  new TextRun({
                    text: alamatSekolah,
                    font: "Times New Roman",
                    size: 20,
                  }),
                ],
              }),
            ]
          : []),
      ];

      const kopTable = new Table({
        width: { size: 100, type: WidthType.PERCENTAGE },
        rows: [
          new TableRow({
            children: [
              ...(parsedLogo
                ? [
                    new TableCell({
                      borders: BORDER_NONE,
                      width: { size: 16, type: WidthType.PERCENTAGE },
                      children: [
                        new Paragraph({
                          children: [
                            new ImageRun({
                              data: parsedLogo.buffer,
                              type: parsedLogo.type,
                              transformation: { width: 72, height: 72 },
                            }),
                          ],
                        }),
                      ],
                    }),
                  ]
                : []),
              new TableCell({
                borders: BORDER_NONE,
                width: {
                  size: parsedLogo ? 84 : 100,
                  type: WidthType.PERCENTAGE,
                },
                children: kopChildren,
              }),
            ],
          }),
        ],
      });

      const sections: (Paragraph | Table)[] = [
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
          spacing: { before: 140, after: 160 },
          children: [
            new TextRun({
              text: `MODUL AJAR (${namaKurikulum.toUpperCase()})`,
              bold: true,
              font: "Times New Roman",
              size: 26,
            }),
          ],
        }),
        new Paragraph({
          spacing: { after: 80 },
          children: [
            new TextRun({
              text: "INFORMASI UMUM",
              bold: true,
              font: "Times New Roman",
              size: 24,
            }),
          ],
        }),
        infoUmumTable,
      ];

      const blokTeks: [string, string][] = [
        ["DIMENSI PROFIL / KARAKTER", modulAktif.dimensiProfil],
        ["IDENTIFIKASI PESERTA DIDIK", modulAktif.identifikasiPeserta],
        ["MODEL, PENDEKATAN, DAN METODE", modulAktif.modelPendekatanMetode],
        ["SARANA DAN PRASARANA", modulAktif.saranaPrasarana],
        [
          "IDENTIFIKASI KONDISI AWAL PESERTA DIDIK DAN MATERI",
          modulAktif.kondisiAwal,
        ],
        [
          "CAPAIAN PEMBELAJARAN (CP) / KI-KD",
          modulAktif.capaianPembelajaran,
        ],
        [
          "TUJUAN PEMBELAJARAN",
          modulAktif.tpTerkait.length
            ? modulAktif.tpTerkait.map((t, i) => `${i + 1}. ${t}`).join("\n\n")
            : `Belum ada TP di ATP yang cocok dengan materi "${modulAktif.materi}".`,
        ],
        ["INTERDISIPLINER", modulAktif.interdisipliner],
        ["PEMAHAMAN BERMAKNA", modulAktif.pemahamanBermakna],
        ["PERTANYAAN PEMANTIK", modulAktif.pertanyaanPemantik],
        ["ASESMEN", modulAktif.asesmen],
        ["TUJUAN PEMBELAJARAN DAN IKTP / KKM", modulAktif.atpDanIkpt],
        ["PENDEKATAN PEMBELAJARAN MENDALAM", modulAktif.deepLearning],
      ];

      blokTeks.forEach(([judul, isi]) => {
        sections.push(
          new Paragraph({
            spacing: { before: 200, after: 60 },
            children: [
              new TextRun({
                text: judul,
                bold: true,
                font: "Times New Roman",
                size: 24,
              }),
            ],
          }),
          ...rapikanParagraf(isi)
            .split("\n\n")
            .map(
              (line) =>
                new Paragraph({
                  alignment: AlignmentType.JUSTIFIED,
                  spacing: { line: 276, after: 60 },
                  children: [
                    new TextRun({
                      text: line,
                      font: "Times New Roman",
                      size: 24,
                    }),
                  ],
                })
            )
        );
      });

      sections.push(
        new Paragraph({
          spacing: { before: 220, after: 80 },
          children: [
            new TextRun({
              text: "LANGKAH-LANGKAH PEMBELAJARAN",
              bold: true,
              font: "Times New Roman",
              size: 24,
            }),
          ],
        })
      );

      modulAktif.rencanaPertemuan.forEach((p) => {
        sections.push(
          new Paragraph({
            spacing: { before: 120, after: 40 },
            children: [
              new TextRun({
                text: `PERTEMUAN ${p.ke} — ${p.judul}`,
                bold: true,
                font: "Times New Roman",
                size: 24,
              }),
            ],
          }),
          new Table({
            width: { size: 100, type: WidthType.PERCENTAGE },
            rows: [
              new TableRow({
                children: [
                  docxCell("Tujuan Pembelajaran", true, 28),
                  docxCell(p.tp, false, 72, AlignmentType.JUSTIFIED),
                ],
              }),
              new TableRow({
                children: [
                  docxCell(`Pendahuluan (${p.pendahuluanMenit} mnt)`, true, 28),
                  docxCell(
                    `${p.pendekatan}: ${p.langkahPendahuluan.join("; ")}`,
                    false,
                    72,
                    AlignmentType.JUSTIFIED
                  ),
                ],
              }),
              new TableRow({
                children: [
                  docxCell(`Kegiatan Inti (${p.intiMenit} mnt)`, true, 28),
                  docxCell(p.langkahInti.join("; "), false, 72, AlignmentType.JUSTIFIED),
                ],
              }),
              new TableRow({
                children: [
                  docxCell(`Penutup (${p.penutupMenit} mnt)`, true, 28),
                  docxCell(p.langkahPenutup.join("; "), false, 72, AlignmentType.JUSTIFIED),
                ],
              }),
            ],
          })
        );
      });

      const penutupBlok: [string, string][] = [
        ["DIFERENSIASI PEMBELAJARAN", modulAktif.diferensiasi],
        ["PENGAYAAN", modulAktif.pengayaan],
        ["REMEDIAL", modulAktif.remedial],
        ["REFLEKSI PESERTA DIDIK DAN GURU", modulAktif.refleksi],
        ["GLOSARIUM", modulAktif.glosarium],
        ["DAFTAR PUSTAKA", modulAktif.daftarPustaka],
      ];

      penutupBlok.forEach(([judul, isi]) => {
        sections.push(
          new Paragraph({
            spacing: { before: 180, after: 60 },
            children: [
              new TextRun({
                text: judul,
                bold: true,
                font: "Times New Roman",
                size: 24,
              }),
            ],
          }),
          ...rapikanParagraf(isi)
            .split("\n\n")
            .map(
              (line) =>
                new Paragraph({
                  alignment: AlignmentType.JUSTIFIED,
                  spacing: { line: 276, after: 60 },
                  children: [
                    new TextRun({
                      text: line,
                      font: "Times New Roman",
                      size: 24,
                    }),
                  ],
                })
            )
        );
      });

      const ttdTable = new Table({
        width: { size: 100, type: WidthType.PERCENTAGE },
        rows: [
          new TableRow({
            children: [
              new TableCell({
                borders: BORDER_NONE,
                width: { size: 50, type: WidthType.PERCENTAGE },
                children: [
                  new Paragraph({
                    children: [
                      new TextRun({
                        text: "Mengetahui,",
                        font: "Times New Roman",
                        size: 24,
                      }),
                    ],
                  }),
                  new Paragraph({
                    spacing: { after: 720 },
                    children: [
                      new TextRun({
                        text: "Kepala Sekolah",
                        bold: true,
                        font: "Times New Roman",
                        size: 24,
                      }),
                    ],
                  }),
                  new Paragraph({
                    children: [
                      new TextRun({
                        text: namaKepsek,
                        bold: true,
                        underline: {},
                        font: "Times New Roman",
                        size: 24,
                      }),
                    ],
                  }),
                  ...(nipKepsek
                    ? [
                        new Paragraph({
                          children: [
                            new TextRun({
                              text: nipKepsek,
                              font: "Times New Roman",
                              size: 22,
                            }),
                          ],
                        }),
                      ]
                    : []),
                ],
              }),
              new TableCell({
                borders: BORDER_NONE,
                width: { size: 50, type: WidthType.PERCENTAGE },
                children: [
                  new Paragraph({
                    alignment: AlignmentType.RIGHT,
                    children: [
                      new TextRun({
                        text: kotaTanggal,
                        font: "Times New Roman",
                        size: 24,
                      }),
                    ],
                  }),
                  new Paragraph({
                    alignment: AlignmentType.RIGHT,
                    spacing: { after: 720 },
                    children: [
                      new TextRun({
                        text: "Guru Mata Pelajaran",
                        bold: true,
                        font: "Times New Roman",
                        size: 24,
                      }),
                    ],
                  }),
                  new Paragraph({
                    alignment: AlignmentType.RIGHT,
                    children: [
                      new TextRun({
                        text: namaGuru,
                        bold: true,
                        underline: {},
                        font: "Times New Roman",
                        size: 24,
                      }),
                    ],
                  }),
                  ...(nipGuru
                    ? [
                        new Paragraph({
                          alignment: AlignmentType.RIGHT,
                          children: [
                            new TextRun({
                              text: nipGuru,
                              font: "Times New Roman",
                              size: 22,
                            }),
                          ],
                        }),
                      ]
                    : []),
                ],
              }),
            ],
          }),
        ],
      });

      sections.push(new Paragraph({ spacing: { before: 260 } }), ttdTable);

      const doc = new Document({
        sections: [
          {
            properties: {
              page: {
                size: { width: 11906, height: 16838 },
                margin: { top: 900, bottom: 900, left: 1080, right: 1080 },
              },
            },
            children: sections,
          },
        ],
      });
      const blob = await Packer.toBlob(doc);
      const safeMateri = modulAktif.materi
        .replace(/[^a-zA-Z0-9_-]+/g, "_")
        .toUpperCase();
      triggerDownload(
        new Blob([blob], { type: DOCX_MIME }),
        `MODUL_AJAR_${safeMateri}_FREE.docx`
      );
      setPesan("File Modul Ajar (.docx) edisi FREE berhasil diunduh.");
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
            onClick={() => muatModul(true)}
            className="inline-flex items-center gap-1.5 rounded-xl px-3.5 py-2 text-xs font-bold text-slate-700 hover:bg-slate-100"
          >
            <RefreshCw className="h-3.5 w-3.5" />
            <span>Sinkron Materi &amp; ATP</span>
          </button>
          <button
            type="button"
            disabled={!modulAktif || kuotaHabis}
            onClick={() => mulaiAlurEkspor("print")}
            className="inline-flex items-center gap-1.5 rounded-xl px-3.5 py-2 text-xs font-bold text-slate-700 hover:bg-slate-100 disabled:opacity-50"
          >
            <Printer className="h-3.5 w-3.5" />
            <span>{kuotaHabis ? "Cetak (PRO)" : "Cetak / PDF"}</span>
          </button>
          <button
            type="button"
            disabled={!modulAktif || isExporting || kuotaHabis}
            onClick={() => mulaiAlurEkspor("docx")}
            className="inline-flex items-center gap-1.5 rounded-xl bg-indigo-600 px-3.5 py-2 text-xs font-bold text-white hover:bg-indigo-700 disabled:opacity-60"
          >
            <FileText className="h-3.5 w-3.5" />
            <span>
              {kuotaHabis
                ? "Word (PRO)"
                : isExporting
                ? "Mengunduh..."
                : "Word (.docx)"}
            </span>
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

        <div className="inline-flex items-center gap-2 rounded-xl border border-indigo-200 bg-indigo-50 px-3.5 py-2 text-xs font-bold text-indigo-800">
          <Sparkles className="h-4 w-4" />
          <span>
            {namaKurikulum} · {moduls.length} Modul · {totalPertemuan} Pertemuan
          </span>
        </div>
      </div>

      <MonetagExportGateBar
        pendingAksi={pendingAksi}
        kuotaHabis={kuotaHabis}
        errorGate={errorGate}
        onLanjutkan={lanjutkanPendingAksi}
      />

      <div className="flex flex-wrap gap-2 print:hidden">
        {moduls.map((m, i) => (
          <button
            key={m.id}
            type="button"
            onClick={() => setAktifIdx(i)}
            className={`inline-flex items-center gap-2 rounded-xl border px-3.5 py-2 text-xs font-bold ${
              i === aktifIdx
                ? "border-indigo-600 bg-indigo-600 text-white"
                : "border-slate-200 bg-white text-slate-700 hover:bg-slate-50"
            }`}
          >
            <BookOpen className="h-3.5 w-3.5" />
            <span>
              Modul {m.nomor}: {m.materi} ({m.pertemuan} Pert.)
            </span>
          </button>
        ))}
      </div>

      {pesan && (
        <div className="flex items-center gap-2 rounded-xl border border-emerald-200 bg-emerald-50 px-4 py-2.5 text-xs font-semibold text-emerald-800 print:hidden">
          <CheckCircle2 className="h-4 w-4" />
          <span>{pesan}</span>
        </div>
      )}

      {!modulAktif ? (
        <div className="rounded-2xl border border-dashed border-slate-300 bg-white p-10 text-center text-sm text-slate-500">
          Belum ada materi di semester aktif.
        </div>
      ) : (
        <div className="rounded-2xl border border-slate-200 bg-slate-100/70 p-4 md:p-8 print:bg-white print:p-0 print:border-0">
          <div
            className="mx-auto max-w-[900px] bg-white px-8 py-10 shadow-md border border-slate-200 print:shadow-none print:border-0 space-y-5 text-[12pt] leading-[1.5] text-slate-900"
            style={{ fontFamily: '"Times New Roman", Times, serif' }}
          >
            <div className="rounded border border-amber-300 bg-amber-50 px-3 py-1 text-center text-[11px] font-bold text-amber-800">
              AJARPRO AI FREE — Watermark Aktif
            </div>

            <div className="flex items-center gap-5 border-b-4 border-double border-slate-900 pb-3">
              {logoSekolah ? (
                <img
                  src={logoSekolah}
                  alt="Logo"
                  className="h-24 w-24 object-contain shrink-0"
                />
              ) : (
                <div className="flex h-24 w-24 shrink-0 items-center justify-center rounded-full border-2 border-slate-800 text-[10px] font-bold">
                  LOGO
                </div>
              )}
              <div className="flex-1 text-center pr-12">
                {yayasan ? <p className="text-xs font-bold">{yayasan}</p> : null}
                <h2 className="text-2xl font-bold">{namaSekolah}</h2>
                {akreditasi ? (
                  <p className="text-xs font-semibold">{akreditasi}</p>
                ) : null}
                {alamatSekolah ? <p className="text-xs">{alamatSekolah}</p> : null}
              </div>
            </div>

            <h3 className="text-center text-lg font-bold tracking-wider">
              MODUL AJAR
            </h3>

            <section className="space-y-1.5">
              <h4 className="font-bold">INFORMASI UMUM</h4>
              <table className="w-full border-collapse border border-slate-900 text-[12pt]">
                <tbody>
                  {[
                    ["Nama Sekolah", namaSekolah],
                    ["Mata Pelajaran", mapel],
                    ["Fase/Kelas/Semester", faseKelasSem],
                    [
                      "Alokasi Waktu",
                      `${modulAktif.pertemuan} Pertemuan (${modulAktif.jp} x ${modulAktif.menitPerJp} Menit)`,
                    ],
                    ["Materi Pokok", modulAktif.materi],
                    ["Guru Mapel", namaGuru],
                  ].map(([k, v]) => (
                    <tr key={k}>
                      <td className="border border-slate-900 w-52 px-3 py-1 font-bold">
                        {k}
                      </td>
                      <td className="border border-slate-900 w-8 px-2 py-1 text-center">
                        :
                      </td>
                      <td className="border border-slate-900 px-3 py-1 text-justify">
                        {v}
                      </td>
                    </tr>
                  ))}
                </tbody>
              </table>
            </section>

            {viewMode === "edit" && (
              <div className="grid grid-cols-1 gap-3 rounded-xl border border-indigo-200 bg-indigo-50/50 p-4 font-sans text-xs sm:grid-cols-3">
                <div>
                  <label className="mb-1 block font-bold">JP Materi</label>
                  <input
                    type="number"
                    min={1}
                    value={modulAktif.jp}
                    onChange={(e) =>
                      updateModul({ jp: Math.max(1, Number(e.target.value) || 1) })
                    }
                    className="w-full rounded-lg border border-slate-300 bg-white px-2.5 py-1.5"
                  />
                </div>
                <div>
                  <label className="mb-1 block font-bold">JP / Minggu</label>
                  <input
                    type="number"
                    min={1}
                    value={modulAktif.jpPerMinggu}
                    onChange={(e) =>
                      updateModul({
                        jpPerMinggu: Math.max(1, Number(e.target.value) || 1),
                      })
                    }
                    className="w-full rounded-lg border border-slate-300 bg-white px-2.5 py-1.5"
                  />
                </div>
                <div>
                  <label className="mb-1 block font-bold">
                    Pertemuan (Otomatis)
                  </label>
                  <input
                    type="text"
                    readOnly
                    value={`${modulAktif.pertemuan} Pertemuan`}
                    className="w-full rounded-lg border border-slate-200 bg-slate-100 px-2.5 py-1.5 font-bold"
                  />
                </div>
              </div>
            )}

            {[
              ["DIMENSI PROFIL / KARAKTER", "dimensiProfil", modulAktif.dimensiProfil],
              ["IDENTIFIKASI PESERTA DIDIK", "identifikasiPeserta", modulAktif.identifikasiPeserta],
              ["MODEL, PENDEKATAN, DAN METODE", "modelPendekatanMetode", modulAktif.modelPendekatanMetode],
              ["SARANA DAN PRASARANA", "saranaPrasarana", modulAktif.saranaPrasarana],
              ["IDENTIFIKASI KONDISI AWAL PESERTA DIDIK DAN MATERI", "kondisiAwal", modulAktif.kondisiAwal],
              ["CAPAIAN PEMBELAJARAN (CP) / KI-KD", "capaianPembelajaran", modulAktif.capaianPembelajaran],
            ].map(([judul, field, isi]) => (
              <section key={field} className="space-y-1">
                <h4 className="font-bold">{judul}</h4>
                {viewMode === "preview" ? (
                  <p className="whitespace-pre-line text-justify">
                    {rapikanParagraf(isi)}
                  </p>
                ) : (
                  <textarea
                    rows={3}
                    value={isi}
                    onChange={(e) =>
                      updateModul({ [field]: e.target.value } as Partial<ModulAjarItem>)
                    }
                    className="w-full rounded-lg border border-slate-300 p-2 font-sans text-xs"
                  />
                )}
              </section>
            ))}

            <section className="space-y-1">
              <h4 className="font-bold">TUJUAN PEMBELAJARAN</h4>
              {modulAktif.tpTerkait.length === 0 ? (
                <p className="text-slate-600 text-justify">
                  Belum ada TP di ATP yang cocok dengan materi &ldquo;
                  {modulAktif.materi}&rdquo;.
                </p>
              ) : (
                <ol className="list-decimal pl-6 space-y-0.5 text-justify">
                  {modulAktif.tpTerkait.map((tp, i) => (
                    <li key={i}>{tp}</li>
                  ))}
                </ol>
              )}
            </section>

            {[
              ["INTERDISIPLINER", "interdisipliner", modulAktif.interdisipliner],
              ["PEMAHAMAN BERMAKNA", "pemahamanBermakna", modulAktif.pemahamanBermakna],
              ["PERTANYAAN PEMANTIK", "pertanyaanPemantik", modulAktif.pertanyaanPemantik],
              ["ASESMEN", "asesmen", modulAktif.asesmen],
              ["TUJUAN PEMBELAJARAN DAN IKTP / KKM", "atpDanIkpt", modulAktif.atpDanIkpt],
              ["PENDEKATAN PEMBELAJARAN MENDALAM", "deepLearning", modulAktif.deepLearning],
            ].map(([judul, field, isi]) => (
              <section key={field} className="space-y-1">
                <h4 className="font-bold">{judul}</h4>
                {viewMode === "preview" ? (
                  <p className="whitespace-pre-line text-justify">
                    {rapikanParagraf(isi)}
                  </p>
                ) : (
                  <textarea
                    rows={3}
                    value={isi}
                    onChange={(e) =>
                      updateModul({ [field]: e.target.value } as Partial<ModulAjarItem>)
                    }
                    className="w-full rounded-lg border border-slate-300 p-2 font-sans text-xs"
                  />
                )}
              </section>
            ))}

            <section className="space-y-3">
              <h4 className="font-bold">LANGKAH-LANGKAH PEMBELAJARAN</h4>
              {modulAktif.rencanaPertemuan.map((p) => (
                <table
                  key={p.ke}
                  className="w-full border-collapse border border-slate-900 text-[12pt] print:break-inside-avoid"
                >
                  <tbody>
                    <tr className="bg-slate-100">
                      <td
                        colSpan={3}
                        className="border border-slate-900 px-3 py-1 font-bold"
                      >
                        PERTEMUAN {p.ke} — {p.judul}
                      </td>
                    </tr>
                    <tr>
                      <td className="border border-slate-900 w-48 px-3 py-1 font-bold">
                        Tujuan Pembelajaran
                      </td>
                      <td className="border border-slate-900 w-8 px-2 py-1 text-center">
                        :
                      </td>
                      <td className="border border-slate-900 px-3 py-1 text-justify">
                        {p.tp}
                      </td>
                    </tr>
                    <tr>
                      <td className="border border-slate-900 px-3 py-1 font-bold">
                        Pendahuluan ({p.pendahuluanMenit} menit)
                      </td>
                      <td className="border border-slate-900 px-2 py-1 text-center">
                        :
                      </td>
                      <td className="border border-slate-900 px-3 py-1 text-justify">
                        <span className="font-semibold">{p.pendekatan}: </span>
                        {p.langkahPendahuluan.join(" · ")}
                      </td>
                    </tr>
                    <tr>
                      <td className="border border-slate-900 px-3 py-1 font-bold">
                        Kegiatan inti ({p.intiMenit} menit)
                      </td>
                      <td className="border border-slate-900 px-2 py-1 text-center">
                        :
                      </td>
                      <td className="border border-slate-900 px-3 py-1 text-justify">
                        {p.langkahInti.join(" · ")}
                      </td>
                    </tr>
                    <tr>
                      <td className="border border-slate-900 px-3 py-1 font-bold">
                        Penutup ({p.penutupMenit} menit)
                      </td>
                      <td className="border border-slate-900 px-2 py-1 text-center">
                        :
                      </td>
                      <td className="border border-slate-900 px-3 py-1 text-justify">
                        {p.langkahPenutup.join(" · ")}
                      </td>
                    </tr>
                  </tbody>
                </table>
              ))}
            </section>

            {[
              ["DIFERENSIASI PEMBELAJARAN", "diferensiasi", modulAktif.diferensiasi],
              ["PENGAYAAN", "pengayaan", modulAktif.pengayaan],
              ["REMEDIAL", "remedial", modulAktif.remedial],
              ["REFLEKSI PESERTA DIDIK DAN GURU", "refleksi", modulAktif.refleksi],
              ["GLOSARIUM", "glosarium", modulAktif.glosarium],
              ["DAFTAR PUSTAKA", "daftarPustaka", modulAktif.daftarPustaka],
            ].map(([judul, field, isi]) => (
              <section key={field} className="space-y-1">
                <h4 className="font-bold">{judul}</h4>
                {viewMode === "preview" ? (
                  <p className="whitespace-pre-line text-justify">
                    {rapikanParagraf(isi)}
                  </p>
                ) : (
                  <textarea
                    rows={3}
                    value={isi}
                    onChange={(e) =>
                      updateModul({ [field]: e.target.value } as Partial<ModulAjarItem>)
                    }
                    className="w-full rounded-lg border border-slate-300 p-2 font-sans text-xs"
                  />
                )}
              </section>
            ))}

            <div className="pt-6 grid grid-cols-2 gap-8 text-[12pt]">
              <div>
                <p>Mengetahui,</p>
                <p className="font-bold">Kepala Sekolah</p>
                <div className="h-16" />
                <p className="font-bold underline">{namaKepsek}</p>
                {nipKepsek ? <p className="text-sm">{nipKepsek}</p> : null}
              </div>
              <div className="text-right">
                <p>{kotaTanggal}</p>
                <p className="font-bold">Guru Mata Pelajaran</p>
                <div className="h-16" />
                <p className="font-bold underline">{namaGuru}</p>
                {nipGuru ? <p className="text-sm">{nipGuru}</p> : null}
              </div>
            </div>
          </div>
        </div>
      )}
    </div>
  );
}