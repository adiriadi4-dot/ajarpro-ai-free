"use client";

import { useState, useEffect, useCallback, useMemo } from "react";
import {
  Sparkles,
  Loader2,
  KeyRound,
  CheckCircle2,
  AlertTriangle,
  RefreshCw,
  Trash2,
  Copy,
  Check,
  FileJson,
  Upload,
  Wand2,
} from "lucide-react";
import {
  AJARPRO_KEYS,
  bacaJsonAman,
  sebarkanAnalisisAiKeSemuaModul,
  siarkanSync,
  type AnalisisAiData,
  type AnalisisTpItem,
} from "../lib/ajarproStore";

interface IdentitasSnapshot {
  namaSekolah?: string;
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

export interface CpTpPoint {
  kode: string;
  teks: string;
}

export interface CpAnalisisBaris {
  id: string;
  no: number;
  elemen: string;
  konten: string[];
  kompetensi: string[];
  tpPoints: CpTpPoint[];
  tpAcuan: string;
  semester: "1" | "2";
  jp: number;
}

export const STORAGE_CP_ANALISIS = "ajarpro_cp_analisis_matriks_v2";
export const STORAGE_CP_SIGNATURE = "ajarpro_cp_source_signature_v1";
export const LOCK_CP_KEY = "ajarpro_cptp_locked";
export const STORAGE_GEMINI_KEY = "ajarpro_gemini_api_key";

type ModeAnalisis = "manual-json" | "api-key" | "gratis";

function getPrefixKelas(kelas?: string, fase?: string): string {
  const k = (kelas || "").toUpperCase();
  if (k.includes("XII") || k.includes("12")) return "12";
  if (k.includes("XI") || k.includes("11")) return "11";
  if (k.includes("X") || k.includes("10")) return "10";
  const f = (fase || "").toUpperCase();
  if (f.includes("F")) return "11";
  if (f.includes("E")) return "10";
  return "10";
}

function rapikanTeksPotongan(raw: string): string {
  return raw
    .replace(/\bkonsep\s+dkk\.?/gi, "")
    .replace(/\s*,?\s*dkk\.?$/i, "")
    .replace(/\([^)]*$/g, "")
    .replace(/^[^(]*\)/g, "")
    .replace(/[()]/g, "")
    .replace(/\b(dan|serta|maupun|baik|atau|dengan|dalam|pada|ke|dari)$/i, "")
    .replace(
      /^(menunjukkan penerapan|penerapan konsep|konsep dan prinsip|konsep|prinsip)\s+/i,
      ""
    )
    .replace(/\s+/g, " ")
    .trim();
}

function bersihkanJudulElemen(raw: string, mapel: string, no: number): string {
  const cleaned = rapikanTeksPotongan(raw);
  if (!cleaned || cleaned.length < 3 || /^profil pelajar pancasila/i.test(cleaned)) {
    return `${mapel} — Lingkup Materi ${no}`;
  }
  return cleaned.charAt(0).toUpperCase() + cleaned.slice(1);
}

function rakitPromptMaster(
  cpRaw: string,
  kurikulum: KurikulumSnapshot,
  identitas: IdentitasSnapshot
): string {
  const prefix = getPrefixKelas(kurikulum.kelas, kurikulum.fase);
  const mapel = kurikulum.mataPelajaran || "Fisika";
  const kelas = kurikulum.kelas || "XI";
  const fase = kurikulum.fase || "Fase F";
  const tahun = identitas.tahunAjaran || kurikulum.tahunAjaran || "2026/2027";
  const sekolah = identitas.namaSekolah || "SMA Islam Plus Musthofa Kamal";

  return [
    "Anda adalah ahli Kurikulum Merdeka Indonesia.",
    "Tugas: Bedah teks Capaian Pembelajaran (CP) di bawah ini menjadi JSON Array murni untuk aplikasi AjarPro.",
    `Identitas: Sekolah=${sekolah}, Mapel=${mapel}, Kelas=${kelas}, Fase=${fase}, Tahun=${tahun}.`,
    "",
    "ATURAN WAJIB:",
    "1. Keluarkan HANYA JSON Array murni (tanpa ```json, tanpa penjelasan pembuka/penutup).",
    "2. Pecah setiap lingkup materi/elemen CP menjadi objek terpisah dengan nama topik spesifik (jangan pakai 'Konsep dkk.').",
    "3. Isi array 'konten' dan 'kompetensi' yang benar-benar ada pada CP.",
    "4. Buat 'tpPoints' bertahap (4-8 TP per elemen), setiap 'teks' WAJIB diawali 'Peserta didik mampu ...'.",
    `5. Format 'kode': '${prefix}.<no_baris>.<no_tp>' (contoh: ${prefix}.1.1).`,
    "6. Isi 'semester' ('1' atau '2') dan 'jp' (angka estimasi JP).",
    "",
    "SKEMA JSON:",
    `[{"elemen":"...","konten":["..."],"kompetensi":["..."],"tpPoints":[{"kode":"${prefix}.1.1","teks":"Peserta didik mampu ..."}],"tpAcuan":"...","semester":"1","jp":12}]`,
    "",
    "TEKS CP SUMBER:",
    '"""',
    cpRaw.trim() || "(Tempel teks CP di sini)",
    '"""',
  ].join("\n");
}

function bersihkanTeksJsonMentah(rawJson: string): string {
  return rawJson
    .replace(/&#x20;/gi, " ")
    .replace(/&#39;|&apos;/gi, "'")
    .replace(/&quot;/gi, '"')
    .replace(/&amp;/gi, "&")
    .replace(/&lt;/gi, "<")
    .replace(/&gt;/gi, ">")
    .replace(/&nbsp;/gi, " ")
    .replace(/[“”]/g, '"')
    .replace(/[‘’]/g, "'")
    .replace(/\\\s*$/gm, "")
    .replace(/^```json\s*/i, "")
    .replace(/^```\s*/i, "")
    .replace(/```\s*$/i, "")
    .trim();
}

function bersihkanDanParseJson(rawJson: string): unknown {
  const cleaned = bersihkanTeksJsonMentah(rawJson);
  const startArr = cleaned.indexOf("[");
  const endArr = cleaned.lastIndexOf("]");
  if (startArr !== -1 && endArr !== -1 && endArr > startArr) {
    return JSON.parse(cleaned.slice(startArr, endArr + 1));
  }
  return JSON.parse(cleaned);
}

function normalizeJsonMatriks(
  raw: unknown,
  prefix: string,
  mapel: string
): CpAnalisisBaris[] {
  const sourceArr = Array.isArray(raw)
    ? raw
    : raw && typeof raw === "object" && Array.isArray((raw as Record<string, unknown>).data)
    ? ((raw as Record<string, unknown>).data as unknown[])
    : [];

  return sourceArr
    .map((item, idx) => {
      const o = (item && typeof item === "object" ? item : {}) as Record<string, unknown>;
      const no = idx + 1;
      const elemen = bersihkanJudulElemen(
        String(o.elemen || o.lingkup || ""),
        mapel,
        no
      );
      const konten = Array.isArray(o.konten)
        ? o.konten.map((x) => rapikanTeksPotongan(String(x))).filter((x) => x.length >= 3)
        : [];
      const kompetensi = Array.isArray(o.kompetensi)
        ? o.kompetensi.map((x) => String(x).trim()).filter(Boolean)
        : [];

      const rawTp = Array.isArray(o.tpPoints)
        ? o.tpPoints
        : Array.isArray(o.tp)
        ? o.tp
        : [];

      const seenTeks = new Set<string>();
      const tpPoints: CpTpPoint[] = rawTp
        .map((p, pIdx) => {
          if (typeof p === "string") {
            return { kode: `${prefix}.${no}.${pIdx + 1}`, teks: p.trim() };
          }
          const po = (p && typeof p === "object" ? p : {}) as Record<string, unknown>;
          return {
            kode: String(po.kode || `${prefix}.${no}.${pIdx + 1}`).trim(),
            teks: String(po.teks || po.tp || "").trim(),
          };
        })
        .filter((p) => {
          const key = p.teks.toLowerCase();
          if (p.teks.length <= 4 || seenTeks.has(key)) return false;
          seenTeks.add(key);
          return true;
        });

      if (tpPoints.length === 0) return null;

      return {
        id: `ai-matriks-${Date.now()}-${no}`,
        no,
        elemen,
        konten: konten.length > 0 ? konten : [elemen],
        kompetensi: kompetensi.length > 0 ? kompetensi : ["Menerapkan", "Menganalisis"],
        tpPoints,
        tpAcuan: String(o.tpAcuan || `Diturunkan langsung dari CP elemen ${elemen}.`).trim(),
        semester: o.semester === "2" ? "2" : "1",
        jp: Number(o.jp) > 0 ? Number(o.jp) : tpPoints.length * 2,
      };
    })
    .filter((x): x is CpAnalisisBaris => x !== null);
}

function ekstrakGratisDariCp(
  cpRaw: string,
  kurikulum: KurikulumSnapshot
): CpAnalisisBaris[] {
  const prefix = getPrefixKelas(kurikulum.kelas, kurikulum.fase);
  const mapel = kurikulum.mataPelajaran || "Fisika";
  const bersih = cpRaw.replace(/\r?\n+/g, " ").replace(/\s+/g, " ").trim();
  if (!bersih) return [];

  const kalimatList = bersih
    .split(/(?<=[.!?])\s+/)
    .map((s) => s.trim())
    .filter((s) => s.length >= 15);

  const kompDict: Array<[RegExp, string]> = [
    [/menerapkan/i, "Menerapkan"],
    [/menganalisis/i, "Menganalisis"],
    [/menunjukkan/i, "Menunjukkan penerapan"],
    [/mengamati/i, "Mengamati"],
    [/mempertanyakan|memprediksi/i, "Mempertanyakan & memprediksi"],
    [/penyelidikan|eksperimen/i, "Melakukan penyelidikan"],
    [/memproses|mengolah/i, "Memproses data & informasi"],
    [/mengevaluasi|refleksi/i, "Mengevaluasi & merefleksi"],
    [/mengomunikasikan|mengkomunikasikan|menyajikan/i, "Mengomunikasikan hasil"],
    [/menyelesaikan masalah/i, "Menyelesaikan masalah"],
    [/memberi penguatan/i, "Memberi penguatan sesuai minat"],
    [/kerja ilmiah|sikap ilmiah/i, "Melaksanakan kerja ilmiah"],
  ];

  const hasil: CpAnalisisBaris[] = [];

  kalimatList.forEach((kalimat, kIdx) => {
    const no = kIdx + 1;
    const kLower = kalimat.toLowerCase();
    const tanpaAwalan = kalimat
      .replace(/pada akhir fase\s*[a-f][,:]?\s*/gi, "")
      .replace(/^\s*peserta didik\s+(mampu|dapat|diharapkan)\s+/i, "")
      .replace(/\.$/, "")
      .trim();

    const kompetensi = kompDict
      .filter(([rx]) => rx.test(kLower))
      .map(([, label]) => label);
    const finalKomp =
      kompetensi.length > 0 ? kompetensi : ["Memahami", "Menerapkan", "Menganalisis"];

    const isSikapAtauMinat =
      /kerja ilmiah|sikap ilmiah|profil pelajar pancasila|memberi penguatan/i.test(kLower);

    const potongan = tanpaAwalan
      .split(/[,;:]|\b(?:dan|serta|maupun|dalam|pada)\b/i)
      .map((p) => rapikanTeksPotongan(p))
      .filter((p) => {
        if (p.length < 5 || p.split(/\s+/).length > 8) return false;
        if (/^khususnya\s+/i.test(p)) return false;
        return true;
      });

    const kontenFinal = Array.from(new Set(potongan)).slice(0, 5);
    const finalKontenList =
      kontenFinal.length > 0
        ? kontenFinal
        : [bersihkanJudulElemen(tanpaAwalan.slice(0, 70), mapel, no)];

    const tpPoints: CpTpPoint[] = [];
    let pIdx = 1;
    finalKontenList.forEach((kItem, i) => {
      if (isSikapAtauMinat) {
        tpPoints.push({
          kode: `${prefix}.${no}.${pIdx++}`,
          teks: `Peserta didik mampu membiasakan ${kItem} dalam kegiatan praktikum dan diskusi kelompok.`,
        });
        return;
      }

      const kko = (finalKomp[i % finalKomp.length] || "menerapkan").toLowerCase();
      tpPoints.push({
        kode: `${prefix}.${no}.${pIdx++}`,
        teks: `Peserta didik mampu menjelaskan karakteristik dan prinsip dasar ${kItem} secara akurat.`,
      });
      tpPoints.push({
        kode: `${prefix}.${no}.${pIdx++}`,
        teks: `Peserta didik mampu ${kko} ${kItem} pada kasus nyata serta memverifikasi satuannya.`,
      });
    });

    const judul = bersihkanJudulElemen(finalKontenList[0], mapel, no);

    hasil.push({
      id: `gratis-${no}`,
      no,
      elemen: judul,
      konten: finalKontenList,
      kompetensi: finalKomp,
      tpPoints,
      tpAcuan: `Diturunkan langsung dari kalimat CP #${no} (Mode Gratis).`,
      semester: kIdx < Math.ceil(kalimatList.length / 2) ? "1" : "2",
      jp: tpPoints.length * 2,
    });
  });

  return hasil;
}

async function panggilGeminiCp(
  apiKey: string,
  promptText: string,
  prefix: string,
  mapel: string
): Promise<CpAnalisisBaris[]> {
  const res = await fetch(
    `https://generativelanguage.googleapis.com/v1beta/models/gemini-2.5-flash:generateContent?key=${encodeURIComponent(
      apiKey
    )}`,
    {
      method: "POST",
      headers: { "Content-Type": "application/json" },
      body: JSON.stringify({
        contents: [{ parts: [{ text: promptText }] }],
        generationConfig: {
          temperature: 0.2,
          responseMimeType: "application/json",
        },
      }),
    }
  );

  if (!res.ok) {
    throw new Error(`HTTP ${res.status}`);
  }

  const data = await res.json();
  const text: string = data?.candidates?.[0]?.content?.parts?.[0]?.text || "";
  const parsed = bersihkanDanParseJson(text);
  const matriks = normalizeJsonMatriks(parsed, prefix, mapel);
  if (matriks.length === 0) {
    throw new Error("Respons AI kosong atau tidak sesuai format JSON.");
  }
  return matriks;
}

function simpanDanSebarkan(
  matriks: CpAnalisisBaris[],
  cpFinal: string,
  kurikulum: KurikulumSnapshot,
  identitas: IdentitasSnapshot,
  labelSumber: string
): AnalisisAiData {
  const tpList: AnalisisTpItem[] = [];
  let urut = 1;

  for (const m of matriks) {
    const jpPerPoint = Math.max(2, Math.round(m.jp / Math.max(1, m.tpPoints.length)));
    m.tpPoints.forEach((pt) => {
      tpList.push({
        kode: pt.kode || `TP-${urut}`,
        materi: m.elemen,
        semester: m.semester,
        tp: pt.teks,
        jp: jpPerPoint,
        iktp: m.kompetensi,
        urutanAtp: urut,
      });
      urut++;
    });
  }

  const semesterAktif: "1" | "2" =
    kurikulum.semester === "2" || kurikulum.semester === "Genap" ? "2" : "1";

  const payload: AnalisisAiData = {
    updatedAt: new Date().toISOString(),
    ringkasan: `${kurikulum.mataPelajaran || "Fisika"} ${
      kurikulum.kelas || "XI"
    } — ${tpList.length} poin TP (${labelSumber}) dari ${matriks.length} lingkup CP.`,
    pendekatan: "Kurikulum Merdeka - Deep Learning",
    mataPelajaran: kurikulum.mataPelajaran || "Fisika",
    kelas: kurikulum.kelas || "XI",
    fase: (kurikulum.fase || "Fase F").trim(),
    tahunAjaran: identitas.tahunAjaran || kurikulum.tahunAjaran || "2026/2027",
    semesterAktif,
    mingguEfektifSem1: 21,
    mingguEfektifSem2: 19,
    totalJpTarget: tpList.reduce((s, t) => s + (Number(t.jp) || 0), 0),
    tpList,
  };

  localStorage.removeItem(LOCK_CP_KEY);
  localStorage.setItem(STORAGE_CP_SIGNATURE, cpFinal);
  localStorage.setItem(STORAGE_CP_ANALISIS, JSON.stringify(matriks));
  sebarkanAnalisisAiKeSemuaModul(payload);
  siarkanSync("analisis-ai");
  return payload;
}

export default function AnalisisAI() {
  const [cpText, setCpText] = useState("");
  const [jsonInput, setJsonInput] = useState("");
  const [mode, setMode] = useState<ModeAnalisis>("manual-json");
  const [apiKeyInput, setApiKeyInput] = useState("");
  const [showKey, setShowKey] = useState(false);
  const [copiedPrompt, setCopiedPrompt] = useState(false);
  const [isLoading, setIsLoading] = useState(false);
  const [statusMsg, setStatusMsg] = useState<string | null>(null);
  const [warnMsg, setWarnMsg] = useState<string | null>(null);
  const [ringkasanRender, setRingkasanRender] = useState<string | null>(null);
  const [kurikulum, setKurikulum] = useState<KurikulumSnapshot>({});
  const [identitas, setIdentitas] = useState<IdentitasSnapshot>({});

  const muatAwal = useCallback(() => {
    const id = bacaJsonAman<IdentitasSnapshot>(AJARPRO_KEYS.identitas, {});
    const kur = bacaJsonAman<KurikulumSnapshot>(AJARPRO_KEYS.kurikulum, {});
    const savedKey = localStorage.getItem(STORAGE_GEMINI_KEY) || "";
    const savedMatriks = bacaJsonAman<CpAnalisisBaris[]>(STORAGE_CP_ANALISIS, []);
    setIdentitas(id);
    setKurikulum(kur);
    setCpText((prev) => kur.cp || prev || "");
    if (savedKey) setApiKeyInput(savedKey);
    if (savedMatriks.length > 0) {
      const totalTp = savedMatriks.reduce((s, r) => s + (r.tpPoints?.length || 0), 0);
      setRingkasanRender(
        `${savedMatriks.length} elemen · ${totalTp} TP tersimpan (buka tab Analisis CP Menjadi TP untuk review).`
      );
    } else {
      setRingkasanRender(null);
    }
  }, []);

  useEffect(() => {
    muatAwal();
    const onSync = (ev: Event) => {
      const detail = (ev as CustomEvent<{ sourceTab?: string }>).detail;
      if (detail?.sourceTab === "analisis-ai") return;
      muatAwal();
    };
    window.addEventListener("storage", onSync);
    window.addEventListener("ajarpro:sync", onSync);
    return () => {
      window.removeEventListener("storage", onSync);
      window.removeEventListener("ajarpro:sync", onSync);
    };
  }, [muatAwal]);

  const promptMaster = useMemo(
    () => rakitPromptMaster(cpText, kurikulum, identitas),
    [cpText, kurikulum, identitas]
  );

  const salinPrompt = async () => {
    try {
      await navigator.clipboard.writeText(promptMaster);
      setCopiedPrompt(true);
      setStatusMsg(
        "Prompt Master disalin. Tempel ke Gemini/ChatGPT, lalu tempel hasil JSON-nya ke kotak di bawah."
      );
      setWarnMsg(null);
      setTimeout(() => setCopiedPrompt(false), 2500);
    } catch {
      setWarnMsg("Gagal menyalin otomatis. Salin manual dari kotak Prompt Master.");
    }
  };

  const bersihkanKotakJson = () => {
    const raw = jsonInput.trim();
    if (!raw) {
      setWarnMsg("Kotak JSON masih kosong.");
      return;
    }
    const cleaned = bersihkanTeksJsonMentah(raw);
    try {
      const parsed = JSON.parse(cleaned);
      setJsonInput(JSON.stringify(parsed, null, 2));
      setStatusMsg("Format JSON dibersihkan dan dirapikan. Silakan klik Render JSON.");
      setWarnMsg(null);
    } catch {
      setJsonInput(cleaned);
      setStatusMsg("Karakter HTML/escape dibersihkan. Silakan cek lalu klik Render JSON.");
      setWarnMsg(null);
    }
  };

  const renderDariJsonTempelan = () => {
    const raw = jsonInput.trim();
    if (!raw) {
      setWarnMsg("Tempel hasil JSON dari Gemini atau ChatGPT terlebih dahulu.");
      return;
    }

    setStatusMsg(null);
    setWarnMsg(null);

    try {
      const parsed = bersihkanDanParseJson(raw);
      const prefix = getPrefixKelas(kurikulum.kelas, kurikulum.fase);
      const mapel = kurikulum.mataPelajaran || "Fisika";
      const matriks = normalizeJsonMatriks(parsed, prefix, mapel);
      if (matriks.length === 0) {
        throw new Error("JSON tidak memuat elemen/TP yang valid.");
      }

      const cpFinal = cpText.trim() || kurikulum.cp || "";
      const kurBaru: KurikulumSnapshot = { ...kurikulum, cp: cpFinal };
      localStorage.setItem(AJARPRO_KEYS.kurikulum, JSON.stringify(kurBaru));
      setKurikulum(kurBaru);

      const payload = simpanDanSebarkan(
        matriks,
        cpFinal,
        kurBaru,
        identitas,
        "Import JSON Manual"
      );
      setRingkasanRender(
        `${matriks.length} elemen · ${payload.tpList.length} TP (Import JSON Manual) siap direview di Analisis CP Menjadi TP.`
      );
      setStatusMsg(
        "JSON berhasil dirender dan disebarkan ke semua menu. Buka Analisis CP Menjadi TP untuk review."
      );
    } catch (err) {
      const msg = err instanceof Error ? err.message : "Format JSON tidak valid";
      setWarnMsg(`Gagal memproses JSON: ${msg}`);
    }
  };

  const simpanApiKeySaja = () => {
    const trimmed = apiKeyInput.trim();
    if (trimmed) {
      localStorage.setItem(STORAGE_GEMINI_KEY, trimmed);
      setStatusMsg("API Key Gemini disimpan ke penyimpanan lokal browser.");
    } else {
      localStorage.removeItem(STORAGE_GEMINI_KEY);
      setStatusMsg("API Key dihapus.");
    }
    setWarnMsg(null);
  };

  const jalankanAnalisis = async () => {
    const cpFinal = cpText.trim();
    if (!cpFinal) {
      setWarnMsg("Tempel teks Capaian Pembelajaran (CP) terlebih dahulu.");
      return;
    }

    setIsLoading(true);
    setStatusMsg(null);
    setWarnMsg(null);

    const kurBaru: KurikulumSnapshot = { ...kurikulum, cp: cpFinal };
    localStorage.setItem(AJARPRO_KEYS.kurikulum, JSON.stringify(kurBaru));
    setKurikulum(kurBaru);

    const activeKey = (
      apiKeyInput.trim() ||
      localStorage.getItem(STORAGE_GEMINI_KEY) ||
      process.env.NEXT_PUBLIC_GEMINI_API_KEY ||
      ""
    ).trim();

    if (activeKey) {
      localStorage.setItem(STORAGE_GEMINI_KEY, activeKey);
    }

    try {
      let matriks: CpAnalisisBaris[];
      let sumber: string;
      const mapel = kurBaru.mataPelajaran || "Fisika";

      if (mode === "gratis" || !activeKey) {
        matriks = ekstrakGratisDariCp(cpFinal, kurBaru);
        sumber = "Mode Gratis (Tanpa API Key)";
      } else {
        const prefix = getPrefixKelas(kurBaru.kelas, kurBaru.fase);
        matriks = await panggilGeminiCp(activeKey, promptMaster, prefix, mapel);
        sumber = "Gemini AI (API Key)";
      }

      const payload = simpanDanSebarkan(matriks, cpFinal, kurBaru, identitas, sumber);
      setRingkasanRender(
        `${matriks.length} elemen · ${payload.tpList.length} TP (${sumber}) siap direview di Analisis CP Menjadi TP.`
      );
      setStatusMsg(
        "Render selesai! Silakan buka menu Analisis CP Menjadi TP untuk melihat hasil review."
      );
    } catch (err) {
      const msg = err instanceof Error ? err.message : "Gagal memanggil API";
      const fallback = ekstrakGratisDariCp(cpFinal, kurBaru);
      const payload = simpanDanSebarkan(
        fallback,
        cpFinal,
        kurBaru,
        identitas,
        "Mode Gratis / Fallback"
      );
      setRingkasanRender(
        `${fallback.length} elemen · ${payload.tpList.length} TP (Mode Gratis / Fallback) siap direview di Analisis CP Menjadi TP.`
      );
      setWarnMsg(
        `API Key Gemini kendala (${msg}). Otomatis memakai Mode Gratis (${payload.tpList.length} TP tetap sesuai teks CP).`
      );
    } finally {
      setIsLoading(false);
    }
  };

  const resetCacheLama = () => {
    [
      STORAGE_CP_ANALISIS,
      STORAGE_CP_SIGNATURE,
      LOCK_CP_KEY,
      "ajarpro_atp_matriks_v1",
      "ajarpro_atp_locked",
    ].forEach((k) => localStorage.removeItem(k));
    setRingkasanRender(null);
    setStatusMsg("Cache analisis lama dibersihkan.");
    setWarnMsg(null);
  };

  return (
    <div className="rounded-2xl border border-slate-200 bg-white p-6 shadow-sm space-y-4">
      <div className="flex flex-wrap items-center justify-between gap-3 border-b border-slate-100 pb-4">
        <div className="flex items-center gap-3">
          <div className="flex h-10 w-10 items-center justify-center rounded-xl bg-amber-50 text-amber-700">
            <Sparkles className="h-5 w-5" />
          </div>
          <div>
            <h3 className="text-lg font-bold text-slate-800">
              Analisis AI &mdash; Pusat Perintah &amp; Render
            </h3>
            <p className="text-xs text-slate-500">
              {kurikulum.mataPelajaran || "Fisika"} &middot;{" "}
              {kurikulum.kelas || "XI"} ({kurikulum.fase || "Fase F"})
            </p>
          </div>
        </div>

        <div className="flex flex-wrap items-center gap-2">
          <div className="inline-flex rounded-xl border border-slate-200 bg-slate-50 p-1">
            <button
              type="button"
              onClick={() => setMode("manual-json")}
              className={`rounded-lg px-3 py-1.5 text-xs font-semibold ${
                mode === "manual-json" ? "bg-indigo-600 text-white" : "text-slate-700"
              }`}
            >
              Prompt → JSON
            </button>
            <button
              type="button"
              onClick={() => setMode("gratis")}
              className={`rounded-lg px-3 py-1.5 text-xs font-semibold ${
                mode === "gratis" ? "bg-emerald-600 text-white" : "text-slate-700"
              }`}
            >
              Gratis Lokal
            </button>
            <button
              type="button"
              onClick={() => setMode("api-key")}
              className={`rounded-lg px-3 py-1.5 text-xs font-semibold ${
                mode === "api-key" ? "bg-slate-900 text-white" : "text-slate-700"
              }`}
            >
              API Key
            </button>
          </div>
          <button
            type="button"
            onClick={() => setShowKey((v) => !v)}
            className="inline-flex items-center gap-1.5 rounded-xl border border-slate-200 px-3 py-2 text-xs font-semibold text-slate-700 hover:bg-slate-50"
          >
            <KeyRound className="h-4 w-4" />
            <span>API Key</span>
          </button>
          <button
            type="button"
            onClick={resetCacheLama}
            className="inline-flex items-center gap-1.5 rounded-xl border border-rose-200 px-3 py-2 text-xs font-semibold text-rose-700 hover:bg-rose-50"
          >
            <Trash2 className="h-4 w-4" />
            <span>Bersihkan Cache</span>
          </button>
          <button
            type="button"
            onClick={muatAwal}
            className="inline-flex items-center gap-1.5 rounded-xl border border-slate-200 px-3 py-2 text-xs font-semibold text-slate-700 hover:bg-slate-50"
          >
            <RefreshCw className="h-4 w-4" />
            <span>Muat Ulang CP</span>
          </button>
          {mode !== "manual-json" && (
            <button
              type="button"
              disabled={isLoading}
              onClick={jalankanAnalisis}
              className="inline-flex items-center gap-1.5 rounded-xl bg-amber-600 px-4 py-2 text-xs font-semibold text-white hover:bg-amber-700 disabled:opacity-60"
            >
              {isLoading ? (
                <Loader2 className="h-4 w-4 animate-spin" />
              ) : (
                <Sparkles className="h-4 w-4" />
              )}
              <span>{isLoading ? "Sedang Menganalisis..." : "Jalankan Analisis AI"}</span>
            </button>
          )}
        </div>
      </div>

      {showKey && (
        <div className="rounded-xl border border-amber-200 bg-amber-50 p-3 space-y-2">
          <label className="block text-xs font-bold text-amber-900">
            Gemini API Key (opsional untuk mode API Key)
          </label>
          <div className="flex flex-wrap gap-2">
            <input
              type="password"
              value={apiKeyInput}
              onChange={(e) => setApiKeyInput(e.target.value)}
              placeholder="AIzaSy..."
              className="flex-1 min-w-[220px] rounded-lg border border-amber-300 bg-white px-3 py-1.5 text-xs focus:border-amber-500 focus:outline-none"
            />
            <button
              type="button"
              onClick={simpanApiKeySaja}
              className="rounded-lg bg-amber-700 px-3 py-1.5 text-xs font-semibold text-white hover:bg-amber-800"
            >
              Simpan Key
            </button>
          </div>
        </div>
      )}

      <div className="space-y-1.5">
        <label className="block text-xs font-bold text-slate-700">
          1. Teks Capaian Pembelajaran (CP) Sumber
        </label>
        <textarea
          rows={4}
          value={cpText}
          onChange={(e) => setCpText(e.target.value)}
          placeholder="Tempel teks CP lengkap di sini..."
          className="w-full rounded-xl border border-slate-200 bg-slate-50 px-3 py-2.5 text-xs text-slate-800 focus:border-indigo-500 focus:bg-white focus:outline-none"
        />
      </div>

      {mode === "manual-json" && (
        <div className="grid grid-cols-1 gap-4 lg:grid-cols-2">
          <div className="rounded-xl border border-indigo-200 bg-indigo-50/50 p-3.5 space-y-2">
            <div className="flex items-center justify-between gap-2">
              <span className="text-xs font-bold text-indigo-950">
                2. Salin Prompt Master ke Gemini / ChatGPT
              </span>
              <button
                type="button"
                onClick={salinPrompt}
                className="inline-flex items-center gap-1 rounded-lg bg-indigo-600 px-3 py-1.5 text-xs font-semibold text-white hover:bg-indigo-700"
              >
                {copiedPrompt ? (
                  <Check className="h-3.5 w-3.5" />
                ) : (
                  <Copy className="h-3.5 w-3.5" />
                )}
                <span>{copiedPrompt ? "Tersalin" : "Salin Prompt"}</span>
              </button>
            </div>
            <textarea
              rows={8}
              readOnly
              value={promptMaster}
              className="w-full rounded-lg border border-indigo-200 bg-white px-3 py-2 font-mono text-[11px] text-slate-700 focus:outline-none"
            />
          </div>

          <div className="rounded-xl border border-emerald-200 bg-emerald-50/50 p-3.5 space-y-2">
            <div className="flex flex-wrap items-center justify-between gap-2">
              <span className="inline-flex items-center gap-1.5 text-xs font-bold text-emerald-950">
                <FileJson className="h-4 w-4" />
                <span>3. Tempel Hasil JSON &amp; Render Semua Menu</span>
              </span>
              <div className="flex items-center gap-1.5">
                <button
                  type="button"
                  onClick={bersihkanKotakJson}
                  className="inline-flex items-center gap-1 rounded-lg border border-emerald-300 bg-white px-2.5 py-1.5 text-xs font-semibold text-emerald-800 hover:bg-emerald-100"
                >
                  <Wand2 className="h-3.5 w-3.5" />
                  <span>Bersihkan JSON</span>
                </button>
                <button
                  type="button"
                  onClick={renderDariJsonTempelan}
                  className="inline-flex items-center gap-1 rounded-lg bg-emerald-600 px-3 py-1.5 text-xs font-semibold text-white hover:bg-emerald-700"
                >
                  <Upload className="h-3.5 w-3.5" />
                  <span>Render JSON</span>
                </button>
              </div>
            </div>
            <textarea
              rows={8}
              value={jsonInput}
              onChange={(e) => setJsonInput(e.target.value)}
              placeholder='Tempel output JSON dari Gemini atau ChatGPT di sini, contoh: [{"elemen":"...","konten":[...],"kompetensi":[...],"tpPoints":[{"kode":"11.1.1","teks":"Peserta didik mampu ..."}]}]'
              className="w-full rounded-lg border border-emerald-200 bg-white px-3 py-2 font-mono text-[11px] text-slate-800 focus:border-emerald-500 focus:outline-none"
            />
          </div>
        </div>
      )}

      {ringkasanRender && (
        <div className="rounded-xl border border-indigo-200 bg-indigo-50 px-4 py-2.5 text-xs font-semibold text-indigo-900">
          Status Render: {ringkasanRender}
        </div>
      )}

      {statusMsg && (
        <div className="flex items-center gap-2 rounded-xl border border-emerald-200 bg-emerald-50 px-4 py-2.5 text-xs font-semibold text-emerald-800">
          <CheckCircle2 className="h-4 w-4" />
          <span>{statusMsg}</span>
        </div>
      )}

      {warnMsg && (
        <div className="flex items-center gap-2 rounded-xl border border-amber-200 bg-amber-50 px-4 py-2.5 text-xs font-semibold text-amber-800">
          <AlertTriangle className="h-4 w-4" />
          <span>{warnMsg}</span>
        </div>
      )}
    </div>
  );
}