"use client";

import { useState, useEffect, useCallback } from "react";
import {
  Save,
  Plus,
  Trash2,
  CheckCircle2,
  Copy,
  Check,
  RotateCcw,
  Sparkles,
} from "lucide-react";
import { buatCpHash, buatSumberHash, siarkanCpBerubah } from "../lib/cpTpSync";
import { siarkanSync } from "../lib/ajarproStore";

interface MateriCpItem {
  id: string;
  materi: string;
  semester: "1" | "2";
  keterangan?: string;
}

interface IdentitasAwal {
  jenjang?: string;
  mataPelajaran?: string;
  faseKelas?: string;
  semester?: string;
  tahunPelajaran?: string;
}

interface KurikulumPayload {
  jenisKurikulum?: string;
  jenjang?: string;
  mataPelajaran?: string;
  kelas?: string;
  fase?: string;
  semester?: string;
  tahunAjaran?: string;
  cp?: string;
  capaianPembelajaran?: string;
  cpHash?: string;
  sumberHash?: string;
  generationId?: string;
  materiList?: MateriCpItem[];
  catatanCp?: string;
}

interface BarisMateriAlokasi {
  id: string;
  jenjang?: string;
  materi: string;
  semester: string;
  jp: number;
}

const STORAGE_IDENTITAS = "ajarpro_identitas";
const STORAGE_KURIKULUM = "ajarpro_kurikulum";
const STORAGE_ALOKASI_DOCX = "ajarpro_alokasi_waktu_docx";
const STORAGE_ACTIVE_CP_HASH = "ajarpro_active_cp_hash_v1";
const EVENT_KURIKULUM = "ajarpro:kurikulum-updated";
const EVENT_MINGGU_EFEKTIF = "ajarpro:minggu-efektif-updated";

const OPSI_JENIS_KURIKULUM = [
  "Kurikulum Merdeka",
  "Kurikulum Merdeka (Deep Learning)",
  "Kurikulum Kemenag (KMA / KBC)",
  "Kurikulum 2013 (K-13)",
  "Kurikulum Darurat / Khusus",
] as const;

const DAFTAR_JENJANG = [
  "PAUD",
  "TK/RA",
  "SD/MI",
  "SMP/MTs",
  "SMA/MA",
  "SMK/MAK",
] as const;

const OPSI_MAPEL_PER_JENJANG: Record<string, string[]> = {
  PAUD: [
    "Nilai Agama dan Budi Pekerti",
    "Jati Diri",
    "Dasar-Dasar Literasi, Matematika, Sains, Teknologi, Rekayasa, dan Seni",
  ],
  "TK/RA": [
    "Nilai Agama dan Budi Pekerti",
    "Jati Diri",
    "Dasar-Dasar Literasi, Matematika, Sains, Teknologi, Rekayasa, dan Seni",
  ],
  "SD/MI": [
    "Pendidikan Agama dan Budi Pekerti",
    "Pendidikan Pancasila",
    "Bahasa Indonesia",
    "Matematika",
    "IPAS",
    "Bahasa Inggris",
    "Seni Budaya",
    "PJOK",
  ],
  "SMP/MTs": [
    "Pendidikan Agama dan Budi Pekerti",
    "Pendidikan Pancasila",
    "Bahasa Indonesia",
    "Matematika",
    "IPA",
    "IPS",
    "Bahasa Inggris",
    "Seni Budaya",
    "PJOK",
    "Informatika",
  ],
  "SMA/MA": [
    "Pendidikan Agama dan Budi Pekerti",
    "Pendidikan Pancasila",
    "Bahasa Indonesia",
    "Matematika",
    "Fisika",
    "Kimia",
    "Biologi",
    "Ekonomi",
    "Sosiologi",
    "Geografi",
    "Sejarah",
    "Bahasa Inggris",
    "Seni Budaya",
    "PJOK",
    "Informatika",
  ],
  "SMK/MAK": [
    "Pendidikan Agama dan Budi Pekerti",
    "Pendidikan Pancasila",
    "Bahasa Indonesia",
    "Matematika",
    "Bahasa Inggris",
    "Projek IPAS",
    "Informatika",
    "Seni Budaya",
    "PJOK",
    "Dasar-Dasar Kejuruan",
  ],
};

const OPSI_FASE_PER_JENJANG: Record<string, string[]> = {
  PAUD: ["Fase Fondasi"],
  "TK/RA": ["Fase Fondasi"],
  "SD/MI": ["Fase A", "Fase B", "Fase C"],
  "SMP/MTs": ["Fase D"],
  "SMA/MA": ["Fase E", "Fase F"],
  "SMK/MAK": ["Fase E", "Fase F"],
};

const OPSI_KELAS_PER_JENJANG: Record<string, string[]> = {
  PAUD: ["Kelompok Bermain (KB)", "Usia 2-4 Tahun", "Usia 4-5 Tahun"],
  "TK/RA": ["TK A", "TK B"],
  "SD/MI": ["I", "II", "III", "IV", "V", "VI"],
  "SMP/MTs": ["VII", "VIII", "IX"],
  "SMA/MA": ["X", "XI", "XII"],
  "SMK/MAK": ["X", "XI", "XII", "XIII"],
};

const OPSI_SEMESTER = ["Ganjil (1)", "Genap (2)"] as const;

const OPSI_TAHUN_PELAJARAN = [
  "2024/2025",
  "2025/2026",
  "2026/2027",
  "2027/2028",
  "2028/2029",
] as const;

function buatIdMateri(): string {
  return `mat-${Date.now()}-${Math.random().toString(36).slice(2, 7)}`;
}

function normalisasiJenjang(raw?: string): string {
  const val = String(raw || "").trim().toUpperCase();
  if (val.includes("PAUD")) return "PAUD";
  if (val.includes("TK") || val.includes("RA")) return "TK/RA";
  if (val.includes("SD") || val.includes("MI")) return "SD/MI";
  if (val.includes("SMP") || val.includes("MTS")) return "SMP/MTs";
  if (val.includes("SMK") || val.includes("MAK")) return "SMK/MAK";
  return "SMA/MA";
}

function normalisasiSemester(raw?: string): "Ganjil (1)" | "Genap (2)" {
  const semLower = String(raw || "").toLowerCase();
  if (semLower.includes("genap") || semLower === "2") return "Genap (2)";
  return "Ganjil (1)";
}

function normalisasiJenisKurikulum(raw?: string): string {
  if (!raw) return "Kurikulum Merdeka";
  const match = OPSI_JENIS_KURIKULUM.find(
    (item) => item.toLowerCase() === raw.trim().toLowerCase()
  );
  return match ?? "Kurikulum Merdeka";
}

export default function Kurikulum() {
  const [jenisKurikulum, setJenisKurikulum] = useState<string>("Kurikulum Merdeka");
  const [jenjang, setJenjang] = useState<string>("SMA/MA");
  const [mataPelajaran, setMataPelajaran] = useState<string>("Fisika");
  const [mapelCustom, setMapelCustom] = useState<string>("");
  const [fase, setFase] = useState<string>("Fase E");
  const [kelas, setKelas] = useState<string>("X");
  const [semester, setSemester] = useState<"Ganjil (1)" | "Genap (2)">("Ganjil (1)");
  const [tahunAjaran, setTahunAjaran] = useState<string>("2026/2027");

  const [cp, setCp] = useState<string>("");
  const [catatanCp, setCatatanCp] = useState<string>("");
  const [materiList, setMateriList] = useState<MateriCpItem[]>([
    { id: "mat-1", materi: "", semester: "1", keterangan: "" },
  ]);

  const [pesan, setPesan] = useState<string>("");
  const [copied, setCopied] = useState<boolean>(false);

  const daftarMapelTersedia =
    OPSI_MAPEL_PER_JENJANG[jenjang] ?? OPSI_MAPEL_PER_JENJANG["SMA/MA"];
  const daftarFaseTersedia = OPSI_FASE_PER_JENJANG[jenjang] ?? ["Fase E", "Fase F"];
  const daftarKelasTersedia = OPSI_KELAS_PER_JENJANG[jenjang] ?? ["X", "XI", "XII"];

  const nilaiMapelFinal =
    mataPelajaran === "__CUSTOM__" ? mapelCustom.trim() : mataPelajaran;

  const terapkanMapel = (rawMapel: string, jenjangTarget: string) => {
    const clean = String(rawMapel || "").trim();
    if (!clean) return;
    const opsi =
      OPSI_MAPEL_PER_JENJANG[jenjangTarget] ?? OPSI_MAPEL_PER_JENJANG["SMA/MA"];
    const match = opsi.find((m) => m.toLowerCase() === clean.toLowerCase());
    if (match) {
      setMataPelajaran(match);
      setMapelCustom("");
    } else {
      setMataPelajaran("__CUSTOM__");
      setMapelCustom(clean);
    }
  };

  const handleUbahJenjang = (jenjangBaru: string) => {
    setJenjang(jenjangBaru);

    const opsiMapel = OPSI_MAPEL_PER_JENJANG[jenjangBaru] ?? [];
    if (
      mataPelajaran !== "__CUSTOM__" &&
      opsiMapel.length > 0 &&
      !opsiMapel.includes(mataPelajaran)
    ) {
      setMataPelajaran(opsiMapel[0]);
    }

    const faseValid = OPSI_FASE_PER_JENJANG[jenjangBaru] ?? [];
    if (faseValid.length > 0 && !faseValid.includes(fase)) {
      setFase(faseValid[0]);
    }

    const kelasValid = OPSI_KELAS_PER_JENJANG[jenjangBaru] ?? [];
    if (kelasValid.length > 0 && !kelasValid.includes(kelas)) {
      setKelas(kelasValid[0]);
    }
  };

  const muatAwal = useCallback(() => {
    try {
      let jenjangAwal = "SMA/MA";

      const rawId = localStorage.getItem(STORAGE_IDENTITAS);
      if (rawId) {
        const id = JSON.parse(rawId) as IdentitasAwal;
        if (id.jenjang) {
          jenjangAwal = normalisasiJenjang(id.jenjang);
          setJenjang(jenjangAwal);
        }
        if (id.mataPelajaran) {
          terapkanMapel(id.mataPelajaran, jenjangAwal);
        }
        if (
          id.tahunPelajaran &&
          OPSI_TAHUN_PELAJARAN.includes(
            id.tahunPelajaran as (typeof OPSI_TAHUN_PELAJARAN)[number]
          )
        ) {
          setTahunAjaran(id.tahunPelajaran);
        }
        if (id.semester) {
          setSemester(normalisasiSemester(id.semester));
        }
        if (id.faseKelas) {
          const parts = id.faseKelas.split("/").map((s) => s.trim());
          if (parts[0]) setKelas(parts[0]);
          if (parts[1]) setFase(parts[1]);
        }
      }

      const rawKur = localStorage.getItem(STORAGE_KURIKULUM);
      if (rawKur) {
        const kur = JSON.parse(rawKur) as KurikulumPayload;
        if (typeof kur.jenisKurikulum === "string" && kur.jenisKurikulum) {
          setJenisKurikulum(normalisasiJenisKurikulum(kur.jenisKurikulum));
        }

        const jKur = kur.jenjang ? normalisasiJenjang(kur.jenjang) : jenjangAwal;
        setJenjang(jKur);

        if (typeof kur.mataPelajaran === "string" && kur.mataPelajaran) {
          terapkanMapel(kur.mataPelajaran, jKur);
        }

        const faseValid = OPSI_FASE_PER_JENJANG[jKur] ?? [];
        if (typeof kur.fase === "string" && faseValid.includes(kur.fase)) {
          setFase(kur.fase);
        } else if (faseValid.length > 0) {
          setFase(faseValid[0]);
        }

        const kelasValid = OPSI_KELAS_PER_JENJANG[jKur] ?? [];
        if (typeof kur.kelas === "string" && kelasValid.includes(kur.kelas)) {
          setKelas(kur.kelas);
        } else if (kelasValid.length > 0) {
          setKelas(kelasValid[0]);
        }

        if (typeof kur.semester === "string" && kur.semester) {
          setSemester(normalisasiSemester(kur.semester));
        }
        if (typeof kur.tahunAjaran === "string" && kur.tahunAjaran) {
          setTahunAjaran(kur.tahunAjaran);
        }
        const cpTersimpan = kur.capaianPembelajaran ?? kur.cp;
        if (typeof cpTersimpan === "string") setCp(cpTersimpan);
        if (typeof kur.catatanCp === "string") setCatatanCp(kur.catatanCp);
        if (Array.isArray(kur.materiList) && kur.materiList.length > 0) {
          setMateriList(
            kur.materiList.map((m, idx) => ({
              id: m.id || `mat-${idx + 1}`,
              materi: m.materi ?? "",
              semester: m.semester === "2" ? "2" : "1",
              keterangan: m.keterangan ?? "",
            }))
          );
        }
      }
    } catch {
      // Abaikan error baca localStorage
    }
  }, []);

  useEffect(() => {
    muatAwal();
  }, [muatAwal]);

  const tambahMateri = () => {
    setMateriList((prev) => [
      ...prev,
      {
        id: buatIdMateri(),
        materi: "",
        semester: semester === "Genap (2)" ? "2" : "1",
        keterangan: "",
      },
    ]);
  };

  const hapusMateri = (id: string) => {
    setMateriList((prev) => {
      if (prev.length <= 1) {
        return [{ id: prev[0]?.id || "mat-1", materi: "", semester: "1", keterangan: "" }];
      }
      return prev.filter((item) => item.id !== id);
    });
  };

  const ubahMateri = (id: string, field: keyof MateriCpItem, value: string) => {
    setMateriList((prev) =>
      prev.map((item) => (item.id === id ? { ...item, [field]: value } : item))
    );
  };

  const sinkronKeMingguEfektif = (
    daftarBersih: MateriCpItem[],
    jenjangAktif: string
  ): { totalJp: number; jpPerMinggu: number; menitPerJp: number } => {
    let totalJp = 0;
    let jpPerMinggu = 4;
    let menitPerJp = 45;
    try {
      const rawAlokasi = localStorage.getItem(STORAGE_ALOKASI_DOCX);
      const existingAlokasi = rawAlokasi
        ? (JSON.parse(rawAlokasi) as Record<string, unknown>)
        : {};

      jpPerMinggu = Math.max(1, Number(existingAlokasi.jpPerMinggu) || 4);
      menitPerJp = Math.max(25, Number(existingAlokasi.menitPerJp) || 45);

      const lamaMateri = Array.isArray(existingAlokasi.materiRows)
        ? (existingAlokasi.materiRows as BarisMateriAlokasi[])
        : [];

      const mapJpLama = new Map<string, number>();
      lamaMateri.forEach((row) => {
        const key = row.materi.trim().toLowerCase();
        if (key && typeof row.jp === "number") {
          mapJpLama.set(key, row.jp);
        }
      });

      const nextMateriRows: BarisMateriAlokasi[] = daftarBersih.map((item, idx) => {
        const key = item.materi.trim().toLowerCase();
        const jpTersimpan = mapJpLama.get(key);
        const jp = typeof jpTersimpan === "number" ? jpTersimpan : 4;
        totalJp += jp;
        return {
          id: item.id || `m-${idx + 1}`,
          jenjang: jenjangAktif,
          materi: item.materi.trim(),
          semester: item.semester,
          jp,
        };
      });

      const payloadAlokasi = {
        ...existingAlokasi,
        materiRows: nextMateriRows,
        updatedAt: Date.now(),
      };

      localStorage.setItem(STORAGE_ALOKASI_DOCX, JSON.stringify(payloadAlokasi));
      window.dispatchEvent(
        new CustomEvent(EVENT_MINGGU_EFEKTIF, { detail: payloadAlokasi })
      );
    } catch {
      // Abaikan error sinkronisasi alokasi
    }
    return { totalJp, jpPerMinggu, menitPerJp };
  };

  const simpanCp = (triggerCascadeAi = false) => {
    const daftarBersih = materiList.filter((m) => m.materi.trim().length > 0);
    const cpBersih = cp.trim();

    let existingKur: Record<string, unknown> = {};
    try {
      const rawKur = localStorage.getItem(STORAGE_KURIKULUM);
      if (rawKur) existingKur = JSON.parse(rawKur) as Record<string, unknown>;
    } catch {
      existingKur = {};
    }

    const { totalJp, jpPerMinggu, menitPerJp } = sinkronKeMingguEfektif(
      daftarBersih,
      jenjang
    );

    const cpHash = buatCpHash({
      capaianPembelajaran: cpBersih,
      mataPelajaran: nilaiMapelFinal,
      fase,
      kelas,
      jenisKurikulum,
    });

    const sumberHash = buatSumberHash({
      capaianPembelajaran: cpBersih,
      mataPelajaran: nilaiMapelFinal,
      fase,
      kelas,
      jenisKurikulum,
      jpPerMinggu,
      menitPerJp,
      totalJp,
      materiRingkas: daftarBersih.map((m) => m.materi.trim()).join("|"),
    });

    const generationId = triggerCascadeAi
      ? `gen_${Date.now()}_${Math.random().toString(36).slice(2, 6)}`
      : String(existingKur.generationId || `gen_${Date.now()}`);

    const payload: KurikulumPayload & Record<string, unknown> = {
      ...existingKur,
      jenisKurikulum,
      jenjang,
      mataPelajaran: nilaiMapelFinal,
      kelas,
      fase,
      semester,
      tahunAjaran,
      cp: cpBersih,
      capaianPembelajaran: cpBersih,
      cpHash,
      sumberHash,
      generationId,
      catatanCp: catatanCp.trim(),
      materiList: daftarBersih.length > 0 ? daftarBersih : materiList,
      updatedAt: Date.now(),
    };

    localStorage.setItem(STORAGE_KURIKULUM, JSON.stringify(payload));
    localStorage.setItem(STORAGE_ACTIVE_CP_HASH, cpHash);
    window.dispatchEvent(new CustomEvent(EVENT_KURIKULUM, { detail: payload }));
    siarkanCpBerubah(cpHash);
    siarkanSync("kurikulum");

    setPesan(
      triggerCascadeAi
        ? `Cascade AI aktif: CP (${fase} · ${nilaiMapelFinal}) & ${daftarBersih.length} materi disiarkan ke TP, ATP, IKTP, Prota, Promes & Modul.`
        : `CP (${jenisKurikulum}) & ${daftarBersih.length} materi tersimpan & tersinkron.`
    );
    setTimeout(() => setPesan(""), 3500);
  };

  const salinCp = async () => {
    if (!cp.trim()) return;
    try {
      await navigator.clipboard.writeText(cp.trim());
      setCopied(true);
      setTimeout(() => setCopied(false), 2000);
    } catch {
      setPesan("Gagal menyalin CP.");
    }
  };

  const kosongkanForm = () => {
    setCp("");
    setCatatanCp("");
    setMateriList([{ id: buatIdMateri(), materi: "", semester: "1", keterangan: "" }]);
    setPesan("Form dikosongkan (klik Simpan CP untuk memperbarui penyimpanan).");
    setTimeout(() => setPesan(""), 2500);
  };

  return (
    <div className="space-y-6">
      <div className="rounded-2xl border border-slate-200 bg-white p-6 shadow-sm space-y-6">
        <div className="flex flex-wrap items-center justify-between gap-3 border-b border-slate-100 pb-4">
          <div>
            <h3 className="text-lg font-bold text-slate-800">Capaian Pembelajaran (CP)</h3>
            <p className="text-xs text-slate-500">
              Pilih jenis kurikulum resmi pemerintah, jenjang, mata pelajaran, fase, kelas, semester, dan tahun pelajaran, lalu input CP serta materi.
            </p>
          </div>

          <div className="flex flex-wrap items-center gap-2">
            {pesan && (
              <span className="inline-flex items-center gap-1.5 rounded-full bg-emerald-50 px-3 py-1.5 text-xs font-semibold text-emerald-700">
                <CheckCircle2 className="h-4 w-4 shrink-0" />
                {pesan}
              </span>
            )}
            <button
              type="button"
              onClick={salinCp}
              className="inline-flex items-center gap-1.5 rounded-xl border border-slate-200 px-3.5 py-2 text-xs font-semibold text-slate-700 hover:bg-slate-50"
            >
              {copied ? (
                <Check className="h-4 w-4 text-emerald-600" />
              ) : (
                <Copy className="h-4 w-4" />
              )}
              <span>{copied ? "Tersalin" : "Salin CP"}</span>
            </button>
            <button
              type="button"
              onClick={kosongkanForm}
              className="inline-flex items-center gap-1.5 rounded-xl border border-slate-200 px-3.5 py-2 text-xs font-semibold text-slate-700 hover:bg-slate-50"
            >
              <RotateCcw className="h-4 w-4" />
              <span>Kosongkan</span>
            </button>
            <button
              type="button"
              onClick={() => simpanCp(true)}
              className="inline-flex items-center gap-1.5 rounded-xl bg-indigo-600 px-3.5 py-2 text-xs font-semibold text-white hover:bg-indigo-700"
            >
              <Sparkles className="h-4 w-4" />
              <span>Generate &amp; Sinkron Semua</span>
            </button>
            <button
              type="button"
              onClick={() => simpanCp(false)}
              className="inline-flex items-center gap-1.5 rounded-xl bg-emerald-600 px-4 py-2 text-xs font-semibold text-white hover:bg-emerald-700"
            >
              <Save className="h-4 w-4" />
              <span>Simpan &amp; Sinkron ke Minggu Efektif</span>
            </button>
          </div>
        </div>

        {/* Metadata Jenis Kurikulum, Jenjang, Mata Pelajaran, Fase, Kelas, Semester, Tahun Pelajaran */}
        <div className="grid grid-cols-1 gap-4 sm:grid-cols-2 lg:grid-cols-4">
          <div className="sm:col-span-2">
            <label
              htmlFor="cp-jenis-kurikulum"
              className="mb-1 block text-xs font-bold text-slate-700"
            >
              Jenis Kurikulum (Resmi Pemerintah)
            </label>
            <select
              id="cp-jenis-kurikulum"
              value={jenisKurikulum}
              onChange={(e) => setJenisKurikulum(e.target.value)}
              className="w-full rounded-xl border border-slate-200 bg-white px-3 py-2 text-sm focus:border-indigo-500 focus:outline-none"
            >
              {OPSI_JENIS_KURIKULUM.map((k) => (
                <option key={k} value={k}>
                  {k}
                </option>
              ))}
            </select>
          </div>

          <div>
            <label htmlFor="cp-jenjang" className="mb-1 block text-xs font-bold text-slate-700">
              Jenjang
            </label>
            <select
              id="cp-jenjang"
              value={jenjang}
              onChange={(e) => handleUbahJenjang(e.target.value)}
              className="w-full rounded-xl border border-slate-200 bg-white px-3 py-2 text-sm focus:border-indigo-500 focus:outline-none"
            >
              {DAFTAR_JENJANG.map((j) => (
                <option key={j} value={j}>
                  {j}
                </option>
              ))}
            </select>
          </div>

          <div>
            <label htmlFor="cp-tahun" className="mb-1 block text-xs font-bold text-slate-700">
              Tahun Pelajaran
            </label>
            <select
              id="cp-tahun"
              value={tahunAjaran}
              onChange={(e) => setTahunAjaran(e.target.value)}
              className="w-full rounded-xl border border-slate-200 bg-white px-3 py-2 text-sm focus:border-indigo-500 focus:outline-none"
            >
              {OPSI_TAHUN_PELAJARAN.map((tp) => (
                <option key={tp} value={tp}>
                  {tp}
                </option>
              ))}
            </select>
          </div>

          <div className="sm:col-span-2">
            <label htmlFor="cp-mapel" className="mb-1 block text-xs font-bold text-slate-700">
              Mata Pelajaran
            </label>
            <select
              id="cp-mapel"
              value={mataPelajaran}
              onChange={(e) => setMataPelajaran(e.target.value)}
              className="w-full rounded-xl border border-slate-200 bg-white px-3 py-2 text-sm focus:border-indigo-500 focus:outline-none"
            >
              {daftarMapelTersedia.map((m) => (
                <option key={m} value={m}>
                  {m}
                </option>
              ))}
              <option value="__CUSTOM__">Lainnya (Ketik Manual)</option>
            </select>
            {mataPelajaran === "__CUSTOM__" && (
              <input
                type="text"
                value={mapelCustom}
                onChange={(e) => setMapelCustom(e.target.value)}
                placeholder="Ketik nama mata pelajaran..."
                className="mt-2 w-full rounded-xl border border-slate-200 px-3 py-2 text-sm focus:border-indigo-500 focus:outline-none"
              />
            )}
          </div>

          <div>
            <label htmlFor="cp-fase" className="mb-1 block text-xs font-bold text-slate-700">
              Fase (Mengikuti Jenjang)
            </label>
            <select
              id="cp-fase"
              value={fase}
              onChange={(e) => setFase(e.target.value)}
              className="w-full rounded-xl border border-slate-200 bg-white px-3 py-2 text-sm focus:border-indigo-500 focus:outline-none"
            >
              {daftarFaseTersedia.map((f) => (
                <option key={f} value={f}>
                  {f}
                </option>
              ))}
            </select>
          </div>

          <div>
            <label htmlFor="cp-kelas" className="mb-1 block text-xs font-bold text-slate-700">
              Kelas
            </label>
            <select
              id="cp-kelas"
              value={kelas}
              onChange={(e) => setKelas(e.target.value)}
              className="w-full rounded-xl border border-slate-200 bg-white px-3 py-2 text-sm focus:border-indigo-500 focus:outline-none"
            >
              {daftarKelasTersedia.map((k) => (
                <option key={k} value={k}>
                  {k}
                </option>
              ))}
            </select>
          </div>

          <div className="sm:col-span-2 lg:col-span-4">
            <label htmlFor="cp-semester" className="mb-1 block text-xs font-bold text-slate-700">
              Semester
            </label>
            <select
              id="cp-semester"
              value={semester}
              onChange={(e) =>
                setSemester(e.target.value as "Ganjil (1)" | "Genap (2)")
              }
              className="w-full rounded-xl border border-slate-200 bg-white px-3 py-2 text-sm focus:border-indigo-500 focus:outline-none"
            >
              {OPSI_SEMESTER.map((s) => (
                <option key={s} value={s}>
                  {s}
                </option>
              ))}
            </select>
          </div>
        </div>

        {/* CP Resmi Pemerintah */}
        <div className="space-y-2">
          <label htmlFor="cp-resmi" className="block text-xs font-bold text-slate-700">
            Capaian Pembelajaran (CP) Resmi dari Pemerintah
          </label>
          <textarea
            id="cp-resmi"
            rows={8}
            value={cp}
            onChange={(e) => setCp(e.target.value)}
            placeholder="Tempel atau ketik bunyi CP resmi sesuai jenis kurikulum, jenjang, fase, dan mata pelajaran..."
            className="w-full rounded-xl border border-slate-200 p-3.5 text-sm leading-relaxed focus:border-indigo-500 focus:outline-none"
          />
        </div>

        {/* Kolom Materi Dinamis (Tambah / Hapus) */}
        <div className="space-y-3 border-t border-slate-100 pt-5">
          <div className="flex flex-wrap items-center justify-between gap-2">
            <div>
              <h4 className="text-sm font-bold text-slate-800">
                Daftar Materi (Tersambung ke Minggu Efektif)
              </h4>
              <p className="text-xs text-slate-500">
                Tambah atau hapus baris materi di sini. Pengaturan jumlah JP dilakukan di menu Minggu Efektif.
              </p>
            </div>
            <button
              type="button"
              onClick={tambahMateri}
              className="inline-flex items-center gap-1.5 rounded-xl bg-indigo-600 px-3.5 py-2 text-xs font-semibold text-white hover:bg-indigo-700"
            >
              <Plus className="h-4 w-4" />
              <span>Tambah Materi</span>
            </button>
          </div>

          <div className="space-y-2.5">
            {materiList.map((item, index) => (
              <div
                key={item.id}
                className="grid grid-cols-1 gap-2.5 rounded-xl border border-slate-200 bg-slate-50/60 p-3 md:grid-cols-12 md:items-center"
              >
                <div className="text-xs font-bold text-slate-500 md:col-span-1">
                  #{index + 1}
                </div>

                <div className="md:col-span-5">
                  <input
                    type="text"
                    value={item.materi}
                    onChange={(e) => ubahMateri(item.id, "materi", e.target.value)}
                    placeholder="Nama materi / topik pembelajaran"
                    className="w-full rounded-lg border border-slate-200 bg-white px-3 py-2 text-sm focus:border-indigo-500 focus:outline-none"
                  />
                </div>

                <div className="md:col-span-2">
                  <select
                    value={item.semester}
                    onChange={(e) =>
                      ubahMateri(item.id, "semester", e.target.value as "1" | "2")
                    }
                    className="w-full rounded-lg border border-slate-200 bg-white px-2.5 py-2 text-sm focus:border-indigo-500 focus:outline-none"
                  >
                    <option value="1">Ganjil (1)</option>
                    <option value="2">Genap (2)</option>
                  </select>
                </div>

                <div className="md:col-span-3">
                  <input
                    type="text"
                    value={item.keterangan ?? ""}
                    onChange={(e) => ubahMateri(item.id, "keterangan", e.target.value)}
                    placeholder="Catatan / elemen (opsional)"
                    className="w-full rounded-lg border border-slate-200 bg-white px-3 py-2 text-sm focus:border-indigo-500 focus:outline-none"
                  />
                </div>

                <div className="flex justify-end md:col-span-1">
                  <button
                    type="button"
                    onClick={() => hapusMateri(item.id)}
                    title="Hapus materi"
                    className="inline-flex items-center justify-center rounded-lg border border-rose-200 bg-white p-2 text-rose-600 hover:bg-rose-50"
                  >
                    <Trash2 className="h-4 w-4" />
                  </button>
                </div>
              </div>
            ))}
          </div>
        </div>

        {/* Catatan Opsional */}
        <div className="space-y-1.5">
          <label htmlFor="cp-sumber" className="block text-xs font-bold text-slate-700">
            Catatan / Sumber Regulasi (Opsional)
          </label>
          <input
            id="cp-sumber"
            type="text"
            value={catatanCp}
            onChange={(e) => setCatatanCp(e.target.value)}
            placeholder="Contoh: BSKAP Kemendikdasmen / KMA Kemenag"
            className="w-full rounded-xl border border-slate-200 px-3.5 py-2 text-sm focus:border-indigo-500 focus:outline-none"
          />
        </div>
      </div>
    </div>
  );
}