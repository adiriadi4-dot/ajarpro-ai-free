"use client";

import { useState, useEffect, useRef, useCallback } from "react";
import {
  Save,
  RotateCcw,
  CheckCircle2,
  Building2,
  Upload,
  Trash2,
} from "lucide-react";
import { ACCOUNT_CHANGED_EVENT, scopedKey } from "../lib/accountScope";

export interface IdentitasSekolahData {
  logoSekolah: string;
  yayasan: string;
  namaSekolah: string;
  npsn: string;
  jenjang: "PAUD" | "TK/RA" | "SD/MI" | "SMP/MTs" | "SMA/MA" | "SMK/MAK";
  statusSekolah: "Negeri" | "Swasta";
  alamatSekolah: string;
  kecamatan: string;
  kabupatenKota: string;
  provinsi: string;
  kodePos: string;
  telepon: string;
  email: string;
  website: string;
  namaKepalaSekolah: string;
  nipKepalaSekolah: string;
  namaGuru: string;
  nipGuru: string;
  kotaTanggal: string;
}

const DEFAULT_IDENTITAS: IdentitasSekolahData = {
  logoSekolah: "",
  yayasan: "",
  namaSekolah: "SMA Islam Plus Musthofa Kamal",
  npsn: "70014086",
  jenjang: "SMA/MA",
  statusSekolah: "Swasta",
  alamatSekolah: "Jalan Montong Gading-Perian",
  kecamatan: "Montong Gading",
  kabupatenKota: "Lombok Timur",
  provinsi: "Nusa Tenggara Barat",
  kodePos: "83654",
  telepon: "",
  email: "",
  website: "",
  namaKepalaSekolah: "M. Irwan, S.Pd., M.Pd., Gr",
  nipKepalaSekolah: "",
  namaGuru: "M. Riadi, S.Pd., Gr",
  nipGuru: "",
  kotaTanggal: "Montong Baik, 13 Juli 2026",
};

const STORAGE_KEY_IDENTITAS = "ajarpro_identitas";
const SYNC_EVENT_IDENTITAS = "ajarpro:identitas-updated";

function teksAman(val: unknown, fallback = ""): string {
  if (typeof val === "string") return val;
  if (typeof val === "number") return String(val);
  return fallback;
}

function normalisasiData(
  raw: (Partial<IdentitasSekolahData> & {
    namaYayasan?: unknown;
    yayasanSekolah?: unknown;
  }) | null | undefined
): IdentitasSekolahData {
  const src = raw && typeof raw === "object" ? raw : {};

  const jenjangValid: IdentitasSekolahData["jenjang"][] = [
    "PAUD",
    "TK/RA",
    "SD/MI",
    "SMP/MTs",
    "SMA/MA",
    "SMK/MAK",
  ];
  const jenjang = jenjangValid.includes(
    src.jenjang as IdentitasSekolahData["jenjang"]
  )
    ? (src.jenjang as IdentitasSekolahData["jenjang"])
    : DEFAULT_IDENTITAS.jenjang;

  const statusSekolah: IdentitasSekolahData["statusSekolah"] =
    src.statusSekolah === "Negeri" ? "Negeri" : "Swasta";

  const yayasanNilai = teksAman(
    src.yayasan ?? src.namaYayasan ?? src.yayasanSekolah,
    DEFAULT_IDENTITAS.yayasan
  );

  return {
    logoSekolah: teksAman(src.logoSekolah, ""),
    yayasan: yayasanNilai,
    namaSekolah: teksAman(src.namaSekolah, DEFAULT_IDENTITAS.namaSekolah),
    npsn: teksAman(src.npsn, ""),
    jenjang,
    statusSekolah,
    alamatSekolah: teksAman(src.alamatSekolah, ""),
    kecamatan: teksAman(src.kecamatan, ""),
    kabupatenKota: teksAman(src.kabupatenKota, ""),
    provinsi: teksAman(src.provinsi, ""),
    kodePos: teksAman(src.kodePos, ""),
    telepon: teksAman(src.telepon, ""),
    email: teksAman(src.email, ""),
    website: teksAman(src.website, ""),
    namaKepalaSekolah: teksAman(
      src.namaKepalaSekolah,
      DEFAULT_IDENTITAS.namaKepalaSekolah
    ),
    nipKepalaSekolah: teksAman(src.nipKepalaSekolah, ""),
    namaGuru: teksAman(src.namaGuru, DEFAULT_IDENTITAS.namaGuru),
    nipGuru: teksAman(src.nipGuru, ""),
    kotaTanggal: teksAman(src.kotaTanggal, DEFAULT_IDENTITAS.kotaTanggal),
  };
}

export default function IdentitasSekolah() {
  const [form, setForm] = useState<IdentitasSekolahData>(DEFAULT_IDENTITAS);
  const [pesan, setPesan] = useState<string>("");
  const fileInputRef = useRef<HTMLInputElement | null>(null);

  const muatIdentitasAkun = useCallback(() => {
    try {
      const key = scopedKey(STORAGE_KEY_IDENTITAS);
      const raw = localStorage.getItem(key);
      if (!raw) {
        setForm({ ...DEFAULT_IDENTITAS });
        if (fileInputRef.current) fileInputRef.current.value = "";
        return;
      }
      const parsed = JSON.parse(raw) as Partial<IdentitasSekolahData> & {
        namaYayasan?: unknown;
        yayasanSekolah?: unknown;
      };
      setForm(normalisasiData(parsed));
    } catch {
      setForm({ ...DEFAULT_IDENTITAS });
    }
  }, []);

  useEffect(() => {
    muatIdentitasAkun();
    const onSync = () => muatIdentitasAkun();
    window.addEventListener("storage", onSync);
    window.addEventListener("ajarpro:sync", onSync);
    window.addEventListener(ACCOUNT_CHANGED_EVENT, onSync);
    return () => {
      window.removeEventListener("storage", onSync);
      window.removeEventListener("ajarpro:sync", onSync);
      window.removeEventListener(ACCOUNT_CHANGED_EVENT, onSync);
    };
  }, [muatIdentitasAkun]);

  const setField = <K extends keyof IdentitasSekolahData>(
    key: K,
    value: IdentitasSekolahData[K]
  ) => {
    setForm((prev) => ({ ...prev, [key]: value }));
  };

  const handleUploadLogo = (e: React.ChangeEvent<HTMLInputElement>) => {
    const file = e.target.files?.[0];
    if (!file) return;

    if (!file.type.startsWith("image/")) {
      setPesan("Pilih file gambar (PNG, JPG, WebP, atau SVG).");
      setTimeout(() => setPesan(""), 2500);
      return;
    }

    if (file.size > 1.5 * 1024 * 1024) {
      setPesan("Ukuran logo maksimal 1,5 MB agar penyimpanan stabil.");
      setTimeout(() => setPesan(""), 2500);
      return;
    }

    const reader = new FileReader();
    reader.onload = () => {
      if (typeof reader.result === "string") {
        setField("logoSekolah", reader.result);
        setPesan("Logo siap disimpan. Klik Simpan Identitas.");
        setTimeout(() => setPesan(""), 2500);
      }
    };
    reader.readAsDataURL(file);
  };

  const hapusLogo = () => {
    setField("logoSekolah", "");
    if (fileInputRef.current) fileInputRef.current.value = "";
  };

  const simpanIdentitas = () => {
    const key = scopedKey(STORAGE_KEY_IDENTITAS);
    let existing: Record<string, unknown> = {};
    try {
      const raw = localStorage.getItem(key);
      if (raw) existing = JSON.parse(raw) as Record<string, unknown>;
    } catch {
      existing = {};
    }

    const bersih = normalisasiData(form);
    const payload = { ...existing, ...bersih, updatedAt: Date.now() };
    setForm(bersih);
    localStorage.setItem(key, JSON.stringify(payload));
    window.dispatchEvent(
      new CustomEvent(SYNC_EVENT_IDENTITAS, { detail: payload })
    );
    window.dispatchEvent(new Event("ajarpro:sync"));
    setPesan("Identitas sekolah, yayasan, dan logo tersimpan.");
    setTimeout(() => setPesan(""), 2500);
  };

  const resetIdentitas = () => {
    const key = scopedKey(STORAGE_KEY_IDENTITAS);
    setForm({ ...DEFAULT_IDENTITAS });
    if (fileInputRef.current) fileInputRef.current.value = "";
    localStorage.setItem(key, JSON.stringify(DEFAULT_IDENTITAS));
    window.dispatchEvent(
      new CustomEvent(SYNC_EVENT_IDENTITAS, { detail: DEFAULT_IDENTITAS })
    );
    window.dispatchEvent(new Event("ajarpro:sync"));
    setPesan("Identitas dikembalikan ke bawaan.");
    setTimeout(() => setPesan(""), 2500);
  };

  return (
    <div className="space-y-6">
      <div className="rounded-2xl border border-slate-200 bg-white p-6 shadow-sm space-y-6">
        <div className="flex flex-wrap items-center justify-between gap-3 border-b border-slate-100 pb-4">
          <div className="flex items-center gap-3">
            <div className="flex h-10 w-10 items-center justify-center rounded-xl bg-indigo-50 text-indigo-700">
              <Building2 className="h-5 w-5" />
            </div>
            <div>
              <h3 className="text-lg font-bold text-slate-800">
                Identitas Sekolah
              </h3>
              <p className="text-xs text-slate-500">
                Data yayasan, profil satuan pendidikan, logo sekolah, kepala
                sekolah, dan guru.
              </p>
            </div>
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
              onClick={resetIdentitas}
              className="inline-flex items-center gap-1.5 rounded-xl border border-slate-200 px-3.5 py-2 text-xs font-semibold text-slate-700 hover:bg-slate-50"
            >
              <RotateCcw className="h-4 w-4" />
              <span>Reset</span>
            </button>
            <button
              type="button"
              onClick={simpanIdentitas}
              className="inline-flex items-center gap-1.5 rounded-xl bg-emerald-600 px-4 py-2 text-xs font-semibold text-white hover:bg-emerald-700"
            >
              <Save className="h-4 w-4" />
              <span>Simpan Identitas</span>
            </button>
          </div>
        </div>

        {/* Upload Logo Sekolah */}
        <div className="flex flex-wrap items-center gap-5 rounded-xl border border-slate-200 bg-slate-50/70 p-4">
          <div className="flex h-24 w-24 shrink-0 items-center justify-center overflow-hidden rounded-xl border border-slate-200 bg-white">
            {form.logoSekolah ? (
              <img
                src={form.logoSekolah}
                alt="Logo Sekolah"
                className="h-full w-full object-contain p-1.5"
              />
            ) : (
              <span className="px-2 text-center text-[11px] font-medium text-slate-400">
                Belum ada logo
              </span>
            )}
          </div>

          <div className="space-y-2">
            <p className="text-xs font-bold text-slate-800">Logo Sekolah</p>
            <p className="text-xs text-slate-500">
              Format PNG, JPG, WebP, atau SVG (maks. 1,5 MB). Dipakai untuk kop
              dokumen dan arsip.
            </p>
            <div className="flex flex-wrap items-center gap-2">
              <input
                ref={fileInputRef}
                type="file"
                accept="image/*"
                onChange={handleUploadLogo}
                className="hidden"
                id="upload-logo-sekolah"
              />
              <label
                htmlFor="upload-logo-sekolah"
                className="inline-flex cursor-pointer items-center gap-1.5 rounded-xl bg-indigo-600 px-3.5 py-2 text-xs font-semibold text-white hover:bg-indigo-700"
              >
                <Upload className="h-4 w-4" />
                <span>Pilih Logo</span>
              </label>
              {form.logoSekolah && (
                <button
                  type="button"
                  onClick={hapusLogo}
                  className="inline-flex items-center gap-1.5 rounded-xl border border-rose-200 bg-white px-3 py-2 text-xs font-semibold text-rose-600 hover:bg-rose-50"
                >
                  <Trash2 className="h-4 w-4" />
                  <span>Hapus Logo</span>
                </button>
              )}
            </div>
          </div>
        </div>

        {/* Form Identitas Sekolah Lengkap */}
        <div className="grid grid-cols-1 gap-4 md:grid-cols-2 lg:grid-cols-3">
          <div className="md:col-span-2 lg:col-span-3">
            <label className="mb-1 block text-xs font-bold text-slate-700">
              Nama Yayasan / Penyelenggara
            </label>
            <input
              type="text"
              value={form.yayasan ?? ""}
              onChange={(e) => setField("yayasan", e.target.value)}
              placeholder="Contoh: Yayasan Pendidikan Islam Musthofa Kamal (opsional)"
              className="w-full rounded-xl border border-slate-200 px-3.5 py-2 text-sm focus:border-indigo-500 focus:outline-none"
            />
          </div>

          <div className="lg:col-span-2">
            <label className="mb-1 block text-xs font-bold text-slate-700">
              Nama Satuan Pendidikan
            </label>
            <input
              type="text"
              value={form.namaSekolah ?? ""}
              onChange={(e) => setField("namaSekolah", e.target.value)}
              className="w-full rounded-xl border border-slate-200 px-3.5 py-2 text-sm focus:border-indigo-500 focus:outline-none"
            />
          </div>

          <div>
            <label className="mb-1 block text-xs font-bold text-slate-700">
              NPSN
            </label>
            <input
              type="text"
              value={form.npsn ?? ""}
              onChange={(e) => setField("npsn", e.target.value)}
              placeholder="Contoh: 70014086"
              className="w-full rounded-xl border border-slate-200 px-3.5 py-2 text-sm focus:border-indigo-500 focus:outline-none"
            />
          </div>

          <div>
            <label className="mb-1 block text-xs font-bold text-slate-700">
              Jenjang
            </label>
            <select
              value={form.jenjang}
              onChange={(e) =>
                setField(
                  "jenjang",
                  e.target.value as IdentitasSekolahData["jenjang"]
                )
              }
              className="w-full rounded-xl border border-slate-200 bg-white px-3 py-2 text-sm focus:border-indigo-500 focus:outline-none"
            >
              <option value="PAUD">PAUD</option>
              <option value="TK/RA">TK/RA</option>
              <option value="SD/MI">SD/MI</option>
              <option value="SMP/MTs">SMP/MTs</option>
              <option value="SMA/MA">SMA/MA</option>
              <option value="SMK/MAK">SMK/MAK</option>
            </select>
          </div>

          <div>
            <label className="mb-1 block text-xs font-bold text-slate-700">
              Status Sekolah
            </label>
            <select
              value={form.statusSekolah}
              onChange={(e) =>
                setField(
                  "statusSekolah",
                  e.target.value as IdentitasSekolahData["statusSekolah"]
                )
              }
              className="w-full rounded-xl border border-slate-200 bg-white px-3 py-2 text-sm focus:border-indigo-500 focus:outline-none"
            >
              <option value="Swasta">Swasta</option>
              <option value="Negeri">Negeri</option>
            </select>
          </div>

          <div>
            <label className="mb-1 block text-xs font-bold text-slate-700">
              Kode Pos
            </label>
            <input
              type="text"
              value={form.kodePos ?? ""}
              onChange={(e) => setField("kodePos", e.target.value)}
              placeholder="Contoh: 83654"
              className="w-full rounded-xl border border-slate-200 px-3.5 py-2 text-sm focus:border-indigo-500 focus:outline-none"
            />
          </div>

          <div className="md:col-span-2 lg:col-span-3">
            <label className="mb-1 block text-xs font-bold text-slate-700">
              Alamat Sekolah
            </label>
            <input
              type="text"
              value={form.alamatSekolah ?? ""}
              onChange={(e) => setField("alamatSekolah", e.target.value)}
              placeholder="Jalan, dusun, desa/kelurahan"
              className="w-full rounded-xl border border-slate-200 px-3.5 py-2 text-sm focus:border-indigo-500 focus:outline-none"
            />
          </div>

          <div>
            <label className="mb-1 block text-xs font-bold text-slate-700">
              Kecamatan
            </label>
            <input
              type="text"
              value={form.kecamatan ?? ""}
              onChange={(e) => setField("kecamatan", e.target.value)}
              className="w-full rounded-xl border border-slate-200 px-3.5 py-2 text-sm focus:border-indigo-500 focus:outline-none"
            />
          </div>

          <div>
            <label className="mb-1 block text-xs font-bold text-slate-700">
              Kabupaten / Kota
            </label>
            <input
              type="text"
              value={form.kabupatenKota ?? ""}
              onChange={(e) => setField("kabupatenKota", e.target.value)}
              className="w-full rounded-xl border border-slate-200 px-3.5 py-2 text-sm focus:border-indigo-500 focus:outline-none"
            />
          </div>

          <div>
            <label className="mb-1 block text-xs font-bold text-slate-700">
              Provinsi
            </label>
            <input
              type="text"
              value={form.provinsi ?? ""}
              onChange={(e) => setField("provinsi", e.target.value)}
              className="w-full rounded-xl border border-slate-200 px-3.5 py-2 text-sm focus:border-indigo-500 focus:outline-none"
            />
          </div>

          <div>
            <label className="mb-1 block text-xs font-bold text-slate-700">
              Telepon Sekolah
            </label>
            <input
              type="text"
              value={form.telepon ?? ""}
              onChange={(e) => setField("telepon", e.target.value)}
              placeholder="Opsional"
              className="w-full rounded-xl border border-slate-200 px-3.5 py-2 text-sm focus:border-indigo-500 focus:outline-none"
            />
          </div>

          <div>
            <label className="mb-1 block text-xs font-bold text-slate-700">
              Email Sekolah
            </label>
            <input
              type="email"
              value={form.email ?? ""}
              onChange={(e) => setField("email", e.target.value)}
              placeholder="Opsional"
              className="w-full rounded-xl border border-slate-200 px-3.5 py-2 text-sm focus:border-indigo-500 focus:outline-none"
            />
          </div>

          <div>
            <label className="mb-1 block text-xs font-bold text-slate-700">
              Website
            </label>
            <input
              type="text"
              value={form.website ?? ""}
              onChange={(e) => setField("website", e.target.value)}
              placeholder="Opsional"
              className="w-full rounded-xl border border-slate-200 px-3.5 py-2 text-sm focus:border-indigo-500 focus:outline-none"
            />
          </div>

          <div>
            <label className="mb-1 block text-xs font-bold text-slate-700">
              Nama Kepala Sekolah
            </label>
            <input
              type="text"
              value={form.namaKepalaSekolah ?? ""}
              onChange={(e) => setField("namaKepalaSekolah", e.target.value)}
              className="w-full rounded-xl border border-slate-200 px-3.5 py-2 text-sm focus:border-indigo-500 focus:outline-none"
            />
          </div>

          <div>
            <label className="mb-1 block text-xs font-bold text-slate-700">
              NIP / NUPTK Kepala Sekolah
            </label>
            <input
              type="text"
              value={form.nipKepalaSekolah ?? ""}
              onChange={(e) => setField("nipKepalaSekolah", e.target.value)}
              placeholder="Opsional"
              className="w-full rounded-xl border border-slate-200 px-3.5 py-2 text-sm focus:border-indigo-500 focus:outline-none"
            />
          </div>

          <div>
            <label className="mb-1 block text-xs font-bold text-slate-700">
              Kota, Tanggal Pengesahan
            </label>
            <input
              type="text"
              value={form.kotaTanggal ?? ""}
              onChange={(e) => setField("kotaTanggal", e.target.value)}
              className="w-full rounded-xl border border-slate-200 px-3.5 py-2 text-sm focus:border-indigo-500 focus:outline-none"
            />
          </div>

          <div>
            <label className="mb-1 block text-xs font-bold text-slate-700">
              Nama Guru
            </label>
            <input
              type="text"
              value={form.namaGuru ?? ""}
              onChange={(e) => setField("namaGuru", e.target.value)}
              className="w-full rounded-xl border border-slate-200 px-3.5 py-2 text-sm focus:border-indigo-500 focus:outline-none"
            />
          </div>

          <div className="lg:col-span-2">
            <label className="mb-1 block text-xs font-bold text-slate-700">
              NIP / NUPTK Guru
            </label>
            <input
              type="text"
              value={form.nipGuru ?? ""}
              onChange={(e) => setField("nipGuru", e.target.value)}
              placeholder="Opsional"
              className="w-full rounded-xl border border-slate-200 px-3.5 py-2 text-sm focus:border-indigo-500 focus:outline-none"
            />
          </div>
        </div>
      </div>
    </div>
  );
}