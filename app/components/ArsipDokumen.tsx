"use client";

import { useState, useEffect, useRef } from "react";
import {
  FolderOpen,
  Download,
  Upload,
  Trash2,
  CheckCircle2,
  AlertTriangle,
  Database,
  RefreshCw,
} from "lucide-react";

interface RingkasanArsip {
  identitasAda: boolean;
  namaSekolah: string;
  mapel: string;
  kurikulum: string;
  jumlahTP: number;
  jumlahModul: number;
  jumlahLkpd: number;
  jumlahSoal: number;
  alokasiAda: boolean;
}

const STORAGE_KEYS = [
  "ajarpro_identitas",
  "ajarpro_kurikulum",
  "ajarpro_alokasi",
  "ajarpro_modul",
  "ajarpro_lkpd",
  "ajarpro_asesmen",
];

export default function ArsipDokumen() {
  const [ringkasan, setRingkasan] = useState<RingkasanArsip>({
    identitasAda: false,
    namaSekolah: "-",
    mapel: "-",
    kurikulum: "-",
    jumlahTP: 0,
    jumlahModul: 0,
    jumlahLkpd: 0,
    jumlahSoal: 0,
    alokasiAda: false,
  });
  const [pesan, setPesan] = useState<{ teks: string; tipe: "ok" | "warn" } | null>(null);
  const fileInputRef = useRef<HTMLInputElement>(null);

  const muatRingkasan = () => {
    let identitas: { namaSekolah?: string; mataPelajaran?: string; kurikulum?: string } = {};
    let kurikulum: { daftarTP?: unknown[] } = {};
    let modul: unknown[] = [];
    let lkpd: unknown[] = [];
    let soal: unknown[] = [];
    const alokasiAda = Boolean(localStorage.getItem("ajarpro_alokasi"));

    try {
      identitas = JSON.parse(localStorage.getItem("ajarpro_identitas") || "{}");
    } catch {}
    try {
      kurikulum = JSON.parse(localStorage.getItem("ajarpro_kurikulum") || "{}");
    } catch {}
    try {
      const m = JSON.parse(localStorage.getItem("ajarpro_modul") || "[]");
      modul = Array.isArray(m) ? m : [];
    } catch {}
    try {
      const l = JSON.parse(localStorage.getItem("ajarpro_lkpd") || "[]");
      lkpd = Array.isArray(l) ? l : [];
    } catch {}
    try {
      const s = JSON.parse(localStorage.getItem("ajarpro_asesmen") || "[]");
      soal = Array.isArray(s) ? s : [];
    } catch {}

    setRingkasan({
      identitasAda: Boolean(identitas.namaSekolah || identitas.mataPelajaran),
      namaSekolah: identitas.namaSekolah || "Belum diisi",
      mapel: identitas.mataPelajaran || "Belum diisi",
      kurikulum: identitas.kurikulum || "Belum dipilih",
      jumlahTP: Array.isArray(kurikulum.daftarTP) ? kurikulum.daftarTP.length : 0,
      jumlahModul: modul.length,
      jumlahLkpd: lkpd.length,
      jumlahSoal: soal.length,
      alokasiAda,
    });
  };

  useEffect(() => {
    muatRingkasan();
  }, []);

  const tampilPesan = (teks: string, tipe: "ok" | "warn" = "ok") => {
    setPesan({ teks, tipe });
    setTimeout(() => setPesan(null), 3500);
  };

  const backupJson = () => {
    const backup: Record<string, unknown> = {
      app: "AJARPRO AI",
      exportedAt: new Date().toISOString(),
      data: {},
    };
    const dataObj: Record<string, unknown> = {};
    STORAGE_KEYS.forEach((key) => {
      const raw = localStorage.getItem(key);
      if (raw) {
        try {
          dataObj[key] = JSON.parse(raw);
        } catch {
          dataObj[key] = raw;
        }
      }
    });
    backup.data = dataObj;

    const blob = new Blob([JSON.stringify(backup, null, 2)], {
      type: "application/json",
    });
    const url = URL.createObjectURL(blob);
    const a = document.createElement("a");
    const tgl = new Date().toISOString().slice(0, 10);
    a.href = url;
    a.download = `AJARPRO-Backup-${tgl}.json`;
    document.body.appendChild(a);
    a.click();
    document.body.removeChild(a);
    URL.revokeObjectURL(url);
    tampilPesan("Backup JSON berhasil diunduh!");
  };

  const restoreJson = (e: React.ChangeEvent<HTMLInputElement>) => {
    const file = e.target.files?.[0];
    if (!file) return;

    const reader = new FileReader();
    reader.onload = () => {
      try {
        const parsed = JSON.parse(String(reader.result));
        const source = parsed?.data && typeof parsed.data === "object" ? parsed.data : parsed;
        let jumlahPulih = 0;

        STORAGE_KEYS.forEach((key) => {
          if (source[key] !== undefined) {
            localStorage.setItem(key, JSON.stringify(source[key]));
            jumlahPulih++;
          }
        });

        if (jumlahPulih === 0) {
          tampilPesan("File JSON tidak berisi data AJARPRO AI yang valid.", "warn");
        } else {
          muatRingkasan();
          tampilPesan(`Berhasil memulihkan ${jumlahPulih} modul data!`);
        }
      } catch {
        tampilPesan("Format file JSON rusak atau tidak valid.", "warn");
      }
      if (fileInputRef.current) fileInputRef.current.value = "";
    };
    reader.readAsText(file);
  };

  const resetSemua = () => {
    const konfirmasi = window.confirm(
      "Yakin ingin menghapus SEMUA data perangkat di browser ini? Sebaiknya unduh Backup JSON terlebih dahulu."
    );
    if (!konfirmasi) return;

    STORAGE_KEYS.forEach((key) => localStorage.removeItem(key));
    muatRingkasan();
    tampilPesan("Semua data berhasil direset. Anda dapat memulai proyek baru.", "warn");
  };

  return (
    <div className="space-y-6">
      <div className="rounded-2xl border border-slate-200 bg-white p-6 shadow-sm">
        <div className="flex flex-wrap items-center justify-between gap-3 border-b border-slate-100 pb-4">
          <div className="flex items-center gap-3">
            <div className="rounded-xl bg-slate-100 p-3 text-slate-700">
              <FolderOpen size={22} />
            </div>
            <div>
              <h3 className="text-lg font-bold text-slate-800">
                Arsip Dokumen & Backup Data
              </h3>
              <p className="text-xs text-slate-500">
                Simpan cadangan proyek ke file JSON atau pulihkan kembali kapan saja.
              </p>
            </div>
          </div>

          <button
            onClick={muatRingkasan}
            className="inline-flex items-center gap-2 rounded-xl border border-slate-200 bg-white px-4 py-2 text-xs font-semibold text-slate-700 hover:bg-slate-50"
          >
            <RefreshCw size={15} /> Segarkan
          </button>
        </div>

        {pesan && (
          <div
            className={`mt-4 inline-flex items-center gap-2 rounded-xl px-4 py-2.5 text-xs font-semibold ${
              pesan.tipe === "ok"
                ? "bg-emerald-50 text-emerald-700"
                : "bg-amber-50 text-amber-700"
            }`}
          >
            {pesan.tipe === "ok" ? (
              <CheckCircle2 size={16} />
            ) : (
              <AlertTriangle size={16} />
            )}
            {pesan.teks}
          </div>
        )}

        <div className="mt-6 grid grid-cols-1 gap-4 md:grid-cols-2 lg:grid-cols-3">
          <div className="rounded-xl border border-slate-200 bg-slate-50 p-4">
            <p className="text-xs text-slate-500">Satuan Pendidikan</p>
            <p className="mt-1 truncate text-sm font-bold text-slate-800">
              {ringkasan.namaSekolah}
            </p>
            <p className="mt-1 text-xs text-indigo-600">{ringkasan.kurikulum}</p>
          </div>
          <div className="rounded-xl border border-slate-200 bg-slate-50 p-4">
            <p className="text-xs text-slate-500">Mata Pelajaran</p>
            <p className="mt-1 text-sm font-bold text-slate-800">{ringkasan.mapel}</p>
            <p className="mt-1 text-xs text-slate-500">
              Alokasi Waktu: {ringkasan.alokasiAda ? "Tersimpan" : "Belum disimpan"}
            </p>
          </div>
          <div className="rounded-xl border border-slate-200 bg-slate-50 p-4">
            <p className="text-xs text-slate-500">Jumlah Komponen</p>
            <p className="mt-1 text-sm font-bold text-slate-800">
              {ringkasan.jumlahTP} TP · {ringkasan.jumlahModul} Modul · {ringkasan.jumlahLkpd} LKPD · {ringkasan.jumlahSoal} Soal
            </p>
            <p className="mt-1 text-xs text-emerald-600">Tersimpan lokal di browser</p>
          </div>
        </div>
      </div>

      <div className="grid grid-cols-1 gap-4 md:grid-cols-3">
        <div className="rounded-2xl border border-blue-200 bg-blue-50/40 p-5">
          <div className="mb-3 inline-flex rounded-xl bg-blue-100 p-2.5 text-blue-700">
            <Download size={20} />
          </div>
          <h4 className="font-bold text-slate-800">Backup Proyek (.json)</h4>
          <p className="mt-1 text-xs leading-5 text-slate-600">
            Unduh seluruh isi Identitas, Kurikulum, PROTA/PROMES, Modul Ajar, LKPD, dan Asesmen ke satu file.
          </p>
          <button
            onClick={backupJson}
            className="mt-4 inline-flex w-full items-center justify-center gap-2 rounded-xl bg-blue-600 px-4 py-2.5 text-xs font-semibold text-white hover:bg-blue-700"
          >
            <Database size={15} /> Unduh Backup JSON
          </button>
        </div>

        <div className="rounded-2xl border border-emerald-200 bg-emerald-50/40 p-5">
          <div className="mb-3 inline-flex rounded-xl bg-emerald-100 p-2.5 text-emerald-700">
            <Upload size={20} />
          </div>
          <h4 className="font-bold text-slate-800">Pulihkan Data (.json)</h4>
          <p className="mt-1 text-xs leading-5 text-slate-600">
            Muat kembali file backup JSON yang pernah Anda simpan sebelumnya di perangkat ini atau laptop lain.
          </p>
          <input
            ref={fileInputRef}
            type="file"
            accept=".json,application/json"
            onChange={restoreJson}
            className="hidden"
          />
          <button
            onClick={() => fileInputRef.current?.click()}
            className="mt-4 inline-flex w-full items-center justify-center gap-2 rounded-xl bg-emerald-600 px-4 py-2.5 text-xs font-semibold text-white hover:bg-emerald-700"
          >
            <Upload size={15} /> Pilih File Backup
          </button>
        </div>

        <div className="rounded-2xl border border-rose-200 bg-rose-50/40 p-5">
          <div className="mb-3 inline-flex rounded-xl bg-rose-100 p-2.5 text-rose-700">
            <Trash2 size={20} />
          </div>
          <h4 className="font-bold text-slate-800">Reset Workspace</h4>
          <p className="mt-1 text-xs leading-5 text-slate-600">
            Hapus seluruh data yang tersimpan di browser untuk memulai penyusunan mata pelajaran baru dari nol.
          </p>
          <button
            onClick={resetSemua}
            className="mt-4 inline-flex w-full items-center justify-center gap-2 rounded-xl bg-rose-600 px-4 py-2.5 text-xs font-semibold text-white hover:bg-rose-700"
          >
            <Trash2 size={15} /> Hapus Semua Data
          </button>
        </div>
      </div>
    </div>
  );
}