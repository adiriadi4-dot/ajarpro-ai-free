"use client";

import { useState, useEffect, useCallback } from "react";
import IdentitasSekolah from "./components/IdentitasSekolah";
import Kurikulum from "./components/Kurikulum";
import ProtaPromes from "./components/ProtaPromes";
import AnalisisAI from "./components/AnalisisAI";
import AnalisisAlokasiWaktu from "./components/AnalisisAlokasiWaktu";
import CpMenjadiTp from "./components/CpMenjadiTp";
import Atp from "./components/Atp";
import Iktp from "./components/Iktp";
import ProgramTahunan from "./components/ProgramTahunan";
import ProgramSemester from "./components/ProgramSemester";
import ModulAjar from "./components/ModulAjar";
import LkpdBahanAjar from "./components/LkpdBahanAjar";
import ArsipDokumen from "./components/ArsipDokumen";
import SupabaseAuthBar from "./components/SupabaseAuthBar";
import { ACCOUNT_CHANGED_EVENT, scopedKey } from "./lib/accountScope";

type TabId =
  | "identitas"
  | "cp"
  | "minggu-efektif"
  | "analisis-ai"
  | "alokasi-waktu"
  | "cp-tp"
  | "atp"
  | "iktp"
  | "program-tahunan"
  | "program-semester"
  | "modul-ajar"
  | "lkpd"
  | "arsip";

interface MenuItem {
  id: TabId;
  label: string;
}

const MENU_ITEMS: MenuItem[] = [
  { id: "identitas", label: "IDENTITAS" },
  { id: "cp", label: "CP" },
  { id: "minggu-efektif", label: "MINGGU EFEKTIF" },
  { id: "analisis-ai", label: "ANALISIS AI" },
  { id: "alokasi-waktu", label: "ANALISIS ALOKASI WAKTU" },
  { id: "cp-tp", label: "CP MENJADI TP" },
  { id: "atp", label: "ATP" },
  { id: "iktp", label: "IKTP" },
  { id: "program-tahunan", label: "PROGRAM TAHUNAN" },
  { id: "program-semester", label: "PROGRAM SEMESTER" },
  { id: "modul-ajar", label: "MODUL AJAR" },
  { id: "lkpd", label: "LKPD DAN BAHAN AJAR" },
  { id: "arsip", label: "ARSIP DOKUMEN" },
];

interface IdentitasHeader {
  namaSekolah?: string;
  namaGuru?: string;
  namaKepalaSekolah?: string;
}

const DEFAULT_IDENTITAS: IdentitasHeader = {
  namaSekolah: "SMA Islam Plus Musthofa Kamal",
  namaGuru: "M. Riadi, S.Pd., Gr",
  namaKepalaSekolah: "M. Irwan, S.Pd., M.Pd., Gr",
};

const FREE_GUEST_ID = "free-guest";

export default function HomePage() {
  const [activeTab, setActiveTab] = useState<TabId>("identitas");
  const [identitas, setIdentitas] = useState<IdentitasHeader>(DEFAULT_IDENTITAS);

  const muatIdentitas = useCallback(() => {
    try {
      const raw = localStorage.getItem(scopedKey("ajarpro_identitas", FREE_GUEST_ID));
      if (!raw) {
        setIdentitas(DEFAULT_IDENTITAS);
        return;
      }
      const parsed = JSON.parse(raw) as IdentitasHeader;
      setIdentitas({
        namaSekolah: parsed.namaSekolah || DEFAULT_IDENTITAS.namaSekolah,
        namaGuru: parsed.namaGuru || DEFAULT_IDENTITAS.namaGuru,
        namaKepalaSekolah: parsed.namaKepalaSekolah || DEFAULT_IDENTITAS.namaKepalaSekolah,
      });
    } catch {
      setIdentitas(DEFAULT_IDENTITAS);
    }
  }, []);

  useEffect(() => {
    muatIdentitas();
    const onSync = () => muatIdentitas();
    window.addEventListener("storage", onSync);
    window.addEventListener("ajarpro:sync", onSync);
    window.addEventListener(ACCOUNT_CHANGED_EVENT, onSync);
    return () => {
      window.removeEventListener("storage", onSync);
      window.removeEventListener("ajarpro:sync", onSync);
      window.removeEventListener(ACCOUNT_CHANGED_EVENT, onSync);
    };
  }, [muatIdentitas]);

  return (
    <div className="flex min-h-screen bg-slate-100 text-slate-900">
      <aside className="flex w-64 shrink-0 flex-col bg-[#0b1120] text-white print:hidden">
        <div className="border-b border-white/10 px-5 py-5">
          <h1 className="text-lg font-extrabold tracking-wide text-white">AJARPRO AI</h1>
          <p className="mt-0.5 text-[11px] text-slate-400">
            Smart Teaching Device Generator (FREE)
          </p>
        </div>

        <nav className="flex-1 space-y-1 overflow-y-auto px-3 py-4">
          {MENU_ITEMS.map((item) => {
            const isActive = activeTab === item.id;
            return (
              <button
                key={item.id}
                type="button"
                onClick={() => setActiveTab(item.id)}
                className={`w-full rounded-full px-4 py-2.5 text-left text-xs font-bold tracking-wide transition-colors ${
                  isActive
                    ? "bg-indigo-600 text-white shadow-sm"
                    : "text-slate-200 hover:bg-white/10"
                }`}
              >
                {item.label}
              </button>
            );
          })}
        </nav>
      </aside>

      <div className="flex min-w-0 flex-1 flex-col">
        <header className="space-y-3 border-b border-slate-200 bg-white px-6 py-4 print:hidden">
          <SupabaseAuthBar />
          <div>
            <h2 className="text-sm font-bold text-slate-800">{identitas.namaSekolah}</h2>
            <p className="mt-0.5 text-xs text-slate-500">
              Guru: {identitas.namaGuru} &middot; Kepala Sekolah: {identitas.namaKepalaSekolah}
            </p>
          </div>
        </header>

        <main className="flex-1 space-y-4 overflow-y-auto p-5 md:p-6 print:p-0">
          {activeTab === "identitas" && <IdentitasSekolah />}
          {activeTab === "cp" && <Kurikulum />}
          {activeTab === "minggu-efektif" && <ProtaPromes />}
          {activeTab === "analisis-ai" && <AnalisisAI />}
          {activeTab === "alokasi-waktu" && <AnalisisAlokasiWaktu />}
          {activeTab === "cp-tp" && <CpMenjadiTp />}
          {activeTab === "atp" && <Atp />}
          {activeTab === "iktp" && <Iktp />}
          {activeTab === "program-tahunan" && <ProgramTahunan />}
          {activeTab === "program-semester" && <ProgramSemester />}
          {activeTab === "modul-ajar" && <ModulAjar />}
          {activeTab === "lkpd" && <LkpdBahanAjar />}
          {activeTab === "arsip" && <ArsipDokumen />}
        </main>
      </div>
    </div>
  );
}