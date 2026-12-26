"use client";

import { useEffect, useState, useCallback } from "react";
import { AlertCircle } from "lucide-react";
import {
  claimSponsorBonusQuota,
  getBonusQuotaRemaining,
  getFreeQuotaRemaining,
  getSponsorCooldownRemainingSec,
  getSponsorDailyCount,
  MAX_DAILY_SPONSOR_BONUS,
  MONETAG_DOWNLOAD_URL,
  PRO_CHECKOUT_URL,
  QUOTA_EVENT,
  startSponsorForQuota,
} from "../lib/freeDownloadGate";

export type AksiGate = "print" | "docx" | "pdf";

interface Props {
  pendingAksi: AksiGate | null;
  kuotaHabis: boolean;
  errorGate: string | null;
  onLanjutkan: () => void;
}

export default function MonetagExportGateBar({
  pendingAksi,
  kuotaHabis,
  errorGate,
  onLanjutkan,
}: Props) {
  const [sisaKuota, setSisaKuota] = useState(3);
  const [bonusKuota, setBonusKuota] = useState(0);
  const [dailyCount, setDailyCount] = useState(0);
  const [cooldownSec, setCooldownSec] = useState(0);
  const [claimReadyIn, setClaimReadyIn] = useState(0);
  const [infoSponsor, setInfoSponsor] = useState<string | null>(null);

  const refreshStats = useCallback(() => {
    setSisaKuota(getFreeQuotaRemaining());
    setBonusKuota(getBonusQuotaRemaining());
    setDailyCount(getSponsorDailyCount());
    setCooldownSec(getSponsorCooldownRemainingSec());
  }, []);

  useEffect(() => {
    refreshStats();
    window.addEventListener(QUOTA_EVENT, refreshStats);
    window.addEventListener("storage", refreshStats);
    return () => {
      window.removeEventListener(QUOTA_EVENT, refreshStats);
      window.removeEventListener("storage", refreshStats);
    };
  }, [refreshStats]);

  useEffect(() => {
    if (cooldownSec <= 0 && claimReadyIn <= 0) return;
    const timer = window.setInterval(() => {
      setCooldownSec(getSponsorCooldownRemainingSec());
      setClaimReadyIn((prev) => (prev > 0 ? prev - 1 : 0));
    }, 1000);
    return () => window.clearInterval(timer);
  }, [cooldownSec, claimReadyIn]);

  const handleTontonSponsor = () => {
    setInfoSponsor(null);
    const res = startSponsorForQuota();
    refreshStats();
    if (!res.ok) {
      setInfoSponsor(res.reason || "Belum bisa membuka sponsor.");
      return;
    }
    setClaimReadyIn(8);
    setInfoSponsor(
      res.popupOpened
        ? "Sponsor dibuka di tab baru. Tunggu 8 detik lalu klik Klaim +1 Kuota."
        : res.reason || "Izinkan pop-up lalu klik Buka Ulang Sponsor."
    );
  };

  const handleKlaimBonus = () => {
    const res = claimSponsorBonusQuota();
    refreshStats();
    if (!res.ok) {
      setInfoSponsor(res.reason || "Gagal klaim bonus.");
      return;
    }
    setClaimReadyIn(0);
    setInfoSponsor(`Bonus +1 kuota aktif! Total bonus tersimpan: ${res.bonus}.`);
  };

  const labelAksi =
    pendingAksi === "docx"
      ? "Unduh Word (.docx)"
      : pendingAksi === "pdf"
      ? "Unduh PDF (.pdf)"
      : "Cetak / PDF";

  return (
    <div className="space-y-2 print:hidden">
      {pendingAksi && (
        <div className="flex flex-wrap items-center justify-between gap-3 rounded-xl border border-indigo-200 bg-indigo-50 px-4 py-3 text-xs text-indigo-950">
          <div>
            <strong>Tab sponsor dibuka.</strong> Lanjutkan <strong>{labelAksi}</strong>{" "}
            (memakai 1 kuota FREE).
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
              onClick={onLanjutkan}
              className="rounded-lg bg-indigo-600 px-3 py-1.5 font-semibold text-white hover:bg-indigo-700"
            >
              Lanjutkan
            </button>
          </div>
        </div>
      )}

      {kuotaHabis && sisaKuota <= 0 ? (
        <div className="flex flex-wrap items-center justify-between gap-2 rounded-xl border border-amber-300 bg-amber-50 px-4 py-3 text-xs font-medium text-amber-950">
          <span>
            Kuota uji coba FREE (3/3) sudah habis. Tonton sponsor untuk +1 kuota
            (hari ini {dailyCount}/{MAX_DAILY_SPONSOR_BONUS}) atau upgrade ke PRO.
          </span>
          <div className="flex flex-wrap items-center gap-2">
            <button
              type="button"
              onClick={handleTontonSponsor}
              className="rounded-lg bg-indigo-600 px-3 py-1.5 font-semibold text-white hover:bg-indigo-700"
            >
              {cooldownSec > 0
                ? `Sponsor (${cooldownSec}s)`
                : "Tonton Sponsor (+1)"}
            </button>
            <button
              type="button"
              disabled={claimReadyIn > 0 || dailyCount >= MAX_DAILY_SPONSOR_BONUS}
              onClick={handleKlaimBonus}
              className="rounded-lg bg-emerald-600 px-3 py-1.5 font-semibold text-white hover:bg-emerald-700 disabled:opacity-50"
            >
              {claimReadyIn > 0 ? `Klaim (${claimReadyIn}s)` : "Klaim +1 Kuota"}
            </button>
            <a
              href={PRO_CHECKOUT_URL}
              target="_blank"
              rel="noopener noreferrer"
              className="rounded-lg bg-slate-900 px-3 py-1.5 font-semibold text-white"
            >
              Upgrade ke PRO
            </a>
          </div>
        </div>
      ) : (
        <div className="flex flex-wrap items-center justify-between gap-2 rounded-xl border border-slate-200 bg-white px-4 py-2 text-[11px] text-slate-600">
          <span>
            Sisa kuota: <strong>{sisaKuota}</strong> (bonus sponsor:{" "}
            <strong>{bonusKuota}</strong> · klaim hari ini:{" "}
            {dailyCount}/{MAX_DAILY_SPONSOR_BONUS})
          </span>
          <div className="flex items-center gap-2">
            <button
              type="button"
              onClick={handleTontonSponsor}
              className="rounded-lg border border-indigo-200 bg-indigo-50 px-2.5 py-1 font-semibold text-indigo-700 hover:bg-indigo-100"
            >
              {cooldownSec > 0 ? `Sponsor (${cooldownSec}s)` : "Sponsor (+1)"}
            </button>
            <button
              type="button"
              disabled={claimReadyIn > 0 || dailyCount >= MAX_DAILY_SPONSOR_BONUS}
              onClick={handleKlaimBonus}
              className="rounded-lg border border-emerald-200 bg-emerald-50 px-2.5 py-1 font-semibold text-emerald-700 hover:bg-emerald-100 disabled:opacity-50"
            >
              {claimReadyIn > 0 ? `Klaim (${claimReadyIn}s)` : "Klaim +1"}
            </button>
          </div>
        </div>
      )}

      {infoSponsor && (
        <div className="rounded-xl border border-sky-200 bg-sky-50 px-4 py-2 text-xs text-sky-900">
          {infoSponsor}
        </div>
      )}

      {errorGate && (
        <div className="flex items-center gap-2 rounded-xl border border-rose-200 bg-rose-50 px-4 py-2.5 text-xs font-semibold text-rose-800">
          <AlertCircle className="h-4 w-4 shrink-0" />
          <span>{errorGate}</span>
        </div>
      )}
    </div>
  );
}