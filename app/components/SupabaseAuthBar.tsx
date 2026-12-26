"use client";

import { useEffect, useState, useCallback } from "react";

const QUOTA_KEY = "ajarpro_free_quota_v1";
const MAX_QUOTA = 3;
const PRO_URL =
  "https://winme.id/jayaraya1/ajarpro-ai-smart-teaching-document-generator";

export function SupabaseAuthBar() {
  const [used, setUsed] = useState(0);

  const bacaKuota = useCallback(() => {
    try {
      const saved = Number(localStorage.getItem(QUOTA_KEY) || "0");
      setUsed(Number.isFinite(saved) ? Math.max(0, Math.min(MAX_QUOTA, saved)) : 0);
    } catch {
      setUsed(0);
    }
  }, []);

  useEffect(() => {
    bacaKuota();
    const onSync = () => bacaKuota();
    window.addEventListener("ajarpro:quota-updated", onSync);
    window.addEventListener("storage", onSync);
    return () => {
      window.removeEventListener("ajarpro:quota-updated", onSync);
      window.removeEventListener("storage", onSync);
    };
  }, [bacaKuota]);

  const remaining = Math.max(0, MAX_QUOTA - used);

  const handleUseQuota = () => {
    const next = Math.min(MAX_QUOTA, used + 1);
    localStorage.setItem(QUOTA_KEY, String(next));
    setUsed(next);
    window.dispatchEvent(new Event("ajarpro:quota-updated"));
  };

  return (
    <div className="flex flex-wrap items-center justify-between gap-2 rounded-lg border border-amber-300 bg-amber-50 px-4 py-2 text-sm text-amber-950">
      <div>
        <strong>AJARPRO AI FREE</strong> — Sisa kuota:{" "}
        <strong>
          {remaining}/{MAX_QUOTA}
        </strong>{" "}
        (Watermark aktif)
      </div>
      <div className="flex items-center gap-2">
        <button
          type="button"
          onClick={handleUseQuota}
          disabled={remaining <= 0}
          className="rounded bg-amber-600 px-3 py-1 text-white disabled:opacity-50"
        >
          {remaining > 0 ? "Pakai 1 Kuota Uji" : "Kuota Habis"}
        </button>
        <a
          href={PRO_URL}
          target="_blank"
          rel="noopener noreferrer"
          className="rounded bg-slate-900 px-3 py-1 font-medium text-white"
        >
          Upgrade ke PRO
        </a>
      </div>
    </div>
  );
}

export default SupabaseAuthBar;