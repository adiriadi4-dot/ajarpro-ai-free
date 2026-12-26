"use client";

import { useEffect, useState } from "react";
import { KeyRound, Eye, EyeOff, CheckCircle2, ArrowLeft } from "lucide-react";
import { getSupabaseClient } from "../lib/supabaseClient";

export default function ResetPasswordPage() {
  const [password, setPassword] = useState("");
  const [confirmPassword, setConfirmPassword] = useState("");
  const [showPassword, setShowPassword] = useState(false);
  const [ready, setReady] = useState(false);
  const [hasRecoverySession, setHasRecoverySession] = useState(false);
  const [loading, setLoading] = useState(false);
  const [done, setDone] = useState(false);
  const [info, setInfo] = useState("");

  useEffect(() => {
    const supabase = getSupabaseClient();
    if (!supabase) {
      setInfo("Env Supabase belum terbaca.");
      setReady(true);
      return;
    }

    void supabase.auth.getSession().then(({ data }) => {
      if (data.session) {
        setHasRecoverySession(true);
      }
      setReady(true);
    });

    const { data: sub } = supabase.auth.onAuthStateChange((event, session) => {
      if (event === "PASSWORD_RECOVERY" || Boolean(session)) {
        setHasRecoverySession(true);
      }
      setReady(true);
    });

    return () => {
      sub.subscription.unsubscribe();
    };
  }, []);

  const handleUpdatePassword = async (e: React.FormEvent) => {
    e.preventDefault();
    const supabase = getSupabaseClient();
    if (!supabase) {
      setInfo("Env Supabase belum terbaca.");
      return;
    }
    if (password.length < 6) {
      setInfo("Password baru minimal 6 karakter.");
      return;
    }
    if (password !== confirmPassword) {
      setInfo("Konfirmasi password tidak sama.");
      return;
    }

    setLoading(true);
    setInfo("");
    try {
      const { error } = await supabase.auth.updateUser({ password });
      if (error) {
        setInfo(error.message);
      } else {
        setDone(true);
        setInfo("Password berhasil diperbarui. Silakan kembali ke halaman login.");
      }
    } finally {
      setLoading(false);
    }
  };

  return (
    <div className="flex min-h-screen items-center justify-center bg-slate-100 p-4 text-slate-900">
      <div className="w-full max-w-md space-y-5 rounded-2xl border border-slate-200 bg-white p-7 shadow-sm">
        <div className="space-y-1 text-center">
          <div className="mx-auto flex h-11 w-11 items-center justify-center rounded-xl bg-indigo-600 text-white">
            {done ? <CheckCircle2 className="h-5 w-5" /> : <KeyRound className="h-5 w-5" />}
          </div>
          <h1 className="text-lg font-bold text-slate-900">Buat Password Baru</h1>
          <p className="text-xs text-slate-500">
            Halaman pemulihan akun <strong>AJARPRO AI</strong>.
          </p>
        </div>

        {!ready ? (
          <p className="text-center text-sm text-slate-600">Memverifikasi tautan reset...</p>
        ) : !hasRecoverySession && !done ? (
          <div className="space-y-3 text-center text-xs text-slate-600">
            <p className="rounded-xl bg-amber-50 px-3 py-2.5 text-amber-900">
              Sesi pemulihan tidak ditemukan atau tautan sudah kedaluwarsa. Silakan minta link reset baru dari halaman login.
            </p>
            <a
              href="/"
              className="inline-flex items-center gap-1.5 font-semibold text-indigo-600 underline hover:text-indigo-800"
            >
              <ArrowLeft className="h-3.5 w-3.5" />
              <span>Kembali ke Login</span>
            </a>
          </div>
        ) : done ? (
          <div className="space-y-4 text-center">
            {info && (
              <p className="rounded-xl bg-emerald-50 px-3 py-2.5 text-xs font-medium text-emerald-800">
                {info}
              </p>
            )}
            <a
              href="/"
              className="inline-flex w-full items-center justify-center gap-2 rounded-xl bg-indigo-600 px-4 py-2.5 text-sm font-semibold text-white hover:bg-indigo-700"
            >
              <ArrowLeft className="h-4 w-4" />
              <span>Kembali ke Login</span>
            </a>
          </div>
        ) : (
          <form onSubmit={handleUpdatePassword} className="space-y-3.5 text-sm">
            <div>
              <label className="mb-1 block text-xs font-semibold text-slate-700">
                Password Baru
              </label>
              <div className="relative">
                <input
                  type={showPassword ? "text" : "password"}
                  value={password}
                  onChange={(e) => setPassword(e.target.value)}
                  placeholder="minimal 6 karakter..."
                  className="w-full rounded-xl border border-slate-200 bg-slate-50 py-2.5 pl-3.5 pr-10 text-sm focus:border-indigo-500 focus:bg-white focus:outline-none"
                />
                <button
                  type="button"
                  onClick={() => setShowPassword((prev) => !prev)}
                  aria-label={showPassword ? "Sembunyikan password" : "Lihat password"}
                  className="absolute inset-y-0 right-0 flex items-center pr-3 text-slate-500 hover:text-slate-800"
                >
                  {showPassword ? <EyeOff className="h-4 w-4" /> : <Eye className="h-4 w-4" />}
                </button>
              </div>
            </div>

            <div>
              <label className="mb-1 block text-xs font-semibold text-slate-700">
                Ulangi Password Baru
              </label>
              <input
                type={showPassword ? "text" : "password"}
                value={confirmPassword}
                onChange={(e) => setConfirmPassword(e.target.value)}
                placeholder="ketik ulang password baru..."
                className="w-full rounded-xl border border-slate-200 bg-slate-50 px-3.5 py-2.5 text-sm focus:border-indigo-500 focus:bg-white focus:outline-none"
              />
            </div>

            <button
              type="submit"
              disabled={loading}
              className="flex w-full items-center justify-center gap-2 rounded-xl bg-indigo-600 px-4 py-2.5 text-sm font-semibold text-white hover:bg-indigo-700 disabled:opacity-60"
            >
              <KeyRound className="h-4 w-4" />
              <span>{loading ? "Menyimpan..." : "Simpan Password Baru"}</span>
            </button>

            {info && (
              <p className="rounded-xl bg-slate-100 px-3 py-2 text-center text-xs text-slate-700">
                {info}
              </p>
            )}
          </form>
        )}
      </div>
    </div>
  );
}