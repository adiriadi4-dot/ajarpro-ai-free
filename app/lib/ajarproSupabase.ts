"use client";

import { getSupabaseClient } from "./supabaseClient";

export interface KalenderCloudPayload {
  tahunAjaran: string;
  mataPelajaran: string;
  kelas: string;
  semesterAktif: "1" | "2";
  jpPerMinggu: number;
  catatanSemester: string;
  kalenderSemester: unknown;
  pekanStatus: unknown;
  pekanKeterangan: unknown;
  warnaPekan: unknown;
  materiRows: unknown;
  promesStore?: unknown;
}

export async function simpanKalenderKeSupabase(payload: KalenderCloudPayload) {
  const supabase = getSupabaseClient();
  if (!supabase) return { ok: false, reason: "env_missing" as const };

  const { data: userRes, error: authErr } = await supabase.auth.getUser();
  const user = userRes?.user;
  if (authErr || !user) return { ok: false, reason: "not_logged_in" as const };

  const row = {
    user_id: user.id,
    tahun_ajaran: payload.tahunAjaran || "2026/2027",
    mata_pelajaran: payload.mataPelajaran || "Fisika",
    kelas: payload.kelas || "XI",
    semester_aktif: payload.semesterAktif,
    jp_per_minggu: payload.jpPerMinggu,
    catatan_semester: payload.catatanSemester,
    kalender_semester: payload.kalenderSemester ?? {},
    pekan_status: payload.pekanStatus ?? {},
    pekan_keterangan: payload.pekanKeterangan ?? {},
    warna_pekan: payload.warnaPekan ?? {},
    materi_rows: payload.materiRows ?? [],
    promes_store: payload.promesStore ?? { "1": [], "2": [] },
    updated_at: new Date().toISOString(),
  };

  const { error } = await supabase
    .from("ajarpro_kalender_akademik")
    .upsert(row, {
      onConflict: "user_id,tahun_ajaran,mata_pelajaran,kelas",
    });

  if (error) return { ok: false, reason: "db_error" as const, error: error.message };
  return { ok: true as const };
}

export async function muatKalenderDariSupabase(filter: {
  tahunAjaran: string;
  mataPelajaran: string;
  kelas: string;
}) {
  const supabase = getSupabaseClient();
  if (!supabase) return null;

  const { data: userRes } = await supabase.auth.getUser();
  const user = userRes?.user;
  if (!user) return null;

  const { data, error } = await supabase
    .from("ajarpro_kalender_akademik")
    .select("*")
    .eq("user_id", user.id)
    .eq("tahun_ajaran", filter.tahunAjaran || "2026/2027")
    .eq("mata_pelajaran", filter.mataPelajaran || "Fisika")
    .eq("kelas", filter.kelas || "XI")
    .maybeSingle();

  if (error || !data) return null;
  return data;
}