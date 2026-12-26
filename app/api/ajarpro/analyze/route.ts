import { NextResponse } from "next/server";

interface AnalyzeRequestBody {
  projectId?: string;
  cp?: string;
  mataPelajaran?: string;
  kelas?: string;
  fase?: string;
  tahunAjaran?: string;
  semester?: string;
  kurikulum?: string;
  materi?: string;
  jumlahPertemuan?: number;
  alokasiJp?: number;
  mingguEfektif?: number;
  pendekatan?: string;
  modelPembelajaran?: string;
  informasiTambahan?: string;
  promptOverride?: string;
}

export async function POST(req: Request) {
  const apiKey = process.env.GEMINI_API_KEY?.trim();
  if (!apiKey) {
    return NextResponse.json(
      {
        error:
          "GEMINI_API_KEY belum terpasang di environment server (.env.local).",
      },
      { status: 500 }
    );
  }

  let body: AnalyzeRequestBody;
  try {
    body = (await req.json()) as AnalyzeRequestBody;
  } catch {
    return NextResponse.json(
      { error: "Payload JSON tidak valid." },
      { status: 400 }
    );
  }

  const cp = (body.cp || "").trim();
  if (!cp) {
    return NextResponse.json(
      { error: "Capaian Pembelajaran (CP) wajib diisi." },
      { status: 400 }
    );
  }

  const prompt =
    body.promptOverride?.trim() ||
    [
      "Anda adalah arsitek kurikulum Kurikulum Merdeka Indonesia.",
      "Analisis data proyek pembelajaran berikut dan hasilkan JSON murni sesuai skema.",
      `Project ID: ${body.projectId || "default"}`,
      `Mapel: ${body.mataPelajaran || "Fisika"}, Kelas: ${body.kelas || "XI"}, Fase: ${body.fase || "Fase F"}, Tahun: ${body.tahunAjaran || "2026/2027"}`,
      `Semester: ${body.semester || "1 & 2"}, Kurikulum: ${body.kurikulum || "Kurikulum Merdeka"}`,
      `Pertemuan: ${body.jumlahPertemuan || 16}, JP: ${body.alokasiJp || 64}, Minggu Efektif: ${body.mingguEfektif || 20}`,
      `Pendekatan: ${body.pendekatan || "Deep Learning (Mindful, Meaningful, Joyful)"}, Model: ${body.modelPembelajaran || "PjBL"}`,
      `Catatan Tambahan: ${body.informasiTambahan || "-"}`,
      "CP:",
      cp,
      'Kembalikan JSON objek: {"ringkasan":"","elemen":[{"elemen":"","konten":[],"kompetensi":[],"tpPoints":[{"kode":"","teks":""}],"semester":"1","jp":8}]}',
    ].join("\n");

  try {
    const geminiRes = await fetch(
      `https://generativelanguage.googleapis.com/v1beta/models/gemini-flash-latest:generateContent?key=${encodeURIComponent(
        apiKey
      )}`,
      {
        method: "POST",
        headers: { "Content-Type": "application/json" },
        body: JSON.stringify({
          contents: [{ parts: [{ text: prompt }] }],
          generationConfig: {
            temperature: 0.2,
            responseMimeType: "application/json",
          },
        }),
      }
    );

    if (!geminiRes.ok) {
      const errText = await geminiRes.text();
      return NextResponse.json(
        {
          error: `Gemini API HTTP ${geminiRes.status}: ${errText.slice(0, 240)}`,
        },
        { status: 502 }
      );
    }

    const data = await geminiRes.json();
    const rawText: string =
      data?.candidates?.[0]?.content?.parts?.[0]?.text || "";
    const cleaned = rawText
      .replace(/^```json\s*/i, "")
      .replace(/^```\s*/i, "")
      .replace(/```\s*$/i, "")
      .trim();

    const parsed = JSON.parse(cleaned);
    return NextResponse.json({
      ok: true,
      projectId: body.projectId || "default",
      data: parsed,
    });
  } catch (err) {
    const msg = err instanceof Error ? err.message : "Kesalahan server";
    return NextResponse.json({ error: msg }, { status: 500 });
  }
}