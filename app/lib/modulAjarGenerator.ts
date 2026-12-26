export interface KonteksKurikulumModul {
  jenisKurikulum?: string;
  jenjang?: string;
  mataPelajaran?: string;
  kelas?: string;
  fase?: string;
  semesterLabel?: string;
  capaianPembelajaran?: string;
  tpTerkait?: string[];
  materi: string;
  jp: number;
  jpPerMinggu: number;
  menitPerJp: number;
}

export interface PertemuanRencanaGenerik {
  ke: number;
  judul: string;
  tp: string;
  pendahuluanMenit: number;
  intiMenit: number;
  penutupMenit: number;
  pendekatan: string;
  langkahPendahuluan: string[];
  langkahInti: string[];
  langkahPenutup: string[];
}

export interface KontenModulGenerik {
  dimensiProfil: string;
  identifikasiPeserta: string;
  modelPendekatanMetode: string;
  saranaPrasarana: string;
  kondisiAwal: string;
  capaianPembelajaran: string;
  interdisipliner: string;
  pemahamanBermakna: string;
  pertanyaanPemantik: string;
  asesmen: string;
  atpDanIkpt: string;
  deepLearning: string;
  diferensiasi: string;
  pengayaan: string;
  remedial: string;
  refleksi: string;
  glosarium: string;
  daftarPustaka: string;
}

type DomainMapel = "praktik" | "numerasi" | "bahasa" | "seni" | "umum";

function deteksiDomainMapel(mapel: string): DomainMapel {
  const m = mapel.toLowerCase();
  if (
    /(fisika|kimia|biologi|ipa|informatika|tkj|rpl|kejuruan|praktik|bengkel|laboratorium)/.test(
      m
    )
  ) {
    return "praktik";
  }
  if (/(matematika|statistika|akuntansi|ekonomi|numerasi)/.test(m)) {
    return "numerasi";
  }
  if (/(bahasa|inggris|indonesia|arab|sastra|literasi)/.test(m)) {
    return "bahasa";
  }
  if (/(seni|budaya|musik|tari|rupa|teater|prakarya)/.test(m)) {
    return "seni";
  }
  return "umum";
}

function labelProfilSesuaiKurikulum(kurikulum: string): string {
  const k = kurikulum.toLowerCase();
  if (k.includes("kemenag") || k.includes("kbc") || k.includes("cinta")) {
    return "Profil Pelajar Rahmatan lil 'Alamin & nilai karakter/keagamaan sesuai kurikulum aktif";
  }
  if (k.includes("13") || k.includes("k13")) {
    return "Penguatan Pendidikan Karakter (PPK: religius, nasionalis, mandiri, gotong royong, integritas)";
  }
  return "Dimensi Profil Lulusan (keimanan & ketakwaan, kewargaan, penalaran kritis, kreativitas, kolaborasi, kemandirian, kesehatan, komunikasi)";
}

function istilahKompetensiSesuaiKurikulum(kurikulum: string): {
  cpLabel: string;
  tpLabel: string;
  iktpLabel: string;
} {
  const k = kurikulum.toLowerCase();
  if (k.includes("13") || k.includes("k13")) {
    return {
      cpLabel: "Kompetensi Inti & Kompetensi Dasar (KI/KD)",
      tpLabel: "Indikator Pencapaian Kompetensi & Tujuan Pembelajaran",
      iktpLabel: "Kriteria Ketuntasan Minimal (KKM) / Kriteria Ketercapaian",
    };
  }
  return {
    cpLabel: "Capaian Pembelajaran (CP)",
    tpLabel: "Tujuan Pembelajaran (TP)",
    iktpLabel: "Indikator Ketercapaian Tujuan Pembelajaran (IKTP)",
  };
}

export function bangunKontenModulGenerik(
  ctx: KonteksKurikulumModul
): KontenModulGenerik {
  const kurikulum = (ctx.jenisKurikulum || "Kurikulum Merdeka").trim();
  const jenjang = (ctx.jenjang || "Satuan Pendidikan").trim();
  const mapel = (ctx.mataPelajaran || "Mata Pelajaran").trim();
  const kelas = (ctx.kelas || "-").trim();
  const fase = (ctx.fase || "-").trim();
  const materi = ctx.materi.trim();
  const domain = deteksiDomainMapel(mapel);
  const istilah = istilahKompetensiSesuaiKurikulum(kurikulum);
  const profil = labelProfilSesuaiKurikulum(kurikulum);

  const alokasiDomain = {
    praktik: {
      sarana: `LKPD ${materi}, buku teks ${mapel}, alat/bahan atau simulasi virtual relevan, lembar observasi keselamatan kerja, laptop/perangkat digital, dan proyektor.`,
      inti: "Eksplorasi konsep, pengamatan/percobaan atau simulasi terarah, pencatatan & analisis data, diskusi kelompok, dan verifikasi hasil.",
      asesmen: `Diagnostik: pemetaan kesiapan & keselamatan.\nFormatif: LKPD, observasi praktik/sikap, kuis singkat.\nSumatif: tes tertulis, laporan/produk kerja, atau unjuk kinerja ${materi}.`,
    },
    numerasi: {
      sarana: `Lembar latihan bertingkat ${materi}, buku teks ${mapel}, alat peraga/grafik/kalkulator sesuai aturan jenjang, papan tulis/media visual, dan proyektor.`,
      inti: "Pemahaman masalah kontekstual, perumusan model/strategi penyelesaian, komputasi/pembuktian bertahap, diskusi antar-kelompok, dan generalisasi.",
      asesmen: `Diagnostik: tes prasyarat numerasi.\nFormatif: latihan terstruktur, ketepatan langkah penyelesaian, tanya jawab.\nSumatif: tes uraian/analisis kasus ${materi}.`,
    },
    bahasa: {
      sarana: `Teks/bahan bacaan atau audio-visual ${materi}, kamus/glosarium, LKPD komunikasi, perangkat pemutar audio, dan media presentasi.`,
      inti: "Menyimak/membaca kritis, identifikasi struktur & kosakata kunci, latihan produksi lisan/tulisan, umpan balik sejawat, dan revisi.",
      asesmen: `Diagnostik: pemetaan kemahiran awal.\nFormatif: latihan pemahaman, jurnal/draf, observasi partisipasi.\nSumatif: portofolio/teks/presentasi ${materi}.`,
    },
    seni: {
      sarana: `Contoh karya/referensi ${materi}, bahan & alat berkarya sesuai ketersediaan lokal, sketsa/naskah/partitur, ruang kerja, dan dokumentasi.`,
      inti: "Apresiasi & riset gagasan, perancangan karya, eksperimen teknik/medium, kurasi/latihan bersama, dan pameran/penampilan.",
      asesmen: `Diagnostik: pemetaan minat & kepekaan estetik.\nFormatif: sketsa/draf proses, catatan studio, umpan balik.\nSumatif: karya akhir, presentasi konsep, dan refleksi ${materi}.`,
    },
    umum: {
      sarana: `LKPD ${materi}, buku teks/sumber rujukan ${mapel}, media presentasi/studi kasus, catatan terstruktur, dan perangkat pendukung.`,
      inti: "Identifikasi masalah/fenomena, penelusuran referensi, diskusi analisis, penyusunan kesimpulan, dan presentasi.",
      asesmen: `Diagnostik: pemetaan awal.\nFormatif: LKPD, observasi diskusi, kuis.\nSumatif: tes tertulis, tugas terstruktur, atau proyek ${materi}.`,
    },
  }[domain];

  const cpText =
    ctx.capaianPembelajaran && ctx.capaianPembelajaran.trim().length > 0
      ? ctx.capaianPembelajaran.trim()
      : `Menyesuaikan ${istilah.cpLabel} resmi untuk ${mapel} pada ${jenjang} (Kelas ${kelas}${
          fase !== "-" ? `, Fase ${fase}` : ""
        }) semester ${ctx.semesterLabel || "aktif"}.`;

  return {
    dimensiProfil: `Pengembangan ${profil} yang diwujudkan secara kontekstual melalui pembelajaran ${materi}.`,
    identifikasiPeserta: `Sasaran: peserta didik ${jenjang}, Kelas ${kelas}${
      fase !== "-" ? ` (${fase})` : ""
    }, dengan keberagaman kesiapan awal, gaya belajar, dan kecepatan pemahaman pada ${materi}.`,
    modelPendekatanMetode: `Menyesuaikan karakteristik ${kurikulum} dan ${mapel}: pembelajaran berbasis masalah/inkuiri/proyek terstruktur dengan ${alokasiDomain.inti}`,
    saranaPrasarana: alokasiDomain.sarana,
    kondisiAwal: `Peserta didik memiliki bekal pengetahuan/pengalaman prasyarat sebelum ${materi}; potensi hambatan dipetakan melalui asesmen awal agar pendampingan tepat sasaran.`,
    capaianPembelajaran: cpText,
    interdisipliner: `Keterkaitan lintas disiplin sesuai konteks ${materi} (literasi, numerasi, pemanfaatan teknologi tepat guna, serta etika/nilai sosial-budaya).`,
    pemahamanBermakna: `Pemahaman ${materi} membekali peserta didik untuk menganalisis situasi nyata, mengambil keputusan yang logis, dan mempertanggungjawabkan hasilnya.`,
    pertanyaanPemantik: `1. Di mana dan bagaimana ${materi} dapat ditemukan dalam kehidupan sehari-hari?\n2. Masalah apa yang dapat diselesaikan lebih baik setelah memahami prinsip utama ${materi}?`,
    asesmen: alokasiDomain.asesmen,
    atpDanIkpt: `${istilah.tpLabel} & ${istilah.iktpLabel}: ketercapaian diukur melalui indikator ketuntasan per aspek (pemahaman konsep, penerapan/keterampilan, dan sikap kerja).`,
    deepLearning: `Penerapan prinsip pembelajaran mendalam (kesadaran penuh/mindful, kebermaknaan/meaningful, dan keterlibatan aktif/joyful) yang disesuaikan dengan ${kurikulum}.`,
    diferensiasi: `Konten: variasi tingkat kompleksitas bahan ajar ${materi}.\nProses: pendampingan bertingkat, kerja mandiri, atau kolaborasi kelompok.\nProduk: pilihan luaran sesuai kekuatan peserta didik (laporan, bagan/poster, presentasi, atau unjuk kerja).`,
    pengayaan: `1. Pendalaman analisis kasus atau masalah tingkat lanjut terkait ${materi}.\n2. Proyek mini atau penyusunan ringkasan kritis untuk dibagikan di kelas.`,
    remedial: `1. Reviu konsep prasyarat dan miskonsepsi utama pada ${materi}.\n2. Latihan terbimbing bertahap dan pendampingan sebaya sebelum evaluasi ulang.`,
    refleksi: `Peserta didik: mencatat bagian ${materi} yang paling dipahami, kendala yang dihadapi, dan rencana perbaikan.\nGuru: mengevaluasi ketepatan alokasi JP, efektivitas media/metode, dan tindak lanjut untuk pertemuan berikutnya.`,
    glosarium: `${materi} = Pokok bahasan pada ${mapel} yang dikaji sesuai alokasi waktu (${ctx.jp} JP) dan kebutuhan belajar peserta didik.`,
    daftarPustaka: `Dokumen resmi ${kurikulum}, Buku Panduan Guru & Siswa ${mapel} (${jenjang}), serta referensi pendukung yang relevan dengan ${materi}.`,
  };
}

export function bangunRencanaPertemuanGenerik(
  ctx: KonteksKurikulumModul
): PertemuanRencanaGenerik[] {
  const jumlahPertemuan = Math.max(
    1,
    Math.round(
      Math.max(1, Number(ctx.jp) || 1) / Math.max(1, Number(ctx.jpPerMinggu) || 1)
    )
  );
  const menitPerPertemuan =
    Math.max(1, Number(ctx.jpPerMinggu) || 1) *
    Math.max(25, Number(ctx.menitPerJp) || 45);
  const domain = deteksiDomainMapel(ctx.mataPelajaran || "");
  const tpList = ctx.tpTerkait && ctx.tpTerkait.length > 0 ? ctx.tpTerkait : [];

  const pendekatanRotasi = ["Mindful", "Meaningful", "Joyful"];

  const intiTemplate: Record<
    DomainMapel,
    (ke: number, materi: string) => string[]
  > = {
    praktik: (ke, materi) => [
      `Orientasi masalah & perumusan hipotesis/rencana kerja ${materi} (pertemuan ke-${ke})`,
      "Pelaksanaan pengamatan/percobaan/simulasi, pencatatan data, dan diskusi analisis",
    ],
    numerasi: (ke, materi) => [
      `Bedah contoh kontekstual & strategi penyelesaian ${materi} (pertemuan ke-${ke})`,
      "Latihan bertahap, pemeriksaan antar-peserta didik, dan verifikasi hasil",
    ],
    bahasa: (ke, materi) => [
      `Eksplorasi teks/model penggunaan ${materi} & kosakata kunci (pertemuan ke-${ke})`,
      "Latihan produksi/komunikasi terarah, umpan balik, dan penyempurnaan",
    ],
    seni: (ke, materi) => [
      `Apresiasi karya & eksplorasi gagasan/teknik ${materi} (pertemuan ke-${ke})`,
      "Praktik berkarya/berlatih, konsultasi proses, dan evaluasi karya sementara",
    ],
    umum: (ke, materi) => [
      `Kajian sumber & diskusi terarah topik ${materi} (pertemuan ke-${ke})`,
      "Sintesis argumen/temuan dan presentasi singkat hasil kelompok",
    ],
  };

  return Array.from({ length: jumlahPertemuan }, (_, idx) => {
    const ke = idx + 1;
    const pendahuluan = Math.max(5, Math.round(menitPerPertemuan * 0.12));
    const penutup = Math.max(5, Math.round(menitPerPertemuan * 0.12));
    const inti = Math.max(15, menitPerPertemuan - pendahuluan - penutup);

    const tpItem =
      tpList[idx % Math.max(1, tpList.length)] ||
      `Mencapai indikator ${ctx.materi} yang selaras dengan alokasi pertemuan ke-${ke}.`;

    const judul =
      jumlahPertemuan === 1
        ? `Pembelajaran & Asesmen ${ctx.materi}`
        : ke === 1
        ? `Pengantar & Konsep Dasar ${ctx.materi}`
        : ke === jumlahPertemuan
        ? `Penguatan, Asesmen & Refleksi ${ctx.materi}`
        : `Pendalaman & Penerapan ${ctx.materi} (Pertemuan ${ke})`;

    return {
      ke,
      judul,
      tp: tpItem,
      pendahuluanMenit: pendahuluan,
      intiMenit: inti,
      penutupMenit: penutup,
      pendekatan: pendekatanRotasi[idx % pendekatanRotasi.length],
      langkahPendahuluan: [
        "Salam, doa, dan pengecekan kehadiran",
        "Apersepsi/pemantik keterkaitan dengan materi sebelumnya",
        "Penyampaian tujuan & alur kegiatan",
      ],
      langkahInti: intiTemplate[domain](ke, ctx.materi),
      langkahPenutup: [
        "Simpulan bersama & refleksi singkat",
        "Umpan balik formatif & informasi kegiatan berikutnya",
      ],
    };
  });
}