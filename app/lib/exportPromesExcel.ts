import ExcelJS from "exceljs";

export interface BulanPromesExcel {
  nama: string;
  minggu: number[];
}

export interface BarisPromesExcel {
  noLabel: string;
  materi: string;
  jenis: "materi" | "asesmen" | "cadangan";
  mingguNilai: number[];
}

export interface ExportPromesExcelParams {
  namaSekolah: string;
  alamatSekolah: string;
  npsn?: string;
  logoDataUrl?: string;
  mataPelajaran: string;
  kelasFase: string;
  semester: "1" | "2";
  labelSemester: string;
  tahunAjaran: string;
  kotaTanggal: string;
  namaGuru: string;
  nipGuru?: string;
  bulanList: BulanPromesExcel[];
  rows: BarisPromesExcel[];
  keterangan: string[];
}

function colLetter(colIdx: number): string {
  let n = colIdx;
  let s = "";
  while (n > 0) {
    const mod = (n - 1) % 26;
    s = String.fromCharCode(65 + mod) + s;
    n = Math.floor((n - 1) / 26);
  }
  return s;
}

export async function exportPromesExcel(params: ExportPromesExcelParams) {
  const {
    namaSekolah,
    alamatSekolah,
    npsn,
    logoDataUrl,
    mataPelajaran,
    kelasFase,
    semester,
    labelSemester,
    tahunAjaran,
    kotaTanggal,
    namaGuru,
    nipGuru,
    bulanList,
    rows,
    keterangan,
  } = params;

  const wb = new ExcelJS.Workbook();
  const ws = wb.addWorksheet(`Promes Sem ${semester}`, {
    views: [{ showGridLines: true }],
    pageSetup: {
      paperSize: 9,
      orientation: "landscape",
      fitToPage: true,
      fitToWidth: 1,
      fitToHeight: 1,
      margins: {
        left: 0.35,
        right: 0.35,
        top: 0.35,
        bottom: 0.35,
        header: 0.2,
        footer: 0.2,
      },
    },
  });

  const weekCols = Math.max(
    1,
    bulanList.reduce((acc, b) => acc + b.minggu.length, 0)
  );
  const totalCols = 3 + weekCols;
  const lastCol = colLetter(totalCols);

  const thin = { style: "thin" as const, color: { argb: "FF000000" } };
  const med = { style: "medium" as const, color: { argb: "FF000000" } };
  const doubleBot = { style: "double" as const, color: { argb: "FF000000" } };
  const gridBorder = { top: thin, bottom: thin, left: thin, right: thin };
  const totalBorder = { top: med, bottom: doubleBot, left: thin, right: thin };

  ws.mergeCells(`A1:${lastCol}1`);
  ws.getCell("A1").value = namaSekolah.toUpperCase();
  ws.getCell("A1").font = { name: "Times New Roman", size: 14, bold: true };
  ws.getCell("A1").alignment = { horizontal: "center", vertical: "middle" };
  ws.getRow(1).height = 24;

  ws.mergeCells(`A2:${lastCol}2`);
  ws.getCell("A2").value = alamatSekolah;
  ws.getCell("A2").font = { name: "Times New Roman", size: 10 };
  ws.getCell("A2").alignment = { horizontal: "center", vertical: "middle" };
  ws.getRow(2).height = 18;

  ws.mergeCells(`A3:${lastCol}3`);
  ws.getCell("A3").value = npsn ? `NPSN: ${npsn}` : "";
  ws.getCell("A3").font = { name: "Times New Roman", size: 9.5 };
  ws.getCell("A3").alignment = { horizontal: "center", vertical: "middle" };
  ws.getRow(3).height = 18;
  for (let c = 1; c <= totalCols; c++) {
    ws.getCell(3, c).border = { bottom: doubleBot };
  }

  if (logoDataUrl && /^data:image\/(png|jpeg|jpg);base64,/i.test(logoDataUrl)) {
    const ext = logoDataUrl.toLowerCase().includes("png") ? "png" : "jpeg";
    const base64 = logoDataUrl.split(",")[1];
    const imageId = wb.addImage({ base64, extension: ext });
    ws.addImage(imageId, { tl: { col: 0.2, row: 0.2 }, ext: { width: 56, height: 56 } });
  }

  ws.getRow(4).height = 8;

  ws.mergeCells(`A5:${lastCol}5`);
  ws.getCell("A5").value = "PROGRAM SEMESTER";
  ws.getCell("A5").font = { name: "Times New Roman", size: 13, bold: true };
  ws.getCell("A5").alignment = { horizontal: "center", vertical: "middle" };
  ws.getRow(5).height = 24;
  ws.getRow(6).height = 8;

  const meta: [string, string][] = [
    ["Nama Sekolah", namaSekolah],
    ["Mata Pelajaran", mataPelajaran],
    ["Kelas/Fase", kelasFase],
    ["Semester", labelSemester],
    ["Tahun Pelajaran", tahunAjaran],
  ];
  meta.forEach(([k, v], i) => {
    const r = 7 + i;
    ws.getCell(r, 1).value = k;
    ws.getCell(r, 1).font = { name: "Times New Roman", size: 10.5, bold: true };
    ws.getCell(r, 2).value = ":";
    ws.getCell(r, 2).alignment = { horizontal: "center", vertical: "middle" };
    ws.getCell(r, 2).font = { name: "Times New Roman", size: 10.5, bold: true };
    ws.getCell(r, 3).value = v;
    ws.getCell(r, 3).font = { name: "Times New Roman", size: 10.5 };
    ws.getRow(r).height = 18;
  });

  ws.getRow(12).height = 8;

  const hStart = 13;
  ws.mergeCells(`A${hStart}:A${hStart + 2}`);
  ws.mergeCells(`B${hStart}:B${hStart + 2}`);
  ws.mergeCells(`C${hStart}:C${hStart + 2}`);
  ws.mergeCells(`D${hStart}:${lastCol}${hStart}`);

  ws.getCell(`A${hStart}`).value = "NO";
  ws.getCell(`B${hStart}`).value = "Materi";
  ws.getCell(`C${hStart}`).value = "Alokasi Waktu";
  ws.getCell(`D${hStart}`).value = "Bulan";

  ws.getRow(hStart).height = 22;
  ws.getRow(hStart + 1).height = 20;
  ws.getRow(hStart + 2).height = 18;

  let mCursor = 4;
  bulanList.forEach((b) => {
    const len = Math.max(1, b.minggu.length);
    const startL = colLetter(mCursor);
    const endL = colLetter(mCursor + len - 1);
    if (len > 1) ws.mergeCells(`${startL}${hStart + 1}:${endL}${hStart + 1}`);
    ws.getCell(hStart + 1, mCursor).value = b.nama;

    b.minggu.forEach((m, idx) => {
      ws.getCell(hStart + 2, mCursor + idx).value = m;
    });
    mCursor += len;
  });

  for (let r = hStart; r <= hStart + 2; r++) {
    for (let c = 1; c <= totalCols; c++) {
      const cell = ws.getCell(r, c);
      cell.alignment = { horizontal: "center", vertical: "middle", wrapText: true };
      cell.border = gridBorder;
      cell.fill = {
        type: "pattern",
        pattern: "solid",
        fgColor: {
          argb: r === hStart ? "FFDCE6F1" : r === hStart + 1 ? "FFEDF2F7" : "FFF8FAFC",
        },
      };
      cell.font = {
        name: "Times New Roman",
        size: r === hStart + 2 ? 8.5 : 9.5,
        bold: true,
      };
    }
  }

  const bodyStart = hStart + 3;
  rows.forEach((rowItem, i) => {
    const r = bodyStart + i;
    const isAsesmen =
      rowItem.jenis === "asesmen" || rowItem.noLabel.trim().toLowerCase() === "asesmen";

    ws.getCell(r, 1).value = rowItem.noLabel;
    ws.getCell(r, 2).value = rowItem.materi;
    ws.getCell(r, 3).value = { formula: `SUM(D${r}:${lastCol}${r})` };

    for (let w = 0; w < weekCols; w++) {
      const val = Number(rowItem.mingguNilai[w]) || 0;
      if (val > 0) ws.getCell(r, 4 + w).value = val;
    }

    const lines = Math.max(1, Math.ceil((rowItem.materi || "").length / 34));
    ws.getRow(r).height = isAsesmen ? 22 : Math.max(22, lines * 15 + 6);

    const zebra = !isAsesmen && Math.floor(i / 2) % 2 === 1;
    for (let c = 1; c <= totalCols; c++) {
      const cell = ws.getCell(r, c);
      cell.border = gridBorder;
      if (isAsesmen) {
        cell.fill = { type: "pattern", pattern: "solid", fgColor: { argb: "FFFEF9C3" } };
        cell.font = { name: "Times New Roman", size: 9, bold: true, italic: c <= 2 };
      } else {
        if (zebra && c > 3) {
          cell.fill = { type: "pattern", pattern: "solid", fgColor: { argb: "FFFAFBFD" } };
        }
        cell.font = { name: "Times New Roman", size: 9.5, bold: c === 1 || c === 3 };
      }

      cell.alignment =
        c === 2
          ? { horizontal: "left", vertical: "middle", wrapText: true }
          : { horizontal: "center", vertical: "middle" };

      if (c === 3) cell.numFmt = '0" JP"';
      else if (c > 3) cell.numFmt = "#,##0";
    }
  });

  const totalRow = bodyStart + rows.length;
  ws.mergeCells(`A${totalRow}:B${totalRow}`);
  ws.getCell(totalRow, 1).value = "Total";
  ws.getCell(totalRow, 3).value = { formula: `SUM(C${bodyStart}:C${totalRow - 1})` };
  for (let c = 4; c <= totalCols; c++) {
    const colL = colLetter(c);
    ws.getCell(totalRow, c).value = { formula: `SUM(${colL}${bodyStart}:${colL}${totalRow - 1})` };
  }
  ws.getRow(totalRow).height = 24;

  for (let c = 1; c <= totalCols; c++) {
    const cell = ws.getCell(totalRow, c);
    cell.border = totalBorder;
    cell.fill = { type: "pattern", pattern: "solid", fgColor: { argb: "FFE2E8F0" } };
    cell.font = { name: "Times New Roman", size: 10, bold: true };
    cell.alignment = { horizontal: "center", vertical: "middle" };
    if (c === 3) cell.numFmt = '0" JP"';
    else if (c > 3) cell.numFmt = "#,##0";
  }

  const footStart = totalRow + 2;
  const ttdStartCol = Math.max(4, totalCols - 3);
  const ttdStartL = colLetter(ttdStartCol);
  const ketEndL = colLetter(ttdStartCol - 1);

  const leftLines = ["KETERANGAN:", ...keterangan.map((k) => `• ${k}`)];
  const rightLines = [
    kotaTanggal,
    "Guru Mata Pelajaran",
    "",
    "",
    namaGuru,
    ...(nipGuru ? [`NIP. ${nipGuru}`] : []),
  ];
  const maxFoot = Math.max(leftLines.length, rightLines.length);

  for (let i = 0; i < maxFoot; i++) {
    const r = footStart + i;
    ws.getRow(r).height = 18;

    if (leftLines[i]) {
      ws.mergeCells(`A${r}:${ketEndL}${r}`);
      const lc = ws.getCell(r, 1);
      lc.value = leftLines[i];
      lc.font = { name: "Times New Roman", size: i === 0 ? 10 : 9.5, bold: i === 0 };
      lc.alignment = { horizontal: "left", vertical: "middle" };
    }

    if (rightLines[i]) {
      ws.mergeCells(`${ttdStartL}${r}:${lastCol}${r}`);
      const rc = ws.getCell(r, ttdStartCol);
      rc.value = rightLines[i];
      const isName = rightLines[i] === namaGuru;
      rc.font = {
        name: "Times New Roman",
        size: isName ? 10.5 : 10,
        bold: isName,
        underline: isName,
      };
      rc.alignment = { horizontal: "center", vertical: "middle" };
    }
  }

  ws.getColumn(1).width = 11;
  ws.getColumn(2).width = 38;
  ws.getColumn(3).width = 14;
  for (let c = 4; c <= totalCols; c++) {
    ws.getColumn(c).width = 4.3;
  }

  const buffer = await wb.xlsx.writeBuffer();
  const blob = new Blob([buffer], {
    type: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
  });
  const url = URL.createObjectURL(blob);
  const a = document.createElement("a");
  const safeMapel = mataPelajaran.replace(/[^a-zA-Z0-9_-]+/g, "_");
  a.href = url;
  a.download = `PROGRAM_SEMESTER_${semester}_${safeMapel}_${tahunAjaran.replace("/", "-")}_RAPI.xlsx`;
  document.body.appendChild(a);
  a.click();
  a.remove();
  setTimeout(() => URL.revokeObjectURL(url), 3000);
}