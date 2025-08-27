// Impor library yang dibutuhkan
const express = require("express");
const multer = require("multer");
const fs = require("fs");
const PDFParser = require("pdf2json");
const xlsx = require("xlsx");
const path = require("path");

// Inisialisasi aplikasi Express
const app = express();
const PORT = 3000;

// Pastikan folder 'uploads' ada
const uploadDir = "uploads";
if (!fs.existsSync(uploadDir)) {
  fs.mkdirSync(uploadDir);
}

// Konfigurasi Multer untuk penyimpanan file sementara
const storage = multer.diskStorage({
  destination: (req, file, cb) => {
    cb(null, uploadDir);
  },
  filename: (req, file, cb) => {
    cb(null, Date.now() + "-" + file.originalname);
  },
});
const upload = multer({ storage: storage });

// Rute untuk menyajikan halaman HTML utama
app.get("/", (req, res) => {
  res.sendFile(path.join(__dirname, "index.html"));
});

// Rute utama untuk konversi file
app.post("/convert", upload.single("pdfFile"), (req, res) => {
  if (!req.file) {
    return res.status(400).send("Tidak ada file yang diunggah.");
  }

  const pdfPath = req.file.path;
  const excelPath = path.join(__dirname, "output-" + Date.now() + ".xlsx");
  const pdfParser = new PDFParser(this, 1);

  pdfParser.on("pdfParser_dataError", (errData) => {
    console.error(errData.parserError);
    cleanupFiles([pdfPath]);
    res.status(500).send("Gagal mem-parsing PDF.");
  });

  pdfParser.on("pdfParser_dataReady", (pdfData) => {
    try {
      const allPagesData = [];
      // Iterasi melalui setiap halaman PDF
      pdfData.Pages.forEach((page) => {
        // Heuristik: Kelompokkan teks berdasarkan koordinat Y (baris)
        const rows = {};
        page.Texts.forEach((text) => {
          const y = text.y; // Koordinat vertikal
          const textContent = decodeURIComponent(text.R[0].T).trim();

          if (!textContent) return;

          // Cari baris yang sudah ada di sekitar koordinat Y ini
          let foundRow = false;
          for (const rowY in rows) {
            // Toleransi untuk teks yang tidak sejajar sempurna
            if (Math.abs(rowY - y) < 0.2) {
              rows[rowY].push({ x: text.x, text: textContent });
              foundRow = true;
              break;
            }
          }

          if (!foundRow) {
            rows[y] = [{ x: text.x, text: textContent }];
          }
        });

        // Ubah objek baris menjadi array dan urutkan kolom berdasarkan koordinat X
        const pageData = Object.values(rows).map((row) => {
          return row.sort((a, b) => a.x - b.x).map((cell) => cell.text);
        });
        allPagesData.push(...pageData);
      });

      if (allPagesData.length === 0) {
        throw new Error("Tidak ada konten teks yang dapat diekstrak.");
      }

      // Membuat file Excel menggunakan SheetJS
      const workbook = xlsx.utils.book_new();
      const worksheet = xlsx.utils.aoa_to_sheet(allPagesData);
      xlsx.utils.book_append_sheet(workbook, worksheet, "Hasil Konversi");

      // Tulis file Excel ke disk
      xlsx.writeFile(workbook, excelPath);

      // Kirim file Excel ke pengguna untuk diunduh
      res.download(excelPath, "hasil_konversi.xlsx", (err) => {
        if (err) {
          console.error("Gagal mengirim file:", err);
        }
        // Hapus file sementara setelah diunduh
        cleanupFiles([pdfPath, excelPath]);
      });
    } catch (error) {
      console.error("Error saat memproses data:", error);
      cleanupFiles([pdfPath]);
      res.status(500).send("Terjadi kesalahan saat membuat file Excel: " + error.message);
    }
  });

  pdfParser.loadPDF(pdfPath);
});

// Fungsi untuk membersihkan file sementara
function cleanupFiles(files) {
  files.forEach((file) => {
    fs.unlink(file, (err) => {
      if (err) console.error(`Gagal menghapus file ${file}:`, err);
    });
  });
}

// Jalankan server
app.listen(PORT, () => {
  console.log(`Aplikasi berjalan di http://localhost:${PORT}`);
});
