# PYBYMHD Extractor

Aplikasi untuk mengubah PDF laporan PYBYMHD menjadi file Excel yang siap diolah.

Developed by: Alfian Adi Pratama & Vindri Natasha Wiloso

![Tampilan utama aplikasi](gambar_panduan/Home%20Screen.png)

---

## Daftar Isi

1. [Cara Install](#cara-install)
2. [Cara Menggunakan](#cara-menggunakan)

---

## Cara Install

### 1. Jalankan installer

Klik dua kali file `Setup_PYBYMHD_Extractor_v1.0.exe`.

> Jika muncul peringatan **"Windows protected your PC"**, klik **More info**, lalu **Run anyway**.

### 2. Pilih lokasi instalasi

Secara default, aplikasi akan diinstall di folder berikut:

```
C:\Users\<nama user>\AppData\Local\Programs\PYBYMHD Extractor
```

Lokasi ini tidak membutuhkan izin admin. Klik **Browse...** jika ingin memilih folder lain, lalu klik **Next**.

![Pilih lokasi instalasi](gambar_panduan/1.png)

### 3. Buat shortcut di Desktop

Centang **Buat shortcut di Desktop** jika ingin aplikasi bisa dibuka langsung dari Desktop, lalu klik **Next**.

![Buat shortcut di Desktop](gambar_panduan/2.png)

### 4. Mulai instalasi

Periksa kembali lokasi instalasi dan pilihan shortcut. Jika sudah sesuai, klik **Install**.

![Siap install](gambar_panduan/3.png)

### 5. Tunggu proses instalasi

Tunggu hingga progress bar selesai.

![Proses instalasi](gambar_panduan/4.png)

### 6. Instalasi selesai

Biarkan opsi **Jalankan PYBYMHD Extractor** tercentang jika ingin langsung membuka aplikasi, lalu klik **Finish**.

![Instalasi selesai](gambar_panduan/5.png)

Setelah itu, aplikasi bisa dibuka dari shortcut di Desktop atau dari Start Menu.

---

## Cara Menggunakan

### 1. Buka aplikasi

Buka **PYBYMHD Extractor** dari shortcut di Desktop atau dari Start Menu, lalu klik **Extract Data**.

![Halaman utama](gambar_panduan/7.png)

### 2. Pilih file PDF

Di halaman **Extract Data**, klik **Pilih PDF**, lalu pilih file laporan yang ingin di-convert. Satu kali proses hanya untuk satu file.

![Halaman Extract Data](gambar_panduan/8.png)

### 3. Periksa jenis laporan

Setelah file dipilih, **Jenis laporan** akan terisi otomatis sesuai nama file. Jika tidak sesuai, pilih jenis yang benar dari dropdown.

| Jenis Laporan                       | Contoh Nama File                              |
| ----------------------------------- | --------------------------------------------- |
| Inbound Kantung Rekap               | `Inbound Kantung Rekap - Nov.pdf`             |
| Outbound Despatch                   | `Outbound Despatc - Nov.pdf`                  |
| Inbound Kantung Rincian Range (EMS) | `Inbound Kantung Rincian Range EMS - Nov.pdf` |

![File dipilih](gambar_panduan/9.png)

### 4. Klik Convert dan pilih folder tujuan

Klik **Convert**, lalu pilih folder untuk menyimpan hasil.

### 5. Tunggu proses selesai

Selama proses berjalan, tombol berubah menjadi **Memproses...** dan progresnya tampil di kotak log. File berukuran besar (misalnya EMS) membutuhkan waktu lebih lama.

![Proses berjalan](gambar_panduan/10.png)

### 6. Buka hasil

Jika proses selesai, akan muncul pemberitahuan dan lokasi file hasil ditampilkan di kotak log. Klik **Buka Folder Hasil** untuk membuka folder tersebut.

> Jika muncul **PERINGATAN: Periksa sheet Validasi**, berarti ada selisih atau nilai kosong antara data detail dan total di PDF. Cek sheet **Validasi** pada file Excel hasil.

![Proses selesai](gambar_panduan/11.png)

### File yang dihasilkan

Setiap PDF menghasilkan 3 file:

| File                                | Keterangan                            |
| ----------------------------------- | ------------------------------------- |
| `<nama PDF> - Converted_Rekap.xlsx` | File utama berisi semua sheet         |
| `<nama PDF> - Converted_Detail.csv` | Data detail dalam format CSV          |
| `<nama PDF> - Converted_Full.csv`   | Seluruh baris tabel sesuai urutan PDF dalam format CSV |

Untuk laporan EMS, data yang siap diolah berada di sheet **Clean Data**.

---

**Versi:** 1.0
