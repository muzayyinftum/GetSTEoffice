# Get ST e-Office UM

Get STE e-Office UM adalah aplikasi Python berbasis terminal untuk mengambil data surat dari E-Office Universitas Negeri Malang, kemudian mengekspor kegiatan berjenis **Surat Tugas** atau **Keputusan** ke dalam file Excel (`.xlsx`).

## Fitur

- Login ke E-Office UM melalui SSO UM.
- Mengambil data surat masuk secara otomatis.
- Memfilter kegiatan berdasarkan rentang tanggal.
- Menyaring kegiatan berjenis Surat Tugas dan Keputusan.
- Mengekspor data ke Excel dengan kolom nomor, NIP, nama, kegiatan, dan tautan surat.
- Menyediakan dialog pemilihan lokasi penyimpanan dan notifikasi hasil ekspor.

## Kolom File Excel

| Kolom    | Isi                                           |
| -------- | --------------------------------------------- |
| No       | Nomor urut kegiatan                           |
| NIP      | NIP yang dimasukkan saat menjalankan program  |
| Nama     | Nama yang dimasukkan saat menjalankan program |
| Kegiatan | Isi atau keterangan kegiatan                  |
| Link     | Tautan surat pada E-Office UM                 |

## Persyaratan

- Windows
- Python 3.10 atau lebih baru
- Akun SSO Universitas Negeri Malang
- Paket Python:
  - `requests`
  - `openpyxl`

## Instalasi

1. Clone repository ini:

```powershell
git clone https://github.com/muzayyinftum/GetSTEoffice.git
cd GetSTEoffice
```

2. Buat dan aktifkan virtual environment:

```powershell
py -m venv .venv
.venv\Scripts\Activate.ps1
```

3. Instal dependensi:

```powershell
python -m pip install requests openpyxl
```

## Cara Menjalankan

Jalankan script dari terminal:

```powershell
python get_st_eoffice.py
```

Masukkan data yang diminta:

1. `START_DATE (YYYY-MM-DD)` — tanggal awal periode.
2. `END_DATE (YYYY-MM-DD)` — tanggal akhir periode.
3. `Nama` — nama yang akan ditulis pada file Excel.
4. `NIP` — NIP yang akan ditulis pada file Excel.
5. `Username SSO` — username akun SSO UM.
6. `Password SSO` — password akun SSO UM.

Setelah login berhasil dan data selesai diambil, pilih lokasi serta nama file Excel melalui dialog penyimpanan.

Contoh input:

```text
START_DATE (YYYY-MM-DD): 2026-01-01
END_DATE (YYYY-MM-DD): 2026-12-31
Nama: Moh. Muzayyin Amrulloh
NIP: 198001012010121001
Username SSO: username_um
Password SSO (hidden):
```

File Excel default memiliki nama `kegiatan.xlsx`.

## Output

Program menampilkan ringkasan hasil ekspor, seperti:

```text
Jumlah kegiatan : 25
Penyimpanan     : C:\Users\User\Documents\kegiatan.xlsx
```

Kolom **Link** pada Excel berupa hyperlink langsung ke surat pada E-Office UM.

## Catatan Keamanan

- Password dimasukkan dengan tampilan tersembunyi menggunakan `getpass`.
- Password tidak disimpan ke file atau ditulis ke file Excel.
- Gunakan akun dan akses sesuai dengan ketentuan Universitas Negeri Malang.

## Penanganan Masalah

### Login SSO gagal

Periksa kembali username dan password SSO. Pastikan akun dapat digunakan untuk login ke E-Office UM.

### Respons bukan JSON

Pastikan koneksi internet aktif dan sesi E-Office UM masih valid. Coba jalankan kembali program.

### Python tidak mengenali modul

Aktifkan virtual environment dan instal ulang dependensi:

```powershell
python -m pip install requests openpyxl
```

### Dialog penyimpanan tidak muncul

Pastikan script dijalankan pada lingkungan Windows desktop dan terminal memiliki akses ke GUI.

## Lisensi

Proyek ini dilisensikan di bawah [MIT License](LICENSE).
