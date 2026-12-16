# Penyesuaian Stok

Aplikasi Streamlit untuk menghitung penyesuaian stok semua barang
sekaligus dan membuat file template impor Accurate (Minus, Plus, dan
gabungan).

Rumus: `Selisih = Stok Opname - (Stok Awal + Mutasi Masuk - Mutasi Keluar)`.
Selisih minus menjadi Pengurangan, plus menjadi Penambahan, nol tidak
masuk template.

## Alur aplikasi

1. **Mentahan Yang Di Upload** — kuantitas barang per gudang (stok
   awal), mutasi per gudang, hasil stok opname.
2. **Master Data dan Harga** — daftar barang dan jasa (pemetaan kode
   client ke kode Accurate dan satuan), harga faktur pembelian
   (biaya satuan dari kolom `Sum of Rata Rata`), kuantitas per gudang
   sebagai referensi pengecekan, dan template periode sebelumnya
   (Minus dan Plus boleh di-upload sekaligus) sebagai cadangan biaya
   satuan untuk barang yang tidak ada di faktur pembelian.
3. **Hasil** — ringkasan, tabel Minus/Plus yang bisa diedit, unduhan
   template dan laporan pengecekan.

Nama yang berbeda penulisan antar file dicocokkan setelah normalisasi
dan ditampilkan di daftar konfirmasi. Baris nama bermasalah ditaruh di
bawah pada output; aman selama stok opname-nya kosong atau 0, warning
bila terisi lebih dari 0.

## Menjalankan lokal (Windows)

Klik dua kali `jalankan.bat`, atau:

```bat
py -m pip install -r requirements.txt
py -m streamlit run app.py
```

## Deploy ke Streamlit Community Cloud

1. Buat repository GitHub **private**, lalu upload isi folder ini
   (file `app.py` harus berada di root repository).
2. Buka share.streamlit.io, masuk, hubungkan akun GitHub.
3. Pilih **Create app**, pilih repository, branch `main`, dan file
   `app.py`, lalu **Deploy**.
4. Repository private menghasilkan aplikasi private. Undang viewer
   lewat tombol **Share** dengan email mereka.

## Keamanan data

- `.gitignore` memblokir file Excel/CSV/ZIP agar data kerja tidak ikut
  ter-upload ke GitHub. Hanya `data-contoh/` (data sintetis untuk
  demo) yang dikecualikan.
- File yang di-upload ke aplikasi versi cloud diproses di server
  Streamlit. Untuk data client asli, jalankan aplikasi secara lokal.
- Demo ke orang lain cukup memakai file di `data-contoh/`.
