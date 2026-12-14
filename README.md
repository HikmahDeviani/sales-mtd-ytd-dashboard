# MTD & YTD: Tahun Ini vs Tahun Lalu

Aplikasi Streamlit untuk membandingkan revenue Room & Banquet tahun ini dengan tahun lalu.
Data dibaca dari sheet **Database** di file Excel template GROUP MOVEMENT & SALES TARGET.

## Cara menjalankan (sekali setup)

Buka Anaconda Prompt, masuk ke folder ini, lalu jalankan:

```
pip install -r requirements.txt
streamlit run app.py
```

Browser akan terbuka otomatis di http://localhost:8501.

## Cara pakai

1. Di panel kiri, upload file Excel. Bisa lebih dari satu file sekaligus,
   misalnya file data 2026 dan file Template Input 2027.
2. Pilih **Tanggal acuan**.
   - MTD = tanggal 1 bulan itu sampai tanggal acuan.
   - YTD = 1 Januari sampai tanggal acuan.
   - Tahun lalu dihitung dengan rentang tanggal yang sama.
3. Pilih booking yang dihitung (Definite, Actual saja, atau semua status), lalu filter Sales dan Business Type kalau perlu.
4. Lihat tab **MTD**, **YTD**, **Per bulan**, dan **Rincian**. Data rincian bisa di-download sebagai CSV.

## Aturan perhitungan

- Room Revenue dihitung di bulan **Check In**. Banquet Revenue dihitung di bulan **Start** acara.
- **Actual** = booking Definite yang tanggal selesainya sudah lewat tanggal acuan.
- **OTB** = booking Definite yang belum lewat tanggal acuan.
- Kalau kolom Room Revenue atau Banquet Revenue kosong, aplikasi menghitungnya dengan rumus yang sama seperti di Excel.
