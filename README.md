# Barang Dagangan — Flask App

Aplikasi manajemen barang dagangan berbasis **Flask + Python** yang membaca dan menulis langsung ke file **Excel (.xlsx)**.

## Struktur Proyek

```
gudang-app/
├── app.py              # Backend Flask + REST API
├── data.xlsx           # File Excel (data persisten)
├── requirements.txt
└── templates/
    └── index.html      # Frontend (HTML + Vanilla JS)
```

## Cara Menjalankan

### 1. Install dependensi

```bash
pip install -r requirements.txt
```

### 2. Jalankan server

```bash
python app.py
```

### 3. Buka browser

```
http://localhost:5000
```

---

## REST API Endpoints

| Method | Endpoint | Deskripsi |
|--------|----------|-----------|
| GET | `/api/barang` | Daftar semua barang |
| GET | `/api/barang?q=beras` | Cari barang |
| GET | `/api/barang?kategori=Sembako` | Filter kategori |
| POST | `/api/barang` | Tambah barang baru |
| PUT | `/api/barang/<kode>` | Update barang |
| DELETE | `/api/barang/<kode>` | Hapus barang |
| GET | `/api/stats` | Statistik ringkasan |

### Contoh request POST / PUT

```json
{
  "kode": "BRG-016",
  "nama": "Sirup Marjan 460ml",
  "kategori": "Minuman",
  "satuan": "Botol",
  "stok": 60,
  "harga_beli": 18000,
  "harga_jual": 25000
}
```

---

## Fitur

- **View**: tabel dengan search, filter kategori, dan sort
- **Add**: form tambah barang baru (validasi duplikat kode)
- **Edit**: update data langsung dari tabel
- **Delete**: hapus barang dengan konfirmasi
- **Auto-sync**: semua perubahan langsung tersimpan ke `data.xlsx`
- **Statistik**: total item, stok, nilai inventori, rata-rata margin
- **Indikator stok rendah**: stok < 50 ditampilkan merah

## Fitur Pengembangan Selanjutnya

- [ ] Login / autentikasi
- [ ] Export ke PDF
- [ ] Histori perubahan / audit log
- [ ] Multi-gudang / cabang
- [ ] Notifikasi stok menipis
