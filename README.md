# Customer Insight & Financial Dashboard

Dashboard analisis pelanggan dan keuangan pada Waroeng Soerabi dan Bakso Setiabudhi Bandung.

## Deskripsi Project

Project ini merupakan aplikasi dashboard berbasis Streamlit yang digunakan untuk menampilkan hasil analisis ulasan pelanggan serta informasi keuangan usaha.

Aplikasi mengintegrasikan hasil analisis sentimen menggunakan IndoBERT dan pemodelan topik menggunakan BERTopic untuk membantu memahami persepsi pelanggan terhadap produk dan layanan.

## Fitur Utama

- **Dashboard:** Menampilkan ringkasan informasi usaha.
- **Katalog Menu:** Menampilkan daftar menu dan harga.
- **Promo Bundling:** Membantu membuat paket promo menu.
- **Dataset & Ulasan:** Menampilkan data ulasan pelanggan.
- **Sentiment Analysis:** Menampilkan hasil klasifikasi sentimen positif, negatif, dan netral.
- **Topic Modeling:** Menampilkan hasil pemodelan topik menggunakan BERTopic.
- **Customer Insights:** Menampilkan informasi dan pola persepsi pelanggan.
- **Keuangan:** Menampilkan pemasukan, pengeluaran, dan keuntungan.
- **Riwayat Transaksi:** Menampilkan catatan transaksi.

## Teknologi yang Digunakan

- Python
- Streamlit
- Pandas
- NumPy
- Plotly
- SQLite
- IndoBERT
- BERTopic

## Instalasi

1. Clone repository:

   ```bash
   git clone https://github.com/USERNAME/NAMA-REPOSITORY.git
   ```

2. Masuk ke folder project:

   ```bash
   cd NAMA-REPOSITORY
   ```

3. Buat virtual environment:

   ```bash
   python -m venv venv
   ```

4. Aktifkan virtual environment di Windows:

   ```bash
   venv\Scripts\activate
   ```

5. Install library:

   ```bash
   pip install -r requirements.txt
   ```

## Menjalankan Aplikasi

Jalankan perintah berikut di terminal:

```bash
streamlit run app.py
```

Aplikasi akan terbuka melalui browser.

## Struktur Folder

```text
project/
│
├── app.py
├── README.md
├── requirements.txt
├── Menu Warung Setiabudhi.xlsx
├── hasil_analisis_penelitian.xlsx
├── dataset_menu_final.csv
├── hasil_integrasi_indobert_bertopic.csv
├── informasi_topik.csv
├── sentimen_berdasarkan_topik.csv
├── hasil_ulasan_bertopik.csv
│
├── assets/
│   └── menu_images/
│
└── transactions.db
```

*Catatan: Sesuaikan struktur folder dengan file yang benar-benar ada di repository.*

## Tujuan Project

Project ini dikembangkan untuk membantu menyajikan informasi hasil analisis pelanggan dan kondisi keuangan usaha dalam satu dashboard interaktif, sehingga informasi dapat dipahami dengan lebih mudah.
