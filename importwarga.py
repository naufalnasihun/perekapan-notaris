import sqlite3

conn = sqlite3.connect("dataajb.db")
cursor = conn.cursor()

cursor.execute("""
    CREATE TABLE IF NOT EXISTS warga (
        no_telp TEXT PRIMARY KEY,
        nama_pegawai TEXT,
        nomor_akta TEXT,
        tanggal TEXT,
        nama_penyerah TEXT,
        alamat_penyerah TEXT,
        nik_penyerah TEXT,
        nama_penerima TEXT,
        alamat_penerima TEXT,
        nik_penerima TEXT,
        nomor_hak TEXT,
        letak_tanah TEXT,
        luas_tanah TEXT,
        luas_bangunan TEXT,
        harga_transaksi TEXT,
        data_lengkap TEXT
    )
""")
conn.commit()
print("Tabel berhasil dibuat/diperbarui")
conn.close()
