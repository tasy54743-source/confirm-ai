import io
import pandas as pd
from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.shared import Pt


def get_sample_datasets() -> dict[str, pd.DataFrame]:
    """Menyediakan 2 dataset sampel siap pakai & siap download (Piutang & Utang)."""
    cols = [
        "id_akun", "nama_pihak_ketiga", "email_kontak", "tanggal_cut_off",
        "umur_hari", "saldo_buku_besar", "status_konfirmasi",
        "saldo_balasan", "keterangan_balasan"
    ]

    # Skenario 1: Konfirmasi Piutang Usaha (Accounts Receivable)
    data_ar = [
        ["AR-001", "PT Cahaya Abadi", "finance@cahayaabadi.co.id", "2026-10-31", 15, 75000000, "Dibalas", 75000000, "Saldo sesuai dengan catatan pembukuan kami."],
        ["AR-002", "CV Maju Jaya", "akuntansi@majujaya.id", "2026-10-31", 45, 120000000, "Dibalas", 95000000, "Pembayaran sebesar Rp 25.000.000 sudah ditransfer tanggal 30 Okt via bank (in transit)."],
        ["AR-003", "PT Sentosa Makmur", "ap@sentosamakmur.com", "2026-10-31", 72, 85000000, "Dibalas", 70000000, "Ada retur barang rusak senilai Rp 15.000.000 yang sudah dikirim balik ke gudang."],
        ["AR-004", "Toko Berkah Mandiri", "berkah.mandiri@gmail.com", "2026-10-31", 95, 150000000, "Belum Merespons", 0, ""],
        ["AR-005", "PT Global Tech", "billing@globaltech.co.id", "2026-10-31", 25, 60000000, "Dibalas", 57000000, "Kami memotong diskon pelunasan cepat dan PPh Pasal 23 sebesar Rp 3.000.000."],
        ["AR-006", "CV Sinar Harapan", "admin@sinarharapan.id", "2026-10-31", 65, 92000000, "Belum Merespons", 0, ""],
        ["AR-007", "PT Mitra Utama", "finance@mitrautama.co.id", "2026-10-31", 10, 45000000, "Dibalas", 45000000, "Confirmed match."],
        ["AR-008", "UD Karya Bersama", "karyabersama@yahoo.com", "2026-10-31", 40, 50000000, "Dibalas", 40000000, "Menurut catatan kami invoice nomor 089 tercatat ganda di sistem Anda."],
    ]

    # Skenario 2: Konfirmasi Utang Usaha (Accounts Payable)
    data_ap = [
        ["AP-001", "PT Supplier Nusantara", "ar@suppliernusantara.co.id", "2026-10-31", 20, 110000000, "Dibalas", 110000000, "Saldo piutang kami sesuai."],
        ["AP-002", "CV Logistik Cepat", "tagihan@logistikcepat.id", "2026-10-31", 50, 40000000, "Dibalas", 52000000, "Terdapat pengiriman tambahan akhir bulan sebesar Rp 12.000.000 yang belum Anda catat."],
        ["AP-003", "PT Bahan Baku Prima", "finance@bbprima.co.id", "2026-10-31", 80, 95000000, "Belum Merespons", 0, ""],
        ["AP-004", "PT Solusi Digital", "billing@solusidigital.id", "2026-10-31", 12, 30000000, "Dibalas", 30000000, "Sesuai."],
        ["AP-005", "CV Kemasan Indah", "admin@kemasanindah.com", "2026-10-31", 35, 65000000, "Dibalas", 70000000, "Pelunasan Rp 5.000.000 baru masuk rekening kami tanggal 2 November (cek dalam perjalanan)."],
    ]

    return {
        "Piutang Usaha (Accounts Receivable)": pd.DataFrame(data_ar, columns=cols),
        "Utang Usaha (Accounts Payable)": pd.DataFrame(data_ap, columns=cols),
    }


def classify_exception_reason(keterangan: str, selisih: float) -> tuple[str, str]:
    """Mengklasifikasikan penyebab eksepsi dan rekomendasi tindak lanjut auditor."""
    teks = str(keterangan).lower()

    if any(k in teks for k in ["transit", "transfer", "cek dalam perjalanan", "baru masuk", "november"]):
        return (
            "In-Transit Payment (Beda Waktu)",
            "Verifikasi rekening koran bulan berikutnya untuk memastikan dana masuk/keluar."
        )
    elif any(k in teks for k in ["retur", "rusak", "kembali", "kirim balik"]):
        return (
            "Retur / Klaim Barang",
            "Periksa Nota Kredit (Credit Memo) dan bukti penerimaan barang retur di gudang."
        )
    elif any(k in teks for k in ["diskon", "potongan", "pph", "pajak"]):
        return (
            "Potongan Harga / Pemotongan Pajak",
            "Minta bukti potong PPh atau otorisasi diskon penjualan/pembelian."
        )
    elif any(k in teks for k in ["ganda", "belum Anda catat", "salah", "invoice", "pengiriman tambahan"]):
        return (
            "Kesalahan Pencatatan / Cut-Off",
            "Periksa dokumen surat jalan & faktur untuk penyesuaian jurnal (Audit Adjustment)."
        )
    else:
        return (
            "Eksepsi Lainnya (Perlu Investigasi)",
            "Lakukan rekonsiliasi rincian mutasi transaksi dengan pihak ketiga."
        )


def categorize_aging(days: int) -> str:
    """Mengelompokkan umur piutang/utang."""
    if days <= 30:
        return "0 - 30 Hari (Lancar)"
    elif days <= 60:
        return "31 - 60 Hari"
    elif days <= 90:
        return "61 - 90 Hari"
    else:
        return "> 90 Hari (Prioritas Tinggi)"


def process_confirmations(df: pd.DataFrame) -> pd.DataFrame:
    """Memproses seluruh baris konfirmasi, menghitung selisih, dan melacak eksepsi."""
    result = df.copy()
    result["saldo_buku_besar"] = pd.to_numeric(result["saldo_buku_besar"], errors="coerce").fillna(0)
    result["saldo_balasan"] = pd.to_numeric(result["saldo_balasan"], errors="coerce").fillna(0)
    result["umur_hari"] = pd.to_numeric(result["umur_hari"], errors="coerce").fillna(0).astype(int)

    kategori_hasil = []
    selisih_list = []
    tipe_eksepsi_list = []
    rekomendasi_list = []
    aging_list = []

    for _, row in result.iterrows():
        status_konf = str(row["status_konfirmasi"]).strip().lower()
        buku = row["saldo_buku_besar"]
        balasan = row["saldo_balasan"]
        umur = row["umur_hari"]
        aging_list.append(categorize_aging(umur))

        if status_konf != "dibalas":
            kategori_hasil.append("BELUM MERESPONS")
            selisih_list.append(0.0)
            tipe_eksepsi_list.append("-")
            if umur > 60 or buku >= 100000000:
                rekomendasi_list.append("Kirim Konfirmasi Kedua & Lakukan Prosedur Alternatif (Cek Subsequent Receipt)")
            else:
                rekomendasi_list.append("Kirim Surat Pengingat Konfirmasi")
        else:
            selisih = buku - balasan
            selisih_list.append(selisih)
            if abs(selisih) < 1:
                kategori_hasil.append("MATCH (COCOK)")
                tipe_eksepsi_list.append("Tidak Ada")
                rekomendasi_list.append("Saldo terkonfirmasi akurat. Dokumentasikan ke Kertas Kerja.")
            else:
                kategori_hasil.append("EKSEPSI (SELISIH)")
                tipe_eks, rekom = classify_exception_reason(row.get("keterangan_balasan", ""), selisih)
                tipe_eksepsi_list.append(tipe_eks)
                rekomendasi_list.append(rekom)

    result["Kelompok_Aging"] = aging_list
    result["Hasil_Audit"] = kategori_hasil
    result["Selisih_Rp"] = selisih_list
    result["Klasifikasi_Eksepsi"] = tipe_eksepsi_list
    result["Tindak_Lanjut_Auditor"] = rekomendasi_list
    return result


def generate_confirmation_letter_docx(
    row: pd.Series,
    jenis_akun: str,
    tipe_konfirmasi: str,
    nama_perusahaan: str = "PT Audit Sejahtera Indonesia",
    nama_kap: str = "KAP Rekan & Mitra Akuntan Publik"
) -> bytes:
    """Membuat surat konfirmasi resmi format Microsoft Word (.docx) siap unduh."""
    doc = Document()

    style = doc.styles["Normal"]
    style.font.name = "Calibri"
    style.font.size = Pt(11)

    header = doc.add_paragraph()
    header.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run_h = header.add_run(f"{nama_perusahaan.upper()}\nSURAT KONFIRMASI SALDO {jenis_akun.upper()}")
    run_h.bold = True
    run_h.font.size = Pt(13)

    doc.add_paragraph(f"Nomor Referensi : KONF/{row['id_akun']}/2026")
    doc.add_paragraph(f"Tanggal Cut-Off  : {row['tanggal_cut_off']}")
    doc.add_paragraph(f"Kepada Yth.\nBagian Keuangan / Akuntansi\n{row['nama_pihak_ketiga']}\nEmail: {row['email_kontak']}")

    doc.add_paragraph("Dengan hormat,")

    nominal_str = f"Rp {row['saldo_buku_besar']:,.0f}"
    if "Positif" in tipe_konfirmasi:
        isi = (
            f"Dalam rangka audit laporan keuangan oleh {nama_kap}, kami mohon kesediaan Bapak/Ibu untuk "
            f"mengonfirmasi kebenaran saldo {jenis_akun.lower()} perusahaan kami kepada pihak Bapak/Ibu "
            f"per tanggal {row['tanggal_cut_off']} sebesar {nominal_str}.\n\n"
            f"Mohon beri tanda pada kolom di bawah ini (baik saldo tersebut COCOK maupun TIDAK COCOK) "
            f"dan kirimkan kembali langsung kepada auditor kami."
        )
    else:
        isi = (
            f"Dalam rangka audit laporan keuangan oleh {nama_kap}, catatan pembukuan kami menunjukkan "
            f"saldo {jenis_akun.lower()} per tanggal {row['tanggal_cut_off']} sebesar {nominal_str}.\n\n"
            f"Apabila saldo tersebut SESUAI dengan catatan Bapak/Ibu, surat ini TIDAK PERLU DIBALAS. "
            f"Mohon balas surat ini HANYA JIKA terdapat perbedaan saldo beserta rincian penjelasannya."
        )

    doc.add_paragraph(isi)

    # Kotak Jawaban Konfirmasi
    table = doc.add_table(rows=3, cols=2)
    table.style = "Table Grid"
    table.cell(0, 0).text = "ID Akun / Nama Pihak Ketiga"
    table.cell(0, 1).text = f"{row['id_akun']} - {row['nama_pihak_ketiga']}"
    table.cell(1, 0).text = "Saldo Menurut Catatan Kami"
    table.cell(1, 1).text = nominal_str
    table.cell(2, 0).text = "Status Balasan Pihak Ketiga"
    table.cell(2, 1).text = "[  ] COCOK      [  ] TIDAK COCOK (Saldo menurut kami: Rp ......................)"

    doc.add_paragraph("\nAtas perhatian dan kerja sama Bapak/Ibu, kami ucapkan terima kasih.")
    doc.add_paragraph(f"Hormat kami,\n\n\nManajemen {nama_perusahaan}")

    buf = io.BytesIO()
    doc.save(buf)
    return buf.getvalue()
