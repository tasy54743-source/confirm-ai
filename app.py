import io
import pandas as pd
import plotly.express as px
import streamlit as st
from confirm_engine import (
    generate_confirmation_letter_docx,
    get_sample_datasets,
    process_confirmations,
)

st.set_page_config(
    page_title="ConfirmAI - Otomasi Konfirmasi & Pelacakan Eksepsi",
    page_icon="📩",
    layout="wide"
)

st.title("📩 ConfirmAI")
st.caption("Sistem Otomasi Konfirmasi Piutang/Utang (AR/AP) & Pelacakan Eksepsi Audit")

# --- PANDUAN PENGGUNAAN SINGKAT ---
with st.expander("📖 Panduan Penggunaan Singkat (Klik untuk membuka)", expanded=False):
    g1, g2, g3 = st.columns(3)
    with g1:
        st.markdown("**1️⃣ Pilih atau Unduh Data Sampel**")
        st.write(
            "Gunakan **Mode Uji Coba** untuk menguji simulasi Piutang (AR) atau Utang (AP) secara instan, "
            "atau unduh format `.xlsx` sampel untuk diisi dengan data buku besar Anda."
        )
    with g2:
        st.markdown("**2️⃣ Buat Surat & Lacak Eksepsi**")
        st.write(
            "Sistem otomatis membandingkan saldo buku besar vs balasan pihak ketiga, mendeteksi **`EKSEPSI`**, "
            "dan mengklasifikasikan penyebabnya (*in-transit*, retur, diskon, atau salah catat)."
        )
    with g3:
        st.markdown("**3️⃣ Tindak Lanjut & Ekspor Kertas Kerja**")
        st.write(
            "Cetak surat konfirmasi resmi (`.docx`) di Tab 2 dan unduh rekapitulasi kertas kerja audit "
            "lengkap (`.xlsx`) di Tab 3."
        )

# --- SIDEBAR: SUMBER DATA ---
with st.sidebar:
    st.header("📂 Sumber Data Konfirmasi")
    mode_sumber = st.radio(
        "Pilih Sumber Data:",
        ["Mode Uji Coba (Data Sampel)", "Unggah File Sendiri (.csv / .xlsx)"]
    )

    st.divider()
    st.subheader("🏢 Identitas Entitas Audit")
    nama_entitas = st.text_input("Nama Perusahaan Klien", value="PT Audit Sejahtera Indonesia")
    nama_kap = st.text_input("Nama KAP / Auditor", value="KAP Rekan & Mitra")

df_raw = None
jenis_akun_aktif = "Piutang Usaha"

# --- PANEL UJI COBA & DOWNLOAD SAMPEL DI DASHBOARD ---
if mode_sumber == "Mode Uji Coba (Data Sampel)":
    samples = get_sample_datasets()

    with st.container(border=True):
        st.subheader("🧪 Mode Uji Coba & Download Data Sampel Siap Pakai")
        col_sel, col_dl_ar, col_dl_ap = st.columns([2, 1, 1])

        with col_sel:
            pilihan_sampel = st.selectbox(
                "Pilih Skenario Data Uji Coba:",
                list(samples.keys())
            )
            jenis_akun_aktif = "Piutang Usaha" if "Piutang" in pilihan_sampel else "Utang Usaha"

        # Siapkan file Excel sampel siap unduh
        buf_ar = io.BytesIO()
        samples["Piutang Usaha (Accounts Receivable)"].to_excel(buf_ar, index=False, engine="openpyxl")

        buf_ap = io.BytesIO()
        samples["Utang Usaha (Accounts Payable)"].to_excel(buf_ap, index=False, engine="openpyxl")

        with col_dl_ar:
            st.write("")
            st.download_button(
                label="📥 Unduh Sampel Piutang (.xlsx)",
                data=buf_ar.getvalue(),
                file_name="sampel_konfirmasi_piutang_AR.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                use_container_width=True
            )

        with col_dl_ap:
            st.write("")
            st.download_button(
                label="📥 Unduh Sampel Utang (.xlsx)",
                data=buf_ap.getvalue(),
                file_name="sampel_konfirmasi_utang_AP.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                use_container_width=True
            )

    df_raw = samples[pilihan_sampel]

else:
    with st.sidebar:
        jenis_akun_aktif = st.selectbox("Jenis Akun:", ["Piutang Usaha", "Utang Usaha"])
        uploaded_file = st.file_uploader("Unggah Daftar Saldo (.csv / .xlsx)", type=["csv", "xlsx"])
        if uploaded_file:
            df_raw = (
                pd.read_csv(uploaded_file)
                if uploaded_file.name.endswith(".csv")
                else pd.read_excel(uploaded_file)
            )
            st.success(f"File '{uploaded_file.name}' berhasil dimuat!")

if df_raw is None:
    st.info("👈 Silakan unggah file Excel/CSV Anda di panel kiri, atau pilih **Mode Uji Coba (Data Sampel)**.")
    st.stop()

# Jalankan mesin audit konfirmasi & pelacakan eksepsi
df_audit = process_confirmations(df_raw)

total_saldo = df_audit["saldo_buku_besar"].sum()
jml_match = (df_audit["Hasil_Audit"] == "MATCH (COCOK)").sum()
jml_eksepsi = (df_audit["Hasil_Audit"] == "EKSEPSI (SELISIH)").sum()
jml_pending = (df_audit["Hasil_Audit"] == "BELUM MERESPONS").sum()
total_selisih = df_audit["Selisih_Rp"].abs().sum()

# --- METRIK UTAMA ---
m1, m2, m3, m4 = st.columns(4)
m1.metric(f"Total Saldo {jenis_akun_aktif}", f"Rp {total_saldo:,.0f}", f"{len(df_audit)} Akun")
m2.metric("Terkonfirmasi Cocok (Match)", f"{jml_match} Akun", f"{round(jml_match/len(df_audit)*100, 1)}% dari total")
m3.metric(
    "Terdeteksi Eksepsi (Selisih)",
    f"{jml_eksepsi} Akun",
    f"Total Selisih Rp {total_selisih:,.0f}",
    delta_color="inverse" if jml_eksepsi > 0 else "normal"
)
m4.metric(
    "Belum Merespons",
    f"{jml_pending} Akun",
    "Perlu Follow-Up" if jml_pending > 0 else "Lengkap",
    delta_color="inverse" if jml_pending > 0 else "normal"
)

st.divider()

# --- 3 TAB UTAMA ---
tab1, tab2, tab3 = st.tabs([
    "🔍 Pelacakan Eksepsi & Aging",
    "✉️ Generator Surat Konfirmasi",
    "📑 Kertas Kerja Audit (.xlsx)"
])

# === TAB 1: PELACAKAN EKSEPSI & AGING ===
with tab1:
    c_chart1, c_chart2 = st.columns(2)

    with c_chart1:
        st.subheader("Status Hasil Konfirmasi")
        fig_status = px.pie(
            df_audit,
            names="Hasil_Audit",
            values="saldo_buku_besar",
            hole=0.45,
            color="Hasil_Audit",
            color_discrete_map={
                "MATCH (COCOK)": "#10B981",
                "EKSEPSI (SELISIH)": "#EF4444",
                "BELUM MERESPONS": "#F59E0B"
            }
        )
        fig_status.update_layout(margin=dict(t=20, b=20, l=10, r=10))
        st.plotly_chart(fig_status, use_container_width=True)

    with c_chart2:
        st.subheader("Distribusi Umur Akun (Aging Schedule)")
        aging_summary = df_audit.groupby("Kelompok_Aging", as_index=False)["saldo_buku_besar"].sum()
        fig_aging = px.bar(
            aging_summary,
            x="Kelompok_Aging",
            y="saldo_buku_besar",
            text_auto=".2s",
            color_discrete_sequence=["#2563EB"]
        )
        fig_aging.update_layout(
            xaxis_title="Kelompok Umur",
            yaxis_title="Total Saldo (Rp)",
            margin=dict(t=20, b=20, l=10, r=10)
        )
        st.plotly_chart(fig_aging, use_container_width=True)

    st.subheader("Daftar Rincian Hasil Konfirmasi & Analisis Eksepsi AI")
    filter_status = st.multiselect(
        "Filter Status Audit:",
        options=df_audit["Hasil_Audit"].unique().tolist(),
        default=df_audit["Hasil_Audit"].unique().tolist()
    )

    df_filtered = df_audit[df_audit["Hasil_Audit"].isin(filter_status)]
    st.dataframe(
        df_filtered[[
            "id_akun", "nama_pihak_ketiga", "umur_hari", "saldo_buku_besar",
            "saldo_balasan", "Selisih_Rp", "Hasil_Audit",
            "Klasifikasi_Eksepsi", "Tindak_Lanjut_Auditor"
        ]],
        use_container_width=True,
        hide_index=True
    )

# === TAB 2: GENERATOR SURAT KONFIRMASI ===
with tab2:
    st.subheader("Buat & Unduh Surat Konfirmasi Resmi (.docx)")
    col_s1, col_s2 = st.columns(2)

    with col_s1:
        pilih_akun = st.selectbox(
            "Pilih Pihak Ketiga (Pelanggan / Vendor):",
            df_audit["id_akun"] + " - " + df_audit["nama_pihak_ketiga"]
        )
    with col_s2:
        tipe_surat = st.radio(
            "Jenis Surat Konfirmasi:",
            ["Konfirmasi Positif (Wajib Dibalas)", "Konfirmasi Negatif (Dibalas Jika Selisih)"],
            horizontal=True
        )

    id_terpilih = pilih_akun.split(" - ")[0]
    row_terpilih = df_audit[df_audit["id_akun"] == id_terpilih].iloc[0]

    with st.container(border=True):
        st.markdown(f"**Pratinjau Data Surat:** `{row_terpilih['nama_pihak_ketiga']}` ({row_terpilih['email_kontak']})")
        st.write(f"• **Tanggal Cut-Off:** {row_terpilih['tanggal_cut_off']}")
        st.write(f"• **Saldo Buku Besar:** Rp {row_terpilih['saldo_buku_besar']:,.0f}")
        st.write(f"• **Status Saat Ini:** {row_terpilih['Hasil_Audit']}")

        docx_bytes = generate_confirmation_letter_docx(
            row=row_terpilih,
            jenis_akun=jenis_akun_aktif,
            tipe_konfirmasi=tipe_surat,
            nama_perusahaan=nama_entitas,
            nama_kap=nama_kap
        )

        st.download_button(
            label=f"📥 Unduh Surat Konfirmasi {row_terpilih['id_akun']} (.docx)",
            data=docx_bytes,
            file_name=f"Surat_Konfirmasi_{row_terpilih['id_akun']}.docx",
            mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document"
        )

# === TAB 3: EKSPOR KERTAS KERJA AUDIT ===
with tab3:
    st.subheader("Rekapitulasi & Ekspor Kertas Kerja Audit (KKA)")
    st.write(
        "Kertas kerja ini memuat seluruh populasi konfirmasi, perhitungan selisih, klasifikasi penyebab eksepsi AI, "
        "serta rekomendasi prosedur tindak lanjut auditor."
    )

    df_eksepsi_only = df_audit[df_audit["Hasil_Audit"] != "MATCH (COCOK)"]

    buffer_kka = io.BytesIO()
    with pd.ExcelWriter(buffer_kka, engine="openpyxl") as writer:
        df_audit.to_excel(writer, sheet_name="Populasi_Konfirmasi", index=False)
        df_eksepsi_only.to_excel(writer, sheet_name="Daftar_Eksepsi_FollowUp", index=False)

    st.download_button(
        label="📥 Unduh Kertas Kerja Konfirmasi & Eksepsi (.xlsx)",
        data=buffer_kka.getvalue(),
        file_name="Kertas_Kerja_ConfirmAI_Audit.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
    )
