import json
import os
from datetime import date
from io import BytesIO

import pandas as pd
import streamlit as st
from groq import Groq

# Cek nama model terbaru di https://console.groq.com/docs/models
MODEL = "llama-3.3-70b-versatile"

st.set_page_config(page_title="Catatan Keuangan UMKM", page_icon="🧾", layout="wide")


def get_api_key():
    """Ambil API key dari Streamlit Secrets atau environment variable."""
    try:
        return st.secrets["GROQ_API_KEY"]
    except Exception:
        return os.getenv("GROQ_API_KEY")


def rupiah(angka):
    return "Rp" + f"{angka:,.0f}".replace(",", ".")


SYSTEM_PROMPT = """Kamu adalah asisten pencatatan keuangan untuk pelaku UMKM di Indonesia.
Tugasmu mengubah kalimat singkat pengguna menjadi data transaksi terstruktur.
Balas HANYA dengan JSON valid, tanpa teks lain, dengan format:
{
  "transaksi": [
    {
      "jenis": "Pemasukan atau Pengeluaran",
      "keterangan": "nama barang atau biaya",
      "jumlah": angka,
      "nominal": angka dalam rupiah,
      "nominal_adalah": "satuan atau total",
      "metode": "Tunai, Transfer, Utang, atau Belum disebut"
    }
  ],
  "pertanyaan": "isi pertanyaan jika ada info penting yang kurang, jika tidak ada isi dengan teks kosong"
}
Aturan:
- Jual atau terima uang berarti Pemasukan. Beli, bayar, atau biaya berarti Pengeluaran.
- "ribu", "rb", "k" berarti 1000. "juta" atau "jt" berarti 1000000. Ubah ke angka penuh.
- Jika jumlah tidak disebut, isi 1.
- Jika tidak jelas harga satuan atau total, pilih "satuan" untuk penjualan barang dagangan
  dan "total" untuk pembelian atau biaya, lalu jelaskan asumsimu di "pertanyaan".
- Satu kalimat boleh berisi lebih dari satu transaksi.
- Jangan mengarang data yang tidak ada di kalimat pengguna.
"""


def ekstrak_transaksi(client, teks):
    """Minta LLM mengubah teks bebas menjadi JSON transaksi."""
    respon = client.chat.completions.create(
        model=MODEL,
        messages=[
            {"role": "system", "content": SYSTEM_PROMPT},
            {"role": "user", "content": teks},
        ],
        temperature=0,
        response_format={"type": "json_object"},
    )
    return json.loads(respon.choices[0].message.content)


def normalisasi(item):
    """Hitung total dan harga satuan memakai Python, bukan LLM."""
    try:
        jumlah = float(item.get("jumlah") or 1)
        nominal = float(item.get("nominal") or 0)
    except (TypeError, ValueError):
        jumlah, nominal = 1.0, 0.0
    if jumlah <= 0:
        jumlah = 1.0
    if item.get("nominal_adalah") == "total":
        total = nominal
        harga = total / jumlah
    else:
        harga = nominal
        total = harga * jumlah
    jenis = item.get("jenis", "Pengeluaran")
    if jenis not in ("Pemasukan", "Pengeluaran"):
        jenis = "Pengeluaran"
    return {
        "Tanggal": date.today().strftime("%d/%m/%Y"),
        "Jenis": jenis,
        "Keterangan": str(item.get("keterangan", "")),
        "Jumlah": jumlah,
        "Harga Satuan": harga,
        "Total": total,
        "Metode": item.get("metode", "Belum disebut"),
    }


# ---------- Tampilan ----------
st.title("🧾 Asisten Pencatatan Keuangan UMKM")
st.write(
    "Ketik transaksi dengan kalimat biasa, misalnya: "
    "*jual 5 nasi goreng 15 ribu tunai* atau *beli beras 2 karung 300 ribu*."
)

api_key = get_api_key()
if not api_key:
    st.error("API key belum diisi. Tambahkan GROQ_API_KEY di Streamlit Secrets.")
    st.stop()

client = Groq(api_key=api_key)

if "catatan" not in st.session_state:
    st.session_state.catatan = []
if "draft" not in st.session_state:
    st.session_state.draft = None
if "pertanyaan" not in st.session_state:
    st.session_state.pertanyaan = ""

# 1. Input
teks = st.text_area(
    "Tulis transaksi hari ini",
    height=100,
    placeholder="Contoh: jual 5 nasi goreng 15 ribu tunai, bayar listrik warung 150 ribu",
)

if st.button("Proses dengan AI", type="primary"):
    if not teks.strip():
        st.warning("Isi dulu kalimat transaksinya.")
    else:
        try:
            hasil = ekstrak_transaksi(client, teks)
            baris = [normalisasi(t) for t in hasil.get("transaksi", [])]
            if baris:
                st.session_state.draft = pd.DataFrame(baris)
                st.session_state.pertanyaan = hasil.get("pertanyaan", "")
            else:
                st.session_state.draft = None
                st.warning("AI belum menemukan transaksi. Coba tulis dengan lebih jelas.")
        except Exception as e:
            st.error(f"Terjadi kesalahan saat memproses: {e}")

# 2. Verifikasi manusia (human in the loop)
if st.session_state.draft is not None:
    st.subheader("Periksa hasil sebelum disimpan")
    if st.session_state.pertanyaan:
        st.info(f"Catatan dari AI: {st.session_state.pertanyaan}")

    diedit = st.data_editor(
        st.session_state.draft,
        num_rows="dynamic",
        use_container_width=True,
        column_config={
            "Jenis": st.column_config.SelectboxColumn(
                "Jenis", options=["Pemasukan", "Pengeluaran"]
            ),
            "Metode": st.column_config.SelectboxColumn(
                "Metode", options=["Tunai", "Transfer", "Utang", "Belum disebut"]
            ),
        },
        key="editor_draft",
    )

    kiri, kanan = st.columns(2)
    if kiri.button("✅ Simpan ke catatan"):
        simpan = diedit.copy()
        simpan["Total"] = simpan["Jumlah"] * simpan["Harga Satuan"]
        st.session_state.catatan.extend(simpan.to_dict("records"))
        st.session_state.draft = None
        st.session_state.pertanyaan = ""
        st.rerun()
    if kanan.button("❌ Batalkan"):
        st.session_state.draft = None
        st.session_state.pertanyaan = ""
        st.rerun()

# 3. Catatan dan rekap
st.divider()
st.subheader("Buku catatan")

if not st.session_state.catatan:
    st.write("Belum ada catatan tersimpan.")
else:
    df = pd.DataFrame(st.session_state.catatan)
    st.dataframe(df, use_container_width=True)

    pemasukan = df.loc[df["Jenis"] == "Pemasukan", "Total"].sum()
    pengeluaran = df.loc[df["Jenis"] == "Pengeluaran", "Total"].sum()
    laba = pemasukan - pengeluaran

    c1, c2, c3 = st.columns(3)
    c1.metric("Total pemasukan", rupiah(pemasukan))
    c2.metric("Total pengeluaran", rupiah(pengeluaran))
    c3.metric("Laba sederhana", rupiah(laba))

    st.bar_chart(df.groupby("Jenis")["Total"].sum())

    # 4. Unduh Excel
    buffer = BytesIO()
    with pd.ExcelWriter(buffer, engine="openpyxl") as writer:
        df.to_excel(writer, index=False, sheet_name="Catatan")
    st.download_button(
        "⬇️ Unduh Excel",
        data=buffer.getvalue(),
        file_name="catatan_keuangan.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    )

    # 5. Ringkasan bahasa awam
    if st.button("📝 Buat ringkasan untuk saya"):
        top = (
            df[df["Jenis"] == "Pengeluaran"]
            .groupby("Keterangan")["Total"]
            .sum()
            .sort_values(ascending=False)
            .head(3)
        )
        data_ringkas = (
            f"Total pemasukan: {rupiah(pemasukan)}. "
            f"Total pengeluaran: {rupiah(pengeluaran)}. "
            f"Laba sederhana: {rupiah(laba)}. "
            f"Pengeluaran terbesar: {top.to_dict()}."
        )
        try:
            respon = client.chat.completions.create(
                model=MODEL,
                messages=[
                    {
                        "role": "system",
                        "content": (
                            "Kamu penasihat keuangan yang ramah untuk pedagang kecil. "
                            "Tulis ringkasan 3 sampai 4 kalimat dalam bahasa sehari-hari. "
                            "Gunakan HANYA angka yang diberikan, jangan menghitung ulang "
                            "atau menambah angka baru."
                        ),
                    },
                    {"role": "user", "content": data_ringkas},
                ],
                temperature=0.3,
            )
            st.success(respon.choices[0].message.content)
        except Exception as e:
            st.error(f"Gagal membuat ringkasan: {e}")

st.caption(
    "Catatan: hasil AI perlu diperiksa pengguna. Data di aplikasi ini hilang jika halaman "
    "dimuat ulang, jadi unduh Excel secara berkala. Aplikasi ini alat bantu pencatatan, "
    "bukan pengganti akuntan atau laporan pajak."
)

