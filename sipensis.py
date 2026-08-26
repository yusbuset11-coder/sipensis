from datetime import datetime
import io
import gspread
import pandas as pd
import streamlit as st
from google.oauth2.service_account import Credentials

# Konfigurasi Halaman
st.set_page_config(
    page_title="SIPENSIS - Sistem Presensi Siswa", page_icon="📊", layout="wide"
)

# ID Master Registry Anda (diambil dari spreadsheet pusat)
MASTER_REGISTRY_ID = "1mgN63xzrLt_5b9-GBw8dlWYP3RRgNdagUiTurFZdgg"


def get_gspread_client():
    scope = [
        "https://www.googleapis.com/auth/spreadsheets",
        "https://www.googleapis.com/auth/drive",
    ]
    creds_dict = dict(st.secrets["gcp_service_account"])
    creds = Credentials.from_service_account_info(creds_dict, scopes=scope)
    return gspread.authorize(creds)


@st.cache_resource
def load_master_registry():
    try:
        client = get_gspread_client()
        sh = client.open("DATABASE_MASTER_REGISTRY")
        worksheet = sh.worksheet("DATABASE_MASTER_REGISTRY")
        return worksheet.get_all_records()
    except Exception as e:
        print(f"❌ ERROR GSPREAD DETAIL: {e}")
        return None


# Fungsi untuk Memberikan Border & Format Header Otomatis pada Google Sheets
def apply_sheet_formatting(ws, num_rows, num_cols):
    if num_rows < 1 or num_cols < 1:
        return
    try:
        col_letter = gspread.utils.rowcol_to_a1(num_rows, num_cols)
        cell_range = f"A1:{col_letter}"

        border_format = {
            "top": {"style": "SOLID", "color": {"red": 0, "green": 0, "blue": 0}},
            "bottom": {
                "style": "SOLID",
                "color": {"red": 0, "green": 0, "blue": 0},
            },
            "left": {
                "style": "SOLID",
                "color": {"red": 0, "green": 0, "blue": 0},
            },
            "right": {
                "style": "SOLID",
                "color": {"red": 0, "green": 0, "blue": 0},
            },
            "innerHorizontal": {
                "style": "SOLID",
                "color": {"red": 0, "green": 0, "blue": 0},
            },
            "innerVertical": {
                "style": "SOLID",
                "color": {"red": 0, "green": 0, "blue": 0},
            },
        }

        header_format = {
            "textFormat": {"bold": True},
            "backgroundColor": {"red": 0.9, "green": 0.95, "blue": 1.0},
        }

        ws.format(cell_range, {"borders": border_format})
        ws.format(f"A1:{gspread.utils.rowcol_to_a1(1, num_cols)}", header_format)
    except Exception as e:
        print(f"Gagal menerapkan format sheet: {e}")


# Fungsi untuk Kalkulasi & Sinkronisasi Otomatis Rekap Semester
def proses_update_rekap_semester(sh_guru):
    try:
        sheet_absensi = sh_guru.worksheet("Absensi Siswa")
        data_absensi = sheet_absensi.get_all_records()
        if not data_absensi:
            return

        df_absensi = pd.DataFrame(data_absensi)
        if (
            "Tanggal" not in df_absensi.columns
            or "Status" not in df_absensi.columns
            or "Mapel" not in df_absensi.columns
        ):
            return

        df_absensi["Tanggal_DT"] = pd.to_datetime(
            df_absensi["Tanggal"], errors="coerce"
        )
        df_absensi["Bulan"] = df_absensi["Tanggal_DT"].dt.month

        df_ganjil = df_absensi[df_absensi["Bulan"].isin([7, 8, 9, 10, 11, 12])]
        df_genap = df_absensi[df_absensi["Bulan"].isin([1, 2, 3, 4, 5, 6])]

        def generate_rekap_df(df_sub):
            if df_sub.empty:
                return pd.DataFrame(
                    columns=[
                        "Sekolah",
                        "Kelas",
                        "Mapel",
                        "No_Absen",
                        "Nama_Siswa",
                        "Hadir",
                        "Sakit",
                        "Izin",
                        "Alpa",
                        "Jumlah_TH",
                    ]
                )

            pivot = pd.pivot_table(
                df_sub,
                index=["Sekolah", "Kelas", "Mapel", "No_Absen", "Nama_Siswa"],
                columns="Status",
                aggfunc="size",
                fill_value=0,
            ).reset_index()

            for col in ["Hadir", "Sakit", "Izin", "Alpa"]:
                if col not in pivot.columns:
                    pivot[col] = 0

            pivot["Jumlah_TH"] = pivot["Sakit"] + pivot["Izin"] + pivot["Alpa"]

            cols_order = [
                "Sekolah",
                "Kelas",
                "Mapel",
                "No_Absen",
                "Nama_Siswa",
                "Hadir",
                "Sakit",
                "Izin",
                "Alpa",
                "Jumlah_TH",
            ]
            existing_cols = [c for c in cols_order if c in pivot.columns]
            return pivot[existing_cols]

        df_rekap_ganjil = generate_rekap_df(df_ganjil)
        df_rekap_genap = generate_rekap_df(df_genap)

        # Update Sheet Ganjil
        try:
            ws_g = sh_guru.worksheet("Rekap Semester Ganjil")
        except Exception:
            ws_g = sh_guru.add_worksheet(
                title="Rekap Semester Ganjil", rows="1000", cols="12"
            )
        ws_g.clear()
        if not df_rekap_ganjil.empty:
            data_g = [df_rekap_ganjil.columns.values.tolist()] + df_rekap_ganjil.values.tolist()
            ws_g.update(data_g)
            apply_sheet_formatting(ws_g, len(data_g), len(df_rekap_ganjil.columns))

        # Update Sheet Genap
        try:
            ws_gen = sh_guru.worksheet("Rekap Semester Genap")
        except Exception:
            ws_gen = sh_guru.add_worksheet(
                title="Rekap Semester Genap", rows="1000", cols="12"
            )
        ws_gen.clear()
        if not df_rekap_genap.empty:
            data_gen = [df_rekap_genap.columns.values.tolist()] + df_rekap_genap.values.tolist()
            ws_gen.update(data_gen)
            apply_sheet_formatting(ws_gen, len(data_gen), len(df_rekap_genap.columns))
    except Exception as e:
        print(f"Gagal update rekap: {e}")


st.title("📊 **SIPENSIS: Sistem Presensi Siswa**")
st.markdown("---")

# Inisialisasi Session State untuk Login Guru
if "logged_in" not in st.session_state:
    st.session_state.logged_in = False
    st.session_state.guru_nama = ""
    st.session_state.spreadsheet_id = ""

# --- 1. HALAMAN LOGIN / VERIFIKASI GURU ---
if not st.session_state.logged_in:
    st.subheader("🔐 **Verifikasi Akun Guru**")
    st.write(
        "Masukkan **Email** terdaftar atau **Token Unik** Anda untuk masuk ke "
        "sistem database pribadi Anda."
    )

    with st.form("form_login"):
        input_identifier = st.text_input(
            "**Email / Token Unik**",
            placeholder=(
                "Contoh: yustinussetyanta08@dinas.belajar.id atau TOKEN300869"
            ),
        )
        btn_login = st.form_submit_button("🚀 **Masuk ke Aplikasi**")

        if btn_login:
            if input_identifier:
                with st.spinner("Memeriksa data registrasi..."):
                    registry_data = load_master_registry()

                    if registry_data is not None:
                        found = False
                        for row in registry_data:
                            match_email = (
                                str(row.get("Email", "")).strip().lower()
                                == input_identifier.strip().lower()
                            )
                            match_token = (
                                str(row.get("Token_Unik", "")).strip()
                                == input_identifier.strip()
                            )
                            is_active = (
                                str(row.get("Status", "")).strip().upper()
                                == "AKTIF"
                            )

                            if (match_email or match_token) and is_active:
                                st.session_state.logged_in = True
                                st.session_state.guru_nama = row.get(
                                    "Nama_Guru", "Guru"
                                )
                                st.session_state.spreadsheet_id = str(
                                    row.get("Spreadsheet_ID_Guru", "")
                                ).strip()
                                found = True
                                break

                        if found:
                            if (
                                not st.session_state.spreadsheet_id
                                or st.session_state.spreadsheet_id
                                == "(Kosongkan dulu)"
                            ):
                                st.warning(
                                    "⚠️ Akun Anda aktif, namun "
                                    "`Spreadsheet_ID_Guru` di Master Registry "
                                    "masih kosong."
                                )
                                st.session_state.logged_in = False
                            else:
                                st.success(
                                    "Login Berhasil! Selamat datang, Pendidik "
                                    "Hebat."
                                )
                                st.rerun()
                        else:
                            st.error(
                                "❌ Email/Token tidak ditemukan atau status "
                                "akun tidak AKTIF."
                            )
                    else:
                        st.error(
                            "❌ Gagal terhubung ke Google Spreadsheet Master "
                            "Registry."
                        )
            else:
                st.warning("Mohon masukkan Email atau Token Unik Anda.")

else:
    # --- 2. APLIKASI UTAMA SETELAH LOGIN BERHASIL ---
    st.sidebar.success(f"👤 **{st.session_state.guru_nama}**")
    if st.sidebar.button("🚪 **Keluar / Logout**"):
        st.session_state.logged_in = False
        st.session_state.guru_nama = ""
        st.session_state.spreadsheet_id = ""
        st.rerun()


    @st.cache_resource
    def load_guru_database(sheet_id):
        try:
            client = get_gspread_client()
            return client.open_by_key(sheet_id)
        except Exception:
            return None


    sh_guru = load_guru_database(st.session_state.spreadsheet_id)

    if sh_guru is None:
        st.error(
            "Gagal terhubung ke Database Guru Anda. Periksa kembali ID "
            "Spreadsheet di Master Registry."
        )
    else:
        menu = st.sidebar.selectbox(
            "**Pilih Menu SIPENSIS**",
            [
                "🏠 Beranda",
                "📋 Input Data Siswa",
                "📝 Input Presensi Harian",
                "📈 Rekap Semester",
            ],
        )

        if menu == "🏠 Beranda":
            st.subheader(
                f"Selamat Datang, **{st.session_state.guru_nama}** di Modul SIPENSIS"
            )
            st.write(
                "Sistem Presensi Siswa mandiri yang terhubung ke database Google "
                "Sheets pribadi Anda."
            )
            daftar_sheet = [ws.title for ws in sh_guru.worksheets()]
            st.info(
                f"📑 **Tab Database Anda yang Aktif:** {', '.join(daftar_sheet)}"
            )

        elif menu == "📋 Input Data Siswa":
            st.subheader("📁 **Upload & Download Master Data Siswa (Excel)**")
            st.write(
                "Kelola data siswa dari berbagai sekolah dan kelas secara "
                "massal menggunakan file Excel."
            )

            st.markdown("### **1️⃣ Unduh Template Excel**")
            df_template = pd.DataFrame(
                columns=["Sekolah", "Kelas", "No_Absen", "Nama_Siswa"]
            )
            df_template.loc[0] = [
                "SMK Negeri 2 Bangkalan",
                "X PPLG 1",
                1,
                "Budi Santoso",
            ]

            output = io.BytesIO()
            with pd.ExcelWriter(output, engine="openpyxl") as writer:
                df_template.to_excel(
                    writer, index=False, sheet_name="Data Kelas-Siswa"
                )
            excel_data = output.getvalue()

            st.download_button(
                label="📥 **Download Template Excel Siswa**",
                data=excel_data,
                file_name="Template_Data_Siswa_SIPENSIS.xlsx",
                mime=(
                    "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
                ),
            )

            st.markdown("---")
            st.markdown("### **2️⃣ Unggah File Excel Data Siswa**")
            uploaded_file = st.file_uploader(
                "**Pilih file Excel (.xlsx) yang sudah diisi:**", type=["xlsx"]
            )

            if uploaded_file is not None:
                try:
                    df_upload = pd.read_excel(uploaded_file)
                    st.success("File Excel berhasil diunggah! Pratinjau data:")
                    with st.container(border=True):
                        st.dataframe(
                            df_upload,
                            column_config={
                                "No_Absen": st.column_config.NumberColumn(
                                    "No. Absen", width="small"
                                )
                            },
                            use_container_width=True,
                        )

                    if st.button("🚀 **Sinkronkan & Simpan ke Spreadsheet Anda**"):
                        with st.spinner("Menyimpan ke Google Sheets..."):
                            sheet_siswa = sh_guru.worksheet("Data Kelas-Siswa")
                            sheet_siswa.clear()
                            data_to_upload = [
                                df_upload.columns.values.tolist()
                            ] + df_upload.values.tolist()
                            sheet_siswa.update(data_to_upload)
                            apply_sheet_formatting(
                                sheet_siswa,
                                len(data_to_upload),
                                len(df_upload.columns),
                            )
                            st.balloons()
                            st.success(
                                "🎉 Data siswa berhasil diperbarui di database "
                                "Anda!"
                            )
                except Exception as e:
                    st.error(f"Terjadi kesalahan saat memproses file: {e}")

            st.markdown("---")
            st.subheader("📊 **Data Siswa di Spreadsheet Anda Saat Ini**")
            try:
                sheet_siswa = sh_guru.worksheet("Data Kelas-Siswa")
                data_siswa = sheet_siswa.get_all_records()
                if data_siswa:
                    with st.container(border=True):
                        st.dataframe(
                            pd.DataFrame(data_siswa),
                            column_config={
                                "No_Absen": st.column_config.NumberColumn(
                                    "No. Absen", width="small"
                                )
                            },
                            use_container_width=True,
                        )
                else:
                    st.info("Belum ada data siswa di database Anda.")
            except Exception as e:
                st.error(f"Gagal memuat data: {e}")

        elif menu == "📝 Input Presensi Harian":
            st.subheader("📝 **Pencatatan Presensi Harian**")
            st.write(
                "Pilih Sekolah, Kelas, dan masukkan Mata Pelajaran sebelum melakukan pencatatan kehadiran."
            )

            try:
                sheet_siswa = sh_guru.worksheet("Data Kelas-Siswa")
                data_siswa = sheet_siswa.get_all_records()

                if not data_siswa:
                    st.warning(
                        "⚠️ Belum ada data siswa. Harap isi menu 'Input Data "
                        "Siswa' terlebih dahulu."
                    )
                else:
                    df_siswa = pd.DataFrame(data_siswa)
                    required_cols = ["Sekolah", "Kelas", "Nama_Siswa"]

                    if all(col in df_siswa.columns for col in required_cols):
                        list_sekolah = (
                            df_siswa["Sekolah"].dropna().unique().tolist()
                        )
                        if not list_sekolah:
                            st.warning(
                                "⚠️ Kolom 'Sekolah' pada data siswa masih kosong."
                            )
                        else:
                            col_a, col_b = st.columns(2)
                            with col_a:
                                selected_sekolah = st.selectbox(
                                    "**Pilih Sekolah**", list_sekolah
                                )

                            df_filtered_sekolah = df_siswa[
                                df_siswa["Sekolah"] == selected_sekolah
                            ]
                            list_kelas = (
                                df_filtered_sekolah["Kelas"]
                                .dropna()
                                .unique()
                                .tolist()
                            )
                            with col_b:
                                selected_kelas = st.selectbox(
                                    "**Pilih Kelas**", list_kelas
                                )

                            col_c, col_d = st.columns(2)
                            with col_c:
                                selected_mapel = st.text_input(
                                    "**Mata Pelajaran (Mapel)**",
                                    placeholder=(
                                        "Contoh: Pemrograman Berorientasi Objek"
                                    ),
                                )
                            with col_d:
                                pilih_tanggal = st.date_input(
                                    "**Tanggal Presensi**", datetime.today()
                                )

                            df_final_siswa = df_filtered_sekolah[
                                df_filtered_sekolah["Kelas"] == selected_kelas
                            ]

                            if df_final_siswa.empty:
                                st.info(
                                    "Tidak ada siswa pada kombinasi Sekolah dan Kelas tersebut."
                                )
                            else:
                                st.markdown("---")
                                st.markdown(
                                    f"### **Daftar Siswa: {selected_sekolah} — Kelas {selected_kelas}**"
                                    f" *({selected_mapel if selected_mapel else 'Mapel Belum Diisi'})*"
                                )
                                st.write(
                                    "Tentukan status kehadiran masing-masing siswa di bawah ini:"
                                )

                                with st.form("form_presensi"):
                                    status_list = []
                                    for _, row in df_final_siswa.iterrows():
                                        with st.container(border=True):
                                            c1, c2, c3 = st.columns([1, 2, 3])
                                            with c1:
                                                st.write(
                                                    f"**No. {row.get('No_Absen', '-')}**"
                                                )
                                            with c2:
                                                st.write(
                                                    f"**{row.get('Nama_Siswa')}**"
                                                )
                                            with c3:
                                                status = st.radio(
                                                    "Status",
                                                    [
                                                        "Hadir",
                                                        "Sakit",
                                                        "Izin",
                                                        "Alpa",
                                                    ],
                                                    horizontal=True,
                                                    key=(
                                                        f"status_{selected_sekolah}_{selected_kelas}_"
                                                        f"{row.get('No_Absen')}_{row.get('Nama_Siswa')}"
                                                    ),
                                                )
                                            status_list.append(status)

                                    btn_simpan_presensi = (
                                        st.form_submit_button(
                                            "💾 **Simpan Presensi Harian**"
                                        )
                                    )

                                    if btn_simpan_presensi:
                                        if not selected_mapel:
                                            st.error(
                                                "⚠️ Mohon isi Nama Mata Pelajaran terlebih dahulu!"
                                            )
                                        else:
                                            with st.spinner(
                                                "Menyimpan data presensi..."
                                            ):
                                                df_final_siswa = (
                                                    df_final_siswa.copy()
                                                )
                                                df_final_siswa["Tanggal"] = (
                                                    str(pilih_tanggal)
                                                )
                                                df_final_siswa["Mapel"] = (
                                                    selected_mapel
                                                )
                                                df_final_siswa["Status"] = (
                                                    status_list
                                                )

                                                try:
                                                    sheet_absensi = (
                                                        sh_guru.worksheet(
                                                            "Absensi Siswa"
                                                        )
                                                    )
                                                except Exception:
                                                    sheet_absensi = (
                                                        sh_guru.add_worksheet(
                                                            title=(
                                                                "Absensi Siswa"
                                                            ),
                                                            rows="1000",
                                                            cols="10",
                                                        )
                                                    )

                                                existing_data = sheet_absensi.get_all_values()
                                                if not existing_data:
                                                    sheet_absensi.append_row(
                                                        [
                                                            "Tanggal",
                                                            "Sekolah",
                                                            "Kelas",
                                                            "Mapel",
                                                            "No_Absen",
                                                            "Nama_Siswa",
                                                            "Status",
                                                        ]
                                                    )

                                                rows_to_add = []
                                                for (
                                                    _,
                                                    r,
                                                ) in df_final_siswa.iterrows():
                                                    rows_to_add.append(
                                                        [
                                                            str(
                                                                r.get(
                                                                    "Tanggal", ""
                                                                )
                                                            ),
                                                            str(
                                                                r.get(
                                                                    "Sekolah", ""
                                                                )
                                                            ),
                                                            str(
                                                                r.get(
                                                                    "Kelas", ""
                                                                )
                                                            ),
                                                            str(
                                                                r.get("Mapel", "")
                                                            ),
                                                            str(
                                                                r.get(
                                                                    "No_Absen",
                                                                    "",
                                                                )
                                                            ),
                                                            str(
                                                                r.get(
                                                                    "Nama_Siswa",
                                                                    "",
                                                                )
                                                            ),
                                                            str(
                                                                r.get(
                                                                    "Status", ""
                                                                )
                                                            ),
                                                        ]
                                                    )

                                                sheet_absensi.append_rows(
                                                    rows_to_add
                                                )
                                                all_absensi_data = sheet_absensi.get_all_values()
                                                apply_sheet_formatting(
                                                    sheet_absensi,
                                                    len(all_absensi_data),
                                                    7,
                                                )

                                                # Otomatis update Rekap Semester di Spreadsheet
                                                proses_update_rekap_semester(
                                                    sh_guru
                                                )

                                                st.balloons()
                                                st.success(
                                                    "🎉 Luar Biasa! Data presensi harian & rekap otomatis berhasil disimpan!"
                                                )
                    else:
                        st.error(
                            "❌ Format kolom pada tab 'Data Kelas-Siswa' tidak sesuai."
                        )
            except Exception as e:
                st.error(
                    f"Terjadi kesalahan saat memproses modul presensi: {e}"
                )

        elif menu == "📈 Rekap Semester":
            st.subheader("📈 **Rekapitulasi Ketidakhadiran Semester**")
            st.write(
                "Rekapitulasi otomatis Hadir, Sakit, Izin, Alpa, dan Jumlah TH berdasarkan data presensi harian."
            )

            # Sinkronisasi otomatis saat menu dibuka
            proses_update_rekap_semester(sh_guru)

            tab_ganjil, tab_genap = st.tabs(
                [
                    "📅 **Semester Ganjil (Juli - Des)**",
                    "📅 **Semester Genap (Jan - Jun)**",
                ]
            )

            def tampilkan_rekap_filter(nama_sheet):
                try:
                    sheet_rekap = sh_guru.worksheet(nama_sheet)
                    data_rekap = sheet_rekap.get_all_records()
                    if not data_rekap:
                        st.info(f"Belum ada data presensi untuk {nama_sheet}.")
                        return

                    df_rekap = pd.DataFrame(data_rekap)

                    # Panel Filter Interaktif
                    with st.container(border=True):
                        st.markdown("#### **🔍 Filter Data Rekapitulasi**")
                        col_f1, col_f2, col_f3 = st.columns(3)

                        schools = (
                            df_rekap["Sekolah"].unique().tolist()
                            if "Sekolah" in df_rekap.columns
                            else []
                        )
                        sel_school = col_f1.selectbox(
                            "**🏫 Pilih Sekolah**",
                            ["Semua Sekolah"] + schools,
                            key=f"sch_{nama_sheet}",
                        )

                        if sel_school != "Semua Sekolah":
                            classes = (
                                df_rekap[df_rekap["Sekolah"] == sel_school][
                                    "Kelas"
                                ]
                                .unique()
                                .tolist()
                                if "Kelas" in df_rekap.columns
                                else []
                            )
                        else:
                            classes = (
                                df_rekap["Kelas"].unique().tolist()
                                if "Kelas" in df_rekap.columns
                                else []
                            )
                        sel_class = col_f2.selectbox(
                            "**📚 Pilih Kelas**",
                            ["Semua Kelas"] + classes,
                            key=f"cls_{nama_sheet}",
                        )

                        df_filtered_tmp = df_rekap.copy()
                        if sel_school != "Semua Sekolah":
                            df_filtered_tmp = df_filtered_tmp[
                                df_filtered_tmp["Sekolah"] == sel_school
                            ]
                        if sel_class != "Semua Kelas":
                            df_filtered_tmp = df_filtered_tmp[
                                df_filtered_tmp["Kelas"] == sel_class
                            ]

                        mapels = (
                            df_filtered_tmp["Mapel"].unique().tolist()
                            if "Mapel" in df_filtered_tmp.columns
                            else []
                        )
                        sel_mapel = col_f3.selectbox(
                            "**📖 Pilih Mata Pelajaran**",
                            ["Semua Mapel"] + mapels,
                            key=f"mpl_{nama_sheet}",
                        )

                    # Terapkan Filter ke DataFrame Tampilan
                    df_final = df_rekap.copy()
                    if sel_school != "Semua Sekolah":
                        df_final = df_final[df_final["Sekolah"] == sel_school]
                    if sel_class != "Semua Kelas":
                        df_final = df_final[df_final["Kelas"] == sel_class]
                    if sel_mapel != "Semua Mapel":
                        df_final = df_final[df_final["Mapel"] == sel_mapel]

                    st.markdown("---")
                    with st.container(border=True):
                        st.dataframe(
                            df_final,
                            column_config={
                                "No_Absen": st.column_config.NumberColumn(
                                    "No. Absen", width="small"
                                )
                            },
                            use_container_width=True,
                        )

                    # Tombol Unduh Rekap dalam Format Excel
                    output_rekap = io.BytesIO()
                    with pd.ExcelWriter(output_rekap, engine="openpyxl") as writer:
                        df_final.to_excel(writer, index=False, sheet_name="Rekap")
                    excel_rekap_data = output_rekap.getvalue()

                    st.download_button(
                        label=f"📥 **Download {nama_sheet} (Excel)**",
                        data=excel_rekap_data,
                        file_name=f"Rekap_{nama_sheet.replace(' ', '_')}.xlsx",
                        mime=(
                            "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
                        ),
                        key=f"dl_btn_{nama_sheet}",
                    )

                except Exception:
                    st.info(
                        f"Tab '{nama_sheet}' belum tersedia atau belum ada data."
                    )

            with tab_ganjil:
                st.markdown("### **Rekap Semester Ganjil**")
                tampilkan_rekap_filter("Rekap Semester Ganjil")

            with tab_genap:
                st.markdown("### **Rekap Semester Genap**")
                tampilkan_rekap_filter("Rekap Semester Genap")