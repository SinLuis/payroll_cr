import io
import re
import pandas as pd
import streamlit as st
from openpyxl import load_workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter, column_index_from_string

# Mapping nama bulan Indonesia/Inggris -> (nomor bulan, singkatan 3 huruf, nama lengkap)
BULAN_MAP = {
    "JANUARI": (1, "JAN", "Januari"), "JAN": (1, "JAN", "Januari"), "JANUARY": (1, "JAN", "Januari"),
    "FEBRUARI": (2, "FEB", "Februari"), "FEB": (2, "FEB", "Februari"), "FEBRUARY": (2, "FEB", "Februari"),
    "MARET": (3, "MAR", "Maret"), "MAR": (3, "MAR", "Maret"), "MARCH": (3, "MAR", "Maret"),
    "APRIL": (4, "APR", "April"), "APR": (4, "APR", "April"),
    "MEI": (5, "MEI", "Mei"), "MAY": (5, "MEI", "Mei"),
    "JUNI": (6, "JUN", "Juni"), "JUN": (6, "JUN", "Juni"), "JUNE": (6, "JUN", "Juni"),
    "JULI": (7, "JUL", "Juli"), "JUL": (7, "JUL", "Juli"), "JULY": (7, "JUL", "Juli"),
    "AGUSTUS": (8, "AGU", "Agustus"), "AGU": (8, "AGU", "Agustus"), "AUG": (8, "AGU", "Agustus"), "AUGUST": (8, "AGU", "Agustus"),
    "SEPTEMBER": (9, "SEP", "September"), "SEP": (9, "SEP", "September"), "SEPT": (9, "SEP", "September"),
    "OKTOBER": (10, "OKT", "Oktober"), "OKT": (10, "OKT", "Oktober"), "OCT": (10, "OKT", "Oktober"), "OCTOBER": (10, "OKT", "Oktober"),
    "NOVEMBER": (11, "NOV", "November"), "NOV": (11, "NOV", "November"),
    "DESEMBER": (12, "DES", "Desember"), "DES": (12, "DES", "Desember"), "DEC": (12, "DES", "Desember"), "DECEMBER": (12, "DES", "Desember"),
}


def parse_periode_a2(nilai_a2: str) -> tuple[str, int | None, int | None, str]:
    """
    Mengekstrak singkatan bulan + tahun dari teks seperti 'SALARY DESEMBER II 2026'.
    Mengembalikan: (label_periode, nomor_bulan, tahun, nama_bulan_lengkap)
    Contoh: ('DES 2026', 12, 2026, 'Desember')
    """
    teks = str(nilai_a2).upper().strip()

    match_tahun = re.search(r"\b(20\d{2})\b", teks)
    tahun = int(match_tahun.group(1)) if match_tahun else None

    bulan_num = None
    bulan_label = None
    bulan_nama = ""
    for kata in re.findall(r"[A-Z]+", teks):
        if kata in BULAN_MAP:
            bulan_num, bulan_label, bulan_nama = BULAN_MAP[kata]
            break

    if bulan_label and tahun:
        return f"{bulan_label} {tahun}", bulan_num, tahun, bulan_nama
    return teks, bulan_num, tahun, bulan_nama


def cari_kolom_tanggal(df_raw: pd.DataFrame, start_col_letter: str = "X", stop_row_excel: int = 4) -> list[tuple[int, int]]:
    """
    Mencari kolom tanggal mulai dari start_col_letter (default 'X') sampai
    bertemu tulisan 'Cuti' pada baris stop_row_excel (default baris 4).
    Mengembalikan list of tuple: (col_idx_0based, hari_int).
    """
    start_idx = column_index_from_string(start_col_letter.upper()) - 1
    stop_row_idx = stop_row_excel - 1
    max_col = df_raw.shape[1]

    hasil = []
    for col_idx in range(start_idx, max_col):
        if stop_row_idx < df_raw.shape[0]:
            val_stop = df_raw.iat[stop_row_idx, col_idx]
            if pd.notna(val_stop) and "cuti" in str(val_stop).strip().lower():
                break

        hari = None
        for r_idx in range(3, min(7, df_raw.shape[0])):
            val = df_raw.iat[r_idx, col_idx]
            if pd.notna(val):
                s_val = str(val).strip()
                if re.fullmatch(r"\d{1,2}(\.0+)?", s_val):
                    angka = int(float(s_val))
                    if 1 <= angka <= 31:
                        hari = angka
                        break

        if hari is not None:
            hasil.append((col_idx, hari))

    return hasil


def hitung_daftar_tanggal(kolom_tanggal: list[tuple[int, int]], bulan_num: int, tahun: int) -> list[tuple[int, str]]:
    """
    Menghasilkan pasangan (col_idx, 'YYYY-MM-DD') dari kolom tanggal.
    Mendukung periode lintas bulan (contoh: 21..30 bulan sebelumnya, lalu 1..5 bulan berjalan).
    """
    if not kolom_tanggal:
        return []

    hari_list = [h for _, h in kolom_tanggal]
    idx_reset = None
    for i in range(1, len(hari_list)):
        if hari_list[i] < hari_list[i - 1]:
            idx_reset = i
            break

    hasil = []
    for i, (col_idx, hari) in enumerate(kolom_tanggal):
        b, t = bulan_num, tahun
        if idx_reset is not None and i < idx_reset:
            b = bulan_num - 1
            if b == 0:
                b = 12
                t -= 1
        hasil.append((col_idx, f"{t:04d}-{b:02d}-{hari:02d}"))

    return hasil


def bersihkan_weight(val, default_non_angka: int = 100):
    """
    Jika sel kosong -> dibiarkan kosong.
    Jika berisi teks non-angka (seperti 'interview', 'izin', dll.) -> ubah jadi 100.
    Jika angka valid -> pertahankan angkanya.
    """
    if pd.isna(val) or str(val).strip() == "":
        return 0
    try:
        angka = float(str(val).strip().replace(",", "."))
        return int(angka) if angka.is_integer() else angka
    except (ValueError, TypeError):
        return default_non_angka


def olah_ke_template(
    df_raw: pd.DataFrame,
    periode_str: str,
    daftar_tanggal: list[tuple[int, str]],
    start_data_row_excel: int = 8,
    nilai_kosong_teks: int = 100,
) -> pd.DataFrame:
    """
    Mengubah data mentah (mulai baris 8) ke format template:
    Period | Employeeid | Date | Weight | Reject
    """
    start_idx = start_data_row_excel - 1
    rows_out = []

    for r_idx in range(start_idx, df_raw.shape[0]):
        val_a = df_raw.iat[r_idx, 0] if df_raw.shape[1] > 0 else None
        if pd.isna(val_a) or str(val_a).strip() == "":
            continue

        emp_id = df_raw.iat[r_idx, 3] if df_raw.shape[1] > 3 else ""
        if pd.isna(emp_id):
            emp_id = ""
        else:
            if isinstance(emp_id, float) and emp_id.is_integer():
                emp_id = str(int(emp_id))
            else:
                emp_id = str(emp_id).strip()

        for col_idx, tanggal_str in daftar_tanggal:
            weight_val = bersihkan_weight(df_raw.iat[r_idx, col_idx], default_non_angka=nilai_kosong_teks)

            rows_out.append({
                "Period": periode_str,
                "Employeeid": emp_id,
                "Date": tanggal_str,
                "Weight": weight_val,
                "Reject": 0,
            })

    return pd.DataFrame(rows_out, columns=["Period", "Employeeid", "Date", "Weight", "Reject"])


def export_excel_styled(df_hasil: pd.DataFrame, sheet_name: str = "BW2 - Desember 2026") -> bytes:
    """Menyimpan DataFrame ke bytes Excel (.xlsx) sesuai format sheet BW2 - Desember 2026."""
    sheet_name = sheet_name[:31] if sheet_name else "Template"

    output = io.BytesIO()
    with pd.ExcelWriter(output, engine="openpyxl") as writer:
        df_hasil.to_excel(writer, index=False, sheet_name=sheet_name)

    output.seek(0)
    wb = load_workbook(output)
    ws = wb.active

    header_fill = PatternFill(start_color="1F4E78", end_color="1F4E78", fill_type="solid")
    header_font = Font(color="FFFFFF", bold=True, size=11, name="Calibri")
    data_font = Font(size=10, name="Calibri")
    thin_side = Side(style="thin", color="BFBFBF")
    border = Border(left=thin_side, right=thin_side, top=thin_side, bottom=thin_side)

    ws.row_dimensions[1].height = 24
    for col_idx in range(1, ws.max_column + 1):
        cell = ws.cell(row=1, column=col_idx)
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = Alignment(horizontal="center", vertical="center")
        cell.border = border

    for row_idx in range(2, ws.max_row + 1):
        for col_idx in range(1, ws.max_column + 1):
            cell = ws.cell(row=row_idx, column=col_idx)
            cell.font = data_font
            cell.border = border
            if col_idx == 2:
                cell.number_format = "@"
                cell.alignment = Alignment(horizontal="center", vertical="center")
            elif col_idx in (1, 3):
                cell.alignment = Alignment(horizontal="center", vertical="center")
            else:
                cell.alignment = Alignment(horizontal="right", vertical="center")

    for col_idx in range(1, ws.max_column + 1):
        col_letter = get_column_letter(col_idx)
        max_len = max(
            (len(str(ws.cell(row=r, column=col_idx).value or "")) for r in range(1, min(ws.max_row + 1, 200))),
            default=10,
        )
        ws.column_dimensions[col_letter].width = min(max(max_len + 4, 14), 35)

    ws.freeze_panes = "A2"
    ws.auto_filter.ref = ws.dimensions

    final_buffer = io.BytesIO()
    wb.save(final_buffer)
    final_buffer.seek(0)
    return final_buffer.getvalue()


def main() -> None:
    st.set_page_config(page_title="Payroll Excel ke Template CR", page_icon="📊", layout="wide")
    st.title("📊 Pengolah Payroll Excel ke Template CR")
    st.write("Format output sesuai sheet **`BW2 - Desember 2026`**: `Period`, `Employeeid`, `Date`, `Weight`, `Reject`.")

    uploaded_file = st.file_uploader("Pilih file Excel (.xlsx / .xls)", type=["xlsx", "xls"])

    if uploaded_file is not None:
        try:
            excel_file = pd.ExcelFile(uploaded_file)
            selected_sheet = st.selectbox("Pilih Sheet Sumber", excel_file.sheet_names)

            df_raw = pd.read_excel(excel_file, sheet_name=selected_sheet, header=None, dtype={3: str})

            nilai_a2 = df_raw.iat[1, 0] if df_raw.shape[0] > 1 and df_raw.shape[1] > 0 else ""
            periode_str, bulan_num, tahun, bulan_nama = parse_periode_a2(nilai_a2)

            default_sheet_out = f"BW2 - {bulan_nama} {tahun}" if (bulan_nama and tahun) else "Hasil Template"

            col1, col2, col3, col4 = st.columns(4)
            with col1:
                st.info(f"**Sel A2:** `{nilai_a2}`")
            with col2:
                periode_input = st.text_input("Period (Kolom A)", value=periode_str)
            with col3:
                start_col = st.text_input("Kolom Awal Tanggal", value="X")
            with col4:
                sheet_out = st.text_input("Nama Sheet Output", value=default_sheet_out)

            if bulan_num is None or tahun is None:
                st.warning("Bulan atau tahun tidak terdeteksi otomatis dari sel A2. Isi manual:")
                c_b, c_t = st.columns(2)
                with c_b:
                    bulan_num = st.number_input("Nomor Bulan (1-12)", min_value=1, max_value=12, value=12)
                with c_t:
                    tahun = st.number_input("Tahun", min_value=2000, max_value=2100, value=2026)

            kolom_tanggal = cari_kolom_tanggal(df_raw, start_col_letter=start_col, stop_row_excel=4)

            if not kolom_tanggal:
                st.error(f"Tidak ditemukan kolom tanggal mulai dari kolom `{start_col}` sebelum tulisan 'Cuti' di baris 4.")
            else:
                daftar_tanggal = hitung_daftar_tanggal(kolom_tanggal, int(bulan_num), int(tahun))
                info_kolom = ", ".join([f"{get_column_letter(c+1)} ({tgl})" for c, tgl in daftar_tanggal])
                st.success(f"Ditemukan **{len(daftar_tanggal)} kolom tanggal**: {info_kolom}")

            nama_output = st.text_input(
                "Nama file output",
                value=f"Template_CR - {periode_input}.xlsx" if periode_input else "Template_CR.xlsx",
            )

            if st.button("Proses ke Template Excel", type="primary", disabled=not bool(kolom_tanggal)):
                daftar_tanggal = hitung_daftar_tanggal(kolom_tanggal, int(bulan_num), int(tahun))
                df_hasil = olah_ke_template(
                    df_raw=df_raw,
                    periode_str=periode_input,
                    daftar_tanggal=daftar_tanggal,
                    start_data_row_excel=8,
                    nilai_kosong_teks=100,
                )

                if not nama_output.lower().endswith(".xlsx"):
                    nama_output += ".xlsx"

                excel_bytes = export_excel_styled(df_hasil, sheet_name=sheet_out)

                st.success(f"Berhasil! Total **{len(df_hasil):,} baris** siap diunduh.")
                st.dataframe(df_hasil.head(30), use_container_width=True)

                st.download_button(
                    label="⬇️ Unduh File Template Excel",
                    data=excel_bytes,
                    file_name=nama_output,
                    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                )
        except Exception as e:
            st.error(f"Gagal membaca atau memproses file: {e}")


if __name__ == "__main__":
    main()