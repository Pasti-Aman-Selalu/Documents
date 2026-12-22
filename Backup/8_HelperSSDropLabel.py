import configparser
import os
import openpyxl

CONFIG_FILE = "piutang.conf"
EXCEL_FILE = "Piutang_clean_temp.xlsx"
SHEET_NAME = "Sheet1"
TARGET_COLUMN = "No. Faktur"
LABEL_TO_DROP = "/INV/FPAS/"


def main():
    if not os.path.exists(CONFIG_FILE):
        print(f"--> File konfigurasi tidak ditemukan: {CONFIG_FILE}")
        return

    config = configparser.ConfigParser(
        inline_comment_prefixes=(chr(35), ";"),
        interpolation=None,
    )
    config.read(CONFIG_FILE, encoding="utf-8-sig")

    if not config.has_section("AR"):
        print("--> Seksi [AR] tidak ditemukan di piutang.conf")
        return

    drop_flag = config.get("AR", "ar_drop_label_inv", fallback="No").strip().lower()

    if drop_flag == "no":
        print("--> ar_drop_label_inv bernilai No. Proses dilewati.")
        return

    if drop_flag != "ya":
        print(f"--> Nilai ar_drop_label_inv tidak dikenali: {drop_flag}. Proses dilewati.")
        return

    if not os.path.exists(EXCEL_FILE):
        print(f"--> File Excel tidak ditemukan: {EXCEL_FILE}")
        return

    wb = openpyxl.load_workbook(EXCEL_FILE)
    ws = wb[SHEET_NAME] if SHEET_NAME in wb.sheetnames else wb.active

    target_col_idx = None
    for col in range(1, ws.max_column + 1):
        header_val = ws.cell(row=1, column=col).value
        if header_val is not None and str(header_val).strip() == TARGET_COLUMN:
            target_col_idx = col
            break

    if target_col_idx is None:
        wb.close()
        print(f"--> Kolom {TARGET_COLUMN} tidak ditemukan.")
        return

    updated_count = 0
    for row in range(2, ws.max_row + 1):
        cell = ws.cell(row=row, column=target_col_idx)
        if isinstance(cell.value, str) and LABEL_TO_DROP in cell.value:
            cell.value = cell.value.replace(LABEL_TO_DROP, "").strip()
            updated_count += 1

    try:
        wb.save(EXCEL_FILE)
        print(f"--> Selesai. Label {LABEL_TO_DROP} berhasil dihapus pada {updated_count} baris.")
    except PermissionError:
        print(f"--> Gagal menyimpan {EXCEL_FILE}. Pastikan file sedang tidak dibuka.")
    finally:
        wb.close()


if __name__ == "__main__":
    main()
