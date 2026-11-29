import pandas as pd
from openpyxl import load_workbook
from datetime import datetime
from pathlib import Path


def cari_baris(ws):
    hasil = {}

    for r in range(1, ws.max_row + 1):
        val = ws.cell(r, 2).value

        if val is None:
            continue

        hasil[str(val).strip().lower()] = r

    return hasil


def cari_kolom(ws):
    hasil = {}

    for c in range(1, ws.max_column + 1):
        p = ws.cell(2, c).value
        s = ws.cell(3, c).value

        if s is None:
            continue

        if str(s).strip().upper() != "REALISASI":
            continue

        if isinstance(p, datetime):
            key = p.strftime("%m/%Y")
        else:
            try:
                key = pd.to_datetime(p).strftime("%m/%Y")
            except:
                continue

        hasil[key] = c

    return hasil


def run(file_template, file_data, file_output):
    """
    Membuat file Kinerja Wilayah berdasarkan template dan data Excel.
    Logika pemetaan periode, idPelapor, jenis, dan Realisasi mengikuti
    script sumber.
    """

    FILE_TEMPLATE = Path(file_template)
    FILE_DATA = Path(file_data)
    FILE_OUTPUT = Path(file_output)

    FILE_OUTPUT.parent.mkdir(parents=True, exist_ok=True)

    df = pd.read_excel(FILE_DATA)

    df["idPelapor"] = df["idPelapor"].astype(str).str.strip()

    # Bersihkan nama kolom
    df.columns = (
        df.columns
        .astype(str)
        .str.replace('\xa0', ' ', regex=False)
        .str.strip()
    )

    print([repr(col) for col in df.columns])

    df["periodeData"] = pd.to_datetime(df["periodeData"])

    periode_valid = {
        "2023-12": "12/2023",
        "2024-12": "12/2024",
        "2025-12": "12/2025",
        "2026-01": "01/2026",
        "2026-03": "03/2026",
        "2026-06": "06/2026",
        "2026-07": "07/2026",
        "2026-02": "02/2026",
        "2026-04": "04/2026",
        "2026-05": "05/2026",
        "2026-08": "08/2026",
        "2026-09": "09/2026",
    }

    df["periode_key"] = df["periodeData"].dt.strftime("%Y-%m")
    df = df[df["periode_key"].isin(periode_valid.keys())]

    wb = load_workbook(FILE_TEMPLATE)

    master = wb["001"]

    for idpel in sorted(df["idPelapor"].unique()):
        if idpel not in wb.sheetnames:
            ws = wb.copy_worksheet(master)
            ws.title = idpel

    for idpel, data_id in df.groupby("idPelapor"):
        ws = wb[idpel]

        baris = cari_baris(ws)
        kolom = cari_kolom(ws)

        for _, r in data_id.iterrows():
            periode = periode_valid[r["periode_key"]]

            if periode not in kolom:
                continue

            jenis = str(r["jenis"]).strip().lower()

            if jenis not in baris:
                continue

            ws.cell(
                row=baris[jenis],
                column=kolom[periode]
            ).value = r["Realisasi"]

    if "001" in wb.sheetnames and "001" not in df["idPelapor"].unique():
        wb.remove(wb["001"])

    wb.save(FILE_OUTPUT)

    print("Selesai")
    return FILE_OUTPUT
