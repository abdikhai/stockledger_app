import os
import pandas as pd
from openpyxl import Workbook
from openpyxl.styles import PatternFill, Font, Alignment, Border, Side
from openpyxl.utils import get_column_letter

# CONSTANTS
REQUIRED_COLUMNS = {
    "kd_cabang", "nm_cabang", "nm_klasifikasi", "nm_divisi",
    "nm_lokasi", "kd_barang", "tanggal", "sumber",
    "status_transaksi", "quantity", "harga_dasar",
    "persen_diskon", "persen_ppn", "harga_satuan_net",
}

SUMBER_NORMALIZE = {
    "IN RELOKASI":       "RELOKASI IN",
    "BARANG_RUSAK":      "BARANG RUSAK",
    "BARANG_KADALUARSA": "BARANG KADALUARSA",
}

QTY_IN_TYPES  = ["PEMBELIAN", "RELOKASI IN"]
QTY_OUT_TYPES = ["PENJUALAN", "PINDAH CABANG", "PEMUTIHAN", "BARANG RUSAK", "BARANG KADALUARSA"]

MONTH_ID = {
    1:"JAN", 2:"FEB", 3:"MAR", 4:"APR",
    5:"MEI", 6:"JUN", 7:"JUL", 8:"AGU",
    9:"SEP", 10:"OKT", 11:"NOV", 12:"DES",
}
MONTH_FULL = {
    1:"Januari", 2:"Februari", 3:"Maret", 4:"April",
    5:"Mei", 6:"Juni", 7:"Juli", 8:"Agustus",
    9:"September", 10:"Oktober", 11:"November", 12:"Desember",
}

# Column indices (1-based), matching template layout
COL_KODE        = 1   # A: KODE BARANG
COL_KLASIF      = 2   # B: KLASIFIKASI
COL_HS          = 3   # C: HARGA SATUAN
COL_DISC        = 4   # D: DISC (%)
COL_PPN         = 5   # E: PPN (%)
COL_HS_DISC     = 6   # F: HS - DISC
COL_HS_DISC_PPN = 7   # G: HS - DISC + PPN
COL_HS_PPN      = 8   # H: HS + PPN
COL_HJ          = 9   # I: HARGA JUAL
COL_SA          = 10  # J: SALDO AWAL
N_STATIC        = 9   # Static cols A-I

MINT  = "B7E1CD"   # FFB7E1CD - template header color
WHITE = "FFFFFF"



# STYLE HELPERS
def _fill(hex6):
    return PatternFill("solid", fgColor="FF" + hex6 if len(hex6) == 6 else hex6)

def _border():
    s = Side(style="thin", color="FF000000")
    return Border(left=s, right=s, top=s, bottom=s)

def _font(bold=False, size=9):
    return Font(bold=bold, size=size, name="Calibri")

def _align(h="center", wrap=True):
    return Alignment(horizontal=h, vertical="center", wrap_text=wrap)

def wc(ws, row, col, value=None, bold=False, bg=None,
       align_h="center", border=True, num_fmt=None):
    """Write cell with common styling."""
    cell = ws.cell(row=row, column=col, value=value)
    cell.font      = _font(bold=bold)
    cell.alignment = _align(align_h)
    if bg is not None:
        cell.fill = _fill(bg)
    if border:
        cell.border = _border()
    if num_fmt:
        cell.number_format = num_fmt
    return cell

def merge_header(ws, r1, c1, r2, c2, label, bold=True):
    """Merge and write a MINT-filled header cell; apply fill+border to all cells in range."""
    if not (r1 == r2 and c1 == c2):
        ws.merge_cells(start_row=r1, start_column=c1, end_row=r2, end_column=c2)
    # Set value+style on top-left
    wc(ws, r1, c1, label, bold=bold, bg=MINT)
    # Apply fill+border to every cell in range (needed for correct Excel rendering)
    for r in range(r1, r2 + 1):
        for c in range(c1, c2 + 1):
            cell = ws.cell(row=r, column=c)
            cell.fill   = _fill(MINT)
            cell.border = _border()
            if not (r == r1 and c == c1):
                cell.alignment = _align()


# 1. LOAD & VALIDATE DATA
def load_and_validate(filepath):
    ext = os.path.splitext(filepath)[1].lower()
    if ext in (".xlsx", ".xls"):
        df = pd.read_excel(filepath)
    elif ext == ".csv":
        df = pd.read_csv(filepath)
    else:
        raise ValueError(f"Format file tidak didukung: {ext}")

    df.columns = [c.strip().lower().replace(" ", "_") for c in df.columns]
    missing = REQUIRED_COLUMNS - set(df.columns)
    if missing:
        raise ValueError(f"Kolom tidak ditemukan: {', '.join(sorted(missing))}")

    meta = {
        "total_rows": len(df),
        "unique_skus": df["kd_barang"].nunique(),
        "unique_branches": df["kd_cabang"].nunique(),
    }
    return df, meta



# 2. CLEAN & NORMALIZE DATA
def clean_data(df):
    df = df.copy()
    df["tanggal"] = pd.to_datetime(df["tanggal"], errors="coerce", format="mixed")
    df.dropna(subset=["tanggal"], inplace=True)

    for col in ("quantity", "harga_dasar", "persen_diskon", "persen_ppn", "harga_satuan_net"):
        df[col] = pd.to_numeric(df[col], errors="coerce").fillna(0)

    for col in ("kd_cabang", "nm_cabang", "sumber", "status_transaksi",
                "nm_klasifikasi", "nm_divisi", "nm_lokasi", "kd_barang"):
        df[col] = df[col].astype(str).str.strip().str.upper()

    df["sumber"] = df["sumber"].replace(SUMBER_NORMALIZE)
    df["bulan"]  = df["tanggal"].dt.month
    df["tahun"]  = df["tanggal"].dt.year
    return df

# 3. BUILD COLUMN STRUCTURE
def build_col_structure(df):
    lokasi_per = {}
    for sumber in QTY_IN_TYPES + QTY_OUT_TYPES:
        loks = sorted(df[df["sumber"] == sumber]["nm_lokasi"].dropna().unique().tolist())
        lokasi_per[sumber] = loks

    idx = COL_SA + 1  # Dynamic cols start after SALDO AWAL
    cols = []

    first_in = idx
    for sumber in QTY_IN_TYPES:
        loks = lokasi_per[sumber]
        if loks:
            for lok in loks:
                cols.append({"flow": "IN", "sumber": sumber, "lokasi": lok, "col": idx})
                idx += 1
        else:
            cols.append({"flow": "IN", "sumber": sumber, "lokasi": "", "col": idx})
            idx += 1
    last_in = idx - 1

    first_out = idx
    for sumber in QTY_OUT_TYPES:
        loks = lokasi_per[sumber]
        if loks:
            for lok in loks:
                cols.append({"flow": "OUT", "sumber": sumber, "lokasi": lok, "col": idx})
                idx += 1
        else:
            cols.append({"flow": "OUT", "sumber": sumber, "lokasi": "", "col": idx})
            idx += 1
    last_out = idx - 1

    saldo_akhir_col = idx
    return cols, first_in, last_in, first_out, last_out, saldo_akhir_col



#4. BUILD STATIC PRICE LOOKUP

def build_static_lookup(df):
    scols = ["nm_klasifikasi", "harga_dasar", "persen_diskon", "persen_ppn", "harga_satuan_net"]
    base = (df.sort_values("tanggal")
              .drop_duplicates("kd_barang")
              .set_index("kd_barang")[scols])
    pem = df[df["sumber"] == "PEMBELIAN"]
    if not pem.empty:
        override = (pem.sort_values("tanggal")
                       .drop_duplicates("kd_barang")
                       .set_index("kd_barang")[scols])
        base.update(override)
    return base


# 5 — AGGREGATE BY SKU (qty per kd_barang, sumber, nm_lokasi)
def aggregate_by_sku(df_slice, skus, col_structure, static_lookup):
    if not df_slice.empty:
        grp = (df_slice.groupby(["kd_barang", "sumber", "nm_lokasi"])["quantity"]
                       .sum().to_dict())
    else:
        grp = {}

    records = []
    for kd in skus:
        rec = {"kd_barang": kd}
        if kd in static_lookup.index:
            row = static_lookup.loc[kd]
            rec.update({
                "nm_klasifikasi":   row["nm_klasifikasi"],
                "harga_dasar":      row["harga_dasar"],
                "persen_diskon":    row["persen_diskon"],
                "persen_ppn":       row["persen_ppn"],
                "harga_satuan_net": row["harga_satuan_net"],
            })
        else:
            rec.update({"nm_klasifikasi": "", "harga_dasar": 0,
                        "persen_diskon": 0, "persen_ppn": 0, "harga_satuan_net": 0})

        for ci in col_structure:
            if ci["lokasi"]:
                qty = int(grp.get((kd, ci["sumber"], ci["lokasi"]), 0))
            else:
                # Placeholder col: sum all nm_lokasi for this sumber
                qty = sum(v for (kb, sb, _), v in grp.items()
                          if kb == kd and sb == ci["sumber"])
            rec[f"__q{ci['col']}"] = int(qty)

        records.append(rec)

    return pd.DataFrame(records).reset_index(drop=True)

# 6. WRITE SHEET
def write_sheet(wb, sheet_name, df_agg, col_structure,
                first_in, last_in, first_out, last_out,
                saldo_col, year, month=None):

    ws = wb.create_sheet(sheet_name)
    ws.sheet_view.showGridLines = False
    total_cols = saldo_col

    # Static columns A-I: merged rows 1-4 
    labels = ["KODE BARANG","KLASIFIKASI","HARGA SATUAN","DISC (%)","PPN (%)",
              "HS - DISC","HS - DISC + PPN","HS + PPN","HARGA JUAL"]
    for c, lbl in enumerate(labels, 1):
        merge_header(ws, 1, c, 4, c, lbl)

    # Row 1: Period label spanning J → last column 
    period = f"TAHUN {year}" if month is None else f"{MONTH_FULL[month].upper()} {year}"
    merge_header(ws, 1, COL_SA, 1, total_cols, period)

    # Row 2: SALDO AWAL | QTT IN | QTT OUT | SALDO AKHIR 
    merge_header(ws, 2, COL_SA,        4, COL_SA,        "SALDO AWAL")
    merge_header(ws, 2, first_in,      2, last_in,       "QTT IN")
    merge_header(ws, 2, first_out,     2, last_out,      "QTT OUT")
    merge_header(ws, 2, saldo_col,     4, saldo_col,     "SALDO AKHIR")

    # Rows 3-4: Sumber type names + nm_lokasi
    def get_sumber_cols(flow, sumber):
        return [ci["col"] for ci in col_structure
                if ci["flow"] == flow and ci["sumber"] == sumber]

    for flow, all_types in [("IN", QTY_IN_TYPES), ("OUT", QTY_OUT_TYPES)]:
        for sumber in all_types:
            s_cols = get_sumber_cols(flow, sumber)
            if not s_cols:
                continue
            if len(s_cols) == 1:
                # Single column: merge rows 3-4
                merge_header(ws, 3, s_cols[0], 4, s_cols[0], sumber)
            else:
                # Multiple: row 3 spans all, row 4 = individual nm_lokasi
                merge_header(ws, 3, s_cols[0], 3, s_cols[-1], sumber)
                for ci in col_structure:
                    if ci["flow"] == flow and ci["sumber"] == sumber and ci["lokasi"]:
                        wc(ws, 4, ci["col"], ci["lokasi"], bold=True, bg=MINT)

    # Data rows start at row 5
    C  = get_column_letter
    START = 5
    for row_idx, row_data in df_agg.iterrows():
        r = START + row_idx

        # A: KODE BARANG
        wc(ws, r, COL_KODE, row_data["kd_barang"], align_h="left")

        # B: KLASIFIKASI
        wc(ws, r, COL_KLASIF, str(row_data.get("nm_klasifikasi", "")).title())

        # C: HARGA SATUAN
        wc(ws, r, COL_HS, float(row_data.get("harga_dasar", 0)), num_fmt="#,##0.00")

        # D: DISC (%)
        disc_raw = float(row_data.get("persen_diskon", 0))
        disc_val = disc_raw / 100.0 if disc_raw > 1 else disc_raw
        wc(ws, r, COL_DISC, disc_val, num_fmt="0.0000")

        # E: PPN (%) 
        ppn_raw = float(row_data.get("persen_ppn", 0))
        ppn_val = ppn_raw / 100.0 if ppn_raw > 1 else ppn_raw
        wc(ws, r, COL_PPN, ppn_val, num_fmt="0.0000")

        # F: HS - DISC  (=C-(D*C))
        wc(ws, r, COL_HS_DISC,
           f"={C(COL_HS)}{r}-({C(COL_DISC)}{r}*{C(COL_HS)}{r})",
           num_fmt="#,##0.00")

        # G: HS - DISC + PPN  (=F+(E*F))
        wc(ws, r, COL_HS_DISC_PPN,
           f"={C(COL_HS_DISC)}{r}+({C(COL_PPN)}{r}*{C(COL_HS_DISC)}{r})",
           num_fmt="#,##0.00")

        # H: HS + PPN  (=C+(E*C))
        wc(ws, r, COL_HS_PPN,
           f"={C(COL_HS)}{r}+({C(COL_PPN)}{r}*{C(COL_HS)}{r})",
           num_fmt="#,##0.00")

        # I: HARGA JUAL (static value from harga_satuan_net)
        wc(ws, r, COL_HJ, float(row_data.get("harga_satuan_net", 0)), num_fmt="#,##0.00")

        # J: SALDO AWAL = 0
        wc(ws, r, COL_SA, 0, bg=WHITE)

        # Dynamic qty columns
        for ci in col_structure:
            qty = int(row_data.get(f"__q{ci['col']}", 0))
            wc(ws, r, ci["col"], qty if qty != 0 else None)

        # SALDO AKHIR  (=J + SUM(IN range) - SUM(OUT range))
        formula = (f"={C(COL_SA)}{r}"
                   f"+SUM({C(first_in)}{r}:{C(last_in)}{r})"
                   f"-SUM({C(first_out)}{r}:{C(last_out)}{r})")
        wc(ws, r, saldo_col, formula, bold=True, bg=MINT)

    # TOTAL row 
    n_data     = len(df_agg)
    tr         = START + n_data        # baris tepat di bawah data terakhir
    data_start = START
    data_end   = START + n_data - 1    # jika n_data=0 → data_end < data_start → SUM=0

    def _total_style(cell, value=None, num_fmt="#,##0"):
        """Terapkan style baris TOTAL dan tulis nilai atau kosong jika 0."""
        cell.font         = Font(bold=True, size=10, name="Calibri")
        cell.fill         = _fill(MINT)
        cell.border       = _border()
        cell.alignment    = _align()
        if value is not None:
            cell.value        = value
            cell.number_format = num_fmt

    # A-I: label "TOTAL"
    ws.merge_cells(start_row=tr, start_column=COL_KODE,
                   end_row=tr,   end_column=COL_HJ)   # A sampai I
    lbl = ws.cell(row=tr, column=COL_KODE, value="TOTAL")
    lbl.font      = Font(bold=True, size=10, name="Calibri")
    lbl.fill      = _fill(MINT)
    lbl.alignment = _align("center")
    lbl.border    = _border()
    # Apply fill+border ke semua sel yang ikut dalam merge (B–I)
    for col_n in range(COL_KLASIF, COL_HJ + 1):
        cx = ws.cell(row=tr, column=col_n)
        cx.fill      = _fill(MINT)
        cx.border    = _border()
        cx.alignment = _align()

    # J–AC: SUM tiap kolom
    all_numeric_cols = [COL_SA] + [ci["col"] for ci in col_structure] + [saldo_col]

    for col_n in all_numeric_cols:
        cl = C(col_n)
        # Hitung total aktual dari df_agg untuk tahu apakah kosong
        if n_data > 0:
            key = f"__q{col_n}"
            if col_n == COL_SA:
                col_total = 0          # SALDO AWAL selalu 0
            elif col_n == saldo_col:
                # Hitung dari kolom IN dan OUT di df_agg
                in_sum  = sum(df_agg.get(f"__q{ci['col']}", 0).sum()
                              for ci in col_structure if ci["flow"] == "IN")
                out_sum = sum(df_agg.get(f"__q{ci['col']}", 0).sum()
                              for ci in col_structure if ci["flow"] == "OUT")
                col_total = in_sum - out_sum
            else:
                col_total = int(df_agg.get(key, pd.Series([0])).sum())
        else:
            col_total = 0

        cx = ws.cell(row=tr, column=col_n)
        if col_total == 0:
            _total_style(cx)
        else:
            # Ada nilai: tulis formula SUM
            _total_style(cx, value=f"=SUM({cl}{data_start}:{cl}{data_end})")

    # Tinggi baris total
    ws.row_dimensions[tr].height = 22

    # Column widths 
    fixed_widths = {
        COL_KODE: 28.75, COL_KLASIF: 14.0,
        COL_HS: 14.63,   COL_DISC: 10.0,
        COL_PPN: 10.0,   COL_HS_DISC: 14.0,
        COL_HS_DISC_PPN: 16.5, COL_HS_PPN: 14.0,
        COL_HJ: 14.13,   COL_SA: 11.0,
        saldo_col: 13.0,
    }
    for col_n, w in fixed_widths.items():
        ws.column_dimensions[C(col_n)].width = w
    for ci in col_structure:
        ws.column_dimensions[C(ci["col"])].width = 14.0

    # Row heights 
    for rn in [1, 2, 3, 4]:
        ws.row_dimensions[rn].height = 38


# PUBLIC API
def process_file(filepath, output_dir, year=None):

    df, meta = load_and_validate(filepath)
    df = clean_data(df)

    if year is None:
        year = int(df["tahun"].mode()[0])

    df_year = df[df["tahun"] == year].copy()
    if df_year.empty:
        raise ValueError(f"Tidak ada data untuk tahun {year}.")

    col_structure, first_in, last_in, first_out, last_out, saldo_col = \
        build_col_structure(df_year)

    static_lookup = build_static_lookup(df_year)
    all_skus = sorted(df_year["kd_barang"].unique().tolist())

    wb = Workbook()
    wb.remove(wb.active)

    # Sheet 1: TOTAL
    df_total = aggregate_by_sku(df_year, all_skus, col_structure, static_lookup)
    write_sheet(wb, "TOTAL", df_total, col_structure,
                first_in, last_in, first_out, last_out, saldo_col, year)

    # Sheets 2-13: Monthly
    for month in range(1, 13):
        df_m = df_year[df_year["bulan"] == month]
        skus_m = sorted(df_m["kd_barang"].unique().tolist()) if not df_m.empty else []
        df_agg_m = aggregate_by_sku(df_m, skus_m, col_structure, static_lookup) \
                   if skus_m else pd.DataFrame()

        write_sheet(wb, f"{MONTH_ID[month]} {year}", df_agg_m, col_structure,
                    first_in, last_in, first_out, last_out, saldo_col, year, month=month)

    base = os.path.splitext(os.path.basename(filepath))[0]
    output_filename = f"BukuBesar_{base}_{year}.xlsx"
    output_path = os.path.join(output_dir, output_filename)
    wb.save(output_path)

    meta["output_filename"] = output_filename
    meta["year"] = year
    return output_path, meta
