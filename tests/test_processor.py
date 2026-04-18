"""
Test suite for StockLedger — ETL Processor
Run with: python -m pytest tests/ -v
"""
import os
import sys
import pytest
import tempfile
import pandas as pd

sys.path.insert(0, os.path.join(os.path.dirname(__file__), ".."))
from modules.processor import (
    load_and_validate,
    clean_data,
    build_col_structure,
    build_static_lookup,
    aggregate_by_sku,
    process_file,
    REQUIRED_COLUMNS,
    QTY_IN_TYPES,
    QTY_OUT_TYPES,
    MONTH_ID,
)


# ─────────────────────────────────────────────
# FIXTURES
# ─────────────────────────────────────────────

def make_valid_df(rows=10):
    # Nama transaksi sesuai QTY_IN_TYPES & QTY_OUT_TYPES di processor.py
    SUMBER_CYCLE = [
        "PEMBELIAN", "RELOKASI IN", "PENJUALAN",
        "BARANG RUSAK", "PEMUTIHAN", "BARANG KADALUARSA",
    ]
    QTY_CYCLE = [10, 5, 3, 2, 8, 1]

    data = {
        "kd_cabang":        ["SBN"] * rows,
        "nm_cabang":        ["SUMBER BERKAH NASIONAL"] * rows,
        "nm_klasifikasi":   ["Inventaris"] * rows,
        "nm_divisi":        ["KAMAR BEDAH"] * rows,
        "nm_lokasi":        ["Operasi UMUM"] * rows,
        "kd_barang":        [f"SKU{i:05d}" for i in range(rows)],
        "tanggal":          [pd.Timestamp(f"2025-{(i % 12) + 1:02d}-01") for i in range(rows)],
        "sumber":           [SUMBER_CYCLE[i % len(SUMBER_CYCLE)] for i in range(rows)],
        "status_transaksi": ["PENAMBAH" if SUMBER_CYCLE[i % len(SUMBER_CYCLE)] in QTY_IN_TYPES
                             else "PENGURANG" for i in range(rows)],
        "quantity":         [QTY_CYCLE[i % len(QTY_CYCLE)] for i in range(rows)],
        "harga_dasar":      [10000.0] * rows,
        "persen_diskon":    [0.0] * rows,
        "persen_ppn":       [11] * rows,
        "harga_satuan_net": [11100.0] * rows,
    }
    return pd.DataFrame(data)


def save_temp_xlsx(df, suffix=".xlsx"):
    tf = tempfile.NamedTemporaryFile(suffix=suffix, delete=False)
    df.to_excel(tf.name, index=False)
    tf.close()
    return tf.name


# ─────────────────────────────────────────────
# LOAD & VALIDATE TESTS
# ─────────────────────────────────────────────

class TestLoadAndValidate:

    def test_valid_xlsx_loads_successfully(self):
        df = make_valid_df()
        path = save_temp_xlsx(df)
        try:
            result, meta = load_and_validate(path)
            assert len(result) == 10
            assert meta["total_rows"] == 10
            assert meta["unique_skus"] == 10
        finally:
            os.unlink(path)

    def test_missing_columns_raises_value_error(self):
        df = make_valid_df().drop(columns=["kd_barang", "tanggal"])
        path = save_temp_xlsx(df)
        try:
            with pytest.raises(ValueError, match="Kolom tidak ditemukan"):
                load_and_validate(path)
        finally:
            os.unlink(path)

    def test_empty_dataframe_loads_with_zero_rows(self):
        df = pd.DataFrame(columns=list(REQUIRED_COLUMNS))
        path = save_temp_xlsx(df)
        try:
            result, meta = load_and_validate(path)
            assert meta["total_rows"] == 0
        finally:
            os.unlink(path)

    def test_unsupported_extension_raises_value_error(self):
        with tempfile.NamedTemporaryFile(suffix=".json", delete=False) as tf:
            tf.write(b"{}")
            tf.close()
            try:
                with pytest.raises(ValueError, match="Format file tidak didukung"):
                    load_and_validate(tf.name)
            finally:
                os.unlink(tf.name)

    def test_csv_file_loads_successfully(self):
        df = make_valid_df()
        tf = tempfile.NamedTemporaryFile(suffix=".csv", delete=False)
        df.to_csv(tf.name, index=False)
        tf.close()
        try:
            result, meta = load_and_validate(tf.name)
            assert meta["total_rows"] == 10
        finally:
            os.unlink(tf.name)


# ─────────────────────────────────────────────
# CLEAN DATA TESTS
# ─────────────────────────────────────────────

class TestCleanData:

    def test_invalid_dates_are_dropped(self):
        df = make_valid_df(5)
        df["tanggal"] = df["tanggal"].astype(object)
        df.loc[0, "tanggal"] = "not-a-date"
        cleaned = clean_data(df)
        assert len(cleaned) == 4

    def test_numeric_coercion_fills_nan_with_zero(self):
        df = make_valid_df(3)
        df["quantity"]    = df["quantity"].astype(object)
        df["harga_dasar"] = df["harga_dasar"].astype(object)
        df.loc[0, "quantity"]    = None
        df.loc[1, "harga_dasar"] = "bad"
        cleaned = clean_data(df)
        assert cleaned.loc[0, "quantity"] == 0
        assert cleaned.loc[1, "harga_dasar"] == 0

    def test_bulan_dan_tahun_column_created(self):
        """clean_data harus menambah kolom bulan dan tahun dari tanggal."""
        df = make_valid_df()
        cleaned = clean_data(df)
        assert "bulan" in cleaned.columns
        assert "tahun" in cleaned.columns
        assert cleaned["tahun"].iloc[0] == 2025

    def test_sumber_normalize_applied(self):
        """clean_data harus normalisasi nama transaksi lama ke standar baru."""
        df = make_valid_df(3)
        df["sumber"] = ["IN RELOKASI", "BARANG_RUSAK", "BARANG_KADALUARSA"]
        cleaned = clean_data(df)
        assert "RELOKASI IN"       in cleaned["sumber"].values
        assert "BARANG RUSAK"      in cleaned["sumber"].values
        assert "BARANG KADALUARSA" in cleaned["sumber"].values

    def test_string_columns_uppercased(self):
        df = make_valid_df(3)
        df["sumber"] = ["pembelian", "relokasi in", "penjualan"]
        cleaned = clean_data(df)
        for val in cleaned["sumber"]:
            assert val == val.upper()


# ─────────────────────────────────────────────
# BUSINESS LOGIC TESTS
# ─────────────────────────────────────────────

class TestBusinessLogic:

    def test_col_structure_has_in_and_out(self):
        """build_col_structure harus menghasilkan kolom IN dan OUT."""
        df = make_valid_df(6)
        cleaned = clean_data(df)
        cols, first_in, last_in, first_out, last_out, saldo_col = \
            build_col_structure(cleaned)
        flows = {ci["flow"] for ci in cols}
        assert "IN"  in flows
        assert "OUT" in flows
        assert first_in  < last_in
        assert first_out < last_out
        assert saldo_col > last_out

    def test_col_structure_sumber_sesuai_mapping(self):
        """Kolom IN hanya dari QTY_IN_TYPES, kolom OUT hanya dari QTY_OUT_TYPES."""
        df = make_valid_df(12)
        cleaned = clean_data(df)
        cols, *_ = build_col_structure(cleaned)
        for ci in cols:
            if ci["flow"] == "IN":
                assert ci["sumber"] in QTY_IN_TYPES
            else:
                assert ci["sumber"] in QTY_OUT_TYPES

    def test_static_lookup_indexed_by_kd_barang(self):
        """build_static_lookup harus return DataFrame indexed by kd_barang."""
        df = make_valid_df(6)
        cleaned = clean_data(df)
        lookup = build_static_lookup(cleaned)
        assert lookup.index.name == "kd_barang"
        assert "harga_dasar"      in lookup.columns
        assert "persen_diskon"    in lookup.columns
        assert "harga_satuan_net" in lookup.columns

    def test_pembelian_price_overrides_other_sources(self):
        """Harga SKU harus diambil dari PEMBELIAN jika ada."""
        df = make_valid_df(2)
        df["kd_barang"] = ["SKU001"] * 2
        df["sumber"]    = ["PENJUALAN", "PEMBELIAN"]
        df["harga_dasar"] = [5000.0, 10000.0]  # PEMBELIAN harus menang
        cleaned = clean_data(df)
        lookup = build_static_lookup(cleaned)
        assert lookup.loc["SKU001", "harga_dasar"] == 10000.0

    def test_aggregate_by_sku_returns_one_row_per_sku(self):
        """aggregate_by_sku harus return satu baris per SKU."""
        df = make_valid_df(6)
        cleaned = clean_data(df)
        cols, first_in, last_in, first_out, last_out, saldo_col = \
            build_col_structure(cleaned)
        lookup = build_static_lookup(cleaned)
        skus   = sorted(cleaned["kd_barang"].unique())
        result = aggregate_by_sku(cleaned, skus, cols, lookup)
        assert len(result) == len(skus)
        assert "kd_barang" in result.columns


# ─────────────────────────────────────────────
# INTEGRATION TESTS
# ─────────────────────────────────────────────

class TestIntegration:

    def test_full_pipeline_generates_xlsx(self, tmp_path):
        df = make_valid_df(20)
        input_path = str(tmp_path / "test_input.xlsx")
        df.to_excel(input_path, index=False)
        out_path, meta = process_file(input_path, str(tmp_path), year=2025)
        assert os.path.exists(out_path)
        assert out_path.endswith(".xlsx")
        assert meta["total_rows"] == 20

    def test_output_has_13_sheets(self, tmp_path):
        """Output harus punya 13 sheet: TOTAL + JAN 2025 s/d DES 2025."""
        df = make_valid_df(20)
        input_path = str(tmp_path / "test_input.xlsx")
        df.to_excel(input_path, index=False)
        out_path, _ = process_file(input_path, str(tmp_path), year=2025)
        xl = pd.read_excel(out_path, sheet_name=None)
        sheet_names = list(xl.keys())
        assert "TOTAL" in sheet_names
        for bulan_id in MONTH_ID.values():
            expected = f"{bulan_id} 2025"
            assert expected in sheet_names, f"Sheet '{expected}' tidak ditemukan"

    def test_output_filename_contains_year(self, tmp_path):
        """Nama file output harus mengandung tahun."""
        df = make_valid_df(10)
        input_path = str(tmp_path / "test_input.xlsx")
        df.to_excel(input_path, index=False)
        out_path, meta = process_file(input_path, str(tmp_path), year=2025)
        assert "2025" in os.path.basename(out_path)
        assert meta["year"] == 2025

    def test_wrong_year_raises_value_error(self, tmp_path):
        df = make_valid_df(5)
        input_path = str(tmp_path / "test_input.xlsx")
        df.to_excel(input_path, index=False)
        with pytest.raises(ValueError, match="Tidak ada data untuk tahun"):
            process_file(input_path, str(tmp_path), year=1999)

    def test_all_transaction_types_processed(self, tmp_path):
        """Semua jenis transaksi IN dan OUT harus bisa diproses tanpa error."""
        df = make_valid_df(7)
        df["kd_barang"] = ["SKU001"] * 7
        df["sumber"] = [
            "PEMBELIAN", "RELOKASI IN",       # QTY_IN_TYPES
            "PENJUALAN", "PINDAH CABANG",      # QTY_OUT_TYPES
            "PEMUTIHAN", "BARANG RUSAK",
            "BARANG KADALUARSA",
        ]
        df["quantity"] = [100, 50, 30, 10, 20, 5, 3]
        input_path = str(tmp_path / "all_types.xlsx")
        df.to_excel(input_path, index=False)
        out_path, meta = process_file(input_path, str(tmp_path), year=2025)
        assert os.path.exists(out_path)
        assert meta["total_rows"] == 7
