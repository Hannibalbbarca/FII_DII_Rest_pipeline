from pathlib import Path

from openpyxl import load_workbook

from fii_dii_pipeline import enriched, validate, write_gross_workbook, write_percentage_workbook


def sample():
    return enriched(
        {
            "trade_date": "2026-11-30",
            "turnover_scope": "NSE+BSE+MSEI",
            "nse_turnover_crore": 800,
            "bse_turnover_crore": 200,
            "msei_turnover_crore": 0,
            "total_turnover_crore": 1000,
            "fii_buy_crore": 200,
            "fii_sell_crore": 250,
            "dii_buy_crore": 150,
            "dii_sell_crore": 100,
            "flow_source": "test",
            "turnover_source": "test",
            "data_status": "complete",
        }
    )


def test_residual_and_net_shares_balance():
    row = sample()
    assert row["retail_buy_crore"] == 650
    assert row["retail_sell_crore"] == 650
    assert row["fii_net_share"] == -0.05
    assert row["dii_net_share"] == 0.05
    assert row["retail_net_share"] == 0
    validate([row])


def test_two_workbooks_include_net_columns(tmp_path: Path):
    row = sample()
    gross = tmp_path / "gross.xlsx"
    shares = tmp_path / "shares.xlsx"
    write_gross_workbook([row], gross)
    write_percentage_workbook([row], shares)
    gross_book = load_workbook(gross, read_only=True, data_only=False)
    share_book = load_workbook(shares, read_only=True, data_only=False)
    assert gross_book["Gross daily data"]["I7"].value == "FII net"
    assert gross_book["Gross daily data"]["O7"].value == "Retail net"
    assert share_book["Turnover shares"]["E7"].value == "FII net %"
    assert share_book["Turnover shares"]["K7"].value == "Retail net %"
