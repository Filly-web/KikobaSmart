from pathlib import Path

APP = Path(__file__).resolve().parents[1] / "app.py"


def test_contribution_report_filters_by_allocated_period_not_payment_date():
    source = APP.read_text(encoding="utf-8")
    start = source.index("def contribution_report_rows(")
    end = source.index('@app.route("/contributions/reports/export.xlsx")', start)
    helper = source[start:end]
    assert "outerjoin(ContributionPeriod" in helper
    assert "ContributionPeriod.period>=first_period" in helper
    assert "ContributionPeriod.period<=last_period" in helper
    assert "Transaction.transaction_date>=start" in helper
    assert "Transaction.transaction_date<=end" in helper


def test_excel_details_keep_payment_date_and_show_allocated_month():
    source = APP.read_text(encoding="utf-8")
    assert '["Payment Date","Allocated Month"' in source
    assert 'x.period.period if x.period else x.transaction_date.strftime("%Y-%m")' in source
