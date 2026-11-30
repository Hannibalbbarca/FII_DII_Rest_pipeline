from historical_flows import parse_month


HTML = """
<table><tbody>
<tr><td>30-Nov-2016</td><td>14,567.84</td><td>15,002.26</td><td>-434.42</td>
<td>2,997.27</td><td>2,320.59</td><td>676.68</td></tr>
</tbody></table>
"""


def test_parses_and_reconciles_monthly_gross_values():
    assert parse_month(HTML) == [
        {
            "date": "2016-11-30",
            "fii_buy": 14567.84,
            "fii_sell": 15002.26,
            "dii_buy": 2997.27,
            "dii_sell": 2320.59,
        }
    ]
