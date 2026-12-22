import json

from openpyxl import load_workbook

from bpml_excel import WORKBOOK_HEADERS, generate_bpml_excel, parse_system_files


def write_extract(path, key_figure, headers, rows):
    path.write_text(
        json.dumps(
            {
                "dataSet": {
                    "serviceName": "A4H610",
                    "keyFigureId": key_figure,
                    "timestamp": "20261026120026",
                    "header": headers,
                    "data": rows,
                }
            }
        ),
        encoding="utf-8",
    )


def test_generate_workbook(tmp_path):
    input_dir = tmp_path / "input"
    input_dir.mkdir()
    sales_payload = {
        "dataSet": {
            "serviceName": "A4H610",
            "keyFigureId": "KPSD000133",
            "timestamp": "20261026120026",
            "header": ["VBELN", "AUART", "ERDAT"],
            "data": [["0000000001", "FCQ", "20260101"]],
        }
    }
    (input_dir / "sales_a.json").write_text(json.dumps(sales_payload), encoding="utf-8")
    (input_dir / "sales_b.json").write_text(json.dumps(sales_payload), encoding="utf-8")
    write_extract(input_dir / "empty.json", "KWPM000219", ["AUFNR", "AUART"], [])
    write_extract(
        input_dir / "petst.json",
        "PETST03N01",
        ["PERIOD", "TASKTYPE", "ENTRY", "RTW", "TRANS_COUNT", "USER_COUNT"],
        [
            ["202609", "01", "VA01", "T", "145", "4"],
            ["202609", "01", "UNKNOWN_ACTIVITY", "T", "1", "1"],
        ],
    )
    (input_dir / "system.xml").write_text(
        '<?xml version="1.0"?><asx:abap xmlns:asx="http://www.sap.com/abapxml"><asx:values><HEADER_DATA><item><KEY>UsageSystem</KEY><VALUE>A4H</VALUE></item></HEADER_DATA></asx:values></asx:abap>',
        encoding="utf-8",
    )

    output = tmp_path / "output" / "BPML.xlsx"
    result = generate_bpml_excel(str(input_dir), str(output))

    assert result["duplicates_ignored"] == 1
    assert result["empty_dataset_count"] == 1
    assert output.exists()

    workbook = load_workbook(output)
    assert workbook.sheetnames == ["BPML", "Review", "System Info", "Attribution"]
    assert [cell.value for cell in workbook["BPML"][1]] == WORKBOOK_HEADERS
    rows = list(workbook["BPML"].iter_rows(min_row=2, values_only=True))

    sales_row = next(row for row in rows if row[0] == "3.5.4.1")
    assert sales_row[2] == "Market and Sell Products and Services"
    assert sales_row[4] == "Develop and manage sales plans"
    assert sales_row[6] == "Manage sales orders"
    assert sales_row[8] == "Accept and validate sales orders"

    example_row = next(row for row in rows if row[0] == "3.5.4.1.1.1.1")
    assert example_row[1] == "3"
    assert example_row[3] == "5"
    assert example_row[5] == "4"
    assert example_row[7] == "1"
    assert example_row[15] == "VA01"

    review_rows = list(workbook["Review"].iter_rows(min_row=2, values_only=True))
    assert any(row[0] == "Empty datasets" for row in review_rows)
    assert any(row[0] == "Duplicate uploads ignored" for row in review_rows)
    assert any(row[0] == "Unmapped activity" for row in review_rows)
    assert "APQC" in workbook["Attribution"]["A2"].value


def test_conflicting_extracts_are_ignored(tmp_path):
    write_extract(tmp_path / "first.json", "KPSD000133", ["VBELN"], [["1"]])
    write_extract(tmp_path / "second.json", "KPSD000133", ["VBELN"], [["2"]])

    parsed = parse_system_files(str(tmp_path))

    assert len(parsed["json_records"]) == 1
    assert parsed["conflicting_extracts"] == ["KPSD000133"]
