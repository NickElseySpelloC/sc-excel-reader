import sys

from sc_excel_reader import ExcelReader

EXCEL_FILE = "tests/test_excel.xlsx"
PORTFOLIO_FILE = "/Users/nick/dev/finance_tools/excel_tools/Portfolio.xlsm"
EXCEL_WRITE_FILE = "tests/test_excel_write.xlsx"


def test_load_table():
    """Test the ExcelReader class reading from a table."""
    # Create an instance of ExcelReader
    excel_reader = ExcelReader(PORTFOLIO_FILE)

    # Read a specific sheet
    try:
        sheet_data = excel_reader.extract_data(source_name="TableTradeAnalysis", source_type="sheet")
        print(f"Extracted {len(sheet_data)} rows from TableTradeAnalysis")
    except ImportError as e:
        print(f"Error reading sheet: {e}")
        sys.exit(1)


def test_write_table():
    """Test the ExcelReader class writing to a table."""
    # First read the TableComplex table from EXCEL_FILE to verify it exists and is read correctly
    # Create an instance of ExcelReader
    excel_reader = ExcelReader(EXCEL_FILE)

    # Read a specific sheet
    try:
        rows = excel_reader.extract_data(source_name="TableComplex", source_type="table")
    except ImportError as e:
        print(f"Error reading sheet: {e}")
        sys.exit(1)

    # Columns expected: Symbol, Date, Name, Currency, Price
    columns = ["Symbol", "Date", "Name", "Currency", "Price"]

    # Now write to a new file
    try:
        excel_writer = ExcelReader(EXCEL_WRITE_FILE, file_mode="write")
        excel_writer.write_table(sheet_name="Sheet 1", table_name="Table1", columns=columns, rows=[list(r.values()) for r in rows], freeze_header=True)
        print("Data written successfully to Table1.")
    except ImportError as e:
        print(f"Error writing to table: {e}")
        sys.exit(1)
    else:
        # Read back the data to verify it was written correctly
        try:
            sheet_data = excel_writer.extract_data(source_name="Table1", source_type="table")
        except ImportError as e:
            print(f"Error reading sheet after writing: {e}")
            sys.exit(1)
        else:
            assert isinstance(sheet_data, list), "Sheet data should be a list"
            assert len(sheet_data) > 0, "Sheet data should not be empty"
            assert sheet_data[0] == dict(zip(columns, list(rows[0].values()), strict=False)), "First row of written data should match the original data"


test_load_table()
# test_write_table()
