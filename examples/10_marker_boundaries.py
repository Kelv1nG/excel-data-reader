"""Compare exclusive and inclusive boundaries based on a worksheet text marker."""

from pathlib import Path

from excel_data_reader import BodyPolicy, ExcelReader, TableQuery

WORKBOOK = Path(__file__).parent / "workbooks" / "marker_boundaries.xlsx"


def main() -> None:
    """Print the selected rows for three marker search scopes."""
    policies = (
        BodyPolicy.stop_before("end_of_orders"),
        BodyPolicy.stop_at("end_of_orders", columns=("D",)),
        BodyPolicy.stop_before("ORD-102", header="order id"),
    )

    with ExcelReader.open(WORKBOOK) as reader:
        for policy in policies:
            query = TableQuery(
                required_headers=("order id", "amount"),
                sheet="Marker Boundaries",
                body=policy,
            )
            match = reader.query_tables(query).require_one()
            table = reader.extract(match)
            print(policy.mode.value, match.range, table.values)


if __name__ == "__main__":
    main()
