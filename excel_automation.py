
import pandas as pd
import os


def clean_excel_file():
    print("\n===== SMART EXCEL AUTOMATION TOOL =====")

    file_path = input("Enter Excel or CSV file path: ").strip().strip('"')

    if not os.path.exists(file_path):
        print("Error: File not found!")
        return

    try:
        # Read input file
        if file_path.lower().endswith(".csv"):
            df = pd.read_csv(file_path)
        elif file_path.lower().endswith((".xlsx", ".xls")):
            df = pd.read_excel(file_path)
        else:
            print("Please provide a CSV or Excel file.")
            return

        print("\nOriginal records:", len(df))

        # Clean column names
        df.columns = df.columns.astype(str).str.strip()

        # Remove completely empty rows
        df = df.dropna(how="all")

        # Remove duplicate rows
        df = df.drop_duplicates()

        # Clean text spaces
        for column in df.select_dtypes(include="object").columns:
            df[column] = df[column].str.strip()

        # Remove rows with missing values
        df = df.dropna()

        print("Clean records:", len(df))
        print("Missing data cleaned successfully!")

        # Create output folder
        os.makedirs("output", exist_ok=True)

        output_file = os.path.join(
            "output",
            "cleaned_report.xlsx"
        )

        # Create sales summary if Sales column exists
        with pd.ExcelWriter(output_file, engine="openpyxl") as writer:

            df.to_excel(
                writer,
                sheet_name="Cleaned Data",
                index=False
            )

            if "Sales" in df.columns:
                df["Sales"] = pd.to_numeric(
                    df["Sales"], errors="coerce"
                )
                df = df.dropna(subset=["Sales"])

                summary = pd.DataFrame({
                    "Metric": ["Total Sales", "Average Sales", "Number of Records"],
                    "Value": [
                        df["Sales"].sum(),
                        df["Sales"].mean(),
                        len(df)
                    ]
                })

                summary.to_excel(
                    writer,
                    sheet_name="Sales Summary",
                    index=False
                )

        print("\nAutomation completed successfully!")
        print("Excel report saved at:", output_file)

    except Exception as error:
        print("Something went wrong:", error)


if __name__ == "__main__":
    clean_excel_file()
