import pandas as pd


class ExcelReader:

    def __init__(self):
        self.df = None

    def load_file(self, file_path):

        xls = pd.ExcelFile(file_path)

        print("\n========== SHEETS FOUND ==========")
        for sheet in xls.sheet_names:
            print(sheet)
        print("==================================\n")

        selected_sheet = None
        header_row = None

        for sheet in xls.sheet_names:

            try:

                tmp = pd.read_excel(
                    file_path,
                    sheet_name=sheet,
                    header=None
                )

                for row_idx in range(min(30, len(tmp))):

                    row_values = (
                        tmp.iloc[row_idx]
                        .fillna("")
                        .astype(str)
                        .str.strip()
                        .tolist()
                    )

                    row_text = " ".join(row_values).lower()

                    if (
                        "p&id" in row_text
                        and "cause" in row_text
                    ):
                        selected_sheet = sheet
                        header_row = row_idx
                        break

                if selected_sheet:
                    break

            except Exception:
                pass

        if selected_sheet is None:
            raise Exception(
                "Could not locate HAZOP sheet automatically."
            )

        print(f"Selected sheet: {selected_sheet}")
        print(f"Header row found: {header_row + 1}")

        self.df = pd.read_excel(
            file_path,
            sheet_name=selected_sheet,
            header=header_row
        )

        self.df.dropna(
            axis=0,
            how="all",
            inplace=True
        )

        self.df.dropna(
            axis=1,
            how="all",
            inplace=True
        )

        self.df.columns = [
            str(col).strip()
            for col in self.df.columns
        ]

        print("\n========== COLUMNS ==========")

        for col in self.df.columns:
            print(col)

        print("=============================\n")

        return self.df

    def get_unique_values(self, column_name):

        if self.df is None:
            return []

        matched_col = None

        for col in self.df.columns:

            if (
                str(col).strip().lower()
                ==
                str(column_name).strip().lower()
            ):
                matched_col = col
                break

        if matched_col is None:
            return []

        values = (
            self.df[matched_col]
            .dropna()
            .astype(str)
            .str.strip()
            .unique()
            .tolist()
        )

        values.sort()

        return values

    def filter_data(
        self,
        responsible=None,
        company=None,
        status=None,
    ):

        if self.df is None:
            return pd.DataFrame()

        df = self.df.copy()

        responsible_col = None
        company_col = None
        status_col = None

        for col in df.columns:

            name = str(col).lower().strip()

            if "responsible" in name:
                responsible_col = col

            elif "company" in name:
                company_col = col

            elif "status" in name:
                status_col = col

        print("\n========== FILTER DEBUG ==========")

        print("Responsible:", responsible)
        print("Company:", company)
        print("Status:", status)

        print("Initial Rows:", len(df))

        if (
            responsible
            and responsible != "ALL"
            and responsible_col
        ):

            df = df[
                df[responsible_col]
                .fillna("")
                .astype(str)
                .str.strip()
                .str.lower()
                ==
                str(responsible)
                .strip()
                .lower()
            ]

            print("After Responsible:", len(df))

            if company_col:
                print("\nCompanies available after Responsible filter:")
                print(
                    df[company_col]
                    .dropna()
                    .astype(str)
                    .str.strip()
                    .unique()
                )

        if (
            company
            and company != "ALL"
            and company_col
        ):

            df = df[
                df[company_col]
                .fillna("")
                .astype(str)
                .str.strip()
                .str.lower()
                ==
                str(company)
                .strip()
                .lower()
            ]

            print("After Company:", len(df))

        if (
            status
            and status != "ALL"
            and status_col
        ):

            df = df[
                df[status_col]
                .fillna("")
                .astype(str)
                .str.strip()
                .str.lower()
                ==
                str(status)
                .strip()
                .lower()
            ]

            print("After Status:", len(df))

        print("Final Rows:", len(df))
        print("==================================\n")

        return df
