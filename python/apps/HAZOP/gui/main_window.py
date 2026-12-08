from PySide6.QtWidgets import (
    QMainWindow,
    QWidget,
    QFileDialog,
    QPushButton,
    QLabel,
    QVBoxLayout,
    QHBoxLayout,
    QComboBox,
    QTableWidget,
    QTableWidgetItem,
    QMessageBox,
    QHeaderView,
)

from excel.excel_reader import ExcelReader

from gui.hazop_card import HazopCard


from PySide6.QtWidgets import (
    QLineEdit,
)


class MainWindow(QMainWindow):

    def __init__(self):
        super().__init__()

        self.reader = ExcelReader()
        self.current_df = None
        self.saved_answers = {}

        self.setWindowTitle("HAZOP Copilot Assistant")
        self.resize(1400, 800)

        self.setup_ui()

    def setup_ui(self):

        central = QWidget()
        self.setCentralWidget(central)

        layout = QVBoxLayout()

        browse_button = QPushButton("Browse HAZOP Excel")
        browse_button.clicked.connect(self.load_excel)

        self.file_label = QLabel("No file loaded")

        layout.addWidget(browse_button)
        layout.addWidget(self.file_label)

 
        filter_layout = QHBoxLayout()

        self.responsible_combo = QComboBox()
        self.company_combo = QComboBox()
        self.status_combo = QComboBox()

        self.responsible_combo.addItem("ALL")
        self.company_combo.addItem("ALL")
        self.status_combo.addItem("ALL")

        filter_layout.addWidget(self.responsible_combo)
        filter_layout.addWidget(self.company_combo)
        filter_layout.addWidget(self.status_combo)

        apply_button = QPushButton("Apply Filters")
        apply_button.clicked.connect(self.apply_filters)

        clear_button = QPushButton("Clear Filters")
        clear_button.clicked.connect(self.clear_filters)

        export_button = QPushButton(
            "Export Filtered Actions"
        )
        export_button.clicked.connect(
            self.export_filtered
        )

        filter_layout.addWidget(apply_button)
        filter_layout.addWidget(clear_button)
        filter_layout.addWidget(export_button)

        layout.addLayout(filter_layout)

        stats_layout = QHBoxLayout()

        self.total_label = QLabel("Total: 0")
        self.open_label = QLabel("Open: 0")
        self.finished_label = QLabel("Finished: 0")

        stats_layout.addWidget(self.total_label)
        stats_layout.addWidget(self.open_label)
        stats_layout.addWidget(self.finished_label)

        layout.addLayout(stats_layout)

        self.search_box = QLineEdit()

        self.search_box.setPlaceholderText(
            "Search Cause, Action, P&ID, Responsible..."
        )

        self.search_box.textChanged.connect(
            self.search_data
        )

        layout.addWidget(self.search_box)

        self.table = QTableWidget()
        self.table.cellDoubleClicked.connect(
        self.open_hazop_card
        )
        layout.addWidget(self.table)

        central.setLayout(layout)

    def load_excel(self):

        file_name, _ = QFileDialog.getOpenFileName(
            self,
            "Open Excel",
            "",
            "Excel Files (*.xlsx *.xls *.xlsm)"
        )

        if not file_name:
            return

        try:

            self.reader.load_file(file_name)

            self.file_label.setText(file_name)

            self.current_df = self.reader.df

            print("======================================")
            print("Rows:", len(self.current_df))
            print("Columns:", self.current_df.columns.tolist())
            print(self.current_df.head())
            print("======================================")

            self.populate_filters()
            self.populate_table(self.current_df)

        except Exception as ex:

            QMessageBox.critical(
                self,
                "Error",
                str(ex)
            )

    def populate_filters(self):

        self.responsible_combo.clear()
        self.company_combo.clear()
        self.status_combo.clear()

        self.responsible_combo.addItem("ALL")
        self.company_combo.addItem("ALL")
        self.status_combo.addItem("ALL")

        try:
            self.responsible_combo.addItems(
                self.reader.get_unique_values("RESPONSIBLE")
            )
        except:
            pass

        try:
            self.company_combo.addItems(
                self.reader.get_unique_values("COMPANY")
            )
        except:
            pass

        try:
            self.status_combo.addItems(
                self.reader.get_unique_values("STATUS")
            )
        except:
            pass

    def apply_filters(self):

        try:

            filtered = self.reader.filter_data(
                responsible=self.responsible_combo.currentText(),
                company=self.company_combo.currentText(),
                status=self.status_combo.currentText()
            )

            self.current_df = filtered

            self.populate_table(filtered)

        except Exception as ex:

            QMessageBox.critical(
                self,
                "Filter Error",
                str(ex)
            )

    def clear_filters(self):

        export_button = QPushButton(
            "Export Filtered Actions"
        )

        export_button.clicked.connect(
            self.export_filtered
        )

        filter_layout.addWidget(export_button)

        self.responsible_combo.setCurrentIndex(0)
        self.company_combo.setCurrentIndex(0)
        self.status_combo.setCurrentIndex(0)

        self.current_df = self.reader.df

        self.populate_table(self.current_df)


    def populate_table(self, df):

        if df is None:
            QMessageBox.warning(
                self,
                "Error",
                "DataFrame is None"
            )
            return

        if len(df) == 0:
            QMessageBox.warning(
                self,
                "No Data",
                "DataFrame is empty"
            )
            return

        columns = list(df.columns)

        self.table.clear()

        self.table.setColumnCount(len(columns))
        self.table.setRowCount(len(df))

        self.table.setHorizontalHeaderLabels(columns)

        # Enable word wrap
        self.table.setWordWrap(True)

        for row in range(len(df)):
            for col in range(len(columns)):

                value = str(df.iloc[row, col])

                item = QTableWidgetItem(value)
                                
                self.table.setItem(
                    row,
                    col,
                    item
                )

        # Resize rows according to wrapped text
        self.table.resizeRowsToContents()

        # Make columns compact
        header = self.table.horizontalHeader()

        header.setSectionResizeMode(
            QHeaderView.Interactive
        )

        # Fixed widths by column type
        for col, column_name in enumerate(columns):

            name = str(column_name).lower()

            if "cause" in name:
                self.table.setColumnWidth(col, 180)

            elif "consequence" in name:
                self.table.setColumnWidth(col, 180)

            elif "action" in name:
                self.table.setColumnWidth(col, 220)

            elif "comment" in name:
                self.table.setColumnWidth(col, 220)

            elif "reply" in name:
                self.table.setColumnWidth(col, 180)

            else:
                self.table.setColumnWidth(col, 90)

        self.table.resizeRowsToContents()
        self.update_statistics(df)

    def open_hazop_card(
        self,
        row,
        column
    ):

        if self.current_df is None:
            return

        row_data = (
            self.current_df
            .iloc[row]
            .to_dict()
        )

        dialog = HazopCard(
            row_data,
            self.saved_answers
        )

        dialog.exec()

        

    def update_statistics(self, df):

        total = len(df)

        open_count = 0
        finished_count = 0

        for col in df.columns:

            if "status" in str(col).lower():

                open_count = len(
                    df[
                        df[col]
                        .astype(str)
                        .str.lower()
                        .str.contains(
                            "open",
                            na=False
                        )
                    ]
                )

                finished_count = len(
                    df[
                        df[col]
                        .astype(str)
                        .str.lower()
                        .str.contains(
                            "finished",
                            na=False
                        )
                    ]
                )

                break

        self.total_label.setText(
            f"Total: {total}"
        )

        self.open_label.setText(
            f"Open: {open_count}"
        )

        self.finished_label.setText(
            f"Finished: {finished_count}"
        )

    def search_data(self):

        text = self.search_box.text()

        if not text:

            self.populate_table(
                self.current_df
            )

            return

        df = self.current_df.copy()

        mask = df.astype(str).apply(
            lambda x:
            x.str.contains(
                text,
                case=False,
                na=False
            )
        ).any(axis=1)

        self.populate_table(
            df[mask]
        )

    def export_filtered(self):

        try:

            file_name, _ = QFileDialog.getSaveFileName(
                self,
                "Export Filtered Actions",
                "Filtered_Actions.xlsx",
                "Excel Files (*.xlsx)"
            )

            if not file_name:
                return

            self.current_df.to_excel(
                file_name,
                index=False
            )

            QMessageBox.information(
                self,
                "Success",
                "Filtered actions exported."
            )

        except Exception as ex:

            QMessageBox.critical(
                self,
                "Export Error",
                str(ex)
            )
