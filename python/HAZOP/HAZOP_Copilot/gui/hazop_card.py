from PySide6.QtWidgets import (
    QDialog,
    QVBoxLayout,
    QHBoxLayout,
    QLabel,
    QTextEdit,
    QPushButton,
    QWidget,
    QScrollArea,
    QApplication,
    QFrame,
    QMessageBox,
)

from PySide6.QtCore import Qt

from gui.hazop_discussion import (
    HazopDiscussionDialog
)





class HazopCard(QDialog):

    def __init__(
        self,
        row_data,
        saved_answers
    ):

        super().__init__()

        self.row_data = row_data
        self.saved_answers = saved_answers

        self.saved_answer = ""

        self.setWindowTitle("HAZOP Action Card")
        self.resize(1100, 850)

        self.build_ui()

    def build_ui(self):

        main_layout = QVBoxLayout()

        header_label = QLabel(
            f"""
            <b>ID:</b> {self.row_data.get('ID', '')}
            &nbsp;&nbsp;&nbsp;
            <b>P&ID:</b> {self.row_data.get('P&ID', '')}
            &nbsp;&nbsp;&nbsp;
            <b>Parameter:</b> {self.row_data.get('Parameter / Guideword', '')}
            <br>
            <b>Company:</b> {self.row_data.get('Company', '')}
            &nbsp;&nbsp;&nbsp;
            <b>Responsible:</b> {self.row_data.get('Responsible', '')}
            &nbsp;&nbsp;&nbsp;
            <b>Status:</b> {self.row_data.get('Status', '')}
            &nbsp;&nbsp;&nbsp;
            <b>Finished Date:</b> {self.row_data.get('Finished date', '')}
            """
        )

        header_label.setWordWrap(True)

        # Status Traffic Light
        status_value = str(
            self.row_data.get("Status", "")
        ).strip().lower()

        status_layout = QHBoxLayout()

        status_label = QLabel()

        if status_value == "open":

            status_label.setText(
                "● OPEN"
            )

            status_label.setStyleSheet(
                """
                font-size:18px;
                font-weight:bold;
                color:red;
                """
            )

        elif status_value == "finished":

            status_label.setText(
                "● FINISHED"
            )

            status_label.setStyleSheet(
                """
                font-size:18px;
                font-weight:bold;
                color:green;
                """
            )

        else:

            status_label.setText(
                f"⚪ {status_value.upper()}"
            )

        status_layout.addWidget(status_label)
        status_layout.addStretch()

        main_layout.addLayout(status_layout)

        main_layout.addWidget(header_label)

        scroll = QScrollArea()
        scroll.setWidgetResizable(True)

        content_widget = QWidget()
        content_layout = QVBoxLayout()

        preferred_order = [            
            "Cause",
            "Consequence",
            "Safeguards",
            "Actions",
            "Comments",
            "Reply",            
        ]

        used = set()

        used.update([
            "ID",
            "P&ID",
            "BB",
            "Parameter / Guideword",
            "Company",
            "Responsible",
            "Status",
            "Due date",
            "Finished date",
            "Finished date (Wood action)",
        ])

        for field in preferred_order:

            matching_key = None

            for actual_key in self.row_data.keys():

                if (
                    str(actual_key).strip().lower()
                    ==
                    field.strip().lower()
                ):
                    matching_key = actual_key
                    break

            if matching_key is None:
                continue

            used.add(matching_key)

            title = QLabel(
                f"<b>{matching_key}</b>"
            )

            editor = QTextEdit()

            editor.setPlainText(
                str(
                    self.row_data.get(
                        matching_key,
                        ""
                    )
                )
            )

            editor.setReadOnly(True)

            if any(
                word in str(matching_key).lower()
                for word in [
                    "cause",
                    "consequence",
                    "action",
                    "comment",
                    "reply",
                    "safeguard",
                ]
            ):
                editor.setMinimumHeight(90)

            else:
                editor.setMinimumHeight(60)

            content_layout.addWidget(title)
            content_layout.addWidget(editor)

        # Remaining fields
        for key, value in self.row_data.items():

            if key in used:
                continue

            title = QLabel(
                f"<b>{key}</b>"
            )

            editor = QTextEdit()

            editor.setPlainText(
                str(value)
            )

            editor.setReadOnly(True)

            content_layout.addWidget(title)
            content_layout.addWidget(editor)

        content_widget.setLayout(
            content_layout
        )

        scroll.setWidget(content_widget)

        

        discussion_title = QLabel(
            "<b>Discussion Notes</b>"
        )

        self.discussion_box = QTextEdit()

        self.discussion_box.setPlaceholderText(
            "Write discussion notes here..."
        )

        self.discussion_box.setMinimumHeight(180)

        content_layout.addWidget(
            discussion_title
        )

        content_layout.addWidget(
            self.discussion_box
        )

        answer_title = QLabel(
            "<b>Answer from Responsible</b>"
        )

        self.answer_box = QTextEdit()

        action_id = str(
            self.row_data.get("ID", "")
        )

        if action_id in self.saved_answers:

            self.answer_box.setPlainText(
                self.saved_answers[action_id]
            )

        self.answer_box.setPlaceholderText(
            "Write your technical assessment here..."
        )

        self.answer_box.setMinimumHeight(180)

        content_layout.addWidget(
            answer_title
        )

        content_layout.addWidget(
            self.answer_box
        )

        main_layout.addWidget(scroll)

        # Buttons
        button_layout = QHBoxLayout()

        copy_button = QPushButton(
            "📋 Copy Action"
        )

        copy_button.clicked.connect(
            self.copy_action
        )

        summary_button = QPushButton(
            "📝 Summary"
        )

        summary_button.clicked.connect(
            self.show_summary
        )

        chairman_button = QPushButton(
            "👨‍💼 Explain Like HAZOP Chairman"
        )

        chairman_button.clicked.connect(
            self.show_chairman_view
        )

        ask_button = QPushButton(
            "🤖 Discuss with AI"
        )

        answer_button = QPushButton(
            "✍ Generate HAZOP Answer"
        )

        
        ask_button.clicked.connect(
            self.open_discussion_window
        )

        answer_button.clicked.connect(
            self.generate_hazop_answer
        )

        copy_button.setStyleSheet(
            "font-size: 16px;"
        )

        summary_button.setStyleSheet(
            "font-size: 16px;"
        )

        chairman_button.setStyleSheet(
            "font-size: 16px;"
        )

        answer_button.setStyleSheet(
            "font-size: 16px;"
        )

        ask_button.setStyleSheet(
                    "font-size: 16px;"
                )

        
        button_layout.addWidget(copy_button)
        button_layout.addWidget(summary_button)
        button_layout.addWidget(chairman_button)
        button_layout.addWidget(ask_button)
        button_layout.addWidget(answer_button)
                

        main_layout.addLayout(
            button_layout
        )

        self.setLayout(main_layout)

    def copy_action(self):

        text = ""

        for key, value in self.row_data.items():

            text += (
                f"{key}\n"
                f"{value}\n\n"
            )

        QApplication.clipboard().setText(
            text
        )

    def show_summary(self):

        summary = []

        if "Cause" in self.row_data:
            summary.append(
                f"Cause: {self.row_data['Cause']}"
            )

        if "Consequence" in self.row_data:
            summary.append(
                f"Consequence: {self.row_data['Consequence']}"
            )

        if "Actions" in self.row_data:
            summary.append(
                f"Required Action: {self.row_data['Actions']}"
            )

        dlg = QDialog(self)
        dlg.setWindowTitle(
            "AI Summary"
        )

        dlg.resize(700, 400)

        layout = QVBoxLayout()

        txt = QTextEdit()

        txt.setPlainText(
            "\n\n".join(summary)
        )

        layout.addWidget(txt)

        dlg.setLayout(layout)

        dlg.exec()



    def show_chairman_view(self):

        cause = str(
            self.row_data.get(
                "Cause",
                ""
            )
        )

        consequence = str(
            self.row_data.get(
                "Consequence",
                ""
            )
        )

        action = str(
            self.row_data.get(
                "Actions",
                ""
            )
        )

        explanation = f"""
HAZOP CHAIRMAN VIEW

Issue Identified
----------------
{cause}

Potential Consequence
---------------------
{consequence}

Required Verification
---------------------
{action}

Close-Out Expectation
---------------------
The responsible engineer should provide
evidence that the identified hazard has
been evaluated and that the required
action has been completed satisfactorily.

Typical evidence may include:
• Design calculations
• Simulation results
• Vendor confirmation
• Updated engineering documents
• Operating philosophy review
"""

        dlg = QDialog(self)
        dlg.setWindowTitle(
            "Explain Like HAZOP Chairman"
        )

        dlg.resize(800, 500)

        layout = QVBoxLayout()

        txt = QTextEdit()

        txt.setPlainText(
            explanation
        )

        layout.addWidget(txt)

        dlg.setLayout(layout)

        dlg.exec()

    def generate_hazop_answer(self):

        print("Generate HAZOP Answer clicked")


        answer = (
            self.answer_box
            .toPlainText()
            .strip()
        )

        discussion = (
            self.discussion_box
            .toPlainText()
            .strip()
)

        if not answer:

            QMessageBox.warning(
                self,
                "Missing Information",
                "Please complete 'Answer from Responsible' first."
            )

            return

        cause = str(
            self.row_data.get(
                "Cause",
                ""
            )
        )

        consequence = str(
            self.row_data.get(
                "Consequence",
                ""
            )
        )

        safeguards = str(
            self.row_data.get(
                "Safeguards",
                ""
            )
        )

        action = str(
            self.row_data.get(
                "Actions",
                ""
            )
        )

        generated_answer = f"""
        Answer from Responsible

        The action has been reviewed in relation to the identified concern.

        The HAZOP action was originally raised because:

        {cause}

        The potential consequence identified during the study was:

        {consequence}

        Existing safeguards considered during the review include:

        {safeguards}

        The requested action was:

        {action}

        Discussion Notes
        ----------------

        {discussion}

        Engineering Assessment
        ----------------------

        {answer}

        Conclusion
        ----------

        Based on the engineering assessment performed, the concern raised during the HAZOP study has been evaluated and appropriate technical justification has been provided.

        The findings indicate that the identified risk has been adequately addressed using the existing design, safeguards and assessment results described above.

        Subject to normal project verification and documentation requirements, the action may be considered completed.
        """
        
        dlg = QDialog(self)

        dlg.setWindowTitle(
            "Generated HAZOP Answer"
        )

        dlg.resize(1000, 700)

        layout = QVBoxLayout()

        txt = QTextEdit()

        txt.setPlainText(
            generated_answer
        )

        layout.addWidget(txt)

        dlg.setLayout(layout)

        dlg.exec()
    
    
    
    
    
    
    
    def save_answer(self):

        action_id = str(
            self.row_data.get(
                "ID",
                ""
            )
        )

        self.saved_answers[action_id] = (
            self.answer_box
            .toPlainText()
        )

        QMessageBox.information(
            self,
            "Saved",
            f"Answer saved for Action {action_id}"
        )

    def closeEvent(self, event):

        self.save_answer()

        event.accept()

    
    def open_discussion_window(self):
    
                dlg = HazopDiscussionDialog(
                    self.row_data,
                    self.discussion_box,
                    self.answer_box
                )
    
                dlg.exec()    
