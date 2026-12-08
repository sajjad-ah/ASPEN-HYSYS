from PySide6.QtWidgets import (
    QApplication,
    QDialog,
    QVBoxLayout,
    QLabel,
    QTextEdit,
    QPushButton,
    QHBoxLayout,
)

from ollama import chat


class HazopDiscussionDialog(QDialog):

    def __init__(
        self,
        row_data,
        discussion_box,
        answer_box
    ):
        super().__init__()

        self.row_data = row_data
        self.main_discussion_box = discussion_box
        self.main_answer_box = answer_box

        self.setWindowTitle(
            "Discuss with AI"
        )

        self.resize(900, 700)

        self.build_ui()

    def build_ui(self):

        layout = QVBoxLayout()

        title = QLabel(
            "<b>Discuss with AI</b>"
        )

        layout.addWidget(title)

        self.chat_history = QTextEdit()
        self.chat_history.setReadOnly(True)

        layout.addWidget(self.chat_history)

        question_label = QLabel(
            "<b>Question</b>"
        )

        layout.addWidget(question_label)

        self.question_box = QTextEdit()
        self.question_box.setMaximumHeight(100)

        layout.addWidget(self.question_box)

        button_layout = QHBoxLayout()

        ask_button = QPushButton(
            "Discuss with AI"
        )

        ask_button.clicked.connect(
            self.ask_ai
        )

        transfer_button = QPushButton(
            "Transfer To Main Card"
        )

        transfer_button.clicked.connect(
            self.transfer_to_card
        )

        button_layout.addWidget(
            ask_button
        )

        button_layout.addWidget(
            transfer_button
        )

        layout.addLayout(
            button_layout
        )

        self.setLayout(layout)

    def ask_ai(self):

        print("DISCUSS WITH AI CLICKED")

        question = (
            self.question_box
            .toPlainText()
            .strip()
        )

        print("QUESTION:")
        print(question)

        if not question:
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

        prompt = f"""
    You are an experienced HAZOP chairman.

    Cause:
    {cause}

    Consequence:
    {consequence}

    Safeguards:
    {safeguards}

    Action:
    {action}

    Engineer Question:
    {question}

    Discuss the issue with the engineer.

    Do NOT automatically close the action.

    Challenge assumptions when appropriate.

    Suggest additional evidence if needed.

    Keep the answer practical and engineering-focused.
    """

        try:
            print("CALLING OLLAMA...")

            self.chat_history.append(
                "\nAI is reviewing the HAZOP action...\n"
            )

            QApplication.processEvents()

            response = chat(
                model="qwen2.5:3b",
                messages=[
                    {
                        "role": "user",
                        "content": prompt
                    }
                ]
            )

            ai_reply = (
                response["message"]["content"]
            )

            print("OLLAMA REPLIED")

        except Exception as ex:

            ai_reply = (
                f"AI Error:\n{str(ex)}"
            )

        self.chat_history.append(
            f"\nEngineer:\n{question}\n"
        )

        self.chat_history.append(
            f"\nAI:\n{ai_reply}\n"
        )

        self.question_box.clear()


    def transfer_to_card(self):

        self.main_discussion_box.setPlainText(
            self.chat_history.toPlainText()
        )
