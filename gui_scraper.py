import sys
import threading
from PySide6.QtWidgets import (
    QApplication, QWidget, QVBoxLayout, QHBoxLayout,
    QPushButton, QLabel, QTextEdit, QSpinBox, QCheckBox,
    QProgressBar, QFrame
)
from PySide6.QtCore import Qt
from PySide6.QtGui import QFont

from final_scraper import TruckerBoerseScraper


class ScraperGUI(QWidget):

    def __init__(self):
        super().__init__()

        self.setWindowTitle("TruckerBoerse Job Scraper")
        self.setMinimumSize(900, 600)

        self.setStyleSheet(self.dark_styles())

        self.layout = QVBoxLayout()

        self.title = QLabel("🚛 TruckerBoerse Scraper")
        self.title.setFont(QFont("Segoe UI", 22))
        self.title.setAlignment(Qt.AlignCenter)

        self.layout.addWidget(self.title)

        self.control_card = self.create_controls()
        self.layout.addWidget(self.control_card)

        self.progress = QProgressBar()
        self.progress.setValue(0)
        self.layout.addWidget(self.progress)

        self.logs = QTextEdit()
        self.logs.setReadOnly(True)
        self.logs.setPlaceholderText("Logs will appear here...")
        self.layout.addWidget(self.logs)

        self.setLayout(self.layout)

    def create_controls(self):

        frame = QFrame()
        layout = QHBoxLayout()

        self.page_label = QLabel("Pages:")
        self.pages = QSpinBox()
        self.pages.setRange(1, 100)
        self.pages.setValue(2)

        self.headless = QCheckBox("Headless Mode")

        self.start_btn = QPushButton("Start Scraping")
        self.start_btn.clicked.connect(self.start_scraping)

        self.stop_btn = QPushButton("Stop")
        self.stop_btn.clicked.connect(self.stop_scraping)

        layout.addWidget(self.page_label)
        layout.addWidget(self.pages)
        layout.addWidget(self.headless)
        layout.addStretch()
        layout.addWidget(self.start_btn)
        layout.addWidget(self.stop_btn)

        frame.setLayout(layout)

        return frame

    def start_scraping(self):

        self.logs.append("🚀 Starting scraper...")

        pages = self.pages.value()
        headless = self.headless.isChecked()

        self.thread = threading.Thread(
            target=self.run_scraper,
            args=(pages, headless)
        )
        self.thread.start()

    def run_scraper(self, pages, headless):

        try:
            scraper = TruckerBoerseScraper(
                total_pages=pages,
                headless=headless
            )

            scraper.scrape()

            self.logs.append("✅ Scraping finished!")

        except Exception as e:
            self.logs.append(f"❌ Error: {str(e)}")

    def stop_scraping(self):
        self.logs.append("⚠️ Stop requested (close browser manually if needed)")

    def dark_styles(self):

        return """
        QWidget{
            background-color:#0f172a;
            color:white;
            font-family:Segoe UI;
        }

        QFrame{
            background-color:#1e293b;
            border-radius:12px;
            padding:10px;
        }

        QPushButton{
            background-color:qlineargradient(
                spread:pad,
                x1:0,y1:0,
                x2:1,y2:0,
                stop:0 #6366f1,
                stop:1 #22c55e
            );
            border:none;
            padding:10px 18px;
            border-radius:8px;
            font-weight:bold;
        }

        QPushButton:hover{
            background-color:#4f46e5;
        }

        QTextEdit{
            background:#020617;
            border-radius:10px;
            padding:10px;
        }

        QSpinBox{
            background:#020617;
            padding:5px;
            border-radius:6px;
        }

        QProgressBar{
            border-radius:8px;
            background:#020617;
        }

        QProgressBar::chunk{
            background:#22c55e;
        }
        """


if __name__ == "__main__":

    app = QApplication(sys.argv)

    window = ScraperGUI()
    window.show()

    sys.exit(app.exec())