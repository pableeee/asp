import sys
from PySide6.QtWidgets import QApplication, QStyleFactory
from app.database import init_db
from app.views.main_window import MainWindow


def main():
    init_db()
    app = QApplication(sys.argv)
    style = "windowsvista" if "windowsvista" in QStyleFactory.keys() else "Windows"
    app.setStyle(style)
    window = MainWindow()
    window.show()
    sys.exit(app.exec())


if __name__ == "__main__":
    main()
