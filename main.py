# LrmxToWord_Python/main.py

import sys
from PySide6.QtWidgets import QApplication
# from ui.main_window import MainWindow
from ui.sequoia_window import OptimizedMainWindow

def main():
    """
    应用程序的主入口点。
    """
    app = QApplication(sys.argv)
    
    try:
        window = OptimizedMainWindow()
        window.show()
        result = app.exec()
        sys.exit(result)
        
    except Exception as e:
        print(f"CRITICAL ERROR: An error occurred: {e}")
        import traceback
        traceback.print_exc()
        sys.exit(1)


if __name__ == "__main__":
    main()