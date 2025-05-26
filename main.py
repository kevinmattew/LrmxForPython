# LrmxToWord_Python/main.py

import sys
from PySide6.QtWidgets import QApplication
# from ui.main_window import MainWindow
from ui.sequoia_window import SequoiaMainWindow

def main():
    """
    应用程序的主入口点。
    """
    print("DEBUG: Starting application...") # 调试点 1
    app = QApplication(sys.argv)
    print("DEBUG: QApplication created.") # 调试点 2
    
    try:
        window = SequoiaMainWindow()
        print("DEBUG: SequoiaMainWindow created.") # 调试点 3
        
        window.show()
        print("DEBUG: window.show() called.") # 调试点 4
        
        result = app.exec()
        print(f"DEBUG: app.exec() finished with result: {result}") # 调试点 5
        sys.exit(result)
        
    except Exception as e:
        print(f"CRITICAL ERROR: An error occurred: {e}") # 捕获任何潜在错误
        import traceback
        traceback.print_exc()
        sys.exit(1)


if __name__ == "__main__":
    print("DEBUG: Running main...") # 调试点 0
    main()
    print("DEBUG: Main finished.") # 调试点 6