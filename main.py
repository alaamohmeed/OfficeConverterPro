import os
import sys
import time
import logging
from PySide6.QtWidgets import QApplication, QSplashScreen
from PySide6.QtGui import QPixmap, QIcon
from PySide6.QtCore import Qt

# Setup directory for application logging
APP_DIR = os.path.join(os.path.expanduser("~"), ".office_converter_pro")
os.makedirs(APP_DIR, exist_ok=True)
LOG_FILE = os.path.join(APP_DIR, "office_converter.log")

# Configure Logging
logging.basicConfig(
    level=logging.INFO,
    format="%(asctime)s [%(levelname)s] %(name)s: %(message)s",
    handlers=[
        logging.FileHandler(LOG_FILE, encoding="utf-8"),
        logging.StreamHandler(sys.stdout)
    ]
)
logger = logging.getLogger("main")

def main():
    logger.info("Starting OfficeConverterPro application...")
    
    # Initialize the QApplication
    app = QApplication(sys.argv)
    app.setApplicationName("OfficeConverterPro")
    app.setApplicationDisplayName("OfficeConverterPro")
    
    # Ensure assets directory is resolved relative to the main.py location
    base_dir = os.path.dirname(os.path.abspath(__file__))
    assets_dir = os.path.join(base_dir, "assets")
    
    # Set Window Application Icon
    icon_path = os.path.join(assets_dir, "icon.ico")
    if os.path.exists(icon_path):
        app.setWindowIcon(QIcon(icon_path))
        logger.info("Application icon loaded successfully.")
    else:
        logger.warning(f"Application icon not found at: {icon_path}")
        
    # Load and show the Splash Screen
    splash_path = os.path.join(assets_dir, "splash.png")
    splash = None
    if os.path.exists(splash_path):
        logger.info(f"Displaying splash screen from: {splash_path}")
        pixmap = QPixmap(splash_path)
        splash = QSplashScreen(pixmap, Qt.WindowStaysOnTopHint)
        splash.show()
        app.processEvents()
    else:
        logger.warning(f"Splash screen image not found at: {splash_path}")
        
    # Simulate loading modules and setup processes (1.5 seconds)
    logger.info("Loading interface components...")
    time.sleep(0.5)
    app.processEvents()
    
    # Now import main window to defer heavy PySide UI instantiation cost
    try:
        from ui.main_window import MainWindow
        logger.info("MainWindow class loaded.")
    except Exception as e:
        logger.critical(f"Failed to load UI components: {e}", exc_info=True)
        if splash:
            splash.close()
        sys.exit(1)
        
    time.sleep(0.5)
    app.processEvents()
    
    # Instantiate Main Window
    window = MainWindow()
    logger.info("MainWindow instantiated.")
    
    time.sleep(0.5)
    app.processEvents()
    
    # Close Splash Screen and Show Main Window
    if splash:
        splash.finish(window)
    window.show()
    logger.info("Application window displayed.")
    
    # Execute the application loop
    sys.exit(app.exec())

if __name__ == "__main__":
    main()
