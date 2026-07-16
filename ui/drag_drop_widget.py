import os
from PySide6.QtWidgets import QFrame, QVBoxLayout, QLabel
from PySide6.QtCore import Qt, Signal
from PySide6.QtGui import QDragEnterEvent, QDragLeaveEvent, QDropEvent, QMouseEvent

class DragDropWidget(QFrame):
    """
    A custom QFrame that supports Drag & Drop for files and click-to-browse.
    Configurable to filter files by extensions (e.g. docs, slides, spreadsheets, or pdfs).
    """
    filesDropped = Signal(list)  # Emits list of absolute file paths
    clicked = Signal()           # Emits when clicked

    def __init__(self, parent=None, allowed_extensions=None):
        super().__init__(parent)
        self.setObjectName("DragDropFrame")
        self.setAcceptDrops(True)
        
        # Extensions should be case-insensitive, e.g., ['docx', 'xlsx', 'pdf']
        self.allowed_extensions = set()
        if allowed_extensions:
            self.allowed_extensions = {ext.lower().lstrip('.') for ext in allowed_extensions}
            
        self.init_ui()

    def init_ui(self):
        layout = QVBoxLayout(self)
        layout.setAlignment(Qt.AlignCenter)
        layout.setSpacing(10)
        
        # Big Unicode Icon representing Upload/Files
        self.icon_label = QLabel("📥", self)
        self.icon_label.setObjectName("DragDropIcon")
        self.icon_label.setAlignment(Qt.AlignCenter)
        layout.addWidget(self.icon_label)
        
        self.text_label = QLabel(self)
        self.text_label.setObjectName("DragDropText")
        self.text_label.setAlignment(Qt.AlignCenter)
        self.text_label.setWordWrap(True)
        layout.addWidget(self.text_label)
        
        self.subtext_label = QLabel(self)
        self.subtext_label.setObjectName("DragDropSubtext")
        self.subtext_label.setAlignment(Qt.AlignCenter)
        self.subtext_label.setWordWrap(True)
        layout.addWidget(self.subtext_label)
        
        self.update_texts("Drag & drop files here or click to browse", "Supported formats: " + ", ".join(f".{x}" for x in sorted(self.allowed_extensions)) if self.allowed_extensions else "All files supported")

    def update_texts(self, main_text: str, subtext: str):
        """Allows dynamic language translation of instructions."""
        self.text_label.setText(main_text)
        self.subtext_label.setText(subtext)

    def set_allowed_extensions(self, extensions):
        """Dynamically set the allowed extensions list."""
        self.allowed_extensions = {ext.lower().lstrip('.') for ext in extensions}
        subtext = "Supported formats: " + ", ".join(f".{x}" for x in sorted(self.allowed_extensions)) if self.allowed_extensions else "All files supported"
        self.subtext_label.setText(subtext)

    def dragEnterEvent(self, event: QDragEnterEvent):
        """Fired when a user drags files over the widget."""
        if event.mimeData().hasUrls():
            # Check if at least one file has a valid extension
            valid_file_found = False
            for url in event.mimeData().urls():
                file_path = url.toLocalFile()
                ext = os.path.splitext(file_path)[1].lower().lstrip('.')
                if not self.allowed_extensions or ext in self.allowed_extensions:
                    valid_file_found = True
                    break
            
            if valid_file_found:
                event.acceptProposedAction()
                self.setProperty("active", True)
                self.style().unpolish(self)
                self.style().polish(self)

    def dragLeaveEvent(self, event: QDragLeaveEvent):
        """Fired when the user drags the files out of the widget."""
        self.setProperty("active", False)
        self.style().unpolish(self)
        self.style().polish(self)
        event.accept()

    def dropEvent(self, event: QDropEvent):
        """Fired when the user drops the files."""
        self.setProperty("active", False)
        self.style().unpolish(self)
        self.style().polish(self)
        
        dropped_files = []
        if event.mimeData().hasUrls():
            for url in event.mimeData().urls():
                file_path = os.path.abspath(url.toLocalFile())
                if os.path.isfile(file_path):
                    ext = os.path.splitext(file_path)[1].lower().lstrip('.')
                    if not self.allowed_extensions or ext in self.allowed_extensions:
                        dropped_files.append(file_path)
            
            if dropped_files:
                self.filesDropped.emit(dropped_files)
                event.acceptProposedAction()

    def mousePressEvent(self, event: QMouseEvent):
        """Triggered on clicking the drag-and-drop zone."""
        if event.button() == Qt.LeftButton:
            self.clicked.emit()
            event.accept()
        else:
            super().mousePressEvent(event)
