"""
PPTX to XML Extraction Tool - Main Application
A desktop application for extracting PowerPoint content to structured XML format.
"""

import sys
import os
from pathlib import Path
from PyQt6.QtWidgets import (
    QApplication, QMainWindow, QVBoxLayout, QHBoxLayout, QWidget,
    QPushButton, QLabel, QLineEdit, QProgressBar, QTextEdit,
    QFileDialog, QMessageBox, QFrame, QSpacerItem, QSizePolicy
)
from PyQt6.QtCore import Qt, QThread, pyqtSignal, QTimer
from PyQt6.QtGui import QFont, QIcon, QPalette, QColor
from pptx_extractor import PPTXExtractor


class ExtractionWorker(QThread):
    """Worker thread for PPTX extraction to prevent UI freezing."""
    
    progress_updated = pyqtSignal(int)
    status_updated = pyqtSignal(str)
    extraction_completed = pyqtSignal(bool, str)
    
    def __init__(self, pptx_path: str, output_path: str):
        super().__init__()
        self.pptx_path = pptx_path
        self.output_path = output_path
        self.extractor = PPTXExtractor()
    
    def run(self):
        """Run the extraction process in a separate thread."""
        try:
            self.status_updated.emit("Loading presentation...")
            self.progress_updated.emit(10)
            
            # Load presentation
            if not self.extractor.load_presentation(self.pptx_path):
                self.extraction_completed.emit(False, "Failed to load PPTX file")
                return
            
            self.status_updated.emit("Extracting content...")
            self.progress_updated.emit(30)
            
            # Extract content
            extracted_data = self.extractor.extract_all_content()
            if not extracted_data:
                self.extraction_completed.emit(False, "No content found in presentation")
                return
            
            self.status_updated.emit("Generating XML...")
            self.progress_updated.emit(70)
            
            # Generate XML
            if self.extractor.generate_xml(self.output_path):
                self.progress_updated.emit(100)
                self.status_updated.emit("Extraction completed successfully!")
                self.extraction_completed.emit(True, f"XML file saved to: {self.output_path}")
            else:
                self.extraction_completed.emit(False, "Failed to generate XML file")
                
        except Exception as e:
            self.extraction_completed.emit(False, f"Error during extraction: {str(e)}")


class PPTXExtractorApp(QMainWindow):
    """Main application window for PPTX to XML extraction tool."""
    
    def __init__(self):
        super().__init__()
        self.pptx_file_path = ""
        self.output_directory = str(Path.home() / "Downloads")
        self.worker_thread = None
        
        self.init_ui()
        self.setup_styles()
    
    def init_ui(self):
        """Initialize the user interface."""
        self.setWindowTitle("PPTX to XML Extraction Tool")
        self.setFixedSize(600, 500)
        self.setWindowFlags(Qt.WindowType.Window | Qt.WindowType.WindowCloseButtonHint | Qt.WindowType.WindowMinimizeButtonHint)
        
        # Create central widget and main layout
        central_widget = QWidget()
        self.setCentralWidget(central_widget)
        main_layout = QVBoxLayout(central_widget)
        main_layout.setSpacing(20)
        main_layout.setContentsMargins(30, 30, 30, 30)
        
        # Title
        title_label = QLabel("PPTX to XML Extraction Tool")
        title_label.setAlignment(Qt.AlignmentFlag.AlignCenter)
        title_font = QFont()
        title_font.setPointSize(18)
        title_font.setBold(True)
        title_label.setFont(title_font)
        main_layout.addWidget(title_label)
        
        # Subtitle
        subtitle_label = QLabel("Extract PowerPoint content to structured XML format")
        subtitle_label.setAlignment(Qt.AlignmentFlag.AlignCenter)
        subtitle_label.setStyleSheet("color: #666; margin-bottom: 20px;")
        main_layout.addWidget(subtitle_label)
        
        # Input file section
        input_frame = self.create_section_frame()
        input_layout = QVBoxLayout(input_frame)
        
        input_label = QLabel("Select PPTX File:")
        input_label.setFont(QFont("", 10, QFont.Weight.Bold))
        input_layout.addWidget(input_label)
        
        input_file_layout = QHBoxLayout()
        self.input_file_edit = QLineEdit()
        self.input_file_edit.setPlaceholderText("No file selected...")
        self.input_file_edit.setReadOnly(True)
        self.browse_input_btn = QPushButton("Browse")
        self.browse_input_btn.clicked.connect(self.browse_input_file)
        
        input_file_layout.addWidget(self.input_file_edit)
        input_file_layout.addWidget(self.browse_input_btn)
        input_layout.addLayout(input_file_layout)
        
        main_layout.addWidget(input_frame)
        
        # Output directory section
        output_frame = self.create_section_frame()
        output_layout = QVBoxLayout(output_frame)
        
        output_label = QLabel("Output Directory:")
        output_label.setFont(QFont("", 10, QFont.Weight.Bold))
        output_layout.addWidget(output_label)
        
        output_dir_layout = QHBoxLayout()
        self.output_dir_edit = QLineEdit()
        self.output_dir_edit.setText(self.output_directory)
        self.output_dir_edit.setReadOnly(True)
        self.browse_output_btn = QPushButton("Browse")
        self.browse_output_btn.clicked.connect(self.browse_output_directory)
        
        output_dir_layout.addWidget(self.output_dir_edit)
        output_dir_layout.addWidget(self.browse_output_btn)
        output_layout.addLayout(output_dir_layout)
        
        main_layout.addWidget(output_frame)
        
        # Extract button
        self.extract_btn = QPushButton("Extract to XML")
        self.extract_btn.setMinimumHeight(45)
        self.extract_btn.clicked.connect(self.start_extraction)
        self.extract_btn.setEnabled(False)
        main_layout.addWidget(self.extract_btn)
        
        # Progress section
        progress_frame = self.create_section_frame()
        progress_layout = QVBoxLayout(progress_frame)
        
        self.progress_bar = QProgressBar()
        self.progress_bar.setVisible(False)
        progress_layout.addWidget(self.progress_bar)
        
        self.status_label = QLabel("")
        self.status_label.setAlignment(Qt.AlignmentFlag.AlignCenter)
        self.status_label.setVisible(False)
        progress_layout.addWidget(self.status_label)
        
        main_layout.addWidget(progress_frame)
        
        # Log area
        log_frame = self.create_section_frame()
        log_layout = QVBoxLayout(log_frame)
        
        log_label = QLabel("Status Log:")
        log_label.setFont(QFont("", 10, QFont.Weight.Bold))
        log_layout.addWidget(log_label)
        
        self.log_text = QTextEdit()
        self.log_text.setMaximumHeight(120)
        self.log_text.setReadOnly(True)
        self.log_text.append("Ready to extract PPTX content...")
        log_layout.addWidget(self.log_text)
        
        main_layout.addWidget(log_frame)
        
        # Add stretch to push everything up
        main_layout.addStretch()
    
    def create_section_frame(self) -> QFrame:
        """Create a styled frame for UI sections."""
        frame = QFrame()
        frame.setFrameStyle(QFrame.Shape.Box)
        frame.setStyleSheet("""
            QFrame {
                border: 1px solid #ddd;
                border-radius: 8px;
                padding: 10px;
                background-color: #fafafa;
            }
        """)
        return frame
    
    def setup_styles(self):
        """Setup application styles."""
        self.setStyleSheet("""
            QMainWindow {
                background-color: #f5f5f5;
            }
            QPushButton {
                background-color: #007acc;
                color: white;
                border: none;
                border-radius: 6px;
                padding: 8px 16px;
                font-weight: bold;
            }
            QPushButton:hover {
                background-color: #005a9e;
            }
            QPushButton:pressed {
                background-color: #004578;
            }
            QPushButton:disabled {
                background-color: #cccccc;
                color: #666666;
            }
            QLineEdit {
                border: 1px solid #ccc;
                border-radius: 4px;
                padding: 8px;
                background-color: white;
            }
            QLineEdit:focus {
                border-color: #007acc;
            }
            QProgressBar {
                border: 1px solid #ccc;
                border-radius: 4px;
                text-align: center;
            }
            QProgressBar::chunk {
                background-color: #007acc;
                border-radius: 3px;
            }
            QTextEdit {
                border: 1px solid #ccc;
                border-radius: 4px;
                background-color: white;
                font-family: 'Consolas', 'Monaco', monospace;
                font-size: 9pt;
            }
        """)
    
    def browse_input_file(self):
        """Open file dialog to select PPTX file."""
        file_path, _ = QFileDialog.getOpenFileName(
            self,
            "Select PPTX File",
            "",
            "PowerPoint Files (*.pptx);;All Files (*)"
        )
        
        if file_path:
            self.pptx_file_path = file_path
            self.input_file_edit.setText(file_path)
            self.log_text.append(f"Selected input file: {os.path.basename(file_path)}")
            self.update_extract_button_state()
    
    def browse_output_directory(self):
        """Open dialog to select output directory."""
        directory = QFileDialog.getExistingDirectory(
            self,
            "Select Output Directory",
            self.output_directory
        )
        
        if directory:
            self.output_directory = directory
            self.output_dir_edit.setText(directory)
            self.log_text.append(f"Output directory: {directory}")
    
    def update_extract_button_state(self):
        """Enable/disable extract button based on input validation."""
        has_input = bool(self.pptx_file_path and os.path.exists(self.pptx_file_path))
        has_output = bool(self.output_directory and os.path.exists(self.output_directory))
        
        self.extract_btn.setEnabled(has_input and has_output)
    
    def start_extraction(self):
        """Start the PPTX extraction process."""
        if not self.pptx_file_path or not os.path.exists(self.pptx_file_path):
            QMessageBox.warning(self, "Error", "Please select a valid PPTX file.")
            return
        
        if not self.output_directory or not os.path.exists(self.output_directory):
            QMessageBox.warning(self, "Error", "Please select a valid output directory.")
            return
        
        # Generate output filename
        input_filename = os.path.splitext(os.path.basename(self.pptx_file_path))[0]
        output_filename = f"{input_filename}_extracted.txt"
        output_path = os.path.join(self.output_directory, output_filename)
        
        # Check if output file already exists
        if os.path.exists(output_path):
            reply = QMessageBox.question(
                self,
                "File Exists",
                f"The file '{output_filename}' already exists. Do you want to overwrite it?",
                QMessageBox.StandardButton.Yes | QMessageBox.StandardButton.No
            )
            if reply == QMessageBox.StandardButton.No:
                return
        
        # Disable UI during extraction
        self.extract_btn.setEnabled(False)
        self.browse_input_btn.setEnabled(False)
        self.browse_output_btn.setEnabled(False)
        
        # Show progress elements
        self.progress_bar.setVisible(True)
        self.progress_bar.setValue(0)
        self.status_label.setVisible(True)
        
        # Clear log and add start message
        self.log_text.clear()
        self.log_text.append(f"Starting extraction of: {os.path.basename(self.pptx_file_path)}")
        self.log_text.append(f"Output file: {output_filename}")
        
        # Start worker thread
        self.worker_thread = ExtractionWorker(self.pptx_file_path, output_path)
        self.worker_thread.progress_updated.connect(self.update_progress)
        self.worker_thread.status_updated.connect(self.update_status)
        self.worker_thread.extraction_completed.connect(self.extraction_finished)
        self.worker_thread.start()
    
    def update_progress(self, value: int):
        """Update progress bar value."""
        self.progress_bar.setValue(value)
    
    def update_status(self, message: str):
        """Update status label and log."""
        self.status_label.setText(message)
        self.log_text.append(message)
    
    def extraction_finished(self, success: bool, message: str):
        """Handle extraction completion."""
        # Re-enable UI
        self.extract_btn.setEnabled(True)
        self.browse_input_btn.setEnabled(True)
        self.browse_output_btn.setEnabled(True)
        
        # Hide progress elements
        self.progress_bar.setVisible(False)
        self.status_label.setVisible(False)
        
        # Show result message
        self.log_text.append(message)
        
        if success:
            QMessageBox.information(self, "Success", message)
            self.log_text.append("Extraction completed successfully!")
        else:
            QMessageBox.critical(self, "Error", message)
            self.log_text.append("Extraction failed!")
        
        # Clean up worker thread
        if self.worker_thread:
            self.worker_thread.quit()
            self.worker_thread.wait()
            self.worker_thread = None
    
    def closeEvent(self, event):
        """Handle application close event."""
        if self.worker_thread and self.worker_thread.isRunning():
            reply = QMessageBox.question(
                self,
                "Extraction in Progress",
                "Extraction is currently running. Do you want to close the application?",
                QMessageBox.StandardButton.Yes | QMessageBox.StandardButton.No
            )
            
            if reply == QMessageBox.StandardButton.Yes:
                self.worker_thread.terminate()
                self.worker_thread.wait()
                event.accept()
            else:
                event.ignore()
        else:
            event.accept()


def main():
    """Main application entry point."""
    app = QApplication(sys.argv)
    app.setApplicationName("PPTX to XML Extractor")
    app.setApplicationVersion("1.0.0")
    
    # Set application icon (if available)
    # app.setWindowIcon(QIcon("icon.ico"))
    
    window = PPTXExtractorApp()
    window.show()
    
    sys.exit(app.exec())


if __name__ == "__main__":
    main()