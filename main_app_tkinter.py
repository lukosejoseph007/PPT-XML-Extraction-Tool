"""
PPTX to XML Extraction Tool - Tkinter Version
A desktop application for extracting PowerPoint content to structured XML format.
Uses tkinter for better Windows compatibility.
"""

import sys
import os
import threading
import time
from pathlib import Path
from tkinter import *
from tkinter import ttk, filedialog, messagebox
from tkinter.scrolledtext import ScrolledText
from pptx_extractor import PPTXExtractor


class PPTXExtractorApp:
    """Main application window for PPTX to XML extraction tool."""
    
    def __init__(self, root):
        self.root = root
        self.pptx_file_path = ""
        self.output_directory = str(Path.home() / "Downloads")
        self.extraction_thread = None
        self.is_extracting = False
        
        self.setup_window()
        self.create_widgets()
        self.setup_styles()
    
    def setup_window(self):
        """Configure the main window."""
        self.root.title("PPTX to XML Extraction Tool")
        self.root.geometry("700x600")
        self.root.resizable(True, True)
        
        # Center the window
        self.root.update_idletasks()
        x = (self.root.winfo_screenwidth() // 2) - (700 // 2)
        y = (self.root.winfo_screenheight() // 2) - (600 // 2)
        self.root.geometry(f"700x600+{x}+{y}")
        
        # Configure grid weights for responsive design
        self.root.grid_rowconfigure(0, weight=1)
        self.root.grid_columnconfigure(0, weight=1)
    
    def create_widgets(self):
        """Create and arrange all UI widgets."""
        # Main frame
        main_frame = ttk.Frame(self.root, padding="20")
        main_frame.grid(row=0, column=0, sticky=(W, E, N, S))
        main_frame.grid_rowconfigure(6, weight=1)  # Log area expands
        main_frame.grid_columnconfigure(0, weight=1)
        
        # Title
        title_label = ttk.Label(main_frame, text="PPTX to XML Extraction Tool", 
                               font=("Arial", 18, "bold"))
        title_label.grid(row=0, column=0, pady=(0, 5), sticky=W+E)
        
        # Subtitle
        subtitle_label = ttk.Label(main_frame, 
                                  text="Extract PowerPoint content to structured XML format",
                                  font=("Arial", 10))
        subtitle_label.grid(row=1, column=0, pady=(0, 20), sticky=W+E)
        
        # Input file section
        input_frame = ttk.LabelFrame(main_frame, text="Select PPTX File", padding="10")
        input_frame.grid(row=2, column=0, sticky=(W, E), pady=(0, 10))
        input_frame.grid_columnconfigure(0, weight=1)
        
        input_file_frame = ttk.Frame(input_frame)
        input_file_frame.grid(row=0, column=0, sticky=(W, E))
        input_file_frame.grid_columnconfigure(0, weight=1)
        
        self.input_file_var = StringVar(value="No file selected...")
        self.input_file_entry = ttk.Entry(input_file_frame, textvariable=self.input_file_var, 
                                         state="readonly", font=("Arial", 9))
        self.input_file_entry.grid(row=0, column=0, sticky=(W, E), padx=(0, 10))
        
        self.browse_input_btn = ttk.Button(input_file_frame, text="Browse", 
                                          command=self.browse_input_file)
        self.browse_input_btn.grid(row=0, column=1)
        
        # Output directory section
        output_frame = ttk.LabelFrame(main_frame, text="Output Directory", padding="10")
        output_frame.grid(row=3, column=0, sticky=(W, E), pady=(0, 10))
        output_frame.grid_columnconfigure(0, weight=1)
        
        output_dir_frame = ttk.Frame(output_frame)
        output_dir_frame.grid(row=0, column=0, sticky=(W, E))
        output_dir_frame.grid_columnconfigure(0, weight=1)
        
        self.output_dir_var = StringVar(value=self.output_directory)
        self.output_dir_entry = ttk.Entry(output_dir_frame, textvariable=self.output_dir_var, 
                                         state="readonly", font=("Arial", 9))
        self.output_dir_entry.grid(row=0, column=0, sticky=(W, E), padx=(0, 10))
        
        self.browse_output_btn = ttk.Button(output_dir_frame, text="Browse", 
                                           command=self.browse_output_directory)
        self.browse_output_btn.grid(row=0, column=1)
        
        # Extract button
        self.extract_btn = ttk.Button(main_frame, text="Extract to XML", 
                                     command=self.start_extraction, state="disabled")
        self.extract_btn.grid(row=4, column=0, pady=10, sticky=(W, E))
        
        # Progress section
        progress_frame = ttk.LabelFrame(main_frame, text="Progress", padding="10")
        progress_frame.grid(row=5, column=0, sticky=(W, E), pady=(0, 10))
        progress_frame.grid_columnconfigure(0, weight=1)
        
        self.progress_var = DoubleVar()
        self.progress_bar = ttk.Progressbar(progress_frame, variable=self.progress_var, 
                                           maximum=100, length=400)
        self.progress_bar.grid(row=0, column=0, sticky=(W, E), pady=(0, 5))
        
        self.status_var = StringVar(value="Ready to extract PPTX content...")
        self.status_label = ttk.Label(progress_frame, textvariable=self.status_var, 
                                     font=("Arial", 9))
        self.status_label.grid(row=1, column=0, sticky=W)
        
        # Log area
        log_frame = ttk.LabelFrame(main_frame, text="Status Log", padding="10")
        log_frame.grid(row=6, column=0, sticky=(W, E, N, S), pady=(0, 0))
        log_frame.grid_rowconfigure(0, weight=1)
        log_frame.grid_columnconfigure(0, weight=1)
        
        self.log_text = ScrolledText(log_frame, height=12, font=("Consolas", 9))
        self.log_text.grid(row=0, column=0, sticky=(W, E, N, S))
        self.log_text.insert(END, "Ready to extract PPTX content...\n")
        self.log_text.config(state=DISABLED)
    
    def setup_styles(self):
        """Configure ttk styles."""
        style = ttk.Style()
        
        # Configure button style
        style.configure("Extract.TButton", font=("Arial", 11, "bold"))
        self.extract_btn.configure(style="Extract.TButton")
    
    def log_message(self, message):
        """Add a message to the log area."""
        self.log_text.config(state=NORMAL)
        self.log_text.insert(END, f"{message}\n")
        self.log_text.see(END)
        self.log_text.config(state=DISABLED)
        self.root.update_idletasks()
    
    def browse_input_file(self):
        """Open file dialog to select PPTX file."""
        file_path = filedialog.askopenfilename(
            title="Select PPTX File",
            filetypes=[("PowerPoint Files", "*.pptx"), ("All Files", "*.*")]
        )
        
        if file_path:
            self.pptx_file_path = file_path
            self.input_file_var.set(file_path)
            self.log_message(f"Selected input file: {os.path.basename(file_path)}")
            self.update_extract_button_state()
    
    def browse_output_directory(self):
        """Open dialog to select output directory."""
        directory = filedialog.askdirectory(
            title="Select Output Directory",
            initialdir=self.output_directory
        )
        
        if directory:
            self.output_directory = directory
            self.output_dir_var.set(directory)
            self.log_message(f"Output directory: {directory}")
    
    def update_extract_button_state(self):
        """Enable/disable extract button based on input validation."""
        has_input = bool(self.pptx_file_path and os.path.exists(self.pptx_file_path))
        has_output = bool(self.output_directory and os.path.exists(self.output_directory))
        
        if has_input and has_output and not self.is_extracting:
            self.extract_btn.config(state="normal")
        else:
            self.extract_btn.config(state="disabled")
    
    def start_extraction(self):
        """Start the PPTX extraction process."""
        if not self.pptx_file_path or not os.path.exists(self.pptx_file_path):
            messagebox.showerror("Error", "Please select a valid PPTX file.")
            return
        
        if not self.output_directory or not os.path.exists(self.output_directory):
            messagebox.showerror("Error", "Please select a valid output directory.")
            return
        
        # Generate output filename
        input_filename = os.path.splitext(os.path.basename(self.pptx_file_path))[0]
        output_filename = f"{input_filename}_extracted.txt"
        output_path = os.path.join(self.output_directory, output_filename)
        
        # Check if output file already exists
        if os.path.exists(output_path):
            if not messagebox.askyesno("File Exists", 
                                     f"The file '{output_filename}' already exists. "
                                     "Do you want to overwrite it?"):
                return
        
        # Disable UI during extraction
        self.is_extracting = True
        self.extract_btn.config(state="disabled")
        self.browse_input_btn.config(state="disabled")
        self.browse_output_btn.config(state="disabled")
        
        # Reset progress
        self.progress_var.set(0)
        self.status_var.set("Starting extraction...")
        
        # Clear log and add start message
        self.log_text.config(state=NORMAL)
        self.log_text.delete(1.0, END)
        self.log_text.config(state=DISABLED)
        
        self.log_message(f"Starting extraction of: {os.path.basename(self.pptx_file_path)}")
        self.log_message(f"Output file: {output_filename}")
        
        # Start extraction in a separate thread
        self.extraction_thread = threading.Thread(
            target=self.extraction_worker,
            args=(self.pptx_file_path, output_path),
            daemon=True
        )
        self.extraction_thread.start()
    
    def extraction_worker(self, pptx_path, output_path):
        """Worker function for PPTX extraction."""
        try:
            extractor = PPTXExtractor()
            
            # Update progress and status
            self.root.after(0, lambda: self.update_progress(10, "Loading presentation..."))
            
            # Load presentation
            if not extractor.load_presentation(pptx_path):
                self.root.after(0, lambda: self.extraction_finished(False, "Failed to load PPTX file"))
                return
            
            self.root.after(0, lambda: self.update_progress(30, "Extracting content..."))
            
            # Extract content
            extracted_data = extractor.extract_all_content()
            if not extracted_data:
                self.root.after(0, lambda: self.extraction_finished(False, "No content found in presentation"))
                return
            
            self.root.after(0, lambda: self.update_progress(70, "Generating XML..."))
            
            # Generate XML
            if extractor.generate_xml(output_path):
                self.root.after(0, lambda: self.update_progress(100, "Extraction completed successfully!"))
                self.root.after(0, lambda: self.extraction_finished(True, f"XML file saved to: {output_path}"))
            else:
                self.root.after(0, lambda: self.extraction_finished(False, "Failed to generate XML file"))
                
        except Exception as e:
            self.root.after(0, lambda: self.extraction_finished(False, f"Error during extraction: {str(e)}"))
    
    def update_progress(self, value, status):
        """Update progress bar and status."""
        self.progress_var.set(value)
        self.status_var.set(status)
        self.log_message(status)
    
    def extraction_finished(self, success, message):
        """Handle extraction completion."""
        # Re-enable UI
        self.is_extracting = False
        self.extract_btn.config(state="normal")
        self.browse_input_btn.config(state="normal")
        self.browse_output_btn.config(state="normal")
        
        # Show result message
        self.log_message(message)
        
        if success:
            messagebox.showinfo("Success", message)
            self.log_message("Extraction completed successfully!")
            self.status_var.set("Extraction completed successfully!")
        else:
            messagebox.showerror("Error", message)
            self.log_message("Extraction failed!")
            self.status_var.set("Extraction failed!")
        
        self.update_extract_button_state()
    
    def on_closing(self):
        """Handle application close event."""
        if self.is_extracting:
            if messagebox.askyesno("Extraction in Progress", 
                                 "Extraction is currently running. "
                                 "Do you want to close the application?"):
                self.root.destroy()
        else:
            self.root.destroy()


def main():
    """Main application entry point."""
    root = Tk()
    
    # Set application icon (if available)
    try:
        if os.path.exists("icon.ico"):
            root.iconbitmap("icon.ico")
    except:
        pass
    
    app = PPTXExtractorApp(root)
    
    # Handle window close event
    root.protocol("WM_DELETE_WINDOW", app.on_closing)
    
    # Start the GUI event loop
    root.mainloop()


if __name__ == "__main__":
    main()