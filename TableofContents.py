"""
Edison Engineers Table of Contents Updater

This program automatically updates the Table of Contents for a set of project specifications.
It processes Word documents and optionally includes drawings from a PDF file.
"""

import os
import re
import time
import tkinter as tk
import logging
import tempfile
import shutil
from tkinter import ttk, filedialog, scrolledtext, messagebox
import subprocess
from pathlib import Path
from typing import Dict, List, Tuple, Optional, Any, Union
from threading import Thread
from queue import Queue
import json
from docx import Document
import win32com.client
import pythoncom
import PyPDF2

# Constants
APP_TITLE = "Edison Engineers Table of Contents Updater V1.0"
CONFIG_FILE = Path.home() / "toc_updater_config.json"
DEFAULT_WINDOW_WIDTH = 800
DEFAULT_WINDOW_HEIGHT = 600

# Regex patterns (compiled once for better performance)
SPEC_FILE_PATTERN = re.compile(r"(?:[A-Za-z0-9]+[.\d+]*)?\.?BDS\.(\d{2}) (\d{2} \d{2}) (.+)\.docx")
DRAWING_PATTERN = re.compile(r"(D-\d{2})\s+(.+)")

# NMS Division Mapping
NMS_DIVISIONS = {
    "00": "BID DOCUMENTS",
    "01": "GENERAL REQUIREMENTS",
    "02": "EXISTING CONDITIONS",
    "03": "CONCRETE",
    "04": "MASONRY",
    "05": "METALS",
    "06": "WOOD, PLASTICS, AND COMPOSITES",
    "07": "THERMAL AND MOISTURE PROTECTION",
    "08": "OPENINGS",
    "09": "FINISHES",
    "10": "SPECIALTIES",
    "11": "EQUIPMENT",
    "12": "FURNISHINGS",
    "13": "SPECIAL CONSTRUCTION",
    "14": "CONVEYING EQUIPMENT",
    "21": "FIRE SUPPRESSION",
    "22": "PLUMBING",
    "23": "HEATING, VENTILATING, AND AIR CONDITIONING (HVAC)",
    "25": "INTEGRATED AUTOMATION",
    "26": "ELECTRICAL",
    "27": "COMMUNICATIONS",
    "28": "ELECTRONIC SAFETY AND SECURITY",
    "31": "EARTHWORK",
    "32": "EXTERIOR IMPROVEMENTS",
    "33": "UTILITIES",
    "34": "TRANSPORTATION",
}

# Invalid keywords for drawing titles
INVALID_DRAWING_KEYWORDS = {"NTS", "SCALE", "OPTIONAL", "COMPACT GRANULAR BASE"}

# Words that shouldn't be capitalized in titles (unless at the start)
LOWERCASE_WORDS = {'and', 'or', 'the', 'to', 'at', 'in', 'of', 'with', 'by'}


class Logger:
    """Custom logger that outputs to a ScrolledText widget and console."""
    
    def __init__(self, text_widget: scrolledtext.ScrolledText):
        """Initialize the logger with a text widget for display.
        
        Args:
            text_widget: The ScrolledText widget to display log messages
        """
        self.text_widget = text_widget
        
        # Configure logging with console output only
        logging.basicConfig(
            level=logging.INFO,
            format="%(asctime)s - %(levelname)s - %(message)s",
            handlers=[
                logging.StreamHandler()
            ]
        )
        self.logger = logging.getLogger("TOCUpdater")
    
    def clear(self) -> None:
        """Clear the text widget."""
        self.text_widget.delete(1.0, tk.END)
    
    def log(self, message: str, level: str = "INFO", show_in_gui: bool = True) -> None:
        """Log a message to the text widget and console.
        
        Args:
            message: The message to log
            level: The logging level (INFO, WARNING, ERROR)
            show_in_gui: Whether to show the message in the GUI (default: True)
        """
        # Add to text widget if show_in_gui is True
        if show_in_gui:
            if level == "ERROR":
                self.text_widget.insert(tk.END, f"❌ {message}\n")
            elif level == "WARNING":
                self.text_widget.insert(tk.END, f"⚠️ {message}\n")
            elif level == "SUCCESS":
                self.text_widget.insert(tk.END, f"✅ {message}\n")
            else:
                self.text_widget.insert(tk.END, f"{message}\n")
            
            self.text_widget.see(tk.END)
        
        # Log to console
        if level == "ERROR":
            self.logger.error(message)
        elif level == "WARNING":
            self.logger.warning(message)
        elif level == "SUCCESS":
            self.logger.info(f"SUCCESS: {message}")
        else:
            self.logger.info(message)


class ConfigManager:
    """Manages application configuration and persistence."""
    
    def __init__(self, config_file: Path):
        """Initialize the configuration manager.
        
        Args:
            config_file: Path to the configuration file
        """
        self.config_file = config_file
        self.config = self._load_config()
    
    def _load_config(self) -> Dict[str, Any]:
        """Load configuration from file or create default.
        
        Returns:
            Dictionary containing configuration values
        """
        if self.config_file.exists():
            try:
                with open(self.config_file, 'r') as f:
                    return json.load(f)
            except Exception as e:
                print(f"Error loading config: {e}")
                return self._default_config()
        else:
            return self._default_config()
    
    def _default_config(self) -> Dict[str, Any]:
        """Create default configuration.
        
        Returns:
            Dictionary containing default configuration values
        """
        return {
            "recent_spec_folders": [],
            "recent_toc_files": [],
            "recent_drawing_files": [],
            "window_width": DEFAULT_WINDOW_WIDTH,
            "window_height": DEFAULT_WINDOW_HEIGHT
        }
    
    def save_config(self) -> None:
        """Save configuration to file."""
        try:
            with open(self.config_file, 'w') as f:
                json.dump(self.config, f, indent=2)
        except Exception as e:
            print(f"Error saving config: {e}")
    
    def add_recent_item(self, key: str, value: str, max_items: int = 5) -> None:
        """Add an item to a recent items list.
        
        Args:
            key: The config key for the recent items list
            value: The value to add
            max_items: Maximum number of items to keep
        """
        if key not in self.config:
            self.config[key] = []
        
        # Remove if already exists (to move to front)
        if value in self.config[key]:
            self.config[key].remove(value)
        
        # Add to front
        self.config[key].insert(0, value)
        
        # Trim list
        self.config[key] = self.config[key][:max_items]
        
        # Save changes
        self.save_config()


class InfoDialog:
    """Dialog showing information about the application."""
    
    def __init__(self):
        """Initialize the information dialog."""
        self.dialog = tk.Tk()
        self.dialog.title(APP_TITLE)
        self.dialog.geometry("500x300")
        
        info_text = """This program will automatically update the Table of Contents for a set of project specifications. Below is a summary of how it works:

1) Select the folder that contains the specifications
2) Select the Table of Contents Word file to update
3) Optionally select a drawings PDF file to include in the TOC
4) Click "Update TOC" to begin the process"""

        contact_text = "Please contact ctrento@edisonengineers.ca if there are any bugs or suggested improvements."
        
        # Add main text
        main_label = ttk.Label(self.dialog, text=info_text, wraplength=450, justify="left")
        main_label.pack(padx=20, pady=(20,10))
        
        # Add contact text in bold
        contact_label = ttk.Label(self.dialog, text=contact_text, wraplength=450, justify="left", font=("TkDefaultFont", 9, "bold"))
        contact_label.pack(padx=20, pady=(0,20))
        
        # Add OK and Cancel buttons
        button_frame = ttk.Frame(self.dialog)
        button_frame.pack(pady=(0,20))
        
        ttk.Button(button_frame, text="OK", command=self.ok_clicked).pack(side="left", padx=5)
        ttk.Button(button_frame, text="Cancel", command=self.cancel_clicked).pack(side="left")
        
        # Center the dialog
        self.center_window()
        
        self.result = False
    
    def center_window(self) -> None:
        """Center the dialog on screen."""
        self.dialog.update_idletasks()
        width = self.dialog.winfo_width()
        height = self.dialog.winfo_height()
        x = (self.dialog.winfo_screenwidth() // 2) - (width // 2)
        y = (self.dialog.winfo_screenheight() // 2) - (height // 2)
        self.dialog.geometry(f"{width}x{height}+{x}+{y}")
    
    def ok_clicked(self) -> None:
        """Handle OK button click."""
        self.result = True
        self.dialog.quit()
    
    def cancel_clicked(self) -> None:
        """Handle Cancel button click."""
        self.result = False
        self.dialog.quit()
    
    def show(self) -> bool:
        """Show the dialog and return the result.
        
        Returns:
            True if OK was clicked, False otherwise
        """
        self.dialog.mainloop()
        self.dialog.destroy()
        return self.result


class WordProcessor:
    """Handles interactions with Microsoft Word documents."""
    
    @staticmethod
    def get_page_counts(files: List[str], progress_callback: callable = None) -> Dict[str, Union[int, str]]:
        """Get page counts for multiple files.
        
        Args:
            files: List of file paths to process
            progress_callback: Callback function for progress updates
            
        Returns:
            Dictionary mapping file paths to page counts
        """
        results = {}
        total_files = len(files)
        word_app = None
        temp_dir = None
        
        try:
            # Create a temporary directory for local copies
            temp_dir = tempfile.mkdtemp(prefix="toc_updater_")
            if progress_callback:
                progress_callback(f"Created temporary directory for processing", "INFO", False)  # Hide from GUI
            
            # Initialize COM
            pythoncom.CoInitialize()
            
            # Create a Word application instance
            word_app = win32com.client.DispatchEx("Word.Application")
            word_app.Visible = False
            
            # Process each file sequentially
            for i, file_path in enumerate(files):
                try:
                    # Update status
                    if progress_callback:
                        progress_callback(f"Processing ({i + 1}/{total_files}): {Path(file_path).name}", "INFO")
                    
                    # Create a local copy of the file
                    file_name = Path(file_path).name
                    local_copy_path = os.path.join(temp_dir, file_name)
                    
                    try:
                        shutil.copy2(file_path, local_copy_path)
                        if progress_callback:
                            progress_callback(f"Created local copy of {file_name}", "INFO", False)  # Hide from GUI
                    except Exception as copy_error:
                        if progress_callback:
                            progress_callback(f"Error creating local copy of {file_name}: {str(copy_error)}", "ERROR")
                        raise copy_error
                    
                    # Open document and get page count (using the local copy)
                    doc = word_app.Documents.Open(os.path.abspath(local_copy_path))
                    doc.TrackRevisions = False
                    doc.ShowRevisions = False
                    doc.PrintRevisions = False
                    doc.Repaginate()
                    
                    page_count = doc.ComputeStatistics(2)  # wdStatisticPages = 2
                    results[file_path] = page_count  # Map result to original file path
                    
                    # Log success
                    if progress_callback:
                        progress_callback(f"{Path(file_path).name}: {page_count} pages", "SUCCESS")
                    
                    # Close document
                    doc.Close(SaveChanges=False)
                    
                    # Short sleep between files
                    time.sleep(0.1)
                except Exception as e:
                    results[file_path] = "XX"
                    if progress_callback:
                        progress_callback(f"Error processing {Path(file_path).name}: {str(e)}", "ERROR")
        except Exception as e:
            # Set all remaining files to XX if there's an error
            for file_path in files:
                if file_path not in results:
                    results[file_path] = "XX"
            if progress_callback:
                progress_callback(f"Error initializing Word: {str(e)}", "ERROR")
        finally:
            # Clean up Word and COM
            if word_app:
                try:
                    word_app.Quit()
                except:
                    pass
            
            # Clean up temporary directory
            if temp_dir and os.path.exists(temp_dir):
                try:
                    shutil.rmtree(temp_dir)
                    if progress_callback:
                        progress_callback(f"Cleaned up temporary directory", "INFO", False)  # Hide from GUI
                except Exception as cleanup_error:
                    if progress_callback:
                        progress_callback(f"Error cleaning up temporary directory: {str(cleanup_error)}", "WARNING")
            
            pythoncom.CoUninitialize()
        
        return results
    
    @staticmethod
    def is_file_open_in_word(file_path: str) -> Tuple[bool, Any]:
        """Check if a file is open in Word.
        
        Args:
            file_path: Path to the file to check
            
        Returns:
            Tuple of (is_open, word_app)
        """
        word_app = None
        try:
            # Initialize COM
            pythoncom.CoInitialize()
            
            # Create a new Word application instance instead of trying to get an existing one
            word_app = win32com.client.DispatchEx("Word.Application")
            word_app.Visible = False
            
            # Check if the file is already open in this instance
            for i in range(word_app.Documents.Count):
                if os.path.abspath(word_app.Documents.Item(i+1).FullName) == os.path.abspath(file_path):
                    return True, word_app
                
            # If we get here, the file is not open in this Word instance
            return False, word_app
        except Exception as e:
            print(f"Error checking if file is open: {str(e)}")
            return False, None
        finally:
            # Clean up Word and COM resources if no file was found open
            if word_app and not word_app.Documents.Count:
                try:
                    word_app.Quit()
                except:
                    pass
            pythoncom.CoUninitialize()
    
    @staticmethod
    def close_word_file(file_path: str) -> bool:
        """Close a specific file in Word.
        
        Args:
            file_path: Path to the file to close
            
        Returns:
            True if file was closed, False otherwise
        """
        word_app = None
        try:
            # Initialize COM
            pythoncom.CoInitialize()
            
            # Create a Word application instance
            word_app = win32com.client.DispatchEx("Word.Application")
            word_app.Visible = False
            
            # Check if the file is open in this instance
            file_found = False
            for i in range(word_app.Documents.Count):
                doc = word_app.Documents.Item(i+1)
                if os.path.abspath(doc.FullName) == os.path.abspath(file_path):
                    doc.Close(SaveChanges=False)
                    file_found = True
                    return True
            
            # If we didn't find the file, return False
            return file_found
        except Exception as e:
            print(f"Error closing Word file: {str(e)}")
            return False
        finally:
            # Clean up Word and COM resources
            if word_app:
                try:
                    word_app.Quit()
                except:
                    pass
            pythoncom.CoUninitialize()
    
    @staticmethod
    def open_file(file_path: str) -> bool:
        """Open a file with the default application.
        
        Args:
            file_path: Path to the file to open
            
        Returns:
            True if successful, False otherwise
        """
        try:
            file_path = os.path.normpath(os.path.abspath(file_path))
            if os.name == 'nt':  # Windows
                try:
                    os.startfile(file_path)
                except Exception as e1:
                    try:
                        # Alternative method using subprocess
                        subprocess.Popen(['start', '', file_path], shell=True)
                    except Exception as e2:
                        print(f"Could not open file with startfile: {str(e1)}")
                        print(f"Could not open file with subprocess: {str(e2)}")
                        return False
            else:  # macOS and Linux
                subprocess.run(['open' if os.name == 'darwin' else 'xdg-open', file_path])
            return True
        except Exception as e:
            print(f"Could not open file: {str(e)}")
            return False


class PDFProcessor:
    """Handles PDF file processing."""
    
    @staticmethod
    def is_file_open(file_path: str) -> bool:
        """Check if a file is open by attempting to open it in exclusive mode.
        
        Args:
            file_path: Path to the file to check
            
        Returns:
            True if file is open, False otherwise
        """
        try:
            with open(file_path, 'r+b') as f:
                # If we can open it in read/write mode, it's not open elsewhere
                return False
        except IOError:
            # If we get an IOError, the file is likely open elsewhere
            return True
        except Exception as e:
            # For any other exception, assume it's not open
            print(f"Error checking if file is open: {str(e)}")
            return False
    
    @staticmethod
    def extract_drawing_titles(pdf_path: str) -> List[Tuple[str, str]]:
        """Extract drawing titles from a PDF file.
        
        Args:
            pdf_path: Path to the PDF file
            
        Returns:
            List of tuples containing (sheet_number, title)
        """
        drawings = []
        try:
            with open(pdf_path, "rb") as pdf_file:
                reader = PyPDF2.PdfReader(pdf_file)
                text = "\n".join([page.extract_text() for page in reader.pages if page.extract_text()])
                matches = DRAWING_PATTERN.findall(text)

                if matches:
                    drawings = [(sheet.strip(), title.strip()) for sheet, title in matches]

            unique_drawings = {}
            for num, title in drawings:
                if num not in unique_drawings and not any(word in title.upper() for word in INVALID_DRAWING_KEYWORDS):
                    # Convert to title case, handling special cases
                    title_words = title.lower().split()
                    formatted_title = []
                    for i, word in enumerate(title_words):
                        # Don't capitalize certain words unless they're at the start
                        if i > 0 and word in LOWERCASE_WORDS:
                            formatted_title.append(word)
                        else:
                            formatted_title.append(word.capitalize())
                    unique_drawings[num] = ' '.join(formatted_title)

            return list(unique_drawings.items())
        except Exception as e:
            print(f"Error extracting drawing titles: {str(e)}")
            return []


class TOCUpdaterWorker:
    """Worker class that handles the TOC update process in a separate thread."""
    
    def __init__(self, spec_folder: str, toc_file: str, drawing_file: str, 
                 message_queue: Queue, progress_queue: Queue):
        """Initialize the worker.
        
        Args:
            spec_folder: Path to the folder containing specification files
            toc_file: Path to the Table of Contents file
            drawing_file: Path to the drawings PDF file (optional)
            message_queue: Queue for logging messages
            progress_queue: Queue for progress updates
        """
        self.spec_folder = spec_folder
        self.toc_file = toc_file
        self.drawing_file = drawing_file
        self.message_queue = message_queue
        self.progress_queue = progress_queue
    
    def log(self, message: str, level: str = "INFO", show_in_gui: bool = True) -> None:
        """Send a log message to the main thread.
        
        Args:
            message: The message to log
            level: The logging level
            show_in_gui: Whether to show the message in the GUI (default: True)
        """
        self.message_queue.put((message, level, show_in_gui))
    
    def update_progress(self, value: float) -> None:
        """Send a progress update to the main thread.
        
        Args:
            value: Progress value (0-100)
        """
        self.progress_queue.put(value)
    
    def run(self) -> None:
        """Run the TOC update process."""
        temp_dir = None
        try:
            # Create a temporary directory for local copies
            temp_dir = tempfile.mkdtemp(prefix="toc_updater_main_")
            self.log(f"Created temporary directory for processing", "INFO", False)  # Hide from GUI
            
            # Get spec files
            spec_files = [f for f in os.listdir(self.spec_folder) if f.endswith(".docx")]
            total_files = len(spec_files)
            
            # Process specifications
            spec_sections = []
            for i, file in enumerate(spec_files, 1):
                match = SPEC_FILE_PATTERN.match(file)
                if match:
                    division_code, section_number, title = match.groups()

                    if division_code == "00" and section_number < "21 13":
                        self.log(f"Skipping: {file} (Before 00 21 13)", "WARNING")
                        continue

                    doc_path = os.path.join(self.spec_folder, file)
                    spec_sections.append((division_code, section_number, title, doc_path))
                
                # Update progress
                progress = (i / total_files) * 40  # Use 40% for initial spec processing
                self.update_progress(progress)

            # Get page counts for all files at once
            self.log("\n📄 Getting page counts...", "INFO")
            
            def progress_callback(message, level, show_in_gui=True):
                self.log(message, level, show_in_gui)
                
            page_counts = WordProcessor.get_page_counts(
                [section[3] for section in spec_sections],
                progress_callback
            )
            
            # Update progress after page count
            self.update_progress(80)
            
            # Update spec sections with page counts
            spec_sections = [(div, sec, title, path, page_counts.get(path, "XX")) 
                           for (div, sec, title, path) in spec_sections]

            # Process drawings if selected
            drawings = []
            if self.drawing_file:
                self.log("\nProcessing drawings...", "INFO")
                drawings = PDFProcessor.extract_drawing_titles(self.drawing_file)
                self.update_progress(90)

            # Update TOC
            self.log("\nUpdating Table of Contents...", "INFO")
            
            # Create a local copy of the TOC file
            toc_filename = Path(self.toc_file).name
            local_toc_path = os.path.join(temp_dir, toc_filename)
            
            try:
                shutil.copy2(self.toc_file, local_toc_path)
                self.log(f"Created local copy of TOC file", "INFO", False)  # Hide from GUI
            except Exception as copy_error:
                self.log(f"Error creating local copy of TOC file: {str(copy_error)}", "ERROR")
                raise copy_error
            
            # Load the local copy of the TOC Word document
            doc = Document(local_toc_path)
            
            # Ensure there's at least one table
            if not doc.tables:
                self.log("No table found in the TOC document", "ERROR")
                return
                
            toc_table = doc.tables[0]

            # Remove all rows except the header
            while len(toc_table.rows) > 1:
                toc_table._element.remove(toc_table.rows[1]._element)

            # Right-align the entire Pages column
            def right_align_cell(cell):
                cell.paragraphs[0].alignment = 2  # Right align
                # Set paragraph properties for right alignment
                paragraph_format = cell.paragraphs[0].paragraph_format
                paragraph_format.alignment = 2  # WD_ALIGN_PARAGRAPH.RIGHT
                # Ensure there's no indent
                paragraph_format.left_indent = 0
                paragraph_format.right_indent = 0
                
            # Align header
            right_align_cell(toc_table.rows[0].cells[3])

            # Write updated TOC
            first_division = True
            current_division = None
            for division, section, title, path, page_count in spec_sections:
                division_name = NMS_DIVISIONS.get(division, "UNKNOWN DIVISION")

                if division != current_division:
                    if not first_division:
                        toc_table.add_row().cells  # Add empty row between divisions
                    division_row = toc_table.add_row().cells
                    division_row[0].text = f"Division {division}"
                    division_row[2].text = division_name
                    division_row[0].paragraphs[0].runs[0].bold = True
                    division_row[2].paragraphs[0].runs[0].bold = True
                    current_division = division
                    first_division = False

                row = toc_table.add_row().cells
                row[0].text = "Section"
                row[1].text = f"{division} {section}"
                row[2].text = title
                row[3].text = f"1-{page_count}"
                right_align_cell(row[3])  # Right align the pages cell

            # Add drawings with an empty row above
            if drawings:
                toc_table.add_row().cells  # Empty row before drawings
                drawing_row = toc_table.add_row().cells
                drawing_row[2].text = "DRAWINGS"
                drawing_row[2].paragraphs[0].runs[0].bold = True

                for sheet_number, sheet_title in drawings:
                    row = toc_table.add_row().cells
                    row[1].text = sheet_number
                    row[2].text = sheet_title
                    row[3].text = ""
                    right_align_cell(row[3])  # Right align empty cells too

            # Save to the local copy first
            doc.save(local_toc_path)
            
            # Copy the updated file back to the original location
            try:
                shutil.copy2(local_toc_path, self.toc_file)
                self.log(f"Copied updated TOC file back to original location", "INFO", False)  # Hide from GUI
            except Exception as copy_error:
                self.log(f"Error copying updated TOC file: {str(copy_error)}", "ERROR")
                raise copy_error
                
            self.update_progress(100)
            self.log("\nTOC updated successfully!", "SUCCESS")
            
        except Exception as e:
            self.log(f"\nError: {str(e)}", "ERROR")
        finally:
            # Clean up the main temporary directory
            if temp_dir and os.path.exists(temp_dir):
                try:
                    shutil.rmtree(temp_dir)
                    self.log(f"Cleaned up temporary directory", "INFO", False)  # Hide from GUI
                except Exception as cleanup_error:
                    self.log(f"Error cleaning up temporary directory: {str(cleanup_error)}", "WARNING")


class TOCUpdater:
    """Main application class for the Table of Contents Updater."""
    
    def __init__(self):
        """Initialize the application."""
        # Load configuration
        self.config_manager = ConfigManager(CONFIG_FILE)
        
        # Show info dialog first
        info_dialog = InfoDialog()
        if not info_dialog.show():
            return
            
        # Create and setup the main window
        self.root = tk.Tk()
        self.root.title(APP_TITLE)
        
        # Set window size from config
        window_width = self.config_manager.config.get("window_width", DEFAULT_WINDOW_WIDTH)
        window_height = self.config_manager.config.get("window_height", DEFAULT_WINDOW_HEIGHT)
        
        # Center the root window
        screen_width = self.root.winfo_screenwidth()
        screen_height = self.root.winfo_screenheight()
        x = (screen_width - window_width) // 2
        y = (screen_height - window_height) // 2
        self.root.geometry(f"{window_width}x{window_height}+{x}+{y}")
        
        # Save window size on close
        self.root.protocol("WM_DELETE_WINDOW", self.on_closing)
        
        # Variables to store file paths
        self.spec_folder = tk.StringVar()
        self.toc_file = tk.StringVar()
        self.drawing_file = tk.StringVar()
        
        # Message and progress queues for worker thread
        self.message_queue = Queue()
        self.progress_queue = Queue()
        
        # Worker thread
        self.worker_thread = None
        
        # Setup UI
        self.setup_ui()
        
        # Setup periodic queue checking
        self.check_queues()
        
        # Start main loop
        self.root.mainloop()
    
    def on_closing(self) -> None:
        """Handle window closing event."""
        # Save window size
        self.config_manager.config["window_width"] = self.root.winfo_width()
        self.config_manager.config["window_height"] = self.root.winfo_height()
        self.config_manager.save_config()
        
        # Close window
        self.root.destroy()
    
    def check_queues(self) -> None:
        """Check message and progress queues for updates from worker thread."""
        # Check message queue
        while not self.message_queue.empty():
            message_data = self.message_queue.get()
            if len(message_data) == 3:
                message, level, show_in_gui = message_data
                self.logger.log(message, level, show_in_gui)
            else:
                # For backward compatibility
                message, level = message_data
                self.logger.log(message, level)
        
        # Check progress queue
        while not self.progress_queue.empty():
            progress = self.progress_queue.get()
            self.progress_var.set(progress)
        
        # Schedule next check
        self.root.after(100, self.check_queues)
    
    def setup_ui(self) -> None:
        """Set up the user interface."""
        # File Selection Frame
        file_frame = ttk.LabelFrame(self.root, text="File Selection", padding="10")
        file_frame.pack(fill="x", padx=10, pady=5)
        
        # Specification Folder Selection
        ttk.Label(file_frame, text="Specification Folder:").grid(row=0, column=0, sticky="w", pady=2)
        spec_entry = ttk.Combobox(file_frame, textvariable=self.spec_folder, width=50)
        spec_entry.grid(row=0, column=1, padx=5)
        spec_entry['values'] = self.config_manager.config.get("recent_spec_folders", [])
        ttk.Button(file_frame, text="Browse", command=self.select_spec_folder).grid(row=0, column=2)
        
        # TOC File Selection
        ttk.Label(file_frame, text="Table of Contents File:").grid(row=1, column=0, sticky="w", pady=2)
        toc_entry = ttk.Combobox(file_frame, textvariable=self.toc_file, width=50)
        toc_entry.grid(row=1, column=1, padx=5)
        toc_entry['values'] = self.config_manager.config.get("recent_toc_files", [])
        ttk.Button(file_frame, text="Browse", command=self.select_toc_file).grid(row=1, column=2)
        
        # Drawing File Selection
        ttk.Label(file_frame, text="Drawings PDF File:").grid(row=2, column=0, sticky="w", pady=2)
        drawing_entry = ttk.Combobox(file_frame, textvariable=self.drawing_file, width=50)
        drawing_entry.grid(row=2, column=1, padx=5)
        drawing_entry['values'] = self.config_manager.config.get("recent_drawing_files", [])
        ttk.Button(file_frame, text="Browse", command=self.select_drawing_file).grid(row=2, column=2)
        
        # Progress Frame
        progress_frame = ttk.LabelFrame(self.root, text="Progress", padding="10")
        progress_frame.pack(fill="both", expand=True, padx=10, pady=5)
        
        # Progress Bar
        self.progress_var = tk.DoubleVar()
        self.progress_bar = ttk.Progressbar(progress_frame, variable=self.progress_var, maximum=100)
        self.progress_bar.pack(fill="x", pady=5)
        
        # Status Text Area
        self.status_text = scrolledtext.ScrolledText(progress_frame, height=15)
        self.status_text.pack(fill="both", expand=True, pady=5)
        
        # Initialize logger
        self.logger = Logger(self.status_text)
        
        # Control Buttons
        button_frame = ttk.Frame(self.root)
        button_frame.pack(fill="x", padx=10, pady=5)
        
        ttk.Button(button_frame, text="Update TOC", command=self.run_update).pack(side="right", padx=5)
        ttk.Button(button_frame, text="Exit", command=self.root.quit).pack(side="right")
    
    def select_spec_folder(self) -> None:
        """Handle specification folder selection."""
        folder = filedialog.askdirectory(title="Select the folder containing specification files")
        if folder:
            normalized_path = os.path.normpath(folder)
            self.spec_folder.set(normalized_path)
            self.config_manager.add_recent_item("recent_spec_folders", normalized_path)
    
    def select_toc_file(self) -> None:
        """Handle TOC file selection."""
        file = filedialog.askopenfilename(
            title="Select the Table of Contents Word file",
            filetypes=[("Word Files", "*.docx")]
        )
        if file:
            normalized_path = os.path.normpath(file)
            self.toc_file.set(normalized_path)
            self.config_manager.add_recent_item("recent_toc_files", normalized_path)
    
    def select_drawing_file(self) -> None:
        """Handle drawing file selection."""
        file = filedialog.askopenfilename(
            title="Select the Drawing PDF file",
            filetypes=[("PDF Files", "*.pdf")]
        )
        if file:
            normalized_path = os.path.normpath(file)
            self.drawing_file.set(normalized_path)
            self.config_manager.add_recent_item("recent_drawing_files", normalized_path)
    
    def run_update(self) -> None:
        """Run the TOC update process."""
        # Clear status text
        self.logger.clear()
        self.progress_var.set(0)
        
        # Validate inputs
        if not self.spec_folder.get():
            self.logger.log("Please select a specification folder.", "ERROR")
            return
        if not self.toc_file.get():
            self.logger.log("Please select a Table of Contents file.", "ERROR")
            return
        
        # Check if TOC file exists
        if not Path(self.toc_file.get()).exists():
            self.logger.log("The selected Table of Contents file does not exist.", "ERROR")
            return
        
        # Check if drawing file exists (if specified)
        if self.drawing_file.get() and not Path(self.drawing_file.get()).exists():
            self.logger.log("The selected Drawing PDF file does not exist.", "ERROR")
            return
        
        # Check if TOC file is open in Word
        is_toc_open, _ = WordProcessor.is_file_open_in_word(self.toc_file.get())
        if is_toc_open:
            response = messagebox.askyesno(
                "File Open",
                "The Table of Contents file is currently open in Word. Would you like to close it and continue?",
                parent=self.root
            )
            if response:
                if not WordProcessor.close_word_file(self.toc_file.get()):
                    self.logger.log("Could not close the Table of Contents file. Please close it manually.", "ERROR")
                    return
            else:
                self.logger.log("Operation cancelled. Please close the Table of Contents file and try again.", "ERROR")
                return
        
        # Check if TOC file is open by another process
        if Path(self.toc_file.get()).exists() and PDFProcessor.is_file_open(self.toc_file.get()):
            self.logger.log("The Table of Contents file is open in another application. Please close it and try again.", "ERROR")
            messagebox.showwarning(
                "File Open",
                "The Table of Contents file is open in another application. Please close it and try again.",
                parent=self.root
            )
            return
        
        # Check if drawing file is open (if specified)
        if self.drawing_file.get() and Path(self.drawing_file.get()).exists():
            if PDFProcessor.is_file_open(self.drawing_file.get()):
                self.logger.log("The Drawing PDF file is open. Please close it and try again.", "ERROR")
                messagebox.showwarning(
                    "File Open",
                    "The Drawing PDF file is open. Please close it and try again.",
                    parent=self.root
                )
                return
                
        # Check if any specification files are open
        spec_files = [os.path.join(self.spec_folder.get(), f) for f in os.listdir(self.spec_folder.get()) 
                     if f.endswith(".docx")]
        
        open_spec_files = []
        for spec_file in spec_files:
            if PDFProcessor.is_file_open(spec_file):
                open_spec_files.append(Path(spec_file).name)
        
        if open_spec_files:
            if len(open_spec_files) > 3:
                file_list = ", ".join(open_spec_files[:3]) + f" and {len(open_spec_files) - 3} more"
            else:
                file_list = ", ".join(open_spec_files)
                
            self.logger.log(f"The following specification files are open: {file_list}. Please close them and try again.", "ERROR")
            messagebox.showwarning(
                "Files Open",
                f"The following specification files are open:\n\n{file_list}\n\nPlease close them and try again.",
                parent=self.root
            )
            return
        
        try:
            # Create and start worker thread
            self.logger.log("Starting TOC update process...", "INFO")
            
            # Create worker
            worker = TOCUpdaterWorker(
                self.spec_folder.get(),
                self.toc_file.get(),
                self.drawing_file.get(),
                self.message_queue,
                self.progress_queue
            )
            
            # Create and start thread
            self.worker_thread = Thread(target=worker.run)
            self.worker_thread.daemon = True
            self.worker_thread.start()
            
            # Schedule completion check
            self.root.after(100, self.check_worker_completion)
            
        except Exception as e:
            self.logger.log(f"Error starting update process: {str(e)}", "ERROR")
    
    def check_worker_completion(self) -> None:
        """Check if worker thread has completed."""
        if self.worker_thread and not self.worker_thread.is_alive():
            # Thread completed
            
            # Process any remaining messages in the queue
            self.check_queues()
            
            # Add a small delay to ensure all messages are processed and displayed
            def check_for_success():
                # Check if there was a success message in the log
                success_logged = False
                try:
                    # Convert the line number to an integer
                    end_line = int(self.status_text.index(tk.END).split('.')[0])
                    for i in range(end_line):
                        line = self.status_text.get(f"{i}.0", f"{i}.end")
                        if "TOC updated successfully" in line:
                            success_logged = True
                            break
                except (ValueError, TypeError):
                    # If there's an error converting to int, assume success wasn't logged
                    success_logged = False
                
                # Always consider it a success if progress reached 100%
                if success_logged or self.progress_var.get() == 100:
                    # Open the TOC file
                    self.logger.log("Opening Table of Contents file...", "INFO")
                    success = WordProcessor.open_file(self.toc_file.get())
                    if not success:
                        self.logger.log("Could not automatically open the Table of Contents file. Please open it manually.", "WARNING")
                        # Show a message box to inform the user
                        messagebox.showinfo(
                            "Process Complete",
                            "Table of Contents updated successfully!\nPlease open the file manually.",
                            parent=self.root
                        )
                    else:
                        # Show a message box to inform the user
                        messagebox.showinfo(
                            "Process Complete",
                            "Table of Contents updated successfully!",
                            parent=self.root
                        )
                else:
                    # Only show warning if progress didn't reach 100%
                    if self.progress_var.get() < 100:
                        self.logger.log("Process completed but with errors. Check the log for details.", "WARNING")
                
                self.worker_thread = None
            
            # Schedule the success check after a short delay to ensure all messages are processed
            self.root.after(200, check_for_success)
        elif self.worker_thread:
            # Still running, check again later
            self.root.after(100, self.check_worker_completion)


if __name__ == "__main__":
    app = TOCUpdater()
