#!/usr/bin/env python3
"""
PowerPoint Slide Splitter - GUI Version
A graphical interface for splitting PowerPoint presentations into individual slides.
"""

import tkinter as tk
from tkinter import ttk, filedialog, messagebox
from tkinterdnd2 import DND_FILES, TkinterDnD
from pathlib import Path
import threading
from main import split_pptx
from pptx import Presentation

APP_NAME = "PowerPoint Splitter"


class PPTSplitterGUI:
    def __init__(self, root):
        self.root = root
        self.root.title(APP_NAME)
        self.root.geometry("625x670")
        self.root.resizable(True, True)
        
        # Configure root window grid weights for resizing
        self.root.columnconfigure(0, weight=1)
        self.root.rowconfigure(0, weight=1)
        
        # Variables
        self.file_path = tk.StringVar()
        self.start_slide = tk.StringVar(value="1")
        self.end_slide = tk.StringVar()
        self.output_name = tk.StringVar(value="slide")
        self.total_slides = 0
        
        self.create_widgets()
        
    def create_widgets(self):
        # Main frame
        main_frame = ttk.Frame(self.root, padding="20")
        main_frame.grid(row=0, column=0, sticky="NSEW")

        main_frame.columnconfigure(0, weight=1)
        main_frame.columnconfigure(1, weight=1)
        main_frame.columnconfigure(2, weight=1)
        main_frame.rowconfigure(1, weight=1)  # Allow file_frame to expand vertically
        
        # Title
        title_label = ttk.Label(main_frame, text=APP_NAME, 
                                font=("Segoe UI", 16, "bold"))
        title_label.grid(row=0, column=0, columnspan=3, pady=(0, 20))
        
        # File selection area
        file_frame = ttk.LabelFrame(main_frame, text="Select PowerPoint File", padding="10")
        file_frame.grid(row=1, column=0, columnspan=3, sticky="NSEW", pady=(0, 20))
        file_frame.columnconfigure(0, weight=1)
        file_frame.rowconfigure(0, weight=1)  # Allow drop area to expand vertically
        
        # Drag and drop area
        self.drop_label = tk.Label(file_frame, text="Drag & Drop PPTX file here\nor click Browse",
                                   bg="#f0f0f0", relief=tk.RIDGE, 
                                   font=("Segoe UI", 10))
        self.drop_label.grid(row=0, column=0, columnspan=3, padx=5, pady=5, sticky="NSEW")
        
        # Enable drag and drop
        self.drop_label.drop_target_register(DND_FILES)
        self.drop_label.dnd_bind('<<Drop>>', self.drop_file)
        
        # Browse button
        browse_btn = ttk.Button(file_frame, text="Browse...", command=self.browse_file)
        browse_btn.grid(row=1, column=0, columnspan=3, padx=30, pady=(10, 0))
        
        # Selected file label
        self.file_label = ttk.Label(file_frame, textvariable=self.file_path, 
                                    foreground="blue", wraplength=550)
        self.file_label.grid(row=2, column=0, columnspan=3, pady=(5, 0), sticky="WE")
        
        # Slides info
        self.slides_info = ttk.Label(file_frame, text="", foreground="green")
        self.slides_info.grid(row=3, column=0, columnspan=3, pady=(5, 0), sticky="WE")
        
        # Settings frame
        settings_frame = ttk.LabelFrame(main_frame, text="Settings", padding="10")
        settings_frame.grid(row=2, column=0, columnspan=3, sticky="WE", pady=(0, 20))
        settings_frame.columnconfigure(1, weight=1)
        
        # Start slide
        ttk.Label(settings_frame, text="Start Slide:").grid(row=0, column=0, sticky=tk.W, pady=5)
        start_entry = ttk.Entry(settings_frame, textvariable=self.start_slide, width=10)
        start_entry.grid(row=0, column=1, sticky=tk.W, padx=(10, 0))
        
        # End slide
        ttk.Label(settings_frame, text="End Slide:").grid(row=1, column=0, sticky=tk.W, pady=5)
        end_entry = ttk.Entry(settings_frame, textvariable=self.end_slide, width=10)
        end_entry.grid(row=1, column=1, sticky=tk.W, padx=(10, 0))
        
        # Output filename
        ttk.Label(settings_frame, text="Output Name:").grid(row=2, column=0, sticky=tk.W, pady=5)
        output_entry = ttk.Entry(settings_frame, textvariable=self.output_name, width=30)
        output_entry.grid(row=2, column=1, sticky="WE", padx=(10, 0))
        
        # Info label
        info_label = ttk.Label(settings_frame, 
                              text="Files will be saved in 'output' folder next to the original file",
                              foreground="gray", font=("Segoe UI", 8))
        info_label.grid(row=3, column=0, columnspan=2, pady=(10, 0), sticky="WE")
        
        # Progress bar
        self.progress = ttk.Progressbar(main_frame, mode='indeterminate')
        self.progress.grid(row=3, column=0, columnspan=3, sticky="WE", pady=(0, 10))
        
        # Status label
        self.status_label = ttk.Label(main_frame, text="Ready", foreground="gray")
        self.status_label.grid(row=4, column=0, columnspan=3, pady=(0, 10))
        
        # Split button
        self.split_btn = ttk.Button(main_frame, text="🚀 SPLIT SLIDES", 
                                    command=self.split_slides, state=tk.DISABLED,
                                    width=30)
        self.split_btn.grid(row=5, column=0, columnspan=3, pady=(20, 20), ipady=12)
        
        # Configure button style
        style = ttk.Style()
        style.configure("TButton", font=("Segoe UI", 12, "bold"))


        
    def drop_file(self, event):
        """Handle file drop event"""
        file_path = event.data
        # Remove curly braces if present
        file_path = file_path.strip('{}')
        self.load_file(file_path)
        
    def browse_file(self):
        """Open file browser dialog"""
        file_path = filedialog.askopenfilename(
            title="Select PowerPoint File",
            filetypes=[("PowerPoint Files", "*.pptx"), ("All Files", "*.*")]
        )
        if file_path:
            self.load_file(file_path)
    
    def load_file(self, file_path):
        """Load and validate the PowerPoint file"""
        try:
            # Load presentation to get slide count
            prs = Presentation(file_path)
            self.total_slides = len(prs.slides)
            
            # Update UI
            self.file_path.set(file_path)
            self.slides_info.config(text=f"Total slides: {self.total_slides}")
            self.end_slide.set(str(self.total_slides))
            self.split_btn.config(state=tk.NORMAL)
            self.status_label.config(text="File loaded successfully", foreground="green")
            
            # Update drop label
            self.drop_label.config(bg="#e8f5e9", text="✓ File loaded")
            
        except Exception as e:
            messagebox.showerror("Error", f"Failed to load PowerPoint file:\n{str(e)}")
            self.status_label.config(text="Error loading file", foreground="red")
    
    def validate_inputs(self):
        """Validate user inputs"""
        if not self.file_path.get():
            messagebox.showerror("Error", "Please select a PowerPoint file")
            return False
        
        try:
            start = int(self.start_slide.get())
            end = int(self.end_slide.get())
        except ValueError:
            messagebox.showerror("Error", "Start and End slides must be numbers")
            return False
        
        if start < 1 or start > self.total_slides:
            messagebox.showerror("Error", f"Start slide must be between 1 and {self.total_slides}")
            return False
        
        if end < 1 or end > self.total_slides:
            messagebox.showerror("Error", f"End slide must be between 1 and {self.total_slides}")
            return False
        
        if start > end:
            messagebox.showerror("Error", "Start slide must be less than or equal to End slide")
            return False
        
        if not self.output_name.get().strip():
            messagebox.showerror("Error", "Please enter an output name")
            return False
        
        return True
    
    def split_slides(self):
        """Execute the slide splitting process"""
        if not self.validate_inputs():
            return
        
        # Disable button and show progress
        self.split_btn.config(state=tk.DISABLED)
        self.progress.start(10)
        self.status_label.config(text="Splitting slides...", foreground="blue")
        
        # Run in separate thread to keep UI responsive
        thread = threading.Thread(target=self.run_split)
        thread.start()
    
    def run_split(self):
        """Run the splitting process in a separate thread"""
        try:
            split_pptx(
                self.file_path.get(),
                int(self.start_slide.get()),
                int(self.end_slide.get()),
                self.output_name.get()
            )
            
            # Update UI on success
            self.root.after(0, self.split_success)
            
        except Exception as e:
            # Update UI on error
            self.root.after(0, lambda: self.split_error(str(e)))
    
    def split_success(self):
        """Handle successful split"""
        self.progress.stop()
        self.split_btn.config(state=tk.NORMAL)
        self.status_label.config(text="Slides split successfully!", foreground="green")
        
        num_files = int(self.end_slide.get()) - int(self.start_slide.get()) + 1
        output_dir = Path(self.file_path.get()).parent / "output"
        
        messagebox.showinfo("Success", 
                          f"Successfully created {num_files} file(s)!\n\n"
                          f"Location: {output_dir}")
    
    def split_error(self, error_message):
        """Handle split error"""
        self.progress.stop()
        self.split_btn.config(state=tk.NORMAL)
        self.status_label.config(text="Error occurred", foreground="red")
        messagebox.showerror("Error", f"An error occurred:\n{error_message}")


def main():
    """Main entry point for the GUI application"""
    root = TkinterDnD.Tk()
    app = PPTSplitterGUI(root)
    root.mainloop()


if __name__ == "__main__":
    main()
