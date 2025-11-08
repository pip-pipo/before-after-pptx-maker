import tkinter as tk
from tkinter import ttk, filedialog, messagebox
from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.enum.text import PP_ALIGN
import os

class BeforeAfterApp:
    # Set the fixed path for the master file
    # NOTE: In the Canvas environment, files are in the same directory as the script.
    MASTER_PPTX_PATH = "PPT MASTER FILE - Copy.pptx"

    def __init__(self, master):
        self.master = master
        master.title("Before & After PPTX Maker")
        master.geometry("550x450") # Increased size for new input field
        
        # Style
        self.style = ttk.Style()
        self.style.configure('TButton', font=('Helvetica', 12))
        self.style.configure('TLabel', font=('Helvetica', 11))
        self.style.configure('Header.TLabel', font=('Helvetica', 14, 'bold'))

        # State Variables
        self.image_paths = []
        self.br_number_var = tk.StringVar(value="123") # Default value for the BR number

        # --- Main UI ---
        main_frame = ttk.Frame(master, padding="20")
        main_frame.pack(fill="both", expand=True)

        # 1. Header
        ttk.Label(main_frame, text="Before & After Slide Generator", style='Header.TLabel').pack(pady=10)
        
        # 2. BR Number Input (NEW)
        br_frame = ttk.Frame(main_frame)
        br_frame.pack(pady=10, fill="x")
        ttk.Label(br_frame, text="Enter BR- Number (e.g., 123):", style='TLabel').pack(side="left", padx=5)
        ttk.Entry(br_frame, textvariable=self.br_number_var, width=15, font=('Helvetica', 11)).pack(side="left", padx=5)
        ttk.Label(br_frame, text=f"Using Master: {self.MASTER_PPTX_PATH}", style='TLabel', foreground="blue").pack(side="right", padx=5)


        # 3. Instructions
        instructions = "1. Select all your 'Before' images.\n2. A slide is created for each image, added after the master slides.\n3. Click 'Generate' to save your PPTX."
        ttk.Label(main_frame, text=instructions, justify=tk.LEFT, style='TLabel').pack(pady=10)

        # 4. Select Button
        self.select_button = ttk.Button(main_frame, text="Select 'Before' Images", command=self.select_images)
        self.select_button.pack(pady=15, fill="x", ipady=10)

        # 5. Image Count Label
        self.image_count_label = ttk.Label(main_frame, text="0 images selected", style='TLabel', foreground="gray")
        self.image_count_label.pack()

        # 6. Generate Button
        self.generate_button = ttk.Button(main_frame, text="Generate & Download PPTX", command=self.generate_pptx, state=tk.DISABLED)
        self.generate_button.pack(pady=20, fill="x", ipady=10)

        # 7. Status Bar
        self.status_var = tk.StringVar(value="Ready")
        ttk.Label(master, textvariable=self.status_var, relief=tk.SUNKEN, padding="5").pack(side=tk.BOTTOM, fill="x")

    def select_images(self):
        """Opens a file dialog to select multiple images."""
        file_types = [("Image Files", "*.png *.jpg *.jpeg *.bmp *.gif"), ("All Files", "*.*")]
        paths = filedialog.askopenfilenames(title="Select 'Before' images", filetypes=file_types)
        
        if paths:
            self.image_paths = list(paths)
            self.image_count_label.config(text=f"{len(self.image_paths)} images selected", foreground="green")
            self.generate_button.config(state=tk.NORMAL)
            self.status_var.set(f"Selected {len(self.image_paths)} images.")
        else:
            self.image_paths = []
            self.image_count_label.config(text="0 images selected", foreground="gray")
            self.generate_button.config(state=tk.DISABLED)
            self.status_var.set("Ready")

    def add_text_box(self, slide, text, left, top, width, height):
        """Helper function to add a formatted title box to a slide."""
        txBox = slide.shapes.add_textbox(left, top, width, height)
        tf = txBox.text_frame
        tf.clear()  # Not all layouts come empty
        
        p = tf.paragraphs[0]
        p.text = text
        p.font.name = 'Calibri'
        p.font.size = Pt(24)
        p.font.bold = True
        p.alignment = PP_ALIGN.LEFT

    def generate_pptx(self):
        """Generates the PowerPoint presentation using the master file and selected images."""
        if not self.image_paths:
            messagebox.showerror("Error", "No images selected. Please select your 'Before' images first.")
            return
        
        br_number = self.br_number_var.get().strip()
        if not br_number:
            messagebox.showerror("Error", "Please enter a valid BR- Number.")
            return

        # Check if the master file exists
        if not os.path.exists(self.MASTER_PPTX_PATH):
            messagebox.showerror("Error", f"Master file not found. Ensure '{self.MASTER_PPTX_PATH}' is in the same directory.")
            return

        # Get save location
        save_path = filedialog.asksaveasfilename(
            defaultextension=".pptx",
            filetypes=[("PowerPoint Presentation", "*.pptx")],
            title="Save Final Presentation As"
        )
        
        if not save_path:
            self.status_var.set("Save operation canceled.")
            return

        self.status_var.set("Generating PPTX... Please wait.")
        self.master.update_idletasks() # Force GUI update

        try:
            # 1. Load the existing master presentation
            prs = Presentation(self.MASTER_PPTX_PATH)
            
            # 2. Update the first slide's title with the BR Number
            self.status_var.set("Updating master slide title...")
            first_slide = prs.slides[0]
            try:
                # Assuming the first slide has a title placeholder
                title_shape = first_slide.shapes.title
                
                # Check the current text (e.g., 'Audit Remarks SNB(BR-  )')
                original_text = title_shape.text
                
                # Simple replacement logic: find 'BR-  ' and insert the number
                # We need to handle both the placeholder 'BR-  ' and the possibility of 'BR-XXX'
                
                # A robust way is to replace the text of the entire placeholder.
                # However, to preserve existing formatting, we use string replacement.
                new_title = original_text.replace("(BR-  )", f"(BR-{br_number})").replace("(BR-XXX)", f"(BR-{br_number})")
                
                # Fallback if no specific placeholder is found, just use the new title
                if original_text == new_title:
                     title_shape.text = f"Audit Remarks SNB(BR-{br_number})"
                else:
                    title_shape.text = new_title

            except AttributeError:
                # Handle cases where the first slide doesn't have a title placeholder
                print("Warning: First slide does not have a title placeholder. Skipping title update.")
                
            # --- Slide Creation and Positioning (Copied from previous version) ---

            # Ensure slide size and layout are compatible for new slides
            slide_width = prs.slide_width
            slide_height = prs.slide_height
            
            # Use the blank layout (index 6 is generally blank) or the first layout available
            try:
                blank_slide_layout = prs.slide_layouts[6]
            except IndexError:
                blank_slide_layout = prs.slide_layouts[0] 


            # Define Slide Layout Positions
            top_margin = Inches(0.25)
            side_margin = Inches(0.5)
            bottom_margin = Inches(0.5)
            gap = Inches(0.5) 
            label_height = Inches(0.5)
            
            image_top = top_margin + label_height
            image_width = (slide_width - (2 * side_margin) - gap) / 2
            image_height = slide_height - image_top - bottom_margin
            
            before_label_left = side_margin
            before_image_left = side_margin
            after_label_left = side_margin + image_width + gap

            # --- Create new slides for each image ---
            for i, img_path in enumerate(self.image_paths):
                self.status_var.set(f"Adding slide {i+1} of {len(self.image_paths)}...")
                self.master.update_idletasks()
                
                slide = prs.slides.add_slide(blank_slide_layout)
                
                # Add "Before" label
                self.add_text_box(slide, "Before", before_label_left, top_margin, image_width, label_height)
                
                # Add "After" label
                self.add_text_box(slide, "After", after_label_left, top_margin, image_width, label_height)
                
                # Add the "Before" image
                try:
                    slide.shapes.add_picture(
                        img_path, 
                        before_image_left, 
                        image_top, 
                        width=image_width, 
                        height=image_height
                    )
                except Exception as e:
                    # If image is corrupt or invalid
                    self.add_text_box(slide, f"Error loading image:\n{os.path.basename(img_path)}", 
                                      before_image_left, image_top, image_width, image_height)
                    print(f"Error adding image {img_path}: {e}")

            # 3. Save the final presentation
            prs.save(save_path)
            
            self.status_var.set("Done! PPTX saved successfully.")
            messagebox.showinfo("Success", f"Presentation saved successfully to:\n{save_path}")

        except Exception as e:
            self.status_var.set(f"Error: {e}")
            messagebox.showerror("Error", f"An unexpected error occurred:\n{e}")

# --- Run the application ---
if __name__ == "__main__":
    root = tk.Tk()
    app = BeforeAfterApp(root)
    root.mainloop()