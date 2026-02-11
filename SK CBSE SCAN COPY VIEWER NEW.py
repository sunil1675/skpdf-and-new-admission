import tkinter as tk
from tkinter import filedialog, Listbox, Canvas, PhotoImage
from PIL import Image, ImageTk
import fitz  # PyMuPDF
from tkinter.ttk import *
import os



class PDFViewerApp:
    def __init__(self, root):
        self.root = root
        self.root.title("St Anthony PDF Viewer")
        self.root.geometry("1400x800+0+1")  # fixed window size

        style = Style()
        style=Style()
        style.theme_use('classic')
        style.configure("Vertical.TScrollbar", background="green", bordercolor="red", arrowcolor="white")


        # --- Top Frame with Title and Logo ---
        self.logo = PhotoImage(file="logo.png")  # Replace with your logo image path
        logo_label = tk.Label(root, image=self.logo,bg='green')
        logo_label.place(x=10, y=10)

        title_label = tk.Label(root, text="St Anthony's \nSr.Sec. School,\n Udaipur ", font=("Arial", 18, "bold"),fg='red')
        title_label.place(x=100, y=10)

        browse_btn = tk.Button(root, text="Browse PDF", font=("Arial", 12, "bold"), command=self.open_pdf)
        browse_btn.place(x=10, y=110, width=120, height=30)

        folder_btn = tk.Button(root, text="Select Folder", font=("Arial", 12, "bold"), command=self.open_folder)
        folder_btn.place(x=150, y=110, width=120, height=30)

        # --- Left Listbox ---
        self.file_listbox = Listbox(root, width=40, height=30)
        self.file_listbox.place(x=10, y=150, width=300, height=450)
        self.file_listbox.bind("<<ListboxSelect>>", self.load_selected_pdf)

        remove_btn = tk.Button(root, text="Remove Selected", font=("Arial", 12, "bold"), command=self.remove_selected)
        remove_btn.place(x=10, y=610, width=160, height=30)

        # --- Scrollable Canvas on Right ---
        self.canvas_width = 900   #900
        self.canvas_height = 520   # 750

        self.scroll_x = tk.Scrollbar(root, orient="horizontal")
        self.scroll_y = tk.Scrollbar(root, orient="vertical")

        self.canvas = Canvas(
            root,
            bg="white",
            width=self.canvas_width,
            height=self.canvas_height,
            xscrollcommand=self.scroll_x.set,
            yscrollcommand=self.scroll_y.set
        )
        self.canvas.place(x=350, y=80)

        self.scroll_x.place(x=420, y=600, width=self.canvas_width-50, height=20)
        self.scroll_y.place(x=1250, y=70, width=20, height=self.canvas_height)
    
        self.scroll_x.config(command=self.canvas.xview)
        self.scroll_y.config(command=self.canvas.yview)
        
        #self.canvas.bind("<MouseWheel>", self.OnMouseWheel)
        self.canvas.bind_all("<MouseWheel>", self._on_mousewheel)
    

        # --- Bottom Navigation and Zoom Buttons ---
        prev_btn = tk.Button(root, text="Prev", font=("Arial", 12, "bold"), command=self.prev_page)
        prev_btn.place(x=350, y=630, width=80, height=30)

        next_btn = tk.Button(root, text="Next", font=("Arial", 12, "bold"), command=self.next_page)
        next_btn.place(x=450, y=630, width=80, height=30)

        zoom_in_btn = tk.Button(root, text="+", font=("Arial", 12, "bold"), command=self.zoom_in)
        zoom_in_btn.place(x=850, y=630, width=40, height=30)

        zoom_out_btn = tk.Button(root, text="-", font=("Arial", 12, "bold"), command=self.zoom_out)
        zoom_out_btn.place(x=900, y=630, width=40, height=30)

        # --- Status Bar ---
        self.status_var = tk.StringVar()
        status_bar = tk.Label(root, textvariable=self.status_var, bd=1, relief=tk.SUNKEN, anchor="w", font=("Arial", 12, "bold"),bg='peach puff')
        status_bar.place(x=350, y=30, width=890, height=30)

        # --- PDF Handling ---
        self.pdf_docs = {}
        self.current_doc = None
        self.current_file = None
        self.current_page = 0
        self.page_image = None
        self.zoom_factor = 1.0
        
    def _on_mousewheel(self,event):
        self.canvas.yview_scroll(int(-1*(event.delta/120)), "units")
        
        return "break"

    def open_pdf(self):
        file_path = filedialog.askopenfilename(filetypes=[("PDF Files", "*.pdf")])
        if file_path:
            self.add_pdf(file_path)

    def open_folder(self):
        folder_path = filedialog.askdirectory()
        if folder_path:
            for file_name in os.listdir(folder_path):
                if file_name.lower().endswith(".pdf"):
                    file_path = os.path.join(folder_path, file_name)
                    self.add_pdf(file_path)

    def add_pdf(self, file_path):
        if file_path not in self.pdf_docs:
            doc = fitz.open(file_path)
            self.pdf_docs[file_path] = doc
            self.file_listbox.insert(tk.END, file_path)
        self.file_listbox.selection_clear(0, tk.END)
        self.file_listbox.selection_set(tk.END)
        self.load_pdf(file_path)

    def remove_selected(self):
        selection = self.file_listbox.curselection()
        if selection:
            file_path = self.file_listbox.get(selection[0])
            self.file_listbox.delete(selection[0])
            if file_path in self.pdf_docs:
                del self.pdf_docs[file_path]
            if self.current_file == file_path:
                self.current_doc = None
                self.current_file = None
                self.canvas.delete("all")
                self.status_var.set("")

    def load_selected_pdf(self, event):
        selection = self.file_listbox.curselection()
        if selection:
            file_path = self.file_listbox.get(selection[0])
            self.load_pdf(file_path)

    def load_pdf(self, file_path):
        self.current_doc = self.pdf_docs[file_path]
        self.current_file = file_path
        self.current_page = 0
        self.zoom_factor = 1.0
        self.show_page()

    def show_page(self):
        if self.current_doc:
            page = self.current_doc.load_page(self.current_page)
            mat = fitz.Matrix(self.zoom_factor, self.zoom_factor)
            pix = page.get_pixmap(matrix=mat)
            img = Image.frombytes("RGB", [pix.width, pix.height], pix.samples)

            self.page_image = ImageTk.PhotoImage(img)
            self.canvas.delete("all")
            self.canvas.create_image(0, 0, anchor="nw", image=self.page_image)

            # Update scroll region
            self.canvas.config(scrollregion=(0, 0, pix.width, pix.height))

            total_pages = len(self.current_doc)
            self.status_var.set(f"File: {os.path.basename(self.current_file)} --\t\t Page {self.current_page+1}/{total_pages}")

    def prev_page(self):
        if self.current_doc and self.current_page > 0:
            self.current_page -= 1
            self.show_page()

    def next_page(self):
        if self.current_doc and self.current_page < len(self.current_doc) - 1:
            self.current_page += 1
            self.show_page()

    def zoom_in(self):
        if self.current_doc:
            self.zoom_factor += 0.2
            self.show_page()

    def zoom_out(self):
        if self.current_doc and self.zoom_factor > 0.4:
            self.zoom_factor -= 0.2
            self.show_page()

if __name__ == "__main__":
    root = tk.Tk()
    app = PDFViewerApp(root)
    root.mainloop()
