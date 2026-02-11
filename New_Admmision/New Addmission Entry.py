import tkinter as tk
from tkinter import ttk, filedialog, messagebox
from tkcalendar import DateEntry
from PIL import Image, ImageTk
import pandas as pd
import os
import shutil
import webbrowser
from fpdf import FPDF

class StudentDatabaseApp:
    def __init__(self, root):
        self.root = root
        self.root.title("Student Records Management System")
        
        # --- CENTER WINDOW LOGIC ---
        window_width = 1000
        window_height = 650
        
        # Get screen dimensions
        screen_width = self.root.winfo_screenwidth()
        screen_height = self.root.winfo_screenheight()
        
        # Find the center point
        center_x = int(screen_width/2 - window_width/2)
        center_y = int(screen_height/2 - window_height/2)
        
        # Set geometry with offsets: widthxheight+x_offset+y_offset
        self.root.geometry(f'{window_width}x{window_height}+{center_x}+{center_y}')
        
        # Rest of your setup...
        self.excel_file = "NEW ADMISSION 2026-27.xlsx"
        self.base_img_dir = "IMAGES"
        self.report_dir = "REPORTS"
        
        if not os.path.exists(self.base_img_dir): os.makedirs(self.base_img_dir)
        if not os.path.exists(self.report_dir): os.makedirs(self.report_dir)
        
        self.current_idx = -1
        self.load_data()
        
        self.lbl_font = ("Arial", 11, "bold")
        self.ent_font = ("Arial", 11)
        self.vars = {} 
        
        self.setup_ui()
        if not self.df.empty:
            self.load_record(0)

    def load_data(self):
        self.cols = ["SCHOLAR_NO", "NAME", "CLASS", "SEC", "SEX", "DOB", "CASTE", "ADDRESS", 
                "MOBILE_M", "MOBILE_F", "LAST_SCHOOL", "ANNUAL_INCOME", "FATHER_OCC", 
                "STUDENT_PEN", "APAAR_ID", "STUDENT_ADHAR", "FATHER_ADHAR", "MOTHER_ADHAR", "JAN_ADHAR",
                "STU_PHOTO_PATH", "STU_ADHAR_PATH", "FAT_ADHAR_PATH", "MOT_ADHAR_PATH", "JAN_ADHAR_PATH"]
        if os.path.exists(self.excel_file):
            self.df = pd.read_excel(self.excel_file)
            # Ensure all required columns exist
            for c in self.cols:
                if c not in self.df.columns: self.df[c] = ""
        else:
            self.df = pd.DataFrame(columns=self.cols)

    def setup_ui(self):
        # --- LEFT SIDE ---
        self.create_input("Scholar No", 20, 10, "scholar")
        self.create_input("Student Name", 20, 45, "name")
        
        tk.Label(self.root, text="Class", font=self.lbl_font).place(x=20, y=80)
        self.cb_class = ttk.Combobox(self.root, values=["IX", "X", "XI", "XII"], font=self.ent_font)
        self.cb_class.place(x=180, y=80, width=150)

        tk.Label(self.root, text="Sec", font=self.lbl_font).place(x=20, y=115)
        self.cb_sec = ttk.Combobox(self.root, values=["A", "B", "C", "D"], font=self.ent_font)
        self.cb_sec.place(x=180, y=115, width=150)

        tk.Label(self.root, text="Sex", font=self.lbl_font).place(x=20, y=150)
        self.cb_sex = ttk.Combobox(self.root, values=["MALE", "FEMALE"], font=self.ent_font)
        self.cb_sex.place(x=180, y=150, width=150)

        tk.Label(self.root, text="DOB", font=self.lbl_font).place(x=20, y=185)
        self.de_dob = DateEntry(self.root, font=self.ent_font, date_pattern='dd/mm/yyyy')
        self.de_dob.place(x=180, y=185, width=150)

        tk.Label(self.root, text="Caste", font=self.lbl_font).place(x=20, y=220)
        self.cb_caste = ttk.Combobox(self.root, values=["GEN", "OBC", "SC", "ST"], font=self.ent_font)
        self.cb_caste.place(x=180, y=220, width=150)

        self.create_input("Address", 20, 255, "addr")
        self.create_input("Mobile Mother", 20, 290, "mob_m")
        self.create_input("Mobile Father", 20, 325, "mob_f")
        tk.Button(self.root, text="WA", bg="#25D366", command=self.send_wa).place(x=350, y=325)
        self.create_input("Last School", 20, 360, "school")
        self.create_input("Annual Income", 20, 395, "income")

        # --- RIGHT SIDE ---
        self.create_input("Father Occup", 500, 10, "f_occ")
        self.create_input("Student PEN", 500, 45, "pen")
        self.create_input("APAAR ID", 500, 80, "apaar")
        self.create_input("Student Adhar", 500, 115, "s_adh")
        self.create_input("Father Adhar", 500, 150, "f_adh")
        self.create_input("Mother Adhar", 500, 185, "m_adh")
        self.create_input("Jan Adhar", 500, 220, "j_adh")

        img_fields = [("STU Photo", "p_stu"), ("STU Adhar", "p_sadh"), ("FAT Adhar", "p_fadh"), ("MOT Adhar", "p_madh"), ("JAN Adhar", "p_jadh")]
        y_img = 255
        for lbl, key in img_fields:
            self.create_input(lbl, 500, y_img, key, width=160, is_path=True)
            tk.Button(self.root, text="Browse", command=lambda k=key: self.browse_file(k)).place(x=830, y=y_img)
            y_img += 35

        self.canvas = tk.Canvas(self.root, width=140, height=160, bg="white", bd=2, relief="ridge")
        self.canvas.place(x=830, y=10)

        # --- SEARCH BAR ---
        tk.Label(self.root, text="SEARCH (Name/Adhar):", font=self.lbl_font, fg="blue").place(x=500, y=450)
        self.ent_search = tk.Entry(self.root, font=self.ent_font, width=25)
        self.ent_search.place(x=680, y=450)
        tk.Button(self.root, text="FIND", command=self.search_record, bg="yellow", width=8).place(x=890, y=448)

        # --- BUTTON BAR ---
        btn_frame = tk.Frame(self.root)
        btn_frame.place(x=10, y=580, width=980, height=40)
        
        btns = [
            ("FIRST", self.go_first), ("PREV", self.go_prev), ("NEXT", self.go_next), ("LAST", self.go_last),
            ("NEW", self.clear_all), ("SAVE", self.save_record), ("UPDATE", self.update_record), 
            ("DELETE", self.delete_record), ("PRINT", self.generate_pdf), ("CANCEL", self.clear_all)
        ]
        
        x_p = 0
        for txt, cmd in btns:
            color = "orange" if txt == "PRINT" else "SystemButtonFace"
            tk.Button(btn_frame, text=txt, command=cmd, width=9, font=("Arial", 9, "bold"), bg=color).place(x=x_p, y=0)
            x_p += 98

    def create_input(self, label, x, y, key, width=180, is_path=False):
        tk.Label(self.root, text=label, font=self.lbl_font).place(x=x, y=y)
        ent = tk.Entry(self.root, font=self.ent_font)
        ent.place(x=x+160, y=y, width=width)
        self.vars[key] = ent
        if is_path: ent.bind("<Button-1>", lambda e: self.preview_image(ent.get()))

    def search_record(self):
        query = self.ent_search.get().strip().lower()
        if not query: return
        
        # FIXED: Added .astype(str) to prevent AttributeError
        name_search = self.df['NAME'].astype(str).str.lower().str.contains(query, na=False)
        adhar_search = self.df['STUDENT_ADHAR'].astype(str).str.contains(query, na=False)
        
        results = self.df[name_search | adhar_search]
        
        if not results.empty:
            self.load_record(results.index[0])
        else:
            messagebox.showinfo("Not Found", "No student found with that Name or Aadhaar.")

    def browse_file(self, key):
        path = filedialog.askopenfilename()
        if path:
            self.vars[key].delete(0, tk.END)
            self.vars[key].insert(0, path)
            self.preview_image(path)

    def preview_image(self, path):
        if path and os.path.exists(path):
            try:
                img = Image.open(path).resize((140, 160), Image.Resampling.LANCZOS)
                self.img_tk = ImageTk.PhotoImage(img)
                self.canvas.create_image(0, 0, anchor="nw", image=self.img_tk)
            except: self.canvas.delete("all")
        else: self.canvas.delete("all")

    def process_images(self, scholar_no):
        student_folder = os.path.join(self.base_img_dir, str(scholar_no))
        if not os.path.exists(student_folder): os.makedirs(student_folder)
        new_paths = {}
        for key in ["p_stu", "p_sadh", "p_fadh", "p_madh", "p_jadh"]:
            old_path = self.vars[key].get()
            if old_path and os.path.exists(old_path) and student_folder not in old_path:
                ext = os.path.splitext(old_path)[1]
                dest = os.path.join(student_folder, f"{key}{ext}")
                shutil.copy(old_path, dest)
                new_paths[key] = os.path.abspath(dest)
            else: new_paths[key] = old_path
        return new_paths

    def get_data_list(self, img_paths):
        return [
            self.vars['scholar'].get(), self.vars['name'].get(), self.cb_class.get(),
            self.cb_sec.get(), self.cb_sex.get(), self.de_dob.get(), self.cb_caste.get(),
            self.vars['addr'].get(), self.vars['mob_m'].get(), self.vars['mob_f'].get(),
            self.vars['school'].get(), self.vars['income'].get(), self.vars['f_occ'].get(),
            self.vars['pen'].get(), self.vars['apaar'].get(), self.vars['s_adh'].get(),
            self.vars['f_adh'].get(), self.vars['m_adh'].get(), self.vars['j_adh'].get(),
            img_paths['p_stu'], img_paths['p_sadh'], img_paths['p_fadh'], img_paths['p_madh'], img_paths['p_jadh']
        ]

    def save_record(self):
        s_no = self.vars['scholar'].get()
        if not s_no: return messagebox.showerror("Error", "Scholar No Required")
        img_paths = self.process_images(s_no)
        new_row = self.get_data_list(img_paths)
        self.df.loc[len(self.df)] = new_row
        self.df.to_excel(self.excel_file, index=False)
        messagebox.showinfo("Success", "Record Saved")

    def update_record(self):
        if self.current_idx == -1: return
        s_no = self.vars['scholar'].get()
        img_paths = self.process_images(s_no)
        self.df.iloc[self.current_idx] = self.get_data_list(img_paths)
        self.df.to_excel(self.excel_file, index=False)
        messagebox.showinfo("Success", "Record Updated")

    def delete_record(self):
        if self.current_idx == -1: return
        if messagebox.askyesno("Confirm", "Delete record and its image folder?"):
            s_no = self.df.iloc[self.current_idx]['SCHOLAR_NO']
            folder = os.path.join(self.base_img_dir, str(s_no))
            if os.path.exists(folder): shutil.rmtree(folder)
            self.df = self.df.drop(self.df.index[self.current_idx]).reset_index(drop=True)
            self.df.to_excel(self.excel_file, index=False)
            self.clear_all()
            if not self.df.empty: self.load_record(0)

    def load_record(self, idx):
        if self.df.empty: return
        idx = max(0, min(idx, len(self.df)-1))
        self.current_idx = idx
        row = self.df.iloc[idx]
        
        # Mapping to form fields
        self.vars['scholar'].delete(0, tk.END); self.vars['scholar'].insert(0, str(row['SCHOLAR_NO']))
        self.vars['name'].delete(0, tk.END); self.vars['name'].insert(0, str(row['NAME']))
        self.cb_class.set(row['CLASS']); self.cb_sec.set(row['SEC'])
        self.cb_sex.set(row['SEX']); self.de_dob.set_date(row['DOB'])
        self.cb_caste.set(row['CASTE']); self.vars['addr'].delete(0, tk.END); self.vars['addr'].insert(0, str(row['ADDRESS']))
        self.vars['mob_m'].delete(0, tk.END); self.vars['mob_m'].insert(0, str(row['MOBILE_M']))
        self.vars['mob_f'].delete(0, tk.END); self.vars['mob_f'].insert(0, str(row['MOBILE_F']))
        self.vars['school'].delete(0, tk.END); self.vars['school'].insert(0, str(row['LAST_SCHOOL']))
        self.vars['income'].delete(0, tk.END); self.vars['income'].insert(0, str(row['ANNUAL_INCOME']))
        self.vars['f_occ'].delete(0, tk.END); self.vars['f_occ'].insert(0, str(row['FATHER_OCC']))
        self.vars['pen'].delete(0, tk.END); self.vars['pen'].insert(0, str(row['STUDENT_PEN']))
        self.vars['apaar'].delete(0, tk.END); self.vars['apaar'].insert(0, str(row['APAAR_ID']))
        self.vars['s_adh'].delete(0, tk.END); self.vars['s_adh'].insert(0, str(row['STUDENT_ADHAR']))
        self.vars['f_adh'].delete(0, tk.END); self.vars['f_adh'].insert(0, str(row['FATHER_ADHAR']))
        self.vars['m_adh'].delete(0, tk.END); self.vars['m_adh'].insert(0, str(row['MOTHER_ADHAR']))
        self.vars['j_adh'].delete(0, tk.END); self.vars['j_adh'].insert(0, str(row['JAN_ADHAR']))
        
        img_keys = [("p_stu", 'STU_PHOTO_PATH'), ("p_sadh", 'STU_ADHAR_PATH'), ("p_fadh", 'FAT_ADHAR_PATH'), ("p_madh", 'MOT_ADHAR_PATH'), ("p_jadh", 'JAN_ADHAR_PATH')]
        for k_var, k_col in img_keys:
            self.vars[k_var].delete(0, tk.END)
            self.vars[k_var].insert(0, str(row[k_col]) if pd.notna(row[k_col]) else "")

        self.preview_image(self.vars['p_stu'].get())

    def clear_all(self):
        for e in self.vars.values(): e.delete(0, tk.END)
        self.cb_class.set(''); self.cb_sec.set(''); self.cb_sex.set(''); self.cb_caste.set('')
        self.canvas.delete("all"); self.current_idx = -1

    def generate_pdf(self):
        s_no = self.vars['scholar'].get()
        if not s_no: 
            return messagebox.showwarning("Warning", "Please select or save a student record first!")
        
        pdf = FPDF()
        pdf.add_page()
        
        # --- PDF Header ---
        pdf.set_fill_color(230, 230, 230)
        pdf.set_font("Arial", 'B', 16)
        pdf.cell(0, 12, f"STUDENT PROFILE REPORT: {s_no}", ln=True, align='C', fill=True)
        pdf.ln(5)
        
        # --- Profile Photo ---
        photo_path = self.vars['p_stu'].get()
        if photo_path and os.path.exists(photo_path):
            # Placed at the top right
            pdf.image(photo_path, 160, 30, 35, 40)
        else:
            pdf.rect(160, 30, 35, 40)
            pdf.set_xy(160, 45)
            pdf.set_font("Arial", 'I', 8)
            pdf.cell(35, 10, "No Photo", align='C')

        # --- Data Mapping for 2-Column Layout ---
        # Format: (Label, Value)
        data_left = [
            ("Scholar No", s_no),
            ("Student Name", self.vars['name'].get()),
            ("Class & Section", f"{self.cb_class.get()} - {self.cb_sec.get()}"),
            ("Date of Birth", self.de_dob.get()),
            ("Gender", self.cb_sex.get()),
            ("Caste", self.cb_caste.get()),
            ("Mobile (Mother)", self.vars['mob_m'].get()),
            ("Mobile (Father)", self.vars['mob_f'].get()),
            ("Annual Income", self.vars['income'].get())
        ]

        data_right = [
            ("Father Occupation", self.vars['f_occ'].get()),
            ("Student PEN", self.vars['pen'].get()),
            ("APAAR ID", self.vars['apaar'].get()),
            ("Student Aadhaar", self.vars['s_adh'].get()),
            ("Father Aadhaar", self.vars['f_adh'].get()),
            ("Mother Aadhaar", self.vars['m_adh'].get()),
            ("Jan Aadhaar", self.vars['j_adh'].get()),
            ("Last School", self.vars['school'].get())
        ]

        # Reset Y to start details
        pdf.set_xy(10, 30)
        
        # --- Render Left Column ---
        pdf.set_font("Arial", 'B', 10)
        for label, val in data_left:
            pdf.set_text_color(100, 100, 100)
            pdf.cell(40, 8, f"{label}:", 0)
            pdf.set_text_color(0, 0, 0)
            pdf.set_font("Arial", '', 10)
            pdf.cell(90, 8, str(val), 0)
            pdf.ln()
            pdf.set_font("Arial", 'B', 10)

        pdf.ln(5)
        # Address (Spans full width)
        pdf.set_text_color(100, 100, 100)
        pdf.cell(40, 8, "Address:", 0)
        pdf.set_text_color(0, 0, 0)
        pdf.set_font("Arial", '', 10)
        pdf.multi_cell(0, 8, self.vars['addr'].get())
        
        pdf.ln(5)
        pdf.set_draw_color(200, 200, 200)
        pdf.line(10, pdf.get_y(), 200, pdf.get_y())
        pdf.ln(5)

        # --- Render Right Column (Document Details) ---
        pdf.set_font("Arial", 'B', 10)
        for label, val in data_right:
            pdf.set_text_color(100, 100, 100)
            pdf.cell(40, 8, f"{label}:", 0)
            pdf.set_text_color(0, 0, 0)
            pdf.set_font("Arial", '', 10)
            pdf.cell(0, 8, str(val), ln=True)
            pdf.set_font("Arial", 'B', 10)

        # --- File Paths Footer ---
        pdf.ln(10)
        pdf.set_font("Arial", 'B', 9)
        pdf.set_text_color(150, 0, 0)
        pdf.cell(0, 10, "DOCUMENT FILE PATHS (Stored Locally):", ln=True)
        pdf.set_font("Arial", 'I', 7)
        pdf.set_text_color(50, 50, 50)
        
        img_paths = [
            ("Aadhaar (Student)", self.vars['p_sadh'].get()),
            ("Aadhaar (Father)", self.vars['p_fadh'].get()),
            ("Aadhaar (Mother)", self.vars['p_madh'].get()),
            ("Jan Aadhaar", self.vars['p_jadh'].get())
        ]
        
        for label, path in img_paths:
            pdf.cell(0, 5, f"{label}: {path}", ln=True)

        # Save and Open
        
        report_path = os.path.join(self.report_dir, f"Report_{s_no}.pdf")
        pdf.output(report_path)
        os.startfile(report_path)

    def go_first(self): self.load_record(0)
    def go_last(self): self.load_record(len(self.df)-1)
    def go_next(self): self.load_record(self.current_idx + 1)
    def go_prev(self): self.load_record(self.current_idx - 1)
    def send_wa(self): webbrowser.open(f"https://wa.me/{self.vars['mob_f'].get()}")

if __name__ == "__main__":
    root = tk.Tk(); app = StudentDatabaseApp(root); root.mainloop()