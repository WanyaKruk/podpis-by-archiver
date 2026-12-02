# =========================================================================================
#  Архиватор, сборщик файлов для пакетной рассылки документов через сервис podpis.by
#  (c) 2026 Ivan Kruk (wanya.kruk@gmail.com). Все права защищены.
#  Данное ПО предоставляется "как есть" бесплатно для использования.
# =========================================================================================

import os
import re
import zipfile
import webbrowser
import pandas as pd
import customtkinter as ctk
from tkinter import filedialog, messagebox

# Настройка внешнего вида интерфейса
ctk.set_appearance_mode("System")  # Автотема
ctk.set_default_color_theme("blue") # Синька

def open_email(event):
    webbrowser.open("mailto:wanya.kruk@gmail.com")

class ArchiverApp(ctk.CTk):
    def __init__(self):
        super().__init__()

        self.title("Архиватор для podpis.by")
        self.geometry("620x460")
        self.resizable(False, False)

        self.pdf_folder_path = ctk.StringVar()
        self.excel_file_path = ctk.StringVar()

        # --- ИНТЕРФЕЙС ---
        # Заголовок
        self.label_title = ctk.CTkLabel(self, text="Пакетная сборка документов", font=ctk.CTkFont(size=20, weight="bold"))
        self.label_title.pack(pady=20)

        # Блок выбора папки с PDF
        self.pdf_frame = ctk.CTkFrame(self)
        self.pdf_frame.pack(pady=10, padx=20, fill="x")
        
        self.btn_browse_pdf = ctk.CTkButton(self.pdf_frame, text="Папка с PDF", command=self.browse_pdf_folder, width=120)
        self.btn_browse_pdf.pack(side="left", padx=10, pady=10)
        
        self.entry_pdf = ctk.CTkEntry(self.pdf_frame, textvariable=self.pdf_folder_path, width=400)
        self.entry_pdf.pack(side="left", padx=10, pady=10, expand=True, fill="x")

        # Блок выбора файла контактов Excel
        self.excel_frame = ctk.CTkFrame(self)
        self.excel_frame.pack(pady=10, padx=20, fill="x")
        
        self.btn_browse_excel = ctk.CTkButton(self.excel_frame, text="Файл ФИО.xlsx", command=self.browse_excel_file, width=120)
        self.btn_browse_excel.pack(side="left", padx=10, pady=10)
        
        self.entry_excel = ctk.CTkEntry(self.excel_frame, textvariable=self.excel_file_path, width=400)
        self.entry_excel.pack(side="left", padx=10, pady=10, expand=True, fill="x")

        # Консоль статуса (текстовое поле вывода)
        self.status_text = ctk.CTkTextbox(self, height=120, width=580, font=ctk.CTkFont(size=12))
        self.status_text.pack(pady=15, padx=20)
        self.log_message("Система готова. Выберите пути к файлам.")

        # Главная кнопка запуска процесса
        self.btn_start = ctk.CTkButton(self, text="🚀 Сформировать ZIP-пакет", command=self.process_archiving, font=ctk.CTkFont(size=15, weight="bold"), height=40)
        self.btn_start.pack(pady=10)

        # --- КЛИКАБЕЛЬНЫЙ БЛОК АВТОРА ---
        self.author_frame = ctk.CTkFrame(self, fg_color="transparent")
        self.author_frame.pack(side="bottom", pady=10)

        self.label_author_name = ctk.CTkLabel(
            self.author_frame, 
            text="Разработано: Ivan Kruk © 2026 | Обратная связь: ", 
            font=ctk.CTkFont(size=11, slant="italic"),
            text_color="gray"
        )
        self.label_author_name.pack(side="left")

        self.label_author_email = ctk.CTkLabel(
            self.author_frame, 
            text="wanya.kruk@gmail.com", 
            font=ctk.CTkFont(size=11, slant="italic", underline=True),
            text_color="#1f538d",
            cursor="hand2"
        )
        self.label_author_email.pack(side="left")
        self.label_author_email.bind("<Button-1>", open_email) # Привязка клика мыши
        # --- КОНЕЦ КЛИКАБЕЛЬНОГО БЛОКА ---

    def log_message(self, message):
        """Выводит логи работы программы на экран."""
        self.status_text.insert("end", message + "\n")
        self.status_text.see("end")

    def browse_pdf_folder(self):
        folder = filedialog.askdirectory()
        if folder:
            self.pdf_folder_path.set(folder)

    def browse_excel_file(self):
        file = filedialog.askopenfilename(filetypes=[("Excel files", "*.xlsx *.xls")])
        if file:
            self.excel_file_path.set(file)

    def parse_filename(self, file_name):
        name_clean = os.path.splitext(file_name)[0]
        if " - " in name_clean:
            parts = [p.strip() for p in name_clean.split(" - ")]
        elif "_" in name_clean:
            parts = [p.strip() for p in name_clean.split("_")]
        else:
            parts = [name_clean.split()[0]]

        surname = parts[0] if len(parts) > 0 else "unknown"
        budget_line = None
        
        # Это для себя (прописать БЛ)
        if len(parts) >= 3 and parts[-1].strip():
            budget_line = re.sub(r'^БЛ\s*', '', parts[-1], flags=re.IGNORECASE).strip()
                
        return surname, budget_line


    def load_contacts(self, excel_path):
        df = pd.read_excel(excel_path)
        df.columns = ['fio', 'email'] + list(df.columns[2:])
        contacts = {}
        for _, row in df.iterrows():
            fio = str(row['fio']).strip()
            email = str(row['email']).strip()
            if fio and email and fio != 'nan' and email != 'nan':
                surname = fio.split()
                contacts[surname[0].lower()] = email
        return contacts

    def process_archiving(self):
        pdf_folder = self.pdf_folder_path.get()
        excel_path = self.excel_file_path.get()
        excel_reg_name = "podpis_bulk_recipients.xlsx"

        if not pdf_folder or not excel_path:
            messagebox.showerror("Ошибка", "Пожалуйста, выберите папку с PDF и файл контактов!")
            return

        self.status_text.delete("1.0", "end")
        self.log_message("Начало процесса упаковки...")

        try:
            emails_directory = self.load_contacts(excel_path)
            pdf_files = [f for f in os.listdir(pdf_folder) if f.lower().endswith('.pdf')]
            
            if not pdf_files:
                self.log_message("❌ Ошибка: В выбранной папке нет PDF-файлов.")
                return

            rows = []
            files_to_pack = []
            valid_budget_line = None

            for file_name in pdf_files:
                surname, budget_line = self.parse_filename(file_name)
                
                # Если у файла указана БЛ, запоминаем её для названия итогового архива
                if budget_line and not valid_budget_line:
                    valid_budget_line = budget_line

                # Ищем email сотрудника (независимо от наличия БЛ)
                email = emails_directory.get(surname.lower())
                if email:
                    bl_info = f" (БЛ {budget_line})" if budget_line else ""
                    self.log_message(f"✅ Сопоставлено: {surname}{bl_info} -> {email}")
                    rows.append({"file": file_name, "recipient": email, "is_one_side": ""})
                    files_to_pack.append(os.path.join(pdf_folder, file_name))
                else:
                    self.log_message(f"⚠️ Пропущено: Фамилия '{surname}' не найдена в Excel.")

            if not rows:
                self.log_message("❌ Ошибка: Ни один файл не сопоставлен с базой email.")
                return

            # Формируем имя архива: с БЛ, если она нашлась, или просто базовое имя
            if valid_budget_line:
                zip_filename = f"podpis_bulk_mail_{valid_budget_line}.zip"
            else:
                zip_filename = "podpis_bulk_mail.zip"
                
            output_zip_path = os.path.join(pdf_folder, zip_filename)

            # Создаем реестр
            df_register = pd.DataFrame(rows)
            temp_excel_path = os.path.join(pdf_folder, excel_reg_name)
            df_register.to_excel(temp_excel_path, index=False)

            # Пакуем в ZIP
            with zipfile.ZipFile(output_zip_path, 'w', zipfile.ZIP_DEFLATED) as zipf:
                zipf.write(temp_excel_path, arcname=excel_reg_name)
                for file_path in files_to_pack:
                    zipf.write(file_path, arcname=os.path.basename(file_path))
            
            os.remove(temp_excel_path)
            self.log_message(f"\n🎉 Успех! Создан архив:\n{output_zip_path}")
            messagebox.showinfo("Готово", f"Пакет успешно сформирован!\nФайл: {zip_filename}")

        except Exception as e:
            self.log_message(f"❌ Критическая ошибка: {str(e)}")
            messagebox.showerror("Ошибка", f"Произошел сбой: {str(e)}")


if __name__ == "__main__":
    app = ArchiverApp()
    app.mainloop()
