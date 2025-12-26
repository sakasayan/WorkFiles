import tkinter as tk
from tkinter import filedialog, messagebox
import pandas as pd
from datetime import datetime
from docxtpl import DocxTemplate
import os

class ExcelToWordApp:
    def __init__(self, master):
        self.master = master
        master.title("Ценники")
        master.geometry("300x250")

        # Выбор файла
        self.label = tk.Label(master, text="Выберите файл Excel:", wraplength=350)
        self.label.pack(pady=10)

        self.file_button = tk.Button(master, text="Выбрать файл", command=self.load_file)
        self.file_button.pack(pady=5)

        # Выбор шаблона
        self.param_label = tk.Label(master, text="Выберите параметры (размер):")
        self.param_label.pack(pady=10)

        self.param_var = tk.StringVar(value="6x6")
        self.options = ["6x6", "7x8", "6x12", "10x10", "6x8", "10x8", "15x10"]
        self.param_dropdown = tk.OptionMenu(master, self.param_var, *self.options)
        self.param_dropdown.pack(pady=5)

        # Кнопка старта
        self.process_button = tk.Button(master, text="Сформировать", command=self.process_data, state=tk.DISABLED)
        self.process_button.pack(pady=20)

        # Статус
        self.status_label = tk.Label(master, text="", fg="green")
        self.status_label.pack(pady=10)

        self.excel_file = None

    def load_file(self):
        self.excel_file = filedialog.askopenfilename(filetypes=[("Excel файлы", "*.xlsx;*.xls")])
        if self.excel_file:
            filename = os.path.basename(self.excel_file)
            self.label.config(text=f"Выбран файл: {filename}")
            self.process_button.config(state=tk.NORMAL)

    def process_data(self):
        if not self.excel_file:
            messagebox.showerror("Ошибка", "Сначала выберите файл Excel.")
            return

        # Словарь шаблонов
        templates = {
            "6x6": "template_6x6.docx",
            "7x8": "template_7x8.docx",
            "6x12": "template_6x12.docx",
            "10x10": "template_10x10.docx",
            "6x8": "template_6x8.docx",
            "10x8": "template_10x8.docx",
            "15x10": "template_15x10.docx"
        }

        selected_param = self.param_var.get()
        template_path = templates.get(selected_param)

        # Проверка наличия файла шаблона на диске
        if not os.path.exists(template_path):
            messagebox.showerror("Ошибка", f"Файл шаблона '{template_path}' не найден в папке с программой!")
            return
        
        # Формируем имя файла с текущей датой и временем
        current_time = datetime.now().strftime("%Y-%m-%d-%H-%M-%S")
        file_name = f"{current_time}.docx"

        output_path = filedialog.asksaveasfilename(
            defaultextension=".docx",
            filetypes=[("Word документы", "*.docx")],
            title="Сохраните файл как...",
            initialfile=file_name
        )

        if not output_path:
            return

        try:
            # Читаем Excel
            df = pd.read_excel(self.excel_file)

            if df.empty:
                messagebox.showwarning("Предупреждение", "Файл Excel пуст.")
                return

            # Инициализируем шаблон
            doc = DocxTemplate(template_path)

            # Превращаем все строки Excel в список словарей
            # Чтобы в Word работал цикл {% for row in items %}
            data_list = df.to_dict(orient='records')
            
            context = {
                'items': data_list
            }

            # Отрисовка документа
            doc.render(context)
            doc.save(output_path)

            self.status_label.config(text="Документ успешно создан!")
            messagebox.showinfo("Готово", f"Файл успешно сохранен!")

        except Exception as e:
            messagebox.showerror("Ошибка", f"Произошла ошибка: {str(e)}")

if __name__ == "__main__":
    root = tk.Tk()
    app = ExcelToWordApp(root)
    root.mainloop()