import os
import tkinter as tk
from tkinter import filedialog, messagebox, ttk
from openpyxl import load_workbook
from reportlab.lib.pagesizes import mm
from reportlab.pdfgen import canvas
from PIL import Image, ImageDraw, ImageFont
import barcode
from barcode.writer import ImageWriter

class BarcodeApp:
    def __init__(self, root):
        self.root = root
        self.root.title("Генератор штрихкодов Code-128")
        self.root.geometry("500x400")

        # --- Пути ---
        self.file_path = tk.StringVar()
        self.output_dir = tk.StringVar(value=os.path.join(os.getcwd(), "generated_barcodes"))

        # --- Размеры ---
        self.width_mm = tk.DoubleVar(value=58.0)
        self.height_mm = tk.DoubleVar(value=38.0)

        # --- Интерфейс ---
        self.create_widgets()

    def create_widgets(self):
        # --- Фрейм для выбора файла ---
        frame_file = ttk.Frame(self.root, padding="10")
        frame_file.pack(fill=tk.X)

        ttk.Label(frame_file, text="Файл Excel:").pack(anchor=tk.W)
        file_frame = ttk.Frame(frame_file)
        file_frame.pack(fill=tk.X, pady=2)
        ttk.Entry(file_frame, textvariable=self.file_path, state='readonly').pack(side=tk.LEFT, fill=tk.X, expand=True, padx=(0, 5))
        ttk.Button(file_frame, text="Обзор...", command=self.select_input_file).pack(side=tk.RIGHT)

        # --- Фрейм для выбора папки ---
        frame_output = ttk.Frame(self.root, padding="10")
        frame_output.pack(fill=tk.X)

        ttk.Label(frame_output, text="Папка для сохранения PDF:").pack(anchor=tk.W)
        output_frame = ttk.Frame(frame_output)
        output_frame.pack(fill=tk.X, pady=2)
        ttk.Entry(output_frame, textvariable=self.output_dir, state='readonly').pack(side=tk.LEFT, fill=tk.X, expand=True, padx=(0, 5))
        ttk.Button(output_frame, text="Обзор...", command=self.select_output_dir).pack(side=tk.RIGHT)

        # --- Фрейм для размеров ---
        frame_size = ttk.Frame(self.root, padding="10")
        frame_size.pack(fill=tk.X)

        ttk.Label(frame_size, text="Размеры карточки (мм):").pack(anchor=tk.W)
        size_frame = ttk.Frame(frame_size)
        size_frame.pack(fill=tk.X, pady=2)

        ttk.Label(size_frame, text="Ширина:").grid(row=0, column=0, sticky=tk.W, padx=(0, 5))
        width_entry = ttk.Entry(size_frame, textvariable=self.width_mm, width=10)
        width_entry.grid(row=0, column=1, sticky=tk.W, padx=(0, 10))

        ttk.Label(size_frame, text="Высота:").grid(row=0, column=2, sticky=tk.W, padx=(0, 5))
        height_entry = ttk.Entry(size_frame, textvariable=self.height_mm, width=10)
        height_entry.grid(row=0, column=3, sticky=tk.W)

        # --- Кнопка запуска ---
        ttk.Button(self.root, text="Сгенерировать штрихкоды", command=self.generate_barcodes).pack(pady=20)

    def select_input_file(self):
        path = filedialog.askopenfilename(
            title="Выберите Excel файл",
            filetypes=[("Excel files", "*.xlsx"), ("All files", "*.*")]
        )
        if path:
            self.file_path.set(path)

    def select_output_dir(self):
        path = filedialog.askdirectory(title="Выберите папку для сохранения")
        if path:
            self.output_dir.set(path)

    def generate_barcodes(self):
        input_path = self.file_path.get()
        output_dir = self.output_dir.get()
        width = self.width_mm.get()
        height = self.height_mm.get()

        if not input_path:
            messagebox.showerror("Ошибка", "Пожалуйста, выберите Excel файл!")
            return
        if not output_dir:
            messagebox.showerror("Ошибка", "Пожалуйста, выберите папку для сохранения!")
            return
        if width <= 0 or height <= 0:
            messagebox.showerror("Ошибка", "Размеры должны быть положительными числами!")
            return

        try:
            wb = load_workbook(input_path)
            ws = wb.active

            headers = [cell.value for cell in ws[1]]
            col_pos = headers.index("Позиция") if "Позиция" in headers else None
            col_barcode = headers.index("Штрихкод") if "Штрихкод" in headers else None
            col_art = headers.index("Артикул товара поставщика") if "Артикул товара поставщика" in headers else None
            col_name = headers.index("Наименование") if "Наименование" in headers else None

            if None in [col_barcode, col_art, col_name]:
                raise ValueError("Не найдены необходимые столбцы: Штрихкод, Артикул товара поставщика, Наименование")

            # Создаем папку для результатов, если не указана пользователем
            # os.makedirs(output_dir, exist_ok=True) # Убрано, так как папка уже выбрана

            success_count = 0
            for row in ws.iter_rows(min_row=2, values_only=True):
                barcode_num = str(row[col_barcode]).strip() if row[col_barcode] else ""
                art_num = str(row[col_art]).strip() if row[col_art] else ""
                name = str(row[col_name]).strip() if row[col_name] else ""

                if not barcode_num or not art_num or not name:
                    continue

                # --- Генерация PDF ---
                pdf_filename = os.path.join(output_dir, f"{art_num}.pdf")
                c = canvas.Canvas(pdf_filename, pagesize=(width*mm, height*mm))

                # Генерируем изображение штрихкода (временно)
                code128 = barcode.get('code128', barcode_num, writer=ImageWriter())
                temp_img_path = os.path.join(output_dir, f"temp_{art_num}.png")
                # Подстройка размера штрихкода под ширину карточки
                # ReportLab barcode writer не масштабирует напрямую, поэтому генерируем и вставляем как изображение
                # Упрощенный способ: фиксированный размер модуля и высоты, масштабируем при вставке
                code128.save(temp_img_path, options={
                    'write_text': False,
                    'module_width': 0.2,
                    'module_height': 15.0,
                    'quiet_zone': 6.0,
                    'font_size': 0
                })

                # Вставляем изображение
                img = Image.open(temp_img_path)
                img_width_px, img_height_px = img.size

                # Предположим, что штрихкод был сгенерирован при 300 DPI
                # module_width = 0.2 мм = 0.2 / 25.4 дюйма
                # dpi = 300
                # px_width = module_width * dpi = 0.2 / 25.4 * 300 ~ 2.36 px
                # Это сложно рассчитать точно, поэтому масштабируем относительно ширины страницы
                # Оставим небольшой отступ слева и справа (например, 2мм)
                available_width = (width - 4) * mm
                # scale_factor = available_width / img_width_px # Это было бы растяжение
                # Для сохранения пропорций:
                # Предположим, что ширина штрихкода в mm примерно равна (num_chars * module_width * 11) где 11 - среднее кол-во модулей на символ
                # Это сложно. Проще задать фиксированную ширину и высоту для вставки, пропорционально увеличивая.
                # Пусть ширина будет 90% от ширины карточки
                scaled_width = available_width
                scale_factor = scaled_width / img_width_px
                scaled_height = img_height_px * scale_factor

                # Центрируем по вертикали и горизонтали (примерно)
                x_pos = (width * mm - scaled_width) / 2
                y_pos_base = height * mm - 4*mm # Отступ сверху
                y_pos = y_pos_base - scaled_height

                c.drawImage(temp_img_path, x_pos, y_pos, width=scaled_width, height=scaled_height)

                # Текст
                text_y_start = y_pos - 3*mm # Отступ под штрихкодом

                # Штрихкод (жирный)
                c.setFont("Helvetica-Bold", min(10, max(6, int(10 * scale_factor)))) # Адаптивный размер шрифта
                c.drawString(x_pos, text_y_start, barcode_num)
                text_y_start -= 12 * scale_factor

                # Наименование (обычный, с переносом)
                c.setFont("Helvetica", min(8, max(5, int(7 * scale_factor))))
                lines = self.wrap_text(name, scaled_width, c, "Helvetica", min(8, max(5, int(7 * scale_factor))))
                for line in lines:
                    if text_y_start < 2*mm: # Не выходим за границы
                        break
                    c.drawString(x_pos, text_y_start, line)
                    text_y_start -= 9 * scale_factor

                # Артикул (внизу, жирный)
                c.setFont("Helvetica-Bold", min(8, max(5, int(8 * scale_factor))))
                c.drawString(x_pos, 2*mm, art_num)

                c.showPage()
                c.save()

                # Удаляем временное изображение
                os.remove(temp_img_path)
                success_count += 1

            messagebox.showinfo("Готово", f"Успешно сгенерировано {success_count} штрихкодов в папке:\n{output_dir}")

        except Exception as e:
            messagebox.showerror("Ошибка", f"Произошла ошибка:\n{str(e)}")

    def wrap_text(self, text, max_width, canvas, font_name, font_size):
        # Используем библиотеку PIL для более точного измерения ширины текста
        # Это приближенная оценка, так как ReportLab и PIL могут использовать разные шрифты
        try:
            # Пытаемся использовать системный шрифт
            # font = ImageFont.truetype("arial.ttf", int(font_size)) # Универсального шрифта нет
            font = ImageFont.load_default() # Загрузка стандартного шрифта PIL
            # Это не идеально, но лучше, чем ничего
        except:
            font = ImageFont.load_default()

        words = text.split()
        lines = []
        current_line = ""

        for word in words:
            test_line = current_line + " " + word if current_line else word
            # Используем PIL для измерения ширины
            bbox = font.getbbox(test_line)
            text_width = bbox[2] - bbox[0]
            # Приблизительный пересчет в мм (это приближение)
            # canvas.stringWidth возвращает ширину в точках (points)
            # 1 mm = 72 / 25.4 points
            # Поэтому приблизительно: text_width_in_points = text_width * 72 / 25.4
            # Или наоборот, max_width_in_points = max_width * 25.4 / 72
            # Но canvas.stringWidth работает с ReportLab шрифтами
            # Используем canvas.stringWidth для более точного измерения
            width_in_points = canvas.stringWidth(test_line, font_name, font_size)
            max_width_in_points = max_width
            if width_in_points <= max_width_in_points:
                current_line = test_line
            else:
                if current_line:
                    lines.append(current_line)
                    current_line = word
                else:
                    # Слово слишком длинное, разбиваем его
                    lines.append(word[:int(len(word)/2)])
                    current_line = word[int(len(word)/2):]

        if current_line:
            lines.append(current_line)

        return lines

if __name__ == "__main__":
    root = tk.Tk()
    app = BarcodeApp(root)
    root.mainloop()