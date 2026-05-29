import tkinter as tk
from tkinter import ttk, filedialog, messagebox
from letter_generator import LetterGenerator, Attachment
from validators import LetterValidator
from docx import Document
import os
from datetime import datetime
import subprocess
import sys
import fitz
from PIL import Image, ImageTk
from io import BytesIO


class PDFPreviewWindow:
    """Красивое окно для предпросмотра PDF с прокруткой по страницам"""
    def __init__(self, parent, docx_path):
        self.docx_path = docx_path
        self.pdf_path = docx_path.replace('.docx', '.pdf')
        self.current_page = 0
        self.total_pages = 0
        self.zoom_level = 1.5
        
        # Конвертируем DOCX в PDF используя PyMuPDF
        self._convert_docx_to_pdf()
        
        # Создаём окно
        self.preview_window = tk.Toplevel(parent)
        self.preview_window.title("📄 Предпросмотр сгенерированного письма (PDF)")
        self.preview_window.geometry("900x800")
        self.preview_window.resizable(True, True)
        
        # Главный фрейм
        main_frame = ttk.Frame(self.preview_window, padding="10")
        main_frame.pack(fill=tk.BOTH, expand=True)
        
        # Заголовок с информацией
        self._create_header(main_frame)
        
        # Фрейм с PDF
        self._create_pdf_viewer(main_frame)
        
        # Кнопки управления
        self._create_controls(main_frame)
        
        # Информационная панель
        self._create_info_panel(main_frame)
        
        self.preview_window.transient(parent)
        self.preview_window.grab_set()
    
    def _convert_docx_to_pdf(self):
        """Конвертирует DOCX в PDF используя PyMuPDF"""
        try:
            # Используем LibreOffice для конвертации если доступен
            if sys.platform == 'win32':
                os.system(f'"C:\\Program Files\\LibreOffice\\program\\soffice.exe" --headless --convert-to pdf --outdir "{os.path.dirname(self.docx_path)}" "{self.docx_path}"')
            else:
                os.system(f'libreoffice --headless --convert-to pdf --outdir "{os.path.dirname(self.docx_path)}" "{self.docx_path}"')
        except:
            # Если LibreOffice не установлен, просто используем DOCX как есть
            pass
    
    def _create_header(self, parent):
        """Создаёт заголовок окна"""
        header_frame = ttk.Frame(parent)
        header_frame.pack(fill=tk.X, pady=(0, 10))
        
        title_label = ttk.Label(header_frame, text="📄 Предпросмотр письма (PDF)", 
                               font=("Arial", 14, "bold"))
        title_label.pack(side=tk.LEFT)
        
        # Информация о файле
        file_name = os.path.basename(self.pdf_path if os.path.exists(self.pdf_path) else self.docx_path)
        file_size = os.path.getsize(self.docx_path) / 1024
        info_label = ttk.Label(header_frame, text=f"Файл: {file_name} ({file_size:.1f} КБ)", 
                              font=("Arial", 9), foreground="gray")
        info_label.pack(side=tk.LEFT, padx=(20, 0))
    
    def _create_pdf_viewer(self, parent):
        """Создаёт область просмотра PDF"""
        viewer_frame = ttk.LabelFrame(parent, text="📖 Содержимое письма", padding="10")
        viewer_frame.pack(fill=tk.BOTH, expand=True, pady=(0, 10))
        
        # Canvas для изображения
        self.canvas = tk.Canvas(viewer_frame, bg="#f0f0f0", cursor="hand2")
        self.canvas.pack(fill=tk.BOTH, expand=True)
        
        # Загружаем первую страницу
        self._load_page()
    
    def _load_page(self):
        """Загружает текущую страницу PDF"""
        try:
            if not os.path.exists(self.pdf_path):
                # Если PDF не создан, используем DOCX
                doc = Document(self.docx_path)
                self.total_pages = 1
                self._display_docx_preview()
                return
            
            # Открываем PDF
            doc = fitz.open(self.pdf_path)
            self.total_pages = len(doc)
            
            if self.current_page >= self.total_pages:
                self.current_page = self.total_pages - 1
            
            # Получаем страницу
            page = doc[self.current_page]
            
            # Рендерим в изображение
            mat = fitz.Matrix(self.zoom_level, self.zoom_level)
            pix = page.get_pixmap(matrix=mat)
            
            # Конвертируем в PIL Image
            img_data = pix.tobytes("ppm")
            image = Image.open(BytesIO(img_data))
            
            # Отображаем на canvas
            self.photo = ImageTk.PhotoImage(image)
            self.canvas.delete("all")
            self.canvas.create_image(0, 0, image=self.photo, anchor="nw")
            
            # Обновляем размер canvas
            self.canvas.config(scrollregion=self.canvas.bbox("all"))
            
            doc.close()
        except Exception as e:
            messagebox.showerror("Ошибка", f"Ошибка при загрузке страницы: {str(e)}")
    
    def _display_docx_preview(self):
        """Отображает предпросмотр DOCX если PDF не доступен"""
        try:
            doc = Document(self.docx_path)
            
            # Создаём текстовый предпросмотр
            text = "ПИСЬМО\n\n"
            for para in doc.paragraphs[:20]:  # Первые 20 параграфов
                if para.text.strip():
                    text += para.text + "\n"
            
            self.canvas.delete("all")
            self.canvas.create_text(20, 20, text=text, anchor="nw", font=("Arial", 10), width=800)
        except:
            pass
    
    def _create_controls(self, parent):
        """Создаёт кнопки управления"""
        control_frame = ttk.Frame(parent)
        control_frame.pack(fill=tk.X, pady=(10, 0))
        
        # Кнопка предыдущей страницы
        prev_btn = ttk.Button(control_frame, text="⬅ Предыдущая", command=self._prev_page)
        prev_btn.pack(side=tk.LEFT, padx=5)
        
        # Индикатор страницы
        self.page_label = ttk.Label(control_frame, text="Страница 1 из 1", font=("Arial", 10))
        self.page_label.pack(side=tk.LEFT, padx=20)
        
        # Кнопка следующей страницы
        next_btn = ttk.Button(control_frame, text="Следующая ➜", command=self._next_page)
        next_btn.pack(side=tk.LEFT, padx=5)
        
        # Разделитель
        ttk.Separator(control_frame, orient="vertical").pack(side=tk.LEFT, fill=tk.Y, padx=10)
        
        # Масштабирование
        zoom_label = ttk.Label(control_frame, text="Масштаб:")
        zoom_label.pack(side=tk.LEFT, padx=5)
        
        zoom_minus = ttk.Button(control_frame, text="🔍−", command=self._zoom_out, width=3)
        zoom_minus.pack(side=tk.LEFT, padx=2)
        
        self.zoom_label = ttk.Label(control_frame, text=f"{int(self.zoom_level*100)}%", width=5)
        self.zoom_label.pack(side=tk.LEFT, padx=5)
        
        zoom_plus = ttk.Button(control_frame, text="🔍+", command=self._zoom_in, width=3)
        zoom_plus.pack(side=tk.LEFT, padx=2)
        
        # Разделитель
        ttk.Separator(control_frame, orient="vertical").pack(side=tk.LEFT, fill=tk.Y, padx=10)
        
        # Кнопки действий
        open_btn = ttk.Button(control_frame, text="📂 Открыть в приложении", command=self._open_document)
        open_btn.pack(side=tk.LEFT, padx=5)
        
        folder_btn = ttk.Button(control_frame, text="📁 Открыть папку", command=self._open_folder)
        folder_btn.pack(side=tk.LEFT, padx=5)
        
        close_btn = ttk.Button(control_frame, text="✕ Закрыть", command=self.preview_window.destroy)
        close_btn.pack(side=tk.RIGHT, padx=5)
    
    def _create_info_panel(self, parent):
        """Создаёт информационную панель"""
        info_frame = ttk.LabelFrame(parent, text="ℹ️ Информация о документе", padding="10")
        info_frame.pack(fill=tk.X, pady=(10, 0))
        
        try:
            doc = Document(self.docx_path)
            paragraphs_count = len(doc.paragraphs)
            tables_count = len(doc.tables)
            
            info_text = f"""
✓ Статус: Успешно сгенерировано
✓ Формат: Microsoft Word (.docx)
✓ Параграфов: {paragraphs_count}
✓ Таблиц: {tables_count}
✓ Дата создания: {datetime.now().strftime('%d.%m.%Y %H:%M:%S')}
✓ Путь: {os.path.abspath(self.docx_path)}
            """
            
            info_label = ttk.Label(info_frame, text=info_text.strip(), font=("Arial", 9), justify=tk.LEFT)
            info_label.pack(anchor=tk.W)
        except:
            pass
    
    def _prev_page(self):
        """Переходит на предыдущую страницу"""
        if self.current_page > 0:
            self.current_page -= 1
            self._load_page()
            self._update_page_label()
    
    def _next_page(self):
        """Переходит на следующую страницу"""
        if self.current_page < self.total_pages - 1:
            self.current_page += 1
            self._load_page()
            self._update_page_label()
    
    def _zoom_in(self):
        """Увеличивает масштаб"""
        if self.zoom_level < 3.0:
            self.zoom_level += 0.25
            self._load_page()
            self.zoom_label.config(text=f"{int(self.zoom_level*100)}%")
    
    def _zoom_out(self):
        """Уменьшает масштаб"""
        if self.zoom_level > 0.5:
            self.zoom_level -= 0.25
            self._load_page()
            self.zoom_label.config(text=f"{int(self.zoom_level*100)}%")
    
    def _update_page_label(self):
        """Обновляет индикатор текущей страницы"""
        self.page_label.config(text=f"Страница {self.current_page + 1} из {self.total_pages}")
    
    def _open_document(self):
        """Открывает документ в системной программе"""
        try:
            doc_path = self.pdf_path if os.path.exists(self.pdf_path) else self.docx_path
            if sys.platform == 'win32':
                os.startfile(doc_path)
            elif sys.platform == 'darwin':
                subprocess.Popen(['open', doc_path])
            else:
                subprocess.Popen(['xdg-open', doc_path])
        except Exception as e:
            messagebox.showerror("Ошибка", f"Не удалось открыть файл: {str(e)}")
    
    def _open_folder(self):
        """Открывает папку с документом"""
        try:
            folder_path = os.path.dirname(self.docx_path)
            if sys.platform == 'win32':
                os.startfile(folder_path)
            elif sys.platform == 'darwin':
                subprocess.Popen(['open', folder_path])
            else:
                subprocess.Popen(['xdg-open', folder_path])
        except Exception as e:
            messagebox.showerror("Ошибка", f"Не удалось открыть папку: {str(e)}")


class AttachmentDialog:
    """Диалог для добавления приложения"""
    def __init__(self, parent, attachment_num=1):
        self.result = None
        self.dialog = tk.Toplevel(parent)
        self.dialog.title(f"Приложение {attachment_num}")
        self.dialog.geometry("650x550")
        self.dialog.resizable(False, False)
        self.dialog.grab_set()
        
        # Заголовок диалога
        header = ttk.Label(self.dialog, text=f"Добавление приложения {attachment_num}", 
                          font=("Arial", 12, "bold"))
        header.pack(pady=10, padx=10)
        
        # Основной фрейм
        main_frame = ttk.Frame(self.dialog, padding="10")
        main_frame.pack(fill=tk.BOTH, expand=True)
        
        # Заголовок приложения
        ttk.Label(main_frame, text="Заголовок приложения:", font=("Arial", 10, "bold")).pack(pady=5, anchor=tk.W)
        self.title_entry = ttk.Entry(main_frame, width=70)
        self.title_entry.pack(padx=5, pady=5)
        self.title_entry.insert(0, f"Содержание приложения {attachment_num}")
        
        self.title_error = ttk.Label(main_frame, text="", foreground="red", font=("Arial", 8))
        self.title_error.pack(anchor=tk.W, padx=5)
        
        # Текст приложения
        ttk.Label(main_frame, text="Текст приложения:", font=("Arial", 10, "bold")).pack(pady=5, anchor=tk.W)
        self.content_text = tk.Text(main_frame, width=70, height=12, wrap=tk.WORD)
        self.content_text.pack(padx=5, pady=5)
        self.content_text.insert("1.0", "Введите текст приложения...\n\nМожно использовать несколько строк.")
        
        self.content_error = ttk.Label(main_frame, text="", foreground="red", font=("Arial", 8))
        self.content_error.pack(anchor=tk.W, padx=5)
        
        # Количество листов
        page_frame = ttk.Frame(main_frame)
        page_frame.pack(padx=5, pady=10, anchor=tk.W)
        
        ttk.Label(page_frame, text="Количество листов:", font=("Arial", 10, "bold")).pack(side=tk.LEFT, padx=5)
        self.page_count = ttk.Spinbox(page_frame, from_=1, to=100, width=10)
        self.page_count.set(1)
        self.page_count.pack(side=tk.LEFT, padx=5)
        
        # Кнопки
        button_frame = ttk.Frame(main_frame)
        button_frame.pack(pady=15)
        
        ok_btn = ttk.Button(button_frame, text="✓ ОК", command=self.ok_clicked)
        ok_btn.pack(side=tk.LEFT, padx=5)
        
        cancel_btn = ttk.Button(button_frame, text="✕ Отмена", command=self.dialog.destroy)
        cancel_btn.pack(side=tk.LEFT, padx=5)
    
    def ok_clicked(self):
        title = self.title_entry.get()
        content = self.content_text.get("1.0", tk.END)
        
        # Валидация
        title_valid, title_error = LetterValidator.validate_attachment_title(title)
        content_valid, content_error = LetterValidator.validate_attachment_content(content)
        
        self.title_error.config(text=title_error if not title_valid else "")
        self.content_error.config(text=content_error if not content_valid else "")
        
        if title_valid and content_valid:
            page_count = int(self.page_count.get())
            self.result = Attachment(title, content, page_count)
            self.dialog.destroy()


class PreviewFrame(ttk.Frame):
    """Фрейм с предпросмотром письма и приложений с прокруткой"""
    def __init__(self, parent, **kwargs):
        super().__init__(parent, **kwargs)
        
        # Заголовок
        header = ttk.Label(self, text="📄 Предпросмотр письма", font=("Arial", 11, "bold"))
        header.pack(pady=5)
        
        # Создаем Canvas для прокрутки
        canvas_frame = ttk.Frame(self)
        canvas_frame.pack(fill=tk.BOTH, expand=True, padx=5, pady=5)
        
        self.canvas = tk.Canvas(canvas_frame, bg="white")
        scrollbar = ttk.Scrollbar(canvas_frame, orient="vertical", command=self.canvas.yview)
        self.scrollable_frame = tk.Frame(self.canvas, bg="white")
        
        self.scrollable_frame.bind(
            "<Configure>",
            lambda e: self.canvas.configure(scrollregion=self.canvas.bbox("all"))
        )
        
        self.canvas.create_window((0, 0), window=self.scrollable_frame, anchor="nw")
        self.canvas.configure(yscrollcommand=scrollbar.set)
        
        # Привязываем прокрутку к колесику мыши
        self.canvas.bind("<MouseWheel>", self._on_mousewheel)
        self.canvas.bind("<Button-4>", self._on_mousewheel)
        self.canvas.bind("<Button-5>", self._on_mousewheel)
        
        self.canvas.pack(side="left", fill="both", expand=True)
        scrollbar.pack(side="right", fill="y")
    
    def _on_mousewheel(self, event):
        """Обработка прокрутки колесика мыши"""
        if event.num == 5 or event.delta < 0:
            self.canvas.yview_scroll(3, "units")
        elif event.num == 4 or event.delta > 0:
            self.canvas.yview_scroll(-3, "units")
    
    def update_preview(self, recipient_name, recipient_post, recipient_org, 
                      subject, body, letter_date, attachments):
        """Обновляет предпросмотр письма и приложений"""
        # Очищаем предыдущий контент
        for widget in self.scrollable_frame.winfo_children():
            widget.destroy()
        
        # Создаем текстовое поле для основного письма
        letter_frame = ttk.LabelFrame(self.scrollable_frame, text="📝 Основное письмо", padding="10")
        letter_frame.pack(fill=tk.BOTH, expand=False, padx=5, pady=5)
        
        preview_text = tk.Text(letter_frame, wrap=tk.WORD, state=tk.DISABLED, height=15, width=60, bg="#f9f9f9")
        preview_text.pack(fill=tk.BOTH, expand=True)
        
        # Настройка тегов для форматирования
        preview_text.tag_config("header", font=("Arial", 12, "bold"), justify=tk.CENTER)
        preview_text.tag_config("section", font=("Arial", 10, "bold"), foreground="#003366")
        preview_text.tag_config("content", font=("Arial", 9))
        preview_text.tag_config("indent", lmargin2=20)
        preview_text.tag_config("date", font=("Arial", 9), foreground="#666666")
        
        # Заполняем текст
        preview_text.config(state=tk.NORMAL)
        
        # Заголовок
        preview_text.insert(tk.END, "ПИСЬМО\n", "header")
        preview_text.insert(tk.END, "\n")
        
        # Дата
        if letter_date:
            preview_text.insert(tk.END, f"Дата: {letter_date}\n", "date")
            preview_text.insert(tk.END, "\n")
        
        # Информация о получателе
        preview_text.insert(tk.END, "Кому:\n", "section")
        if recipient_post:
            preview_text.insert(tk.END, f"  {recipient_post}\n", "indent")
        if recipient_name:
            preview_text.insert(tk.END, f"  {recipient_name}\n", "indent")
        if recipient_org:
            preview_text.insert(tk.END, f"  {recipient_org}\n", "indent")
        
        preview_text.insert(tk.END, "\n")
        
        # Тема
        if subject:
            preview_text.insert(tk.END, "Тема: ", "section")
            preview_text.insert(tk.END, f"{subject}\n", "content")
            preview_text.insert(tk.END, "\n")
        
        # Текст письма
        if body:
            preview_text.insert(tk.END, body + "\n", "content")
        
        # Информация о приложениях
        if attachments:
            preview_text.insert(tk.END, "\nПриложение:", "section")
            for i, att in enumerate(attachments, 1):
                preview_text.insert(tk.END, f"\n{i}. {att.title} на {att.page_count} л.", "content")
        
        preview_text.config(state=tk.DISABLED)
        
        # Если есть приложения, добавляем их в отдельных секциях
        if attachments:
            separator = ttk.Separator(self.scrollable_frame, orient="horizontal")
            separator.pack(fill=tk.X, padx=5, pady=10)
            
            for i, attachment in enumerate(attachments, 1):
                # Заголовок приложения как новая "страница"
                attachment_frame = ttk.LabelFrame(self.scrollable_frame, 
                                                 text=f"📎 Приложение {i} - {attachment.title}", 
                                                 padding="10")
                attachment_frame.pack(fill=tk.BOTH, expand=False, padx=5, pady=5)
                
                # Заголовок
                header_label = ttk.Label(attachment_frame, text=attachment.title, 
                                        font=("Arial", 11, "bold"))
                header_label.pack(pady=5)
                
                # Количество листов
                pages_label = ttk.Label(attachment_frame, 
                                       text=f"Листов: {attachment.page_count}", 
                                       font=("Arial", 9), foreground="#666")
                pages_label.pack(pady=2)
                
                # Содержимое приложения
                content_text = tk.Text(attachment_frame, wrap=tk.WORD, height=8, width=60, bg="#f0f0f0")
                content_text.pack(fill=tk.BOTH, expand=True, pady=5)
                content_text.insert("1.0", attachment.content)
                content_text.config(state=tk.DISABLED)
                
                # Разделитель между приложениями
                if i < len(attachments):
                    sep = ttk.Separator(self.scrollable_frame, orient="horizontal")
                    sep.pack(fill=tk.X, padx=5, pady=10)


class LetterGeneratorApp:
    def __init__(self, root):
        self.root = root
        self.root.title("Генератор писем в DOCX v3")
        self.root.geometry("1400x900")
        self.root.resizable(True, True)
        
        self.letter_generator = LetterGenerator()
        self.attachments = []
        
        # Стиль
        style = ttk.Style()
        style.theme_use('clam')
        
        # Главный фрейм
        main_frame = ttk.Frame(root)
        main_frame.pack(fill=tk.BOTH, expand=True, padx=5, pady=5)
        
        # Заголовок приложения
        title_label = ttk.Label(main_frame, text="Генератор писем в формате DOCX с приложениями", 
                               font=("Arial", 14, "bold"))
        title_label.grid(row=0, column=0, columnspan=2, pady=10)
        
        # Левая колонка (форма)
        left_frame = ttk.Frame(main_frame)
        left_frame.grid(row=1, column=0, sticky="nsew", padx=5, pady=5)
        main_frame.columnconfigure(0, weight=1)
        main_frame.columnconfigure(1, weight=1)
        main_frame.rowconfigure(1, weight=1)
        
        self._create_form(left_frame)
        
        # Правая колонка (предпросмотр)
        right_frame = ttk.Frame(main_frame)
        right_frame.grid(row=1, column=1, sticky="nsew", padx=5, pady=5)
        
        self.preview_frame = PreviewFrame(right_frame)
        self.preview_frame.pack(fill=tk.BOTH, expand=True)
    
    def _create_form(self, parent):
        """Создаёт форму ввода данных"""
        # Главный фрейм для прокрутки
        canvas_frame = ttk.Frame(parent)
        canvas_frame.pack(fill=tk.BOTH, expand=True)
        
        canvas = tk.Canvas(canvas_frame, bg="white")
        scrollbar = ttk.Scrollbar(canvas_frame, orient="vertical", command=canvas.yview)
        scrollable_frame = ttk.Frame(canvas)
        
        scrollable_frame.bind(
            "<Configure>",
            lambda e: canvas.configure(scrollregion=canvas.bbox("all"))
        )
        
        canvas.create_window((0, 0), window=scrollable_frame, anchor="nw")
        canvas.configure(yscrollcommand=scrollbar.set)
        
        canvas.pack(side="left", fill="both", expand=True)
        scrollbar.pack(side="right", fill="y")
        
        form_frame = scrollable_frame
        
        # ===== СЕКЦИЯ: ИНФОРМАЦИЯ О ПОЛУЧАТЕЛЕ =====
        recipient_frame = self._create_section(form_frame, "👤 Информация о получателе")
        
        ttk.Label(recipient_frame, text="ФИО адресата:").grid(row=0, column=0, sticky=tk.W, pady=5)
        self.recipient_name = ttk.Entry(recipient_frame, width=40)
        self.recipient_name.grid(row=0, column=1, pady=5, padx=10)
        self.recipient_name.insert(0, "Иван Иванович Иванов")
        self.recipient_name.bind("<KeyRelease>", self._on_input_change)
        self.recipient_name_error = ttk.Label(recipient_frame, text="", foreground="red", font=("Arial", 8))
        self.recipient_name_error.grid(row=1, column=1, sticky=tk.W, padx=10)
        
        ttk.Label(recipient_frame, text="Должность:").grid(row=2, column=0, sticky=tk.W, pady=5)
        self.recipient_post = ttk.Entry(recipient_frame, width=40)
        self.recipient_post.grid(row=2, column=1, pady=5, padx=10)
        self.recipient_post.insert(0, "Директор компании")
        self.recipient_post.bind("<KeyRelease>", self._on_input_change)
        self.recipient_post_error = ttk.Label(recipient_frame, text="", foreground="red", font=("Arial", 8))
        self.recipient_post_error.grid(row=3, column=1, sticky=tk.W, padx=10)
        
        ttk.Label(recipient_frame, text="Организация:").grid(row=4, column=0, sticky=tk.W, pady=5)
        self.recipient_org = ttk.Entry(recipient_frame, width=40)
        self.recipient_org.grid(row=4, column=1, pady=5, padx=10)
        self.recipient_org.insert(0, "ООО Примерная организация")
        self.recipient_org.bind("<KeyRelease>", self._on_input_change)
        self.recipient_org_error = ttk.Label(recipient_frame, text="", foreground="red", font=("Arial", 8))
        self.recipient_org_error.grid(row=5, column=1, sticky=tk.W, padx=10)
        
        # ===== СЕКЦИЯ: ОСНОВНОЙ ТЕКСТ ПИСЬМА =====
        letter_frame = self._create_section(form_frame, "📝 Основной текст письма")
        
        ttk.Label(letter_frame, text="Дата письма:").grid(row=0, column=0, sticky=tk.W, pady=5)
        self.letter_date = ttk.Entry(letter_frame, width=40)
        self.letter_date.grid(row=0, column=1, pady=5, padx=10)
        self.letter_date.insert(0, datetime.now().strftime("%d.%m.%Y"))
        self.letter_date.bind("<KeyRelease>", self._on_input_change)
        self.letter_date_error = ttk.Label(letter_frame, text="", foreground="red", font=("Arial", 8))
        self.letter_date_error.grid(row=1, column=1, sticky=tk.W, padx=10)
        date_hint = ttk.Label(letter_frame, text="Формат: DD.MM.YYYY или DD/MM/YYYY", 
                             font=("Arial", 8), foreground="gray")
        date_hint.grid(row=1, column=0, sticky=tk.W, padx=10, pady=2)
        
        ttk.Label(letter_frame, text="Тема письма:").grid(row=2, column=0, sticky=tk.W, pady=5)
        self.letter_subject = ttk.Entry(letter_frame, width=40)
        self.letter_subject.grid(row=2, column=1, pady=5, padx=10)
        self.letter_subject.insert(0, "Предложение о сотрудничестве")
        self.letter_subject.bind("<KeyRelease>", self._on_input_change)
        self.letter_subject_error = ttk.Label(letter_frame, text="", foreground="red", font=("Arial", 8))
        self.letter_subject_error.grid(row=3, column=1, sticky=tk.W, padx=10)
        
        ttk.Label(letter_frame, text="Текст письма:").grid(row=4, column=0, sticky=tk.NW, pady=5)
        self.letter_body = tk.Text(letter_frame, width=40, height=8, wrap=tk.WORD)
        self.letter_body.grid(row=4, column=1, pady=5, padx=10)
        self.letter_body.insert("1.0", "Уважаемый коллега,\n\nПредлагаем вам...\n\nС уважением,\nВаша компания")
        self.letter_body.bind("<KeyRelease>", self._on_input_change)
        self.letter_body_error = ttk.Label(letter_frame, text="", foreground="red", font=("Arial", 8))
        self.letter_body_error.grid(row=5, column=1, sticky=tk.W, padx=10)
        
        # ===== СЕКЦИЯ: ПРИЛОЖЕНИЯ =====
        attachment_frame = self._create_section(form_frame, "📎 Приложения")
        
        button_frame = ttk.Frame(attachment_frame)
        button_frame.grid(row=0, column=0, columnspan=2, pady=10, sticky=tk.W)
        
        add_attachment_btn = ttk.Button(button_frame, text="➕ Добавить приложение", 
                                       command=self.add_attachment)
        add_attachment_btn.pack(side=tk.LEFT, padx=5)
        
        self.attachments_label = ttk.Label(button_frame, text="(нет приложений)", foreground="gray")
        self.attachments_label.pack(side=tk.LEFT, padx=10)
        
        clear_attachments_btn = ttk.Button(button_frame, text="🗑️ Очистить приложения", 
                                          command=self.clear_attachments)
        clear_attachments_btn.pack(side=tk.LEFT, padx=5)
        
        # Список добавленных приложений
        self.attachments_listbox = tk.Listbox(attachment_frame, height=4, width=50)
        self.attachments_listbox.grid(row=1, column=0, columnspan=2, pady=10, padx=10, sticky="ew")
        
        # ===== СЕКЦИЯ: ДЕЙСТВИЯ =====
        action_frame = self._create_section(form_frame, "⚙️ Действия")
        
        action_button_frame = ttk.Frame(action_frame)
        action_button_frame.grid(row=0, column=0, columnspan=2, pady=10)
        
        generate_btn = ttk.Button(action_button_frame, text="📄 Генерировать письмо", 
                                 command=self.generate_letter)
        generate_btn.pack(side=tk.LEFT, padx=5)
        
        template_btn = ttk.Button(action_button_frame, text="📋 Выбрать шаблон", 
                                 command=self.select_template)
        template_btn.pack(side=tk.LEFT, padx=5)
        
        # Статус
        self.status_label = ttk.Label(action_frame, text="✓ Готово к работе", foreground="green", font=("Arial", 9))
        self.status_label.grid(row=1, column=0, columnspan=2, pady=10)
    
    def _create_section(self, parent, title):
        """Создаёт визуальную секцию с заголовком"""
        section = ttk.LabelFrame(parent, text=title, padding="10")
        section.pack(fill=tk.X, padx=10, pady=10)
        return section
    
    def _on_input_change(self, event=None):
        """Обновляет предпросмотр при изменении данных"""
        self._update_preview()
        self._validate_fields()
    
    def _validate_fields(self):
        """Валидирует все поля и отображает ошибки"""
        # Валидация ФИО
        valid, error = LetterValidator.validate_recipient_name(self.recipient_name.get())
        self.recipient_name_error.config(text=error if not valid else "✓")
        
        # Валидация должности
        valid, error = LetterValidator.validate_recipient_post(self.recipient_post.get())
        self.recipient_post_error.config(text=error if not valid else "✓")
        
        # Валидация организации
        valid, error = LetterValidator.validate_recipient_org(self.recipient_org.get())
        self.recipient_org_error.config(text=error if not valid else "✓")
        
        # Валидация даты
        valid, error, _ = LetterValidator.validate_letter_date(self.letter_date.get())
        self.letter_date_error.config(text=error if not valid else "✓")
        
        # Валидация темы
        valid, error = LetterValidator.validate_letter_subject(self.letter_subject.get())
        self.letter_subject_error.config(text=error if not valid else "✓")
        
        # Валидация текста
        valid, error = LetterValidator.validate_letter_body(self.letter_body.get("1.0", tk.END))
        self.letter_body_error.config(text=error if not valid else "✓")
    
    def _update_preview(self):
        """Обновляет предпросмотр письма"""
        self.preview_frame.update_preview(
            self.recipient_name.get(),
            self.recipient_post.get(),
            self.recipient_org.get(),
            self.letter_subject.get(),
            self.letter_body.get("1.0", tk.END).strip(),
            self.letter_date.get(),
            self.attachments
        )
    
    def add_attachment(self):
        """Добавляет новое приложение"""
        attachment_num = len(self.attachments) + 1
        dialog = AttachmentDialog(self.root, attachment_num)
        self.root.wait_window(dialog.dialog)
        
        if dialog.result:
            self.attachments.append(dialog.result)
            self._update_attachments_list()
            self._update_preview()
            self.status_label.config(text=f"✓ Добавлено приложение ({len(self.attachments)} всего)", 
                                    foreground="blue")
    
    def clear_attachments(self):
        """Очищает список приложений"""
        if self.attachments:
            self.attachments.clear()
            self._update_attachments_list()
            self._update_preview()
            self.status_label.config(text="✓ Приложения очищены", foreground="orange")
    
    def _update_attachments_list(self):
        """Обновляет список приложений в Listbox"""
        self.attachments_listbox.delete(0, tk.END)
        
        if self.attachments:
            self.attachments_label.config(text=f"({len(self.attachments)} приложение(й))", foreground="green")
            for i, att in enumerate(self.attachments, 1):
                self.attachments_listbox.insert(tk.END, f"{i}. {att.title} ({att.page_count} л.)")
        else:
            self.attachments_label.config(text="(нет приложений)", foreground="gray")
    
    def select_template(self):
        """Позволяет выбрать шаблон DOCX"""
        filename = filedialog.askopenfilename(
            title="Выберите шаблон DOCX",
            filetypes=[("Word documents", "*.docx"), ("All files", "*.*")]
        )
        if filename:
            self.letter_generator.template_path = filename
            self.status_label.config(text=f"✓ Шаблон: {os.path.basename(filename)}", 
                                    foreground="blue")
    
    def generate_letter(self):
        """Генерирует письмо с валидацией"""
        # Полная валидация
        validation = LetterValidator.validate_letter_data(
            self.recipient_name.get(),
            self.recipient_post.get(),
            self.recipient_org.get(),
            self.letter_subject.get(),
            self.letter_body.get("1.0", tk.END),
            self.letter_date.get()
        )
        
        if not LetterValidator.is_all_valid(validation):
            errors = [msg for valid, msg in validation.values() if not valid]
            error_text = "\n".join(f"• {e}" for e in errors)
            messagebox.showerror(
                "Ошибка валидации",
                f"Пожалуйста, исправьте следующие ошибки:\n\n{error_text}"
            )
            return
        
        try:
            # Получаем данные из полей
            replacements = {
                "{RECIPIENT_NAME}": self.recipient_name.get(),
                "{RECIPIENT_POST}": self.recipient_post.get(),
                "{RECIPIENT_ORG}": self.recipient_org.get(),
                "{LETTER_DATE}": self.letter_date.get(),
                "{LETTER_SUBJECT}": self.letter_subject.get(),
                "{LETTER_BODY}": self.letter_body.get("1.0", tk.END)
            }
            
            # Генерируем письмо
            output_path = self.letter_generator.generate(replacements, self.attachments)
            
            self.status_label.config(text=f"✓ Письмо создано: {os.path.basename(output_path)}", 
                                    foreground="green")
            
            # Показываем красивое окно предпросмотра PDF
            PDFPreviewWindow(self.root, output_path)
            
        except Exception as e:
            self.status_label.config(text="✗ Ошибка при создании письма", foreground="red")
            messagebox.showerror("Ошибка", f"Ошибка: {str(e)}")


if __name__ == "__main__":
    root = tk.Tk()
    app = LetterGeneratorApp(root)
    root.mainloop()
