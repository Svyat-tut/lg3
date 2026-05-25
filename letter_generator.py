from docx import Document
from docx.shared import Pt, Inches
from docx.enum.text import WD_ALIGN_PARAGRAPH
import os
from datetime import datetime


class Attachment:
    """Класс для представления приложения к письму"""
    def __init__(self, title, content, page_count=1):
        """
        Args:
            title (str): Заголовок приложения
            content (str): Текст приложения
            page_count (int): Количество листов/страниц приложения
        """
        self.title = title
        self.content = content
        self.page_count = page_count


class LetterGenerator:
    def __init__(self, template_path="template.docx"):
        self.template_path = template_path
        self.output_dir = "generated_letters"
        
        # Создаём директорию для сохранения, если её нет
        if not os.path.exists(self.output_dir):
            os.makedirs(self.output_dir)
    
    def generate(self, replacements, attachments=None):
        """
        Генерирует письмо на основе шаблона с заменой плейсхолдеров и приложениями
        
        Args:
            replacements (dict): Словарь {плейсхолдер: значение}
            attachments (list): Список объектов Attachment
            
        Returns:
            str: Путь к созданному файлу
        """
        if attachments is None:
            attachments = []
        
        # Загружаем документ
        doc = Document(self.template_path)
        
        # Заменяем плейсхолдеры в параграфах
        self._replace_in_paragraphs(doc, replacements)
        
        # Заменяем плейсхолдеры в таблицах
        self._replace_in_tables(doc, replacements)
        
        # Заменяем плейсхолдеры в колонтитулах
        self._replace_in_headers_footers(doc, replacements)
        
        # Добавляем приложения перед подписью
        if attachments:
            self._add_attachments_section(doc, attachments)
        
        # Генерируем имя выходного файла
        timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
        output_filename = f"letter_{timestamp}.docx"
        output_path = os.path.join(self.output_dir, output_filename)
        
        # Сохраняем документ
        doc.save(output_path)
        
        return output_path
    
    def _replace_in_paragraphs(self, doc, replacements):
        """Заменяет плейсхолдеры в параграфах"""
        for paragraph in doc.paragraphs:
            for placeholder, value in replacements.items():
                if placeholder in paragraph.text:
                    self._replace_text_in_paragraph(paragraph, placeholder, value)
    
    def _replace_in_tables(self, doc, replacements):
        """Заменяет плейсхолдеры в таблицах"""
        for table in doc.tables:
            for row in table.rows:
                for cell in row.cells:
                    for paragraph in cell.paragraphs:
                        for placeholder, value in replacements.items():
                            if placeholder in paragraph.text:
                                self._replace_text_in_paragraph(paragraph, placeholder, value)
    
    def _replace_in_headers_footers(self, doc, replacements):
        """Заменяет плейсхолдеры в колонтитулах"""
        # Обрабатываем заголовки
        for section in doc.sections:
            header = section.header
            for paragraph in header.paragraphs:
                for placeholder, value in replacements.items():
                    if placeholder in paragraph.text:
                        self._replace_text_in_paragraph(paragraph, placeholder, value)
            
            # Обрабатываем нижние колонтитулы
            footer = section.footer
            for paragraph in footer.paragraphs:
                for placeholder, value in replacements.items():
                    if placeholder in paragraph.text:
                        self._replace_text_in_paragraph(paragraph, placeholder, value)
    
    def _replace_text_in_paragraph(self, paragraph, placeholder, replacement_value):
        """
        Безопасная замена текста в параграфе
        
        Если плейсхолдер разбит на несколько runs, объединяет их
        """
        if placeholder not in paragraph.text:
            return
        
        # Проверяем, находится ли весь плейсхолдер в одном run
        for i, run in enumerate(paragraph.runs):
            if placeholder in run.text:
                run.text = run.text.replace(placeholder, replacement_value)
                return
        
        # Если плейсхолдер разбит на несколько runs, объединяем текст
        full_text = "".join([run.text for run in paragraph.runs])
        
        if placeholder in full_text:
            # Заменяем плейсхолдер
            new_text = full_text.replace(placeholder, replacement_value)
            
            # Очищаем все runs
            for run in paragraph.runs:
                run.text = ""
            
            # Добавляем новый текст в первый run
            if paragraph.runs:
                paragraph.runs[0].text = new_text
            else:
                paragraph.text = new_text
    
    def _add_attachments_section(self, doc, attachments):
        """
        Добавляет раздел с приложениями в конец документа перед подписью
        """
        # Добавляем пустую строку
        doc.add_paragraph()
        
        # Заголовок секции приложений
        attachments_header = doc.add_paragraph()
        attachments_header_run = attachments_header.add_run("Приложение:")
        attachments_header_run.font.bold = True
        
        # Список приложений с количеством листов
        for i, attachment in enumerate(attachments, 1):
            if len(attachments) == 1:
                attachment_item = doc.add_paragraph(
                    f"{attachment.title} на {attachment.page_count} л.",
                    style='List Number'
                )
            else:
                attachment_item = doc.add_paragraph(
                    f"{attachment.title} на {attachment.page_count} л.",
                    style='List Number'
                )
        
        # Добавляем разделитель страницы перед приложениями
        doc.add_page_break()
        
        # Добавляем каждое приложение
        for i, attachment in enumerate(attachments, 1):
            # Заголовок приложения
            attachment_header = doc.add_paragraph()
            attachment_header.alignment = WD_ALIGN_PARAGRAPH.CENTER
            
            if len(attachments) == 1:
                header_text = "Приложение"
            else:
                header_text = f"Приложение {i}"
            
            header_run = attachment_header.add_run(header_text)
            header_run.font.bold = True
            
            # Заголовок содержания приложения
            title_para = doc.add_paragraph()
            title_para.alignment = WD_ALIGN_PARAGRAPH.CENTER
            title_run = title_para.add_run(attachment.title)
            title_run.font.bold = True
            title_run.font.size = Pt(12)
            
            # Пустая строка
            doc.add_paragraph()
            
            # Содержание приложения (многострочный текст)
            content_lines = attachment.content.split('\n')
            for line in content_lines:
                if line.strip():
                    doc.add_paragraph(line)
            
            # Пустая строка после приложения
            doc.add_paragraph()
            
            # Разделитель для следующего приложения
            if i < len(attachments):
                doc.add_page_break()
