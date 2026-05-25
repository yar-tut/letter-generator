from docx import Document
from docx.oxml import parse_xml
from docx.oxml.ns import nsdecls
import os
from datetime import datetime
import shutil


class LetterGenerator:
    def __init__(self, template_path="template.docx"):
        self.template_path = template_path
        self.output_dir = "generated_letters"
        
        # Создаём директорию для сохранения, если её нет
        if not os.path.exists(self.output_dir):
            os.makedirs(self.output_dir)
    
    def generate(self, replacements):
        """
        Генерирует письмо на основе шаблона с заменой плейсхолдеров
        
        Args:
            replacements (dict): Словарь {плейсхолдер: значение}
            
        Returns:
            str: Путь к созданному файлу
        """
        
        # Загружаем документ
        doc = Document(self.template_path)
        
        # Заменяем плейсхолдеры в параграфах
        self._replace_in_paragraphs(doc, replacements)
        
        # Заменяем плейсхолдеры в таблицах
        self._replace_in_tables(doc, replacements)
        
        # Заменяем плейсхолдеры в колонтитулах
        self._replace_in_headers_footers(doc, replacements)
        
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
