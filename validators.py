"""Модуль для валидации данных письма"""
import re
from datetime import datetime

class LetterValidator:
    """Класс для валидации полей письма"""
    
    # Константы для валидации
    MIN_RECIPIENT_NAME_LENGTH = 2
    MIN_SUBJECT_LENGTH = 3
    MIN_BODY_LENGTH = 10
    MIN_ATTACHMENT_TITLE_LENGTH = 3
    MIN_ATTACHMENT_CONTENT_LENGTH = 5
    
    @staticmethod
    def validate_recipient_name(name: str) -> tuple:
        """
        Валидирует ФИО получателя
        Returns: (is_valid, error_message)
        """
        if not name or not name.strip():
            return False, "ФИО получателя не может быть пустым"
        if len(name.strip()) < LetterValidator.MIN_RECIPIENT_NAME_LENGTH:
            return False, "ФИО должно содержать минимум 2 символа"
        return True, ""
    
    @staticmethod
    def validate_recipient_post(post: str) -> tuple:
        """
        Валидирует должность получателя
        Returns: (is_valid, error_message)
        """
        if not post or not post.strip():
            return False, "Должность не может быть пустой"
        return True, ""
    
    @staticmethod
    def validate_recipient_org(org: str) -> tuple:
        """
        Валидирует организацию получателя
        Returns: (is_valid, error_message)
        """
        if not org or not org.strip():
            return False, "Организация не может быть пустой"
        return True, ""
    
    @staticmethod
    def validate_letter_subject(subject: str) -> tuple:
        """
        Валидирует тему письма
        Returns: (is_valid, error_message)
        """
        if not subject or not subject.strip():
            return False, "⚠ Тема письма не может быть пустой"
        if len(subject.strip()) < LetterValidator.MIN_SUBJECT_LENGTH:
            return False, "⚠ Тема должна содержать минимум 3 символа"
        return True, ""
    
    @staticmethod
    def validate_letter_body(body: str) -> tuple:
        """
        Валидирует основной текст письма
        Returns: (is_valid, error_message)
        """
        if not body or not body.strip():
            return False, "⚠ Текст письма не может быть пустым"
        if len(body.strip()) < LetterValidator.MIN_BODY_LENGTH:
            return False, "⚠ Текст должен содержать минимум 10 символов"
        return True, ""
    
    @staticmethod
    def validate_letter_date(date_str: str) -> tuple:
        """
        Валидирует дату письма (формат: DD.MM.YYYY или DD/MM/YYYY)
        Returns: (is_valid, error_message, date_object)
        """
        if not date_str or not date_str.strip():
            return False, "Дата не может быть пустой", None
        
        date_str = date_str.strip()
        
        # Проверяем форматы DD.MM.YYYY или DD/MM/YYYY
        for date_format in ('%d.%m.%Y', '%d/%m/%Y'):
            try:
                date_obj = datetime.strptime(date_str, date_format)
                # Проверяем, что дата не в будущем
                if date_obj > datetime.now():
                    return False, "Дата не может быть в будущем", None
                return True, "", date_obj
            except ValueError:
                continue
        
        return False, "Неверный формат даты. Используйте DD.MM.YYYY или DD/MM/YYYY", None
    
    @staticmethod
    def validate_attachment_title(title: str) -> tuple:
        """
        Валидирует заголовок приложения
        Returns: (is_valid, error_message)
        """
        if not title or not title.strip():
            return False, "Заголовок приложения не может быть пустым"
        if len(title.strip()) < LetterValidator.MIN_ATTACHMENT_TITLE_LENGTH:
            return False, "Заголовок должен содержать минимум 3 символа"
        return True, ""
    
    @staticmethod
    def validate_attachment_content(content: str) -> tuple:
        """
        Валидирует содержимое приложения
        Returns: (is_valid, error_message)
        """
        if not content or not content.strip():
            return False, "Содержимое приложения не может быть пустым"
        if len(content.strip()) < LetterValidator.MIN_ATTACHMENT_CONTENT_LENGTH:
            return False, "Содержимое должно содержать минимум 5 символов"
        return True, ""
    
    @staticmethod
    def validate_attachment_page_count(page_count: int) -> tuple:
        """
        Валидирует количество листов приложения
        Returns: (is_valid, error_message)
        """
        if page_count < 1:
            return False, "Количество листов должно быть минимум 1"
        if page_count > 999:
            return False, "Количество листов не может превышать 999"
        return True, ""
    
    @staticmethod
    def validate_letter_data(recipient_name: str, recipient_post: str,
                             recipient_org: str, subject: str, body: str, date_str: str = "") -> dict:
        """
        Полная валидация всех основных полей письма
        Returns: dict с результатами валидации каждого поля
        """
        results = {}
        
        results['recipient_name'] = LetterValidator.validate_recipient_name(recipient_name)
        results['recipient_post'] = LetterValidator.validate_recipient_post(recipient_post)
        results['recipient_org'] = LetterValidator.validate_recipient_org(recipient_org)
        results['subject'] = LetterValidator.validate_letter_subject(subject)
        results['body'] = LetterValidator.validate_letter_body(body)
        
        if date_str.strip():
            valid, error, _ = LetterValidator.validate_letter_date(date_str)
            results['date'] = (valid, error)
        
        return results
    
    @staticmethod
    def is_all_valid(validation_results: dict) -> bool:
        """
        Проверяет, валидны ли все поля
        Returns: True если все поля валидны
        """
        return all(result[0] for result in validation_results.values())
