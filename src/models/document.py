# src/models/document.py
"""Модели данных для документов"""

from dataclasses import dataclass, field
from datetime import datetime
from typing import Optional, Dict, Any
from pathlib import Path

@dataclass
class DirectumDocument:
    """Модель документа из Директума"""
    
    # Основные поля
    zakazchik: str = ""
    initiator: str = ""
    kontragent: str = ""
    our_organization: str = ""
    category: str = ""
    subject: str = ""
    amount_str: str = ""
    
    # Дополнительные поля
    employee: str = ""
    consumer: str = ""
    currency: str = "RUB"
    price: str = ""
    volume: str = ""
    delivery_terms: str = ""
    responsibility: str = ""
    prepayment_percent: str = ""
    prepayment_amount: str = ""
    delay_payment: str = ""
    delay_days: str = ""
    penalty: str = ""
    penalty_percent: str = ""
    contact_person: str = ""
    legal_address: str = ""
    phones: str = ""
    email: str = ""
    comments: str = ""
    
    # Метаданные
    file_path: Optional[Path] = None
    directum_link: str = ""
    parse_date: datetime = field(default_factory=datetime.now)
    
    # Вычисляемые поля
    amount: float = 0.0
    regulation: str = "Не определен"
    status: str = "Новая"
    month: str = field(default_factory=lambda: datetime.now().strftime('%Y-%m'))
    
    @classmethod
    def from_dict(cls, data: Dict[str, str], file_path: Optional[Path] = None) -> 'DirectumDocument':
        """Создает документ из словаря"""
        return cls(
            zakazchik=data.get('Заказчик', ''),
            initiator=data.get('Инициатор', ''),
            kontragent=data.get('Контрагент', ''),
            our_organization=data.get('Наша организация', ''),
            category=data.get('Категория', ''),
            subject=data.get('Предмет договора', ''),
            amount_str=data.get('Сумма договора, руб.', ''),
            employee=data.get('Сотрудник, ведущий сделку', ''),
            consumer=data.get('Потребитель (хозяйство)', ''),
            currency=data.get('Валюта', 'RUB'),
            price=data.get('Цена, руб.', ''),
            volume=data.get('Объем', ''),
            delivery_terms=data.get('Условия поставки', ''),
            responsibility=data.get('Ответственность', ''),
            prepayment_percent=data.get('% предоплаты', ''),
            prepayment_amount=data.get('Сумма предоплаты, руб.', ''),
            delay_payment=data.get('Есть отсрочка платежа', ''),
            delay_days=data.get('Количество дней отсрочки', ''),
            penalty=data.get('Штраф к оплате', ''),
            penalty_percent=data.get('% пени к оплате за каждый день просрочки', ''),
            contact_person=data.get('Контакт', ''),
            legal_address=data.get('Юр. Адрес', ''),
            phones=data.get('Телефоны', ''),
            email=data.get('Эл. почта', ''),
            comments=data.get('Комментарии', ''),
            file_path=file_path
        )
    
    def to_excel_row(self) -> list:
        """Преобразует в строку для Excel"""
        return [
            self.month,
            self.directum_link,
            self.zakazchik,
            self.initiator,
            self.kontragent,
            self.our_organization,
            self.category,
            self.subject,
            self.amount_str,
            self.regulation,
            self.status
        ]
    
    def validate(self) -> tuple[bool, list[str]]:
        """Валидирует документ"""
        errors = []
        
        # Обязательные поля
        if not self.zakazchik:
            errors.append("Отсутствует заказчик")
        if not self.kontragent:
            errors.append("Отсутствует контрагент")
        
        # Проверка суммы
        if self.amount_str and self.amount <= 0:
            errors.append(f"Некорректная сумма: {self.amount_str}")
        
        return len(errors) == 0, errors