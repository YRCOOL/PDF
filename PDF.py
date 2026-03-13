# app.py - Улучшенная версия с анимациями (сохранен оригинальный дизайн)
import os
import re
import io
import json
import hashlib
import tempfile
from pathlib import Path
from datetime import datetime
from typing import List, Dict, Any, Optional
from contextlib import asynccontextmanager

# FastAPI и связанные библиотеки
from fastapi import FastAPI, Request, UploadFile, File, Form, HTTPException, BackgroundTasks
from fastapi.responses import Response, FileResponse
from fastapi.staticfiles import StaticFiles
from fastapi.templating import Jinja2Templates
from fastapi.middleware.cors import CORSMiddleware
from pydantic import BaseModel, Field
from pydantic_settings import BaseSettings

# Обработка документов
from docx import Document
import pdfkit

# Логирование
from loguru import logger
import sys

# Настройка логов
logger.remove()
logger.add(
    sys.stdout,
    format="<green>{time:YYYY-MM-DD HH:mm:ss}</green> | <level>{level: <8}</level> | <cyan>{name}</cyan>:<cyan>{function}</cyan>:<cyan>{line}</cyan> - <level>{message}</level>",
    level="INFO",
    colorize=True
)

# Создаем папку для логов
os.makedirs("logs", exist_ok=True)
logger.add(
    "logs/app.log",
    rotation="500 MB",
    retention="10 days",
    format="{time:YYYY-MM-DD HH:mm:ss} | {level: <8} | {name}:{function}:{line} - {message}",
    level="DEBUG"
)

# ==================== НАСТРОЙКИ ====================
class Settings(BaseSettings):
    """Настройки приложения"""
    APP_NAME: str = "DOCX to PDF Generator"
    APP_VERSION: str = "1.0.0"
    DEBUG: bool = True
    MAX_FILE_SIZE: int = 5 * 1024 * 1024  # 5 MB
    ALLOWED_EXTENSIONS: set = {".docx"}
    TEMP_DIR: str = "temp"
    UPLOAD_DIR: str = "uploads"
    
    class Config:
        env_file = ".env"
        extra = "ignore"

settings = Settings()

# Создаем необходимые директории
os.makedirs(settings.UPLOAD_DIR, exist_ok=True)
os.makedirs(settings.TEMP_DIR, exist_ok=True)
os.makedirs("app/static/css", exist_ok=True)
os.makedirs("app/static/js", exist_ok=True)
os.makedirs("app/templates", exist_ok=True)
os.makedirs("fixtures", exist_ok=True)

# ==================== СХЕМЫ ====================
class TemplateParseResponse(BaseModel):
    """Схема для ответа парсинга шаблона"""
    variables: List[str] = Field(..., description="Список переменных в шаблоне")
    count: int = Field(..., description="Количество переменных")
    filename: str = Field(..., description="Имя файла")

# ==================== СЕРВИСЫ ====================
class DocxProcessor:
    """Сервис для обработки DOCX файлов"""
    
    @staticmethod
    def extract_variables(docx_content: bytes) -> List[str]:
        try:
            doc = Document(io.BytesIO(docx_content))
            variables = set()
            pattern = r'\{\{\s*([a-zA-Z_][a-zA-Z0-9_]*)\s*\}\}'
            
            for paragraph in doc.paragraphs:
                matches = re.findall(pattern, paragraph.text)
                variables.update(matches)
            
            for table in doc.tables:
                for row in table.rows:
                    for cell in row.cells:
                        matches = re.findall(pattern, cell.text)
                        variables.update(matches)
            
            logger.info(f"Найдено переменных: {len(variables)}")
            return sorted(list(variables))
            
        except Exception as e:
            logger.error(f"Ошибка при извлечении переменных: {str(e)}")
            raise
    
    @staticmethod
    def fill_template(docx_content: bytes, variables: Dict[str, Any]) -> bytes:
        try:
            doc = Document(io.BytesIO(docx_content))
            pattern = r'\{\{\s*([a-zA-Z_][a-zA-Z0-9_]*)\s*\}\}'
            
            for paragraph in doc.paragraphs:
                DocxProcessor._replace_in_text(paragraph, variables, pattern)
            
            for table in doc.tables:
                for row in table.rows:
                    for cell in row.cells:
                        for paragraph in cell.paragraphs:
                            DocxProcessor._replace_in_text(paragraph, variables, pattern)
            
            output = io.BytesIO()
            doc.save(output)
            output.seek(0)
            
            logger.info("Шаблон успешно заполнен")
            return output.getvalue()
            
        except Exception as e:
            logger.error(f"Ошибка при заполнении шаблона: {str(e)}")
            raise
    
    @staticmethod
    def _replace_in_text(paragraph, variables: Dict[str, Any], pattern: str):
        full_text = paragraph.text
        for var_name, value in variables.items():
            full_text = full_text.replace(f"{{{{ {var_name} }}}}", str(value))
            full_text = full_text.replace(f"{{{{{var_name}}}}}", str(value))
        
        for run in paragraph.runs:
            run.text = ""
        if paragraph.runs:
            paragraph.runs[0].text = full_text
        else:
            paragraph.add_run(full_text)

class PdfConverter:
    """Сервис для конвертации DOCX в PDF"""
    
    def __init__(self):
        self.config = None
        self._setup_wkhtmltopdf()
    
    def _setup_wkhtmltopdf(self):
        possible_paths = [
            r'C:\Program Files\wkhtmltopdf\bin\wkhtmltopdf.exe',
            r'C:\Program Files (x86)\wkhtmltopdf\bin\wkhtmltopdf.exe',
            '/usr/local/bin/wkhtmltopdf',
            '/usr/bin/wkhtmltopdf',
        ]
        
        for path in possible_paths:
            if os.path.exists(path):
                try:
                    self.config = pdfkit.configuration(wkhtmltopdf=path)
                    logger.info(f"wkhtmltopdf найден по пути: {path}")
                    return
                except:
                    continue
        
        logger.warning("wkhtmltopdf не найден. PDF конвертация может не работать.")
    
    def convert_to_pdf(self, docx_content: bytes) -> bytes:
        temp_files = []
        
        try:
            timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
            
            docx_path = os.path.join(settings.TEMP_DIR, f"doc_{timestamp}.docx")
            with open(docx_path, 'wb') as f:
                f.write(docx_content)
            temp_files.append(docx_path)
            
            doc = Document(docx_path)
            
            html_path = os.path.join(settings.TEMP_DIR, f"doc_{timestamp}.html")
            html_content = self._docx_to_html(doc)
            
            with open(html_path, 'w', encoding='utf-8') as f:
                f.write(html_content)
            temp_files.append(html_path)
            
            pdf_path = os.path.join(settings.TEMP_DIR, f"doc_{timestamp}.pdf")
            temp_files.append(pdf_path)
            
            options = {
                'encoding': "UTF-8",
                'page-size': 'A4',
                'margin-top': '20mm',
                'margin-right': '20mm',
                'margin-bottom': '20mm',
                'margin-left': '20mm',
                'footer-center': '[page]',
                'enable-local-file-access': None,
                'quiet': '',
                'no-outline': None,
                'disable-smart-shrinking': None,
                'print-media-type': None
            }
            
            try:
                if self.config:
                    pdfkit.from_file(html_path, pdf_path, options=options, configuration=self.config)
                else:
                    pdfkit.from_file(html_path, pdf_path, options=options)
                    
                logger.info(f"PDF создан: {pdf_path}")
                
            except Exception as e:
                error_msg = f"Ошибка wkhtmltopdf: {str(e)}"
                logger.error(error_msg)
                raise Exception(error_msg)
            
            with open(pdf_path, 'rb') as f:
                pdf_content = f.read()
            
            logger.info(f"PDF успешно создан, размер: {len(pdf_content)} байт")
            return pdf_content
            
        except Exception as e:
            logger.error(f"Ошибка при конвертации в PDF: {str(e)}")
            raise
        finally:
            for file_path in temp_files:
                try:
                    if os.path.exists(file_path):
                        os.unlink(file_path)
                except Exception as e:
                    logger.warning(f"Не удалось удалить {file_path}: {str(e)}")
    
    def _docx_to_html(self, doc) -> str:
        html_parts = []
        html_parts.append('''<!DOCTYPE html>
<html>
<head>
    <meta charset="UTF-8">
    <meta http-equiv="Content-Type" content="text/html; charset=utf-8">
    <style>
        body { 
            font-family: 'Arial', 'Helvetica', sans-serif; 
            line-height: 1.6;
            margin: 2cm;
            font-size: 12pt;
        }
        h1 { font-size: 24pt; margin: 20pt 0 10pt; }
        h2 { font-size: 20pt; margin: 15pt 0 8pt; }
        h3 { font-size: 18pt; margin: 12pt 0 6pt; }
        p { margin: 8pt 0; }
        table { border-collapse: collapse; width: 100%; margin: 15pt 0; }
        td, th { border: 1px solid #ddd; padding: 8pt; text-align: left; }
        th { background-color: #f5f5f5; font-weight: bold; }
    </style>
</head>
<body>
''')
        
        for paragraph in doc.paragraphs:
            if paragraph.text.strip():
                style = paragraph.style.name.lower() if paragraph.style else ''
                text = paragraph.text
                
                if 'heading 1' in style:
                    html_parts.append(f'<h1>{text}</h1>')
                elif 'heading 2' in style:
                    html_parts.append(f'<h2>{text}</h2>')
                elif 'heading' in style:
                    html_parts.append(f'<h3>{text}</h3>')
                else:
                    html_parts.append(f'<p>{text}</p>')
        
        for table in doc.tables:
            html_parts.append('<table>')
            for i, row in enumerate(table.rows):
                html_parts.append('<tr>')
                for cell in row.cells:
                    cell_text = cell.text.strip()
                    if i == 0:
                        html_parts.append(f'<th>{cell_text}</th>')
                    else:
                        html_parts.append(f'<td>{cell_text}</td>')
                html_parts.append('</tr>')
            html_parts.append('</table>')
        
        html_parts.append('</body></html>')
        return '\n'.join(html_parts)

class FileManager:
    """Сервис для управления файлами"""
    
    def __init__(self):
        self.upload_dir = Path(settings.UPLOAD_DIR)
        self.temp_dir = Path(settings.TEMP_DIR)
    
    async def save_upload(self, file: UploadFile) -> tuple[str, bytes]:
        if not file.filename.lower().endswith('.docx'):
            raise HTTPException(status_code=400, detail="Допустимы только файлы .docx")
        
        content = await file.read()
        if len(content) > settings.MAX_FILE_SIZE:
            raise HTTPException(status_code=400, detail=f"Размер файла превышает {settings.MAX_FILE_SIZE // 1024 // 1024} MB")
        
        file_hash = hashlib.md5(content).hexdigest()[:8]
        timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
        
        clean_filename = re.sub(r'[^\x00-\x7F]+', '', file.filename)
        if not clean_filename:
            clean_filename = "document.docx"
        
        unique_filename = f"{timestamp}_{file_hash}_{clean_filename}"
        
        file_path = self.upload_dir / unique_filename
        with open(file_path, 'wb') as f:
            f.write(content)
        
        logger.info(f"Файл сохранен: {unique_filename}")
        return unique_filename, content
    
    def get_file_path(self, filename: str) -> Path:
        return self.upload_dir / filename
    
    def cleanup_temp(self, file_paths: list[str]):
        for path in file_paths:
            try:
                path = Path(path)
                if path.exists():
                    path.unlink()
            except Exception as e:
                logger.warning(f"Не удалось удалить {path}: {e}")

# ==================== УЛУЧШЕННЫЙ CSS С АНИМАЦИЯМИ (сохранен оригинальный дизайн) ====================
def create_static_files():
    """Создание статических файлов с добавлением анимаций"""
    
    # CSS файл - сохранен оригинальный дизайн, добавлены анимации
    css_content = """:root {
    --primary-color: #4361ee;
    --secondary-color: #3f37c9;
    --success-color: #4cc9f0;
    --danger-color: #f72585;
    --warning-color: #f8961e;
    --light-bg: #f8f9fa;
    --dark-text: #212529;
}

* {
    margin: 0;
    padding: 0;
    box-sizing: border-box;
}

body {
    font-family: 'Inter', sans-serif;
    background: linear-gradient(135deg, #667eea 0%, #764ba2 100%);
    min-height: 100vh;
    color: var(--dark-text);
    overflow-x: hidden;
    position: relative;
}

/* Анимированный фон - улучшен */
.animated-bg {
    position: fixed;
    top: 0;
    left: 0;
    width: 100%;
    height: 100%;
    z-index: -1;
    overflow: hidden;
}

.gradient-circle {
    position: absolute;
    border-radius: 50%;
    filter: blur(80px);
    opacity: 0.3;
    animation: float 20s infinite ease-in-out;
}

.circle-1 {
    width: 500px;
    height: 500px;
    background: linear-gradient(135deg, #667eea, #764ba2);
    top: -250px;
    right: -100px;
    animation-delay: 0s;
}

.circle-2 {
    width: 600px;
    height: 600px;
    background: linear-gradient(135deg, #f093fb, #f5576c);
    bottom: -300px;
    left: -200px;
    animation-delay: 5s;
}

.circle-3 {
    width: 400px;
    height: 400px;
    background: linear-gradient(135deg, #4facfe, #00f2fe);
    top: 50%;
    left: 50%;
    transform: translate(-50%, -50%);
    animation-delay: 10s;
}

@keyframes float {
    0%, 100% {
        transform: translate(0, 0) scale(1);
    }
    33% {
        transform: translate(50px, -50px) scale(1.1);
    }
    66% {
        transform: translate(-30px, 30px) scale(0.9);
    }
}

/* Навигация - с анимацией появления */
.navbar {
    background: rgba(255, 255, 255, 0.95);
    backdrop-filter: blur(10px);
    box-shadow: 0 2px 20px rgba(0, 0, 0, 0.1);
    animation: slideDown 0.8s ease-out;
}

@keyframes slideDown {
    from {
        transform: translateY(-100%);
        opacity: 0;
    }
    to {
        transform: translateY(0);
        opacity: 1;
    }
}

.navbar-brand {
    font-weight: 700;
    font-size: 1.5rem;
    background: linear-gradient(135deg, var(--primary-color), var(--secondary-color));
    -webkit-background-clip: text;
    -webkit-text-fill-color: transparent;
    transition: all 0.3s ease;
}

.navbar-brand:hover {
    transform: scale(1.05);
    filter: drop-shadow(0 0 10px rgba(67, 97, 238, 0.5));
}

/* Анимации */
.fade-in {
    animation: fadeIn 0.8s cubic-bezier(0.4, 0, 0.2, 1);
}

@keyframes fadeIn {
    from {
        opacity: 0;
        transform: translateY(30px);
    }
    to {
        opacity: 1;
        transform: translateY(0);
    }
}

/* Основная карточка - с эффектом появления */
.main-card {
    background: rgba(255, 255, 255, 0.95);
    backdrop-filter: blur(10px);
    border: none;
    border-radius: 20px;
    box-shadow: 0 20px 60px rgba(0, 0, 0, 0.3);
    overflow: hidden;
    transition: all 0.4s cubic-bezier(0.4, 0, 0.2, 1);
    animation: cardAppear 0.8s cubic-bezier(0.4, 0, 0.2, 1);
}

@keyframes cardAppear {
    from {
        opacity: 0;
        transform: scale(0.95) translateY(30px);
    }
    to {
        opacity: 1;
        transform: scale(1) translateY(0);
    }
}

.main-card:hover {
    transform: translateY(-5px);
    box-shadow: 0 25px 70px rgba(0, 0, 0, 0.4);
}

/* Шаги - с анимацией */
.step-header {
    display: flex;
    align-items: center;
    margin-bottom: 30px;
}

.step-number {
    width: 40px;
    height: 40px;
    background: linear-gradient(135deg, var(--primary-color), var(--secondary-color));
    color: white;
    border-radius: 50%;
    display: flex;
    align-items: center;
    justify-content: center;
    font-weight: 700;
    margin-right: 15px;
    animation: pulse 2s infinite;
    box-shadow: 0 0 20px rgba(67, 97, 238, 0.3);
}

@keyframes pulse {
    0%, 100% {
        transform: scale(1);
        box-shadow: 0 0 20px rgba(67, 97, 238, 0.3);
    }
    50% {
        transform: scale(1.1);
        box-shadow: 0 0 30px rgba(67, 97, 238, 0.5);
    }
}

.step-title {
    margin: 0;
    font-weight: 600;
    animation: slideInRight 0.5s ease-out;
}

@keyframes slideInRight {
    from {
        opacity: 0;
        transform: translateX(-20px);
    }
    to {
        opacity: 1;
        transform: translateX(0);
    }
}

/* Область загрузки - улучшена анимация */
.upload-area {
    border: 3px dashed #dee2e6;
    border-radius: 20px;
    padding: 50px;
    text-align: center;
    cursor: pointer;
    transition: all 0.4s cubic-bezier(0.4, 0, 0.2, 1);
    background: rgba(255, 255, 255, 0.5);
    position: relative;
    overflow: hidden;
}

.upload-area::before {
    content: '';
    position: absolute;
    top: 0;
    left: -100%;
    width: 100%;
    height: 100%;
    background: linear-gradient(90deg, transparent, rgba(255, 255, 255, 0.2), transparent);
    transition: left 0.5s ease;
}

.upload-area:hover::before {
    left: 100%;
}

.upload-area:hover, .upload-area.dragover {
    border-color: var(--primary-color);
    background: rgba(67, 97, 238, 0.05);
    transform: scale(1.02) translateY(-5px);
    box-shadow: 0 10px 30px rgba(67, 97, 238, 0.2);
}

.upload-icon {
    font-size: 80px;
    color: var(--primary-color);
    margin-bottom: 20px;
    animation: bounce 2s infinite ease-in-out;
    filter: drop-shadow(0 10px 15px rgba(67, 97, 238, 0.3));
}

@keyframes bounce {
    0%, 100% {
        transform: translateY(0) scale(1);
    }
    50% {
        transform: translateY(-15px) scale(1.1);
    }
}

/* Информация о файле */
.file-info {
    background: rgba(67, 97, 238, 0.1);
    padding: 10px 20px;
    border-radius: 10px;
    display: inline-block;
    animation: slideInUp 0.5s ease-out;
}

@keyframes slideInUp {
    from {
        opacity: 0;
        transform: translateY(20px);
    }
    to {
        opacity: 1;
        transform: translateY(0);
    }
}

/* Форма переменных */
.variables-form {
    background: rgba(255, 255, 255, 0.8);
    border-radius: 15px;
    padding: 20px;
}

/* Элементы переменных с улучшенной анимацией */
.variable-item {
    background: white;
    border-radius: 10px;
    padding: 15px;
    margin-bottom: 15px;
    box-shadow: 0 2px 10px rgba(0, 0, 0, 0.05);
    transition: all 0.3s cubic-bezier(0.4, 0, 0.2, 1);
    animation: slideInItem 0.5s ease-out forwards;
    opacity: 0;
    transform: translateX(-20px);
}

@keyframes slideInItem {
    to {
        opacity: 1;
        transform: translateX(0);
    }
}

.variable-item:hover {
    transform: translateX(10px) scale(1.02);
    box-shadow: 0 8px 25px rgba(67, 97, 238, 0.15);
    border-left: 4px solid var(--primary-color);
}

.variable-label {
    font-weight: 600;
    color: var(--primary-color);
    margin-bottom: 5px;
    display: flex;
    align-items: center;
    gap: 8px;
}

.variable-label i {
    transition: transform 0.3s ease;
}

.variable-item:hover .variable-label i {
    transform: rotate(15deg) scale(1.2);
}

.variable-input {
    border: 2px solid #e9ecef;
    border-radius: 8px;
    padding: 10px 15px;
    width: 100%;
    transition: all 0.3s ease;
}

.variable-input:focus {
    border-color: var(--primary-color);
    box-shadow: 0 0 0 4px rgba(67, 97, 238, 0.2);
    outline: none;
    transform: scale(1.02);
}

/* Индикатор загрузки - улучшен */
.loading-overlay {
    position: fixed;
    top: 0;
    left: 0;
    width: 100%;
    height: 100%;
    background: rgba(255, 255, 255, 0.9);
    backdrop-filter: blur(5px);
    display: none;
    justify-content: center;
    align-items: center;
    z-index: 9999;
    animation: fadeIn 0.3s ease-out;
}

.spinner-container {
    text-align: center;
    position: relative;
}

.spinner-glow {
    position: absolute;
    top: 50%;
    left: 50%;
    transform: translate(-50%, -50%);
    width: 80px;
    height: 80px;
    background: radial-gradient(circle, rgba(67, 97, 238, 0.3) 0%, transparent 70%);
    border-radius: 50%;
    animation: pulseGlow 1.5s infinite ease-in-out;
}

@keyframes pulseGlow {
    0%, 100% {
        transform: translate(-50%, -50%) scale(0.8);
        opacity: 0.3;
    }
    50% {
        transform: translate(-50%, -50%) scale(1.5);
        opacity: 0.8;
    }
}

.loading-text {
    font-size: 18px;
    font-weight: 600;
    color: var(--primary-color);
    margin-top: 20px;
    animation: textPulse 1.5s infinite;
}

@keyframes textPulse {
    0%, 100% {
        opacity: 0.8;
        transform: scale(1);
    }
    50% {
        opacity: 1;
        transform: scale(1.1);
    }
}

/* Информационные карточки - с анимацией */
.info-card {
    background: rgba(255, 255, 255, 0.9);
    backdrop-filter: blur(10px);
    border-radius: 15px;
    padding: 30px;
    text-align: center;
    box-shadow: 0 10px 30px rgba(0, 0, 0, 0.1);
    transition: all 0.4s cubic-bezier(0.4, 0, 0.2, 1);
    height: 100%;
    animation: cardFadeIn 0.8s ease-out forwards;
    opacity: 0;
    transform: translateY(30px);
}

.info-card:nth-child(1) { animation-delay: 0.2s; }
.info-card:nth-child(2) { animation-delay: 0.4s; }
.info-card:nth-child(3) { animation-delay: 0.6s; }

@keyframes cardFadeIn {
    to {
        opacity: 1;
        transform: translateY(0);
    }
}

.info-card:hover {
    transform: translateY(-15px) scale(1.05);
    box-shadow: 0 25px 50px rgba(0, 0, 0, 0.2);
    background: white;
}

.info-card i {
    background: linear-gradient(135deg, var(--primary-color), var(--secondary-color));
    -webkit-background-clip: text;
    -webkit-text-fill-color: transparent;
    transition: all 0.4s ease;
}

.info-card:hover i {
    transform: scale(1.2) rotateY(180deg);
}

/* Кнопки - с улучшенными анимациями */
.btn {
    border-radius: 10px;
    padding: 12px 30px;
    font-weight: 600;
    transition: all 0.4s cubic-bezier(0.4, 0, 0.2, 1);
    position: relative;
    overflow: hidden;
    z-index: 1;
}

.btn::before {
    content: '';
    position: absolute;
    top: 50%;
    left: 50%;
    width: 0;
    height: 0;
    border-radius: 50%;
    background: rgba(255, 255, 255, 0.3);
    transform: translate(-50%, -50%);
    transition: width 0.6s, height 0.6s;
    z-index: -1;
}

.btn:active::before {
    width: 300px;
    height: 300px;
}

.btn::after {
    content: '';
    position: absolute;
    top: 0;
    left: -100%;
    width: 100%;
    height: 100%;
    background: linear-gradient(90deg, transparent, rgba(255, 255, 255, 0.2), transparent);
    transition: left 0.5s ease;
    z-index: -1;
}

.btn:hover::after {
    left: 100%;
}

.btn-primary {
    background: linear-gradient(135deg, var(--primary-color), var(--secondary-color));
    border: none;
}

.btn-primary:hover {
    transform: translateY(-3px) scale(1.05);
    box-shadow: 0 15px 30px rgba(67, 97, 238, 0.4);
}

.btn-success {
    background: linear-gradient(135deg, #4cc9f0, #4361ee);
    border: none;
}

.btn-success:hover {
    transform: translateY(-3px) scale(1.05);
    box-shadow: 0 15px 30px rgba(76, 201, 240, 0.4);
}

.btn-outline-secondary:hover {
    transform: translateY(-3px);
    box-shadow: 0 10px 20px rgba(0, 0, 0, 0.1);
}

/* Уведомления - с анимацией */
.toast-container {
    position: fixed;
    top: 20px;
    right: 20px;
    z-index: 99999;
}

.toast-custom {
    background: white;
    border-radius: 10px;
    padding: 15px 25px;
    margin-bottom: 10px;
    box-shadow: 0 10px 30px rgba(0, 0, 0, 0.2);
    display: flex;
    align-items: center;
    animation: slideInRight 0.5s cubic-bezier(0.4, 0, 0.2, 1);
    border-left: 4px solid;
    transform-origin: right;
}

@keyframes slideInRight {
    from {
        transform: translateX(100%) scale(0.8);
        opacity: 0;
    }
    to {
        transform: translateX(0) scale(1);
        opacity: 1;
    }
}

.toast-success {
    border-left-color: #10b981;
}

.toast-error {
    border-left-color: #ef4444;
}

.toast-warning {
    border-left-color: #f59e0b;
}

.toast-info {
    border-left-color: #3b82f6;
}

.toast-icon {
    margin-right: 15px;
    font-size: 20px;
    animation: toastIcon 1s infinite;
}

@keyframes toastIcon {
    0%, 100% {
        transform: scale(1);
    }
    50% {
        transform: scale(1.2) rotate(5deg);
    }
}

.toast-content {
    flex: 1;
}

.toast-title {
    font-weight: 600;
    margin-bottom: 5px;
}

.toast-message {
    color: #6b7280;
    font-size: 14px;
}

/* Футер */
.footer {
    background: rgba(255, 255, 255, 0.95);
    backdrop-filter: blur(10px);
    margin-top: auto;
    animation: slideUp 0.8s ease-out;
}

@keyframes slideUp {
    from {
        transform: translateY(100%);
        opacity: 0;
    }
    to {
        transform: translateY(0);
        opacity: 1;
    }
}

/* Адаптивность */
@media (max-width: 768px) {
    .upload-area {
        padding: 30px;
    }
    
    .upload-icon {
        font-size: 60px;
    }
    
    .step-header {
        flex-direction: column;
        text-align: center;
    }
    
    .step-number {
        margin-right: 0;
        margin-bottom: 10px;
    }
    
    .display-4 {
        font-size: 2rem;
    }
}

/* Анимация градиентного текста - улучшена */
.gradient-text {
    background: linear-gradient(135deg, #667eea, #764ba2, #4cc9f0, #f72585);
    -webkit-background-clip: text;
    -webkit-text-fill-color: transparent;
    background-size: 300% 300%;
    animation: gradient 8s ease infinite;
}

@keyframes gradient {
    0% {
        background-position: 0% 50%;
    }
    25% {
        background-position: 50% 50%;
    }
    50% {
        background-position: 100% 50%;
    }
    75% {
        background-position: 50% 50%;
    }
    100% {
        background-position: 0% 50%;
    }
}

/* Дополнительные анимации */
@keyframes shake {
    0%, 100% { transform: translateX(0); }
    25% { transform: translateX(-5px); }
    75% { transform: translateX(5px); }
}

.shake {
    animation: shake 0.5s ease-in-out;
}

@keyframes spin {
    from { transform: rotate(0deg); }
    to { transform: rotate(360deg); }
}

.spin {
    animation: spin 2s linear infinite;
}

/* Эффект пульсации для кнопок */
.btn-pulse {
    animation: buttonPulse 2s infinite;
}

@keyframes buttonPulse {
    0%, 100% {
        box-shadow: 0 0 0 0 rgba(67, 97, 238, 0.4);
    }
    50% {
        box-shadow: 0 0 0 15px rgba(67, 97, 238, 0);
    }
}

/* Анимация для загрузки файла */
@keyframes fileUpload {
    0% {
        transform: scale(1);
    }
    50% {
        transform: scale(1.05);
    }
    100% {
        transform: scale(1);
    }
}

.file-upload-animation {
    animation: fileUpload 0.5s ease-in-out;
}"""
    
    with open("app/static/css/style.css", "w", encoding="utf-8") as f:
        f.write(css_content)
    
    # JS файл - добавлены дополнительные анимации
    js_content = """class DocxToPdfGenerator {
    constructor() {
        this.currentFile = null;
        this.variables = [];
        this.initElements();
        this.initEventListeners();
        this.initDragAndDrop();
    }

    initElements() {
        this.uploadArea = document.getElementById('uploadArea');
        this.fileInput = document.getElementById('fileInput');
        this.analyzeBtn = document.getElementById('analyzeBtn');
        this.step1 = document.getElementById('step1');
        this.step2 = document.getElementById('step2');
        this.backBtn = document.getElementById('backBtn');
        this.generateBtn = document.getElementById('generateBtn');
        this.variablesForm = document.getElementById('variablesForm');
        this.loadingOverlay = document.getElementById('loading-overlay');
        this.fileInfo = document.getElementById('fileInfo');
        this.fileName = document.getElementById('fileName');
        this.toastContainer = document.getElementById('toastContainer');
    }

    initEventListeners() {
        this.uploadArea.addEventListener('click', () => this.fileInput.click());
        this.fileInput.addEventListener('change', (e) => this.handleFileSelect(e));
        this.analyzeBtn.addEventListener('click', () => this.analyzeTemplate());
        this.backBtn.addEventListener('click', () => this.goBack());
        this.generateBtn.addEventListener('click', () => this.generatePDF());
    }

    initDragAndDrop() {
        ['dragenter', 'dragover', 'dragleave', 'drop'].forEach(eventName => {
            this.uploadArea.addEventListener(eventName, (e) => {
                e.preventDefault();
                e.stopPropagation();
            });
        });

        this.uploadArea.addEventListener('dragover', () => {
            this.uploadArea.classList.add('dragover');
        });

        this.uploadArea.addEventListener('dragleave', () => {
            this.uploadArea.classList.remove('dragover');
        });

        this.uploadArea.addEventListener('drop', (e) => {
            this.uploadArea.classList.remove('dragover');
            const file = e.dataTransfer.files[0];
            if (file) this.validateAndSetFile(file);
        });
    }

    handleFileSelect(e) {
        const file = e.target.files[0];
        if (file) this.validateAndSetFile(file);
    }

    validateAndSetFile(file) {
        if (!file.name.toLowerCase().endsWith('.docx')) {
            this.showToast('Ошибка', 'Допустимы только файлы .docx', 'error');
            return;
        }

        if (file.size > 5 * 1024 * 1024) {
            this.showToast('Ошибка', 'Размер файла не должен превышать 5 МБ', 'error');
            return;
        }

        this.currentFile = file;
        this.fileName.textContent = file.name;
        this.fileInfo.style.display = 'inline-block';
        this.analyzeBtn.disabled = false;
        
        // Анимация успешной загрузки
        this.uploadArea.style.borderColor = '#10b981';
        this.uploadArea.classList.add('file-upload-animation');
        setTimeout(() => {
            this.uploadArea.classList.remove('file-upload-animation');
        }, 500);
        
        this.showToast('Успешно', 'Файл загружен', 'success');
        
        // Мини-конфетти при загрузке
        this.miniConfetti();
    }

    miniConfetti() {
        for (let i = 0; i < 10; i++) {
            setTimeout(() => {
                const confetti = document.createElement('div');
                confetti.style.cssText = `
                    position: fixed;
                    left: ${Math.random() * 100}%;
                    top: -10px;
                    width: 6px;
                    height: 6px;
                    background: ${['#4361ee', '#3f37c9', '#4cc9f0', '#f72585'][Math.floor(Math.random() * 4)]};
                    border-radius: 50%;
                    z-index: 10000;
                    pointer-events: none;
                `;
                document.body.appendChild(confetti);
                
                confetti.animate([
                    { transform: `translate(0, 0) rotate(0deg)`, opacity: 1 },
                    { transform: `translate(${Math.random() * 200 - 100}px, ${window.innerHeight}px) rotate(${Math.random() * 720}deg)`, opacity: 0 }
                ], {
                    duration: 2000,
                    easing: 'cubic-bezier(0.25,0.46,0.45,0.94)'
                }).onfinish = () => confetti.remove();
            }, i * 100);
        }
    }

    async analyzeTemplate() {
        if (!this.currentFile) return;

        this.showLoading(true);
        
        const formData = new FormData();
        formData.append('file', this.currentFile);

        try {
            const response = await fetch('/api/parse-template', { 
                method: 'POST', 
                body: formData 
            });

            if (!response.ok) {
                const error = await response.json();
                throw new Error(error.detail || 'Ошибка при анализе шаблона');
            }

            const data = await response.json();
            this.variables = data.variables;
            
            if (this.variables.length === 0) {
                this.showToast('Внимание', 'В шаблоне не найдено переменных', 'warning');
            }
            
            this.renderVariablesForm();
            this.transitionToStep2();
            
        } catch (error) {
            this.showToast('Ошибка', error.message, 'error');
        } finally {
            this.showLoading(false);
        }
    }

    renderVariablesForm() {
        if (this.variables.length === 0) {
            this.variablesForm.innerHTML = `
                <div class="alert alert-info text-center fade-in">
                    <i class="fas fa-info-circle me-2"></i>
                    В шаблоне не найдено переменных. PDF будет сгенерирован без изменений.
                </div>
            `;
            return;
        }

        let html = '';
        this.variables.forEach((variable, index) => {
            html += `
                <div class="variable-item" style="animation-delay: ${index * 0.1}s">
                    <div class="variable-label">
                        <i class="fas fa-tag me-2"></i>
                        ${variable}
                    </div>
                    <input type="text" 
                           class="variable-input" 
                           id="var-${variable}"
                           name="${variable}"
                           placeholder="Введите значение для {{ ${variable} }}"
                           autocomplete="off">
                </div>
            `;
        });

        this.variablesForm.innerHTML = html;

        setTimeout(() => {
            const firstInput = this.variablesForm.querySelector('.variable-input');
            if (firstInput) {
                firstInput.focus();
                this.typewriterEffect(firstInput, 'Пример значения');
            }
        }, 500);
    }

    typewriterEffect(input, text) {
        let i = 0;
        input.placeholder = '';
        const typing = setInterval(() => {
            if (i < text.length) {
                input.placeholder += text.charAt(i);
                i++;
            } else {
                clearInterval(typing);
            }
        }, 100);
    }

    transitionToStep2() {
        this.step1.style.display = 'none';
        this.step2.style.display = 'block';
        this.step2.classList.add('fade-in');
        
        setTimeout(() => {
            this.step2.scrollIntoView({ behavior: 'smooth', block: 'center' });
        }, 100);
    }

    goBack() {
        this.step2.style.display = 'none';
        this.step1.style.display = 'block';
        this.step1.classList.add('fade-in');
        this.variables = [];
    }

    async generatePDF() {
        if (!this.currentFile) return;

        const variables = {};
        if (this.variables.length > 0) {
            this.variables.forEach(variable => {
                const input = document.getElementById(`var-${variable}`);
                variables[variable] = input ? input.value : '';
            });
        }

        this.showLoading(true);

        const formData = new FormData();
        formData.append('file', this.currentFile);
        formData.append('variables', JSON.stringify(variables));

        try {
            const response = await fetch('/api/generate-pdf', { 
                method: 'POST', 
                body: formData 
            });

            if (!response.ok) {
                const error = await response.json();
                throw new Error(error.detail || 'Ошибка при генерации PDF');
            }

            const blob = await response.blob();
            const url = window.URL.createObjectURL(blob);
            const a = document.createElement('a');
            a.href = url;
            a.download = this.currentFile.name.replace('.docx', '.pdf');
            document.body.appendChild(a);
            a.click();
            document.body.removeChild(a);
            window.URL.revokeObjectURL(url);

            this.showToast('Успешно', 'PDF успешно сгенерирован', 'success');
            this.confettiEffect();
            
        } catch (error) {
            this.showToast('Ошибка', error.message, 'error');
        } finally {
            this.showLoading(false);
        }
    }

    showLoading(show) {
        if (show) {
            this.loadingOverlay.style.display = 'flex';
            const loadingText = this.loadingOverlay.querySelector('.loading-text');
            const texts = [
                '🔄 Обработка документа...',
                '📄 Анализ шаблона...',
                '✨ Заполнение переменных...',
                '📑 Генерация PDF...',
                '✅ Завершение...'
            ];
            let index = 0;
            
            this.loadingInterval = setInterval(() => {
                index = (index + 1) % texts.length;
                loadingText.textContent = texts[index];
            }, 1500);
        } else {
            this.loadingOverlay.style.display = 'none';
            if (this.loadingInterval) clearInterval(this.loadingInterval);
        }
    }

    showToast(title, message, type = 'info') {
        const toast = document.createElement('div');
        toast.className = `toast-custom toast-${type}`;
        
        const icons = { 
            success: 'fa-check-circle', 
            error: 'fa-exclamation-circle', 
            warning: 'fa-exclamation-triangle', 
            info: 'fa-info-circle' 
        };
        
        toast.innerHTML = `
            <div class="toast-icon">
                <i class="fas ${icons[type]}"></i>
            </div>
            <div class="toast-content">
                <div class="toast-title">${title}</div>
                <div class="toast-message">${message}</div>
            </div>
        `;
        
        this.toastContainer.appendChild(toast);
        
        setTimeout(() => {
            toast.style.animation = 'slideOutRight 0.3s ease-out';
            setTimeout(() => toast.remove(), 300);
        }, 5000);
    }

    confettiEffect() {
        const colors = ['#4361ee', '#3f37c9', '#4cc9f0', '#f72585', '#f8961e', '#06d6a0'];
        
        for (let i = 0; i < 100; i++) {
            setTimeout(() => {
                const confetti = document.createElement('div');
                const size = 5 + Math.random() * 10;
                confetti.style.cssText = `
                    position: fixed;
                    left: ${Math.random() * 100}%;
                    top: -20px;
                    width: ${size}px;
                    height: ${size}px;
                    background: ${colors[Math.floor(Math.random() * colors.length)]};
                    border-radius: ${Math.random() > 0.5 ? '50%' : '2px'};
                    transform: rotate(${Math.random() * 360}deg);
                    z-index: 10000;
                    pointer-events: none;
                    box-shadow: 0 0 5px rgba(255,255,255,0.8);
                `;
                document.body.appendChild(confetti);
                
                confetti.animate([
                    { 
                        transform: `translate(0, 0) rotate(0deg)`,
                        opacity: 1 
                    },
                    { 
                        transform: `translate(${Math.random() * 200 - 100}px, ${window.innerHeight + 100}px) rotate(${Math.random() * 720}deg)`,
                        opacity: 0 
                    }
                ], {
                    duration: 3000 + Math.random() * 2000,
                    easing: 'cubic-bezier(0.25,0.46,0.45,0.94)'
                }).onfinish = () => confetti.remove();
            }, i * 20);
        }
    }
}

document.addEventListener('DOMContentLoaded', () => {
    new DocxToPdfGenerator();
});"""
    
    with open("app/static/js/main.js", "w", encoding="utf-8") as f:
        f.write(js_content)
    
    # HTML шаблон (сохранен оригинальный, добавлены небольшие улучшения)
    html_content = """<!DOCTYPE html>
<html lang="ru">
<head>
    <meta charset="UTF-8">
    <meta name="viewport" content="width=device-width, initial-scale=1.0">
    <title>DOCX to PDF Generator</title>
    <link href="https://cdn.jsdelivr.net/npm/bootstrap@5.3.2/dist/css/bootstrap.min.css" rel="stylesheet">
    <link rel="stylesheet" href="https://cdnjs.cloudflare.com/ajax/libs/font-awesome/6.4.2/css/all.min.css">
    <link href="https://fonts.googleapis.com/css2?family=Inter:wght@400;500;600;700&display=swap" rel="stylesheet">
    <link rel="stylesheet" href="/static/css/style.css">
</head>
<body>
    <!-- Анимированный фон -->
    <div class="animated-bg">
        <div class="gradient-circle circle-1"></div>
        <div class="gradient-circle circle-2"></div>
        <div class="gradient-circle circle-3"></div>
    </div>

    <!-- Навигация -->
    <nav class="navbar navbar-expand-lg">
        <div class="container">
            <a class="navbar-brand" href="/">
                <i class="fas fa-file-pdf me-2"></i>
                DOCX to PDF Generator
            </a>
            <div class="ms-auto">
                <a href="/docs" class="btn btn-outline-primary" target="_blank">
                    <i class="fas fa-code me-2"></i>API Документация
                </a>
            </div>
        </div>
    </nav>

    <!-- Основной контент -->
    <div class="container mt-5">
        <div class="row justify-content-center">
            <div class="col-lg-10">
                <!-- Заголовок -->
                <div class="text-center mb-5 fade-in">
                    <h1 class="display-4 fw-bold gradient-text">
                        Генератор PDF из DOCX
                    </h1>
                    <p class="lead text-muted">
                        Загрузите шаблон DOCX с переменными {{ variable }}, 
                        заполните форму и получите готовый PDF
                    </p>
                </div>

                <!-- Индикатор загрузки -->
                <div id="loading-overlay" class="loading-overlay">
                    <div class="spinner-container">
                        <div class="spinner-glow"></div>
                        <div class="spinner-border text-primary" role="status">
                            <span class="visually-hidden">Загрузка...</span>
                        </div>
                        <div class="loading-text mt-3">Обработка документа...</div>
                    </div>
                </div>

                <!-- Основная карточка -->
                <div class="card main-card fade-in">
                    <div class="card-body p-5">
                        <!-- Шаг 1: Загрузка файла -->
                        <div id="step1" class="step active">
                            <div class="step-header">
                                <span class="step-number">1</span>
                                <h3 class="step-title">Загрузите DOCX шаблон</h3>
                            </div>
                            
                            <div class="upload-area" id="uploadArea">
                                <input type="file" id="fileInput" accept=".docx" hidden>
                                <i class="fas fa-cloud-upload-alt upload-icon"></i>
                                <h4>Перетащите файл сюда или нажмите для выбора</h4>
                                <p class="text-muted">Поддерживаются только файлы .docx до 5 МБ</p>
                                <div id="fileInfo" class="file-info mt-3" style="display: none;">
                                    <i class="fas fa-file-word me-2"></i>
                                    <span id="fileName"></span>
                                </div>
                            </div>
                            
                            <div class="text-center mt-4">
                                <button class="btn btn-primary btn-lg" id="analyzeBtn" disabled>
                                    <i class="fas fa-search me-2"></i>
                                    Анализировать шаблон
                                </button>
                            </div>
                        </div>

                        <!-- Шаг 2: Форма заполнения -->
                        <div id="step2" class="step" style="display: none;">
                            <div class="step-header">
                                <span class="step-number">2</span>
                                <h3 class="step-title">Заполните переменные</h3>
                            </div>
                            
                            <div id="variablesForm" class="variables-form mt-4">
                                <!-- Динамически заполняется JS -->
                            </div>
                            
                            <div class="d-flex justify-content-between mt-4">
                                <button class="btn btn-outline-secondary" id="backBtn">
                                    <i class="fas fa-arrow-left me-2"></i>
                                    Назад
                                </button>
                                <button class="btn btn-success btn-lg" id="generateBtn">
                                    <i class="fas fa-file-pdf me-2"></i>
                                    Сгенерировать PDF
                                </button>
                            </div>
                        </div>
                    </div>
                </div>

                <!-- Уведомления -->
                <div id="toastContainer" class="toast-container"></div>
            </div>
        </div>
    </div>

    <!-- Информация о формате -->
    <div class="container mt-5">
        <div class="row g-4">
            <div class="col-md-4 fade-in">
                <div class="info-card">
                    <i class="fas fa-tag fa-2x text-primary mb-3"></i>
                    <h5>Формат переменных</h5>
                    <p>Используйте {{ variable_name }} в тексте документа для обозначения мест заполнения</p>
                </div>
            </div>
            <div class="col-md-4 fade-in">
                <div class="info-card">
                    <i class="fas fa-language fa-2x text-primary mb-3"></i>
                    <h5>Поддержка кириллицы</h5>
                    <p>Полная поддержка русского языка в итоговом PDF документе</p>
                </div>
            </div>
            <div class="col-md-4 fade-in">
                <div class="info-card">
                    <i class="fas fa-shield-alt fa-2x text-primary mb-3"></i>
                    <h5>Безопасность</h5>
                    <p>Все временные файлы автоматически удаляются после обработки</p>
                </div>
            </div>
        </div>
    </div>

    <!-- Footer -->
    <footer class="footer mt-5">
        <div class="container">
            <div class="text-center py-4">
                <p class="mb-0 text-muted">
                    <i class="fas fa-code-branch me-2"></i>
                    DOCX to PDF Generator v1.0.0
                </p>
            </div>
        </div>
    </footer>

    <!-- Скрипты -->
    <script src="https://cdn.jsdelivr.net/npm/bootstrap@5.3.2/dist/js/bootstrap.bundle.min.js"></script>
    <script src="/static/js/main.js"></script>
</body>
</html>"""
    
    with open("app/templates/index.html", "w", encoding="utf-8") as f:
        f.write(html_content)
    
    logger.info("Статические файлы с анимациями успешно созданы")

# ==================== СОЗДАНИЕ ПРИМЕРА ШАБЛОНА ====================
def create_example_template():
    """Создание примера шаблона DOCX"""
    try:
        doc = Document()
        title = doc.add_heading('Договор оказания услуг', 0)
        title.alignment = 1
        doc.add_paragraph(f'г. {{ city }}                                     «{{ day }}» {{ month }} {{ year }} г.')
        doc.add_paragraph()
        p = doc.add_paragraph()
        p.add_run('Общество с ограниченной ответственностью «').bold = True
        p.add_run('{{ company_name }}').bold = True
        p.add_run('», именуемое в дальнейшем «Исполнитель», в лице ').bold = True
        p.add_run('{{ director_name }}').bold = True
        p.add_run(', действующего на основании ').bold = True
        p.add_run('{{ document_basis }}').bold = True
        p.add_run(', с одной стороны, и ').bold = True
        p = doc.add_paragraph()
        p.add_run('{{ client_name }}').bold = True
        p.add_run(', именуемый в дальнейшем «Заказчик», с другой стороны, заключили настоящий Договор о нижеследующем:')
        doc.add_heading('1. ПРЕДМЕТ ДОГОВОРА', level=1)
        doc.add_paragraph('1.1. Исполнитель обязуется оказать услуги по {{ service_description }}, а Заказчик обязуется оплатить эти услуги.')
        doc.add_paragraph('1.2. Срок оказания услуг: с {{ start_date }} по {{ end_date }}.')
        doc.add_heading('2. СТОИМОСТЬ УСЛУГ И ПОРЯДОК РАСЧЕТОВ', level=1)
        doc.add_paragraph('2.1. Стоимость услуг составляет {{ price }} рублей.')
        doc.add_paragraph('2.2. Оплата производится в течение {{ payment_days }} дней с момента подписания акта.')
        doc.add_heading('3. ЭТАПЫ РАБОТ', level=1)
        table = doc.add_table(rows=1, cols=4)
        table.style = 'Table Grid'
        hdr_cells = table.rows[0].cells
        hdr_cells[0].text = 'Этап'
        hdr_cells[1].text = 'Содержание работ'
        hdr_cells[2].text = 'Срок'
        hdr_cells[3].text = 'Стоимость'
        stages = [
            ('1', 'Подготовительный этап', '{{ stage1_term }}', '{{ stage1_price }}'),
            ('2', 'Основной этап', '{{ stage2_term }}', '{{ stage2_price }}'),
            ('3', 'Заключительный этап', '{{ stage3_term }}', '{{ stage3_price }}')
        ]
        for stage in stages:
            row_cells = table.add_row().cells
            for i, cell_text in enumerate(stage):
                row_cells[i].text = cell_text
        doc.add_paragraph()
        doc.add_paragraph()
        p = doc.add_paragraph()
        p.add_run('ИСПОЛНИТЕЛЬ:').bold = True
        doc.add_paragraph('{{ company_name }}')
        doc.add_paragraph('Адрес: {{ company_address }}')
        doc.add_paragraph('ИНН/КПП: {{ company_inn }}/{{ company_kpp }}')
        doc.add_paragraph('Р/с: {{ company_account }}')
        doc.add_paragraph('____________________ {{ director_name }}')
        doc.add_paragraph()
        p = doc.add_paragraph()
        p.add_run('ЗАКАЗЧИК:').bold = True
        doc.add_paragraph('{{ client_name }}')
        doc.add_paragraph('Паспорт: {{ client_passport }}')
        doc.add_paragraph('Адрес: {{ client_address }}')
        doc.add_paragraph('Телефон: {{ client_phone }}')
        doc.add_paragraph('____________________ {{ client_name }}')
        doc.save('fixtures/example_template.docx')
        logger.info("Пример шаблона успешно создан: fixtures/example_template.docx")
    except Exception as e:
        logger.error(f"Ошибка при создании примера шаблона: {e}")

# ==================== ИНИЦИАЛИЗАЦИЯ ПРИЛОЖЕНИЯ ====================
@asynccontextmanager
async def lifespan(app: FastAPI):
    """Управление жизненным циклом приложения"""
    create_static_files()
    create_example_template()
    logger.info("Сервис запущен с улучшенными анимациями")
    yield
    logger.info("Сервис остановлен")

# Создание приложения FastAPI
app = FastAPI(
    title="DOCX to PDF Generator",
    description="Сервис для генерации PDF документов из DOCX шаблонов",
    version="1.0.0",
    lifespan=lifespan,
    docs_url="/docs",
    redoc_url="/redoc"
)

# Настройка CORS
app.add_middleware(
    CORSMiddleware,
    allow_origins=["*"],
    allow_credentials=True,
    allow_methods=["*"],
    allow_headers=["*"],
)

# Подключение статических файлов
app.mount("/static", StaticFiles(directory="app/static"), name="static")

# Подключение шаблонов
templates = Jinja2Templates(directory="app/templates")

# Инициализация сервисов
docx_processor = DocxProcessor()
pdf_converter = PdfConverter()
file_manager = FileManager()

# ==================== API ЭНДПОИНТЫ ====================
@app.get("/")
async def root(request: Request):
    """Главная страница"""
    return templates.TemplateResponse(
        "index.html",
        {"request": request, "title": "DOCX to PDF Generator"}
    )

@app.get("/health")
async def health_check():
    """Проверка здоровья сервиса"""
    return {"status": "healthy"}

@app.post("/api/parse-template", response_model=TemplateParseResponse)
async def parse_template(
    background_tasks: BackgroundTasks,
    file: UploadFile = File(..., description="DOCX файл шаблона")
):
    """Парсинг DOCX шаблона и извлечение переменных"""
    try:
        filename, content = await file_manager.save_upload(file)
        variables = docx_processor.extract_variables(content)
        background_tasks.add_task(
            file_manager.cleanup_temp, 
            [str(file_manager.get_file_path(filename))]
        )
        return TemplateParseResponse(
            variables=variables,
            count=len(variables),
            filename=filename
        )
    except HTTPException:
        raise
    except Exception as e:
        logger.error(f"Ошибка при парсинге шаблона: {str(e)}")
        raise HTTPException(status_code=400, detail=str(e))

@app.post("/api/generate-pdf")
async def generate_pdf(
    background_tasks: BackgroundTasks,
    file: UploadFile = File(..., description="DOCX файл шаблона"),
    variables: str = Form(..., description="JSON с переменными для заполнения")
):
    """Генерация PDF из шаблона с заполненными переменными"""
    try:
        try:
            variables_dict = json.loads(variables)
        except json.JSONDecodeError:
            raise HTTPException(status_code=400, detail="Неверный формат JSON")
        
        filename, content = await file_manager.save_upload(file)
        filled_docx = docx_processor.fill_template(content, variables_dict)
        pdf_content = pdf_converter.convert_to_pdf(filled_docx)
        
        background_tasks.add_task(
            file_manager.cleanup_temp,
            [str(file_manager.get_file_path(filename))]
        )
        
        download_filename = f"document_{datetime.now().strftime('%Y%m%d_%H%M%S')}.pdf"
        
        return Response(
            content=pdf_content,
            media_type="application/pdf",
            headers={
                "Content-Disposition": f"attachment; filename={download_filename}"
            }
        )
    except HTTPException:
        raise
    except Exception as e:
        logger.error(f"Ошибка при генерации PDF: {str(e)}")
        raise HTTPException(status_code=400, detail=str(e))

# ==================== ЗАПУСК ====================
if __name__ == "__main__":
    import uvicorn
    print("""
    ╔════════════════════════════════════════════════════════════╗
    ║     DOCX to PDF Generator - С АНИМАЦИЯМИ                  ║
    ╠════════════════════════════════════════════════════════════╣
    ║  • Адрес: http://localhost:8000                           ║
    ║  • Документация API: http://localhost:8000/docs           ║
    ║  • Пример шаблона: fixtures/example_template.docx         ║
    ║  • Улучшенные анимации и плавность                        ║
    ╚════════════════════════════════════════════════════════════╝
    """)
    uvicorn.run(app, host="0.0.0.0", port=8000)