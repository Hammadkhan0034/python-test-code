import shutil
import tempfile
import fitz  
from docx import Document as DocxDocument
import mammoth
from pptx import Presentation
import openpyxl
from typing import List, Dict, Any, Generator
import logging
import re
from functools import lru_cache
from pathlib import Path

logging.basicConfig(level=logging.INFO, format='%(asctime)s - %(name)s - %(levelname)s - %(message)s')
logger = logging.getLogger(__name__)

class DocumentProcessor:    
    def __init__(self, upload_dir: str | Path):
        self.upload_dir = Path(upload_dir)
        self.upload_dir.mkdir(parents=True, exist_ok=True)
        self.extractors = {
            '.pdf': self._extract_text_from_pdf,
            '.docx': self._extract_text_from_docx,
            '.doc': self._extract_text_from_doc,
            '.pptx': self._extract_text_from_pptx,
            '.ppt': self._extract_text_from_pptx,
            '.xlsx': self._extract_text_from_excel,
            '.xls': self._extract_text_from_excel,
            '.txt': self._extract_text_from_txt,
        }
    
    @staticmethod
    def _sanitize_text(text: str) -> str:
        """Removes null characters and normalizes whitespace."""
        if not text:
            return ""
        # Replace null chars and normalize all whitespace to a single space
        return re.sub(r'\s+', ' ', text.replace('\x00', '')).strip()

    @lru_cache(maxsize=128)
    @staticmethod
    def _is_section_header(text: str) -> bool:
        if not text or len(text) > 100:
            return False
        
        # Common header patterns
        patterns = [
            r'^\d+(\.\d+)*\.',         # e.g., 1., 1.1., 1.1.2.
            r'^[IVXLC]+\.',            # e.g., I., II., III.
            r'^[A-Z][A-Z\s]*$',        # e.g., ALL CAPS HEADING
            r'^[A-Z][a-z\s]+:',        # e.g., Title Case:
            r'^(?:Chapter|Section)\s+\d+', # e.g., Chapter 1
            r'^[A-Z][a-z]+(?:\s+[A-Z][a-z]+)*$', # e.g., Title Case
        ]
        
        return any(re.match(pattern, text, re.IGNORECASE) for pattern in patterns)

    def _extract_pages_with_sectioning(self, content_generator: Generator[str, None, None], chunk_size: int = 2000) -> List[Dict[str, Any]]:
        """
        Extracts content into a list of dictionaries with basic section and page info.
        This handles a stream of text content and divides it into "pages".
        """
        pages_data = []
        current_page_text = ""
        current_section = "Main Content"
        page_number = 1

        for content in content_generator:
            sanitized_content = self._sanitize_text(content)
            if not sanitized_content:
                continue

            if self._is_section_header(sanitized_content):
                current_section = sanitized_content
            
            if len(current_page_text) + len(sanitized_content) > chunk_size and current_page_text:
                pages_data.append({
                    'page_number': page_number,
                    'text': current_page_text,
                    'section': current_section,
                    'header': '',
                    'footer': ''
                })
                page_number += 1
                current_page_text = sanitized_content
            else:
                current_page_text += ("\n" + sanitized_content) if current_page_text else sanitized_content
        
        if current_page_text:
            pages_data.append({
                'page_number': page_number,
                'text': current_page_text,
                'section': current_section,
                'header': '',
                'footer': ''
            })

        return pages_data
    
    def _extract_text_from_pdf(self, file_path: str) -> List[Dict[str, Any]]:
        try:
            with fitz.open(file_path) as doc:
                pages_data = []
                for page_num, page in enumerate(doc):
                    text = self._sanitize_text(page.get_text())
                    lines = text.split('\n')
                    pages_data.append({
                        'page_number': page_num + 1,
                        'text': text,
                        'section': self._identify_section(text),
                        'header': lines[0] if lines else "",
                        'footer': lines[-1] if len(lines) > 1 else ""
                    })
                return pages_data
        except Exception as e:
            logger.error(f"Failed to process PDF file {file_path}: {e}")
            raise

    def _identify_section(self, text: str) -> str:
        lines = text.strip().split('\n')
        for line in lines[:5]:
            sanitized_line = self._sanitize_text(line)
            if self._is_section_header(sanitized_line):
                return sanitized_line
        return "Main Content"

    def _extract_text_from_docx(self, file_path: str) -> List[Dict[str, Any]]:
        try:
            doc = DocxDocument(file_path)
            return self._extract_pages_with_sectioning((para.text for para in doc.paragraphs))
        except Exception as e:
            logger.error(f"Failed to process DOCX file {file_path}: {e}")
            raise

    def _extract_text_from_doc(self, file_path: str) -> List[Dict[str, Any]]:
        try:
            with open(file_path, "rb") as doc_file:
                result = mammoth.convert_to_html(doc_file)
                text = self._sanitize_text(result.value)
            return self._extract_pages_with_sectioning([text])
        except Exception as e:
            logger.error(f"Failed to process DOC file {file_path}: {e}")
            raise

    def _extract_text_from_pptx(self, file_path: str) -> List[Dict[str, Any]]:
        try:
            prs = Presentation(file_path)
            pages_data = []
            for slide_num, slide in enumerate(prs.slides):
                text = ""
                for shape in slide.shapes:
                    if hasattr(shape, "has_text_frame") and shape.has_text_frame:
                        text += "\n".join(p.text for p in shape.text_frame.paragraphs if p.text)
                text = self._sanitize_text(text)
                pages_data.append({
                    'page_number': slide_num + 1,
                    'text': text,
                    'section': self._identify_section(text),
                    'header': '',
                    'footer': ''
                })
            return pages_data
        except Exception as e:
            logger.error(f"Failed to process PPTX file {file_path}: {e}")
            raise

    def _extract_text_from_excel(self, file_path: str) -> List[Dict[str, Any]]:
        try:
            wb = openpyxl.load_workbook(file_path, read_only=True, data_only=True)
            pages_data = []
            for sheet_num, sheet_name in enumerate(wb.sheetnames):
                sheet = wb[sheet_name]
                text_parts = [f"Sheet: {sheet_name}"]
                for row in sheet.iter_rows(values_only=True):
                    row_text = " | ".join(str(cell) for cell in row if cell is not None)
                    if row_text:
                        text_parts.append(row_text)
                text = self._sanitize_text("\n".join(text_parts))
                pages_data.append({
                    'page_number': sheet_num + 1,
                    'text': text,
                    'section': sheet_name,
                    'header': f"Sheet: {sheet_name}",
                    'footer': ''
                })
            return pages_data
        except Exception as e:
            logger.error(f"Failed to process Excel file {file_path}: {e}")
            raise
    
    def _extract_text_from_txt(self, file_path: str) -> List[Dict[str, Any]]:
        encodings_to_try = ['utf-8', 'latin-1', 'cp1252']
        text = ""
        for encoding in encodings_to_try:
            try:
                with open(file_path, 'r', encoding=encoding) as f:
                    text = f.read()
                break
            except (UnicodeDecodeError, IOError) as e:
                logger.warning(f"Could not read with {encoding}: {e}")
        
        if not text:
            raise UnicodeDecodeError(f"Failed to decode TXT file {file_path} with any of the tried encodings.")
        
        lines = [line.strip() for line in text.split('\n') if line.strip()]
        return self._extract_pages_with_sectioning(lines)
    
    def extract_text(self, file_path: str | Path) -> List[Dict[str, Any]]:
        file_path = Path(file_path)
        file_extension = file_path.suffix.lower()
        
        try:
            extractor = self.extractors.get(file_extension)
            if not extractor:
                raise ValueError(f"Unsupported file type: {file_extension}")
            
            logger.info(f"Extracting text from {file_path} using {extractor.__name__}")
            return extractor(str(file_path))
        except Exception as e:
            logger.error(f"An error occurred during text extraction from {file_path}: {e}", exc_info=True)
            return []

    def save_file(self, file_content: bytes, filename: str) -> str:
        if not isinstance(file_content, bytes):
            raise TypeError("file_content must be bytes.")
    
        file_path = self.upload_dir / Path(filename).name
        temp_path = None
        
        try:
            with tempfile.NamedTemporaryFile(dir=self.upload_dir, delete=False, mode='wb') as tmp_file:
                tmp_file.write(file_content)
                temp_path = Path(tmp_file.name)
            
            # Use atomic move for safety
            shutil.move(str(temp_path), str(file_path))
            logger.info(f"File saved to {file_path.resolve()}")
            return str(file_path.resolve())
        except Exception as e:
            if temp_path and temp_path.exists():
                temp_path.unlink(missing_ok=True)
            logger.error(f"Error saving file {filename}: {e}", exc_info=True)
            raise RuntimeError(f"Error saving file: {e}")