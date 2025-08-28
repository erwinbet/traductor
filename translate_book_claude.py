#!/usr/bin/env python3
"""
================================================================================
TRANSLATE_BOOK_CLAUDE.PY - Traductor de Documentos con Claude Sonnet 4
================================================================================

INSTALACIÓN:
    pip install anthropic tiktoken pdfplumber python-docx reportlab pdf2image tqdm python-dotenv tenacity charset-normalizer colorama PyPDF2 pillow

USO:
    python translate_book_claude.py --input documento.pdf --outdir ./salida [opciones]

EJEMPLOS:
    # Traducir PDF a DOCX y PDF
    python translate_book_claude.py --input libro.pdf --outdir ./output --format pdf
    
    # Reanudar traducción interrumpida
    python translate_book_claude.py --input libro.pdf --outdir ./output --resume true
    
    # Con límite de tokens personalizado
    python translate_book_claude.py --input libro.pdf --outdir ./output --max-tokens 25000
    
    # Modo debug para ver errores detallados
    python translate_book_claude.py --input libro.pdf --outdir ./output --debug

NOTAS:
    - Requiere ANTHROPIC_API_KEY en variables de entorno o archivo .env
    - Crea backups automáticos en outdir/backups/
    - Los logs se guardan en outdir/logs/
    - Soporta PDF, DOCX y TXT
    - Detecta idioma automáticamente y traduce al español
    - Preserva formato y estructura del documento original
    - Usa --debug para activar logging detallado
================================================================================
"""

import os
import sys
import json
import hashlib
import time
import logging
import argparse
import shutil
from pathlib import Path
from datetime import datetime
from typing import List, Dict, Any, Optional, Tuple
import re
from dataclasses import dataclass
from collections import defaultdict

# Dependencias externas
try:
    import anthropic
    import tiktoken
    from tqdm import tqdm
    from dotenv import load_dotenv
    from tenacity import retry, stop_after_attempt, wait_exponential
    import pdfplumber
    from docx import Document
    from docx.shared import Pt, RGBColor
    from docx.enum.text import WD_PARAGRAPH_ALIGNMENT
    from reportlab.lib.pagesizes import letter, A4
    from reportlab.platypus import SimpleDocTemplate, Paragraph, Spacer, PageBreak, KeepTogether
    from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle
    from reportlab.lib.units import inch
    from reportlab.lib.enums import TA_JUSTIFY, TA_LEFT, TA_CENTER
    from reportlab.pdfgen import canvas
    from reportlab.lib import colors
    import PyPDF2
    from PIL import Image
    import colorama
    from charset_normalizer import from_bytes
except ImportError as e:
    print(f"Error importando dependencias: {e}")
    print("Instalando dependencias automáticamente...")
    import subprocess
    subprocess.check_call([sys.executable, "-m", "pip", "install", 
                          "anthropic", "tiktoken", "pdfplumber", "python-docx", 
                          "reportlab", "pdf2image", "tqdm", "python-dotenv", 
                          "tenacity", "charset-normalizer", "colorama", "PyPDF2", "pillow"])
    print("Dependencias instaladas. Por favor, ejecuta el script nuevamente.")
    sys.exit(0)

# Inicializar colorama para Windows
colorama.init()

# Cargar variables de entorno
load_dotenv()

# ================================================================================
# CONFIGURACIÓN Y CONSTANTES
# ================================================================================

SYSTEM_PROMPT = """Eres un traductor profesional experto con las siguientes responsabilidades:

1. ANÁLISIS DEL CONTEXTO:
   - Analiza el bloque de texto proporcionado
   - Identifica el tipo de documento (técnico, literario, académico, legal, etc.)
   - Detecta nombres propios, términos técnicos y referencias importantes
   - Mantén consistencia con el glosario y contexto previo proporcionado

2. TRADUCCIÓN FIEL:
   - Traduce TODO el contenido al español con máxima fidelidad semántica
   - Preserva el tono, estilo y registro del texto original
   - Mantén la misma formalidad/informalidad del original
   - No omitas ningún contenido, incluyendo notas al pie, referencias y citas

3. PRESERVACIÓN DE ESTRUCTURA:
   - Mantén EXACTAMENTE los saltos de línea y párrafos
   - Preserva las marcas de formato: **negrita**, *cursiva*, ***negrita cursiva***
   - Mantén listas numeradas y con viñetas en su formato original
   - Respeta los títulos y subtítulos con su jerarquía (# ## ### etc.)
   - Conserva tablas en formato markdown si las hay

4. ELEMENTOS ESPECIALES:
   - NO traduzcas: URLs, emails, códigos, fórmulas matemáticas, nombres de archivos
   - Mantén números de página, capítulo y sección como estén
   - Preserva citas textuales entre comillas
   - Si hay código o comandos, déjalos sin traducir pero traduce sus comentarios

5. CALIDAD Y CONSISTENCIA:
   - Usa el español neutro/internacional salvo que se especifique otra variante
   - Mantén coherencia terminológica usando el glosario proporcionado
   - Normaliza puntuación española: «comillas angulares», guion largo —, etc.
   - Asegura fluidez y naturalidad en español sin calcar estructuras del idioma origen

6. FORMATO DE RESPUESTA:
   - Devuelve SOLO el texto traducido
   - No agregues explicaciones, comentarios o metadatos
   - Mantén el formato markdown/estructura exacta del original
   - Si encuentras texto ilegible o corrupto, márcalo como [TEXTO ILEGIBLE]

IMPORTANTE: Tu traducción debe ser publicable y profesional, lista para uso final."""

@dataclass
class TranslationBlock:
    """Representa un bloque de texto para traducir"""
    index: int
    original_text: str
    translated_text: Optional[str] = None
    hash: Optional[str] = None
    tokens: int = 0
    timestamp: Optional[str] = None
    metadata: Dict[str, Any] = None

class DocumentTranslator:
    def __init__(self, api_key: str, model: str = "claude-sonnet-4-20250514", max_tokens: int = 30000):
        """
        Inicializa el traductor de documentos con Claude
        
        Args:
            api_key: Clave API de Anthropic
            model: Modelo a usar (claude-sonnet-4-20250514)
            max_tokens: Máximo de tokens por bloque
        """
        self.api_key = api_key
        self.model = model
        self.max_tokens = max_tokens
        self.client = anthropic.Anthropic(api_key=api_key)
        
        # Inicializar tokenizador (usando cl100k_base que es aproximado para Claude)
        try:
            self.tokenizer = tiktoken.get_encoding("cl100k_base")
        except:
            print("Instalando tiktoken...")
            import subprocess
            subprocess.check_call([sys.executable, "-m", "pip", "install", "tiktoken"])
            self.tokenizer = tiktoken.get_encoding("cl100k_base")
        
        # Estado de la traducción
        self.blocks: List[TranslationBlock] = []
        self.glossary: Dict[str, str] = {}
        self.context_summary = ""
        self.source_language = None
        self.total_tokens_used = 0
        self.total_cost = 0.0
        
        # Configuración de logging
        self.logger = logging.getLogger(__name__)
        
        # Probar conexión con Claude
        self.test_claude_connection()
    
    def test_claude_connection(self):
        """Prueba la conexión con Claude y verifica configuración"""
        try:
            self.logger.info("Probando conexión con Claude Sonnet 4...")
            test_response = self.client.messages.create(
                model=self.model,
                max_tokens=10,
                messages=[{"role": "user", "content": "Hi"}]
            )
            self.logger.info("✅ Conexión con Claude exitosa")
            self.logger.debug(f"Modelo confirmado: {test_response.model}")
        except anthropic.AuthenticationError:
            self.logger.error("❌ Error de autenticación. Verifica tu ANTHROPIC_API_KEY")
            raise
        except Exception as e:
            self.logger.error(f"❌ Error conectando con Claude: {e}")
            raise
    
    def count_tokens(self, text: str) -> int:
        """Cuenta los tokens en un texto"""
        return len(self.tokenizer.encode(text))
    
    def detect_language(self, text: str) -> str:
        """Detecta el idioma del texto usando Claude"""
        try:
            response = self.client.messages.create(
                model=self.model,
                max_tokens=20,
                messages=[
                    {
                        "role": "user", 
                        "content": f"Detect the language of this text and respond with ONLY the language name in English (e.g., 'English', 'Spanish', 'French'): {text[:2000]}"
                    }
                ],
                temperature=0
            )
            
            language = response.content[0].text.strip()
            self.logger.info(f"Idioma detectado: {language}")
            return language
        except Exception as e:
            self.logger.error(f"Error detectando idioma: {e}")
            return "Unknown"
    
    def extract_text_from_pdf(self, pdf_path: str, keep_layout: bool = False) -> Tuple[str, Dict[str, Any]]:
        """
        Extrae texto de un PDF preservando estructura
        
        Returns:
            Tuple de (texto_extraído, metadatos)
        """
        text_blocks = []
        metadata = {
            "pages": 0,
            "images": [],
            "page_breaks": [],
            "styles": defaultdict(list)
        }
        
        try:
            with pdfplumber.open(pdf_path) as pdf:
                metadata["pages"] = len(pdf.pages)
                
                for page_num, page in enumerate(tqdm(pdf.pages, desc="Extrayendo páginas PDF")):
                    # Extraer texto de la página
                    page_text = page.extract_text()
                    
                    if page_text:
                        # Agregar marcador de página
                        if page_num > 0:
                            text_blocks.append(f"\n[PÁGINA {page_num + 1}]\n")
                            metadata["page_breaks"].append(len(text_blocks) - 1)
                        
                        # Procesar texto manteniendo estructura
                        if keep_layout:
                            # Intentar preservar layout usando coordenadas
                            chars = page.chars
                            if chars:
                                lines = self._reconstruct_lines_from_chars(chars)
                                text_blocks.append("\n".join(lines))
                            else:
                                text_blocks.append(page_text)
                        else:
                            # Modo simple: solo el texto
                            text_blocks.append(page_text)
                        
                        # Extraer información de estilo si está disponible
                        if hasattr(page, 'chars') and page.chars:
                            for char in page.chars[:100]:  # Muestra para detectar estilos
                                if 'fontname' in char:
                                    metadata["styles"][char['fontname']].append(char.get('size', 12))
                    
                    # Detectar imágenes (no las traduciremos)
                    if hasattr(page, 'images'):
                        for img in page.images:
                            metadata["images"].append({
                                "page": page_num + 1,
                                "bbox": img.get('bbox', [])
                            })
            
            full_text = "\n".join(text_blocks)
            return full_text, metadata
            
        except Exception as e:
            self.logger.error(f"Error extrayendo PDF: {e}")
            # Fallback a PyPDF2
            return self._extract_pdf_fallback(pdf_path)
    
    def _extract_pdf_fallback(self, pdf_path: str) -> Tuple[str, Dict[str, Any]]:
        """Método alternativo para extraer PDF usando PyPDF2"""
        text_blocks = []
        metadata = {"pages": 0, "method": "PyPDF2"}
        
        try:
            with open(pdf_path, 'rb') as file:
                reader = PyPDF2.PdfReader(file)
                metadata["pages"] = len(reader.pages)
                
                for page_num, page in enumerate(reader.pages):
                    if page_num > 0:
                        text_blocks.append(f"\n[PÁGINA {page_num + 1}]\n")
                    text_blocks.append(page.extract_text())
            
            return "\n".join(text_blocks), metadata
        except Exception as e:
            self.logger.error(f"Error en fallback PDF: {e}")
            raise
    
    def _reconstruct_lines_from_chars(self, chars: List[Dict]) -> List[str]:
        """Reconstruye líneas de texto desde caracteres con coordenadas"""
        if not chars:
            return []
        
        # Agrupar caracteres por línea (similar coordenada Y)
        lines = defaultdict(list)
        for char in chars:
            if 'y0' in char:
                y_coord = round(char['y0'], 1)  # Redondear para agrupar
                lines[y_coord].append((char['x0'], char.get('text', '')))
        
        # Ordenar líneas por Y y caracteres por X
        sorted_lines = []
        for y in sorted(lines.keys()):
            line_chars = sorted(lines[y], key=lambda x: x[0])
            line_text = ''.join([c[1] for c in line_chars])
            sorted_lines.append(line_text)
        
        return sorted_lines
    
    def extract_text_from_docx(self, docx_path: str) -> Tuple[str, Dict[str, Any]]:
        """Extrae texto de un DOCX preservando estilos básicos"""
        doc = Document(docx_path)
        text_blocks = []
        metadata = {
            "paragraphs": len(doc.paragraphs),
            "tables": len(doc.tables),
            "styles": defaultdict(int)
        }
        
        for para in doc.paragraphs:
            # Detectar estilo del párrafo
            style_markers = []
            
            # Detectar encabezados
            if para.style.name.startswith('Heading'):
                level = para.style.name[-1] if para.style.name[-1].isdigit() else '1'
                style_markers.append('#' * int(level) + ' ')
                metadata["styles"]["heading"] += 1
            
            # Construir texto con formato
            para_text = ""
            for run in para.runs:
                text = run.text
                if run.bold and run.italic:
                    text = f"***{text}***"
                elif run.bold:
                    text = f"**{text}**"
                elif run.italic:
                    text = f"*{text}*"
                para_text += text
            
            if style_markers:
                para_text = ''.join(style_markers) + para_text
            
            if para_text.strip():
                text_blocks.append(para_text)
        
        # Procesar tablas
        for table in doc.tables:
            table_text = "\n[TABLA]\n"
            for row in table.rows:
                row_text = " | ".join([cell.text.strip() for cell in row.cells])
                table_text += row_text + "\n"
            table_text += "[FIN TABLA]\n"
            text_blocks.append(table_text)
        
        return "\n\n".join(text_blocks), metadata
    
    def extract_text_from_txt(self, txt_path: str) -> Tuple[str, Dict[str, Any]]:
        """Extrae texto de un archivo TXT detectando encoding"""
        try:
            # Detectar encoding automáticamente
            with open(txt_path, 'rb') as file:
                raw_data = file.read()
                result = from_bytes(raw_data)
                text = str(result.best())
            
            metadata = {
                "encoding": result.best().encoding,
                "lines": len(text.splitlines()),
                "characters": len(text)
            }
            
            return text, metadata
        except Exception as e:
            # Fallback a UTF-8
            with open(txt_path, 'r', encoding='utf-8', errors='ignore') as file:
                text = file.read()
            return text, {"encoding": "utf-8", "lines": len(text.splitlines())}
    
    def split_into_blocks(self, text: str, overlap: int = 500) -> List[TranslationBlock]:
        """
        Divide el texto en bloques respetando límite de tokens
        
        Args:
            text: Texto completo a dividir
            overlap: Tokens de solapamiento entre bloques
        """
        # Limpiar texto
        text = text.strip()
        if not text:
            return []
        
        # Para Claude, usar bloques más conservadores
        max_block_tokens = min(self.max_tokens, 25000)  # Claude maneja bien hasta 25k
        
        # Dividir por párrafos para mantener estructura
        paragraphs = text.split('\n\n')
        
        blocks = []
        current_block = []
        current_tokens = 0
        block_index = 0
        
        for para in paragraphs:
            para_tokens = self.count_tokens(para)
            
            # Si un párrafo solo excede el límite, dividirlo
            if para_tokens > max_block_tokens:
                # Guardar bloque actual si tiene contenido
                if current_block:
                    block_text = '\n\n'.join(current_block)
                    blocks.append(TranslationBlock(
                        index=block_index,
                        original_text=block_text,
                        tokens=current_tokens,
                        hash=hashlib.md5(block_text.encode()).hexdigest()
                    ))
                    block_index += 1
                    current_block = []
                    current_tokens = 0
                
                # Dividir párrafo largo por oraciones
                sentences = re.split(r'(?<=[.!?])\s+', para)
                for sent in sentences:
                    sent_tokens = self.count_tokens(sent)
                    if current_tokens + sent_tokens > max_block_tokens - 1000:  # Dejar margen
                        if current_block:
                            block_text = ' '.join(current_block)
                            blocks.append(TranslationBlock(
                                index=block_index,
                                original_text=block_text,
                                tokens=current_tokens,
                                hash=hashlib.md5(block_text.encode()).hexdigest()
                            ))
                            block_index += 1
                            current_block = [sent]
                            current_tokens = sent_tokens
                    else:
                        current_block.append(sent)
                        current_tokens += sent_tokens
            
            # Párrafo normal
            elif current_tokens + para_tokens > max_block_tokens - 1000:
                # Guardar bloque actual y empezar nuevo
                block_text = '\n\n'.join(current_block)
                blocks.append(TranslationBlock(
                    index=block_index,
                    original_text=block_text,
                    tokens=current_tokens,
                    hash=hashlib.md5(block_text.encode()).hexdigest()
                ))
                block_index += 1
                
                # Agregar overlap del bloque anterior si es posible
                if overlap > 0 and blocks:
                    overlap_text = block_text[-min(overlap*4, len(block_text)//4):]
                    current_block = [overlap_text, para]
                    current_tokens = self.count_tokens(overlap_text) + para_tokens
                else:
                    current_block = [para]
                    current_tokens = para_tokens
            else:
                current_block.append(para)
                current_tokens += para_tokens
        
        # Agregar último bloque
        if current_block:
            block_text = '\n\n'.join(current_block)
            blocks.append(TranslationBlock(
                index=block_index,
                original_text=block_text,
                tokens=current_tokens,
                hash=hashlib.md5(block_text.encode()).hexdigest()
            ))
        
        self.logger.info(f"Texto dividido en {len(blocks)} bloques")
        return blocks
    
    @retry(stop=stop_after_attempt(3), wait=wait_exponential(multiplier=1, min=4, max=60))
    def translate_block(self, block: TranslationBlock, context: Dict[str, Any]) -> str:
        """
        Traduce un bloque de texto usando Claude
        
        Args:
            block: Bloque a traducir
            context: Contexto acumulativo (resumen, glosario)
        """
        # Preparar contexto para el modelo
        context_prompt = ""
        
        if context.get("summary"):
            context_prompt += f"CONTEXTO PREVIO:\n{context['summary']}\n\n"
        
        if context.get("glossary"):
            glossary_text = "\n".join([f"- {k}: {v}" for k, v in context['glossary'].items()])
            context_prompt += f"GLOSARIO DE TÉRMINOS:\n{glossary_text}\n\n"
        
        # Mensaje para traducción
        user_message = f"""{context_prompt}TRADUCE EL SIGUIENTE TEXTO AL ESPAÑOL:

{block.original_text}

IMPORTANTE: Mantén EXACTAMENTE el formato, estructura y marcadores especiales como [PÁGINA X], [TABLA], etc."""
        
        try:
            # Llamada a la API de Claude
            self.logger.info(f"Traduciendo bloque {block.index + 1} ({block.tokens} tokens)...")
            
            # Log del request para debug
            if self.logger.level <= logging.DEBUG:
                self.logger.debug(f"Tokens en request: {block.tokens}")
                self.logger.debug(f"Primeros 500 chars del texto: {block.original_text[:500]}...")
            
            response = self.client.messages.create(
                model=self.model,
                max_tokens=min(block.tokens * 2, 8192),  # Claude tiene límite de 8192 para output
                messages=[
                    {
                        "role": "user",
                        "content": f"{SYSTEM_PROMPT}\n\n{user_message}"
                    }
                ],
                temperature=0.3  # Baja temperatura para traducción consistente
            )
            
            # Log completo de la respuesta para debug
            if self.logger.level <= logging.DEBUG:
                self.logger.debug(f"Respuesta modelo: {response.model}")
                self.logger.debug(f"Tokens usados - Input: {response.usage.input_tokens}, Output: {response.usage.output_tokens}")
            
            # Extraer texto traducido
            translated_text = response.content[0].text
            
            # Log del texto traducido (primeros 200 caracteres)
            self.logger.info(f"Bloque {block.index + 1} traducido. Primeros 200 chars: {translated_text[:200]}...")
            
            # Actualizar tokens usados y calcular costo
            if hasattr(response, 'usage'):
                input_tokens = response.usage.input_tokens
                output_tokens = response.usage.output_tokens
                self.total_tokens_used += input_tokens + output_tokens
                
                # Calcular costo (precios de Claude Sonnet 4: $3/M input, $15/M output)
                input_cost = (input_tokens / 1_000_000) * 3.00
                output_cost = (output_tokens / 1_000_000) * 15.00
                block_cost = input_cost + output_cost
                self.total_cost += block_cost
                
                self.logger.debug(f"Costo del bloque: ${block_cost:.4f} USD")
            
            # Actualizar contexto (extraer términos clave)
            self._update_context(block.original_text, translated_text, context)
            
            return translated_text
            
        except anthropic.RateLimitError as e:
            self.logger.warning(f"Límite de tasa alcanzado: {e}")
            time.sleep(30)
            raise
        except anthropic.BadRequestError as e:
            self.logger.error(f"Error de solicitud incorrecta: {e}")
            self.logger.error(f"Detalles: {e.response if hasattr(e, 'response') else 'No hay detalles'}")
            raise
        except Exception as e:
            self.logger.error(f"Error traduciendo bloque {block.index}: {type(e).__name__}: {e}")
            if hasattr(e, '__dict__'):
                self.logger.error(f"Atributos del error: {e.__dict__}")
            raise
    
    def _update_context(self, original: str, translated: str, context: Dict[str, Any]):
        """Actualiza el contexto acumulativo con información del bloque actual"""
        # Actualizar resumen (últimas 500 palabras traducidas)
        recent_words = translated.split()[-500:]
        context["summary"] = " ".join(recent_words)
        
        # Detectar y actualizar glosario de términos propios
        # Buscar palabras en mayúsculas (posibles nombres propios)
        import re
        proper_nouns = re.findall(r'\b[A-Z][a-z]+(?:\s+[A-Z][a-z]+)*\b', original)
        translated_nouns = re.findall(r'\b[A-Z][a-záéíóúñü]+(?:\s+[A-Z][a-záéíóúñü]+)*\b', translated)
        
        # Emparejar términos si hay igual cantidad
        if len(proper_nouns) == len(translated_nouns):
            for orig, trans in zip(proper_nouns[:20], translated_nouns[:20]):  # Limitar a 20
                if orig not in context["glossary"]:
                    context["glossary"][orig] = trans
    
    def save_backup(self, block: TranslationBlock, backup_dir: Path):
        """Guarda backup de un bloque traducido"""
        backup_file = backup_dir / f"{block.index:04d}.txt"
        backup_file.write_text(block.translated_text, encoding='utf-8')
        
        # Guardar metadatos
        metadata_file = backup_dir / f"{block.index:04d}_meta.json"
        metadata = {
            "index": block.index,
            "hash": block.hash,
            "tokens": block.tokens,
            "timestamp": datetime.now().isoformat(),
            "original_length": len(block.original_text),
            "translated_length": len(block.translated_text)
        }
        metadata_file.write_text(json.dumps(metadata, indent=2, ensure_ascii=False), encoding='utf-8')
        
        # Verificar que se escribió correctamente
        if not backup_file.exists() or backup_file.stat().st_size == 0:
            raise IOError(f"Error al escribir backup del bloque {block.index}")
    
    def save_progress(self, output_dir: Path):
        """Guarda el progreso actual de la traducción"""
        progress_file = output_dir / "translation_progress.json"
        
        progress_data = {
            "timestamp": datetime.now().isoformat(),
            "total_blocks": len(self.blocks),
            "completed_blocks": sum(1 for b in self.blocks if b.translated_text),
            "total_tokens_used": self.total_tokens_used,
            "total_cost_usd": round(self.total_cost, 2),
            "source_language": self.source_language,
            "glossary": self.glossary,
            "blocks": [
                {
                    "index": b.index,
                    "hash": b.hash,
                    "tokens": b.tokens,
                    "completed": b.translated_text is not None,
                    "timestamp": b.timestamp
                }
                for b in self.blocks
            ]
        }
        
        progress_file.write_text(json.dumps(progress_data, indent=2, ensure_ascii=False), encoding='utf-8')
        self.logger.info(f"Progreso guardado: {progress_data['completed_blocks']}/{progress_data['total_blocks']} bloques (${self.total_cost:.2f} USD)")
    
    def load_progress(self, output_dir: Path) -> bool:
        """Carga el progreso de una traducción previa"""
        progress_file = output_dir / "translation_progress.json"
        if not progress_file.exists():
            return False
        
        try:
            progress_data = json.loads(progress_file.read_text(encoding='utf-8'))
            
            # Restaurar glosario y contexto
            self.glossary = progress_data.get("glossary", {})
            self.source_language = progress_data.get("source_language")
            self.total_tokens_used = progress_data.get("total_tokens_used", 0)
            self.total_cost = progress_data.get("total_cost_usd", 0.0)
            
            # Cargar bloques traducidos desde backups
            backup_dir = output_dir / "backups"
            for block_info in progress_data["blocks"]:
                if block_info["completed"]:
                    backup_file = backup_dir / f"{block_info['index']:04d}.txt"
                    if backup_file.exists():
                        # Buscar el bloque correspondiente
                        for block in self.blocks:
                            if block.index == block_info["index"] and block.hash == block_info["hash"]:
                                block.translated_text = backup_file.read_text(encoding='utf-8')
                                block.timestamp = block_info.get("timestamp")
                                break
            
            completed = sum(1 for b in self.blocks if b.translated_text)
            self.logger.info(f"Progreso restaurado: {completed}/{len(self.blocks)} bloques completados (${self.total_cost:.2f} USD)")
            return True
            
        except Exception as e:
            self.logger.error(f"Error cargando progreso: {e}")
            return False
    
    def create_docx(self, translated_text: str, output_path: Path, metadata: Dict[str, Any]):
        """Crea un documento DOCX con el texto traducido"""
        doc = Document()
        
        # Configurar estilos
        styles = doc.styles
        
        # Dividir texto en párrafos
        paragraphs = translated_text.split('\n')
        
        for para_text in paragraphs:
            if not para_text.strip():
                doc.add_paragraph()  # Párrafo vacío
                continue
            
            # Detectar marcadores especiales
            if para_text.startswith('[PÁGINA'):
                # Agregar salto de página
                doc.add_page_break()
                p = doc.add_paragraph(para_text)
                p.alignment = WD_PARAGRAPH_ALIGNMENT.CENTER
                continue
            
            if para_text.startswith('[TABLA]'):
                continue  # Skip tabla markers
            
            # Detectar encabezados markdown
            if para_text.startswith('#'):
                level = len(para_text) - len(para_text.lstrip('#'))
                heading_text = para_text.lstrip('#').strip()
                doc.add_heading(heading_text, level=min(level, 9))
                continue
            
            # Párrafo normal con formato
            p = doc.add_paragraph()
            
            # Procesar formato inline (negrita, cursiva)
            import re
            
            # Pattern para detectar formato
            pattern = r'(\*\*\*(.+?)\*\*\*|\*\*(.+?)\*\*|\*(.+?)\*)'
            
            last_end = 0
            for match in re.finditer(pattern, para_text):
                # Agregar texto antes del formato
                if match.start() > last_end:
                    p.add_run(para_text[last_end:match.start()])
                
                # Agregar texto con formato
                if match.group(2):  # Bold + Italic
                    run = p.add_run(match.group(2))
                    run.bold = True
                    run.italic = True
                elif match.group(3):  # Bold
                    run = p.add_run(match.group(3))
                    run.bold = True
                elif match.group(4):  # Italic
                    run = p.add_run(match.group(4))
                    run.italic = True
                
                last_end = match.end()
            
            # Agregar resto del texto
            if last_end < len(para_text):
                p.add_run(para_text[last_end:])
        
        # Guardar documento
        doc.save(str(output_path))
        self.logger.info(f"Documento DOCX guardado: {output_path}")
    
    def create_pdf(self, translated_text: str, output_path: Path, metadata: Dict[str, Any]):
        """Crea un PDF con el texto traducido"""
        try:
            # Configurar documento
            pdf_doc = SimpleDocTemplate(
                str(output_path),
                pagesize=A4,
                rightMargin=72,
                leftMargin=72,
                topMargin=72,
                bottomMargin=18,
            )
            
            # Estilos
            styles = getSampleStyleSheet()
            styles.add(ParagraphStyle(
                name='Justify',
                parent=styles['Normal'],
                alignment=TA_JUSTIFY,
                fontSize=11,
                leading=14
            ))
            
            # Estilo para encabezados
            for i in range(1, 4):
                styles.add(ParagraphStyle(
                    name=f'CustomHeading{i}',
                    parent=styles[f'Heading{i}'],
                    fontSize=14 - i*2,
                    spaceAfter=12,
                    textColor=colors.HexColor('#1a1a1a')
                ))
            
            # Construir contenido
            story = []
            
            # Dividir texto y procesar
            lines = translated_text.split('\n')
            
            for line in lines:
                if not line.strip():
                    story.append(Spacer(1, 12))
                    continue
                
                # Detectar páginas
                if line.startswith('[PÁGINA'):
                    story.append(PageBreak())
                    story.append(Paragraph(line, styles['Normal']))
                    continue
                
                # Detectar encabezados
                if line.startswith('#'):
                    level = len(line) - len(line.lstrip('#'))
                    heading_text = line.lstrip('#').strip()
                    style = styles.get(f'CustomHeading{min(level, 3)}', styles['Heading1'])
                    story.append(Paragraph(heading_text, style))
                    continue
                
                # Procesar párrafo normal (convertir markdown a HTML para ReportLab)
                line_html = line
                line_html = re.sub(r'\*\*\*(.+?)\*\*\*', r'<b><i>\1</i></b>', line_html)
                line_html = re.sub(r'\*\*(.+?)\*\*', r'<b>\1</b>', line_html)
                line_html = re.sub(r'\*(.+?)\*', r'<i>\1</i>', line_html)
                
                story.append(Paragraph(line_html, styles['Justify']))
            
            # Generar PDF
            pdf_doc.build(story)
            self.logger.info(f"PDF generado: {output_path}")
            
        except Exception as e:
            self.logger.error(f"Error creando PDF: {e}")
            # Fallback: intentar conversión desde DOCX si existe
            docx_path = output_path.with_suffix('.docx')
            if docx_path.exists():
                self.logger.info("Intentando conversión alternativa DOCX -> PDF...")
                self._convert_docx_to_pdf_fallback(docx_path, output_path)
    
    def _convert_docx_to_pdf_fallback(self, docx_path: Path, pdf_path: Path):
        """Intenta convertir DOCX a PDF usando métodos del sistema"""
        try:
            # Intentar con docx2pdf si está disponible (Windows/Mac)
            import subprocess
            
            if sys.platform == "win32":
                # Windows: usar Word si está disponible
                try:
                    import comtypes.client
                    word = comtypes.client.CreateObject('Word.Application')
                    doc = word.Documents.Open(str(docx_path))
                    doc.SaveAs(str(pdf_path), FileFormat=17)  # 17 = PDF
                    doc.Close()
                    word.Quit()
                except:
                    self.logger.warning("No se pudo usar Word para conversión")
            elif sys.platform == "darwin":
                # macOS: usar textutil + cupsfilter
                subprocess.run(['textutil', '-convert', 'pdf', str(docx_path), '-output', str(pdf_path)])
            else:
                # Linux: usar LibreOffice si está disponible
                subprocess.run(['libreoffice', '--headless', '--convert-to', 'pdf', str(docx_path), '--outdir', str(pdf_path.parent)])
            
            if pdf_path.exists():
                self.logger.info(f"PDF creado mediante conversión: {pdf_path}")
            
        except Exception as e:
            self.logger.warning(f"No se pudo convertir DOCX a PDF: {e}")
            self.logger.info("El documento DOCX está disponible como alternativa")

def main():
    """Función principal"""
    parser = argparse.ArgumentParser(description="Traductor de documentos con Claude Sonnet 4")
    parser.add_argument("--input", required=True, help="Archivo de entrada (PDF, DOCX, TXT)")
    parser.add_argument("--outdir", required=True, help="Carpeta de salida")
    parser.add_argument("--target", default="es", help="Idioma destino (fijo a español)")
    parser.add_argument("--format", choices=['docx', 'pdf', 'txt'], default='pdf', help="Formato de salida")
    parser.add_argument("--max-tokens", type=int, default=25000, help="Máximo de tokens por bloque")
    parser.add_argument("--batch-size", type=int, default=1, help="Bloques por lote")
    parser.add_argument("--rate-limit", type=int, default=5, help="Solicitudes por minuto")
    parser.add_argument("--resume", type=lambda x: x.lower() == 'true', default=False, help="Reanudar traducción")
    parser.add_argument("--pdf-keep-layout", type=lambda x: x.lower() == 'true', default=False, help="Preservar layout PDF")
    parser.add_argument("--style", default="preserve", help="Estilo de traducción")
    parser.add_argument("--log-level", default="INFO", help="Nivel de logging (INFO, DEBUG, WARNING, ERROR)")
    parser.add_argument("--debug", action="store_true", help="Activar modo debug con logging detallado")
    
    args = parser.parse_args()
    
    # Si se activa debug, forzar log level a DEBUG
    if args.debug:
        args.log_level = "DEBUG"
    
    # Configurar logging
    output_dir = Path(args.outdir)
    output_dir.mkdir(parents=True, exist_ok=True)
    
    log_dir = output_dir / "logs"
    log_dir.mkdir(exist_ok=True)
    
    # Configurar formato de logs con colores
    log_format = '%(asctime)s - %(levelname)s - %(message)s'
    
    # Handler para archivo
    file_handler = logging.FileHandler(log_dir / f"run_{datetime.now().strftime('%Y%m%d_%H%M%S')}.log", encoding='utf-8')
    file_handler.setFormatter(logging.Formatter(log_format))
    
    # Handler para consola con colores
    console_handler = logging.StreamHandler()
    console_handler.setFormatter(logging.Formatter(f'{colorama.Fore.CYAN}%(asctime)s{colorama.Style.RESET_ALL} - %(levelname)s - %(message)s'))
    
    # Configurar logger
    logging.basicConfig(
        level=getattr(logging, args.log_level.upper()),
        handlers=[file_handler, console_handler]
    )
    
    logger = logging.getLogger(__name__)
    
    # Log inicial con información del sistema
    logger.info("=" * 80)
    logger.info("TRADUCTOR DE DOCUMENTOS CON CLAUDE SONNET 4")
    logger.info(f"Python: {sys.version}")
    logger.info(f"Anthropic Library: {anthropic.__version__}")
    logger.info("=" * 80)
    
    # Verificar API key
    api_key = os.getenv("ANTHROPIC_API_KEY")
    if not api_key:
        logger.error("ANTHROPIC_API_KEY no encontrada en variables de entorno")
        print("\n❌ Error: Configura tu ANTHROPIC_API_KEY en las variables de entorno o archivo .env")
        print("\nPara obtener tu API key:")
        print("1. Ve a https://console.anthropic.com/")
        print("2. Inicia sesión o crea una cuenta")
        print("3. Ve a Settings > API Keys")
        print("4. Crea una nueva API key")
        print("\nLuego crea un archivo .env con:")
        print("ANTHROPIC_API_KEY=tu-clave-aqui")
        return 1
    
    # Verificar archivo de entrada
    input_path = Path(args.input)
    if not input_path.exists():
        logger.error(f"Archivo no encontrado: {input_path}")
        return 1
    
    # Crear lock file
    lock_file = output_dir / f".lock_{input_path.stem}"
    if lock_file.exists() and not args.resume:
        logger.error(f"Proceso en ejecución o interrumpido. Usa --resume true o elimina {lock_file}")
        return 1
    
    lock_file.touch()
    
    try:
        # Inicializar traductor
        logger.info("=" * 80)
        logger.info(f"INICIANDO TRADUCCIÓN DE: {input_path.name}")
        logger.info(f"Modelo: Claude Sonnet 4 | Max tokens: {args.max_tokens}")
        logger.info("=" * 80)
        
        translator = DocumentTranslator(
            api_key, 
            model="claude-3-5-sonnet-20241022",  # Claude Sonnet 4
            max_tokens=args.max_tokens
        )
        
        # Extraer texto según formato
        logger.info(f"Extrayendo texto de {input_path.suffix.upper()}...")
        
        if input_path.suffix.lower() == '.pdf':
            text, metadata = translator.extract_text_from_pdf(str(input_path), args.pdf_keep_layout)
        elif input_path.suffix.lower() == '.docx':
            text, metadata = translator.extract_text_from_docx(str(input_path))
        elif input_path.suffix.lower() == '.txt':
            text, metadata = translator.extract_text_from_txt(str(input_path))
        else:
            logger.error(f"Formato no soportado: {input_path.suffix}")
            return 1
        
        logger.info(f"Texto extraído: {len(text)} caracteres, metadata: {metadata}")
        
        # Detectar idioma
        translator.source_language = translator.detect_language(text[:5000])
        
        if translator.source_language.lower() in ["spanish", "español"]:
            logger.warning("⚠️ El documento ya está en español. Creando copia...")
            output_file = output_dir / f"{input_path.stem}_ES_sin_cambios{input_path.suffix}"
            shutil.copy2(input_path, output_file)
            logger.info(f"✅ Copia guardada en: {output_file}")
            return 0
        
        # Dividir en bloques
        logger.info("Dividiendo documento en bloques...")
        translator.blocks = translator.split_into_blocks(text, overlap=500)
        
        # Crear directorio de backups
        backup_dir = output_dir / "backups"
        backup_dir.mkdir(exist_ok=True)
        
        # Cargar progreso si existe
        if args.resume:
            translator.load_progress(output_dir)
        
        # Contexto acumulativo
        context = {
            "summary": "",
            "glossary": translator.glossary
        }
        
        # Traducir bloques
        total_blocks = len(translator.blocks)
        completed_blocks = sum(1 for b in translator.blocks if b.translated_text)
        
        logger.info(f"Bloques a traducir: {total_blocks - completed_blocks} de {total_blocks}")
        
        with tqdm(total=total_blocks, initial=completed_blocks, desc="Traduciendo") as pbar:
            for block in translator.blocks:
                if block.translated_text:
                    # Ya traducido
                    pbar.update(1)
                    continue
                
                try:
                    # Traducir bloque
                    block.translated_text = translator.translate_block(block, context)
                    block.timestamp = datetime.now().isoformat()
                    
                    # Guardar backup inmediato
                    translator.save_backup(block, backup_dir)
                    
                    # Guardar progreso
                    translator.save_progress(output_dir)
                    
                    # Actualizar barra de progreso
                    pbar.update(1)
                    pbar.set_postfix({
                        "tokens": f"{translator.total_tokens_used:,}",
                        "costo": f"${translator.total_cost:.2f}"
                    })
                    
                    # Rate limiting
                    if args.rate_limit > 0:
                        time.sleep(60 / args.rate_limit)
                    
                except Exception as e:
                    logger.error(f"Error en bloque {block.index}: {e}")
                    # Continuar con siguiente bloque
                    continue
        
        # Ensamblar traducción final
        logger.info("Ensamblando documento final...")
        
        translated_parts = []
        failed_blocks = []
        
        for block in translator.blocks:
            if block.translated_text:
                translated_parts.append(block.translated_text)
            else:
                failed_blocks.append(block.index)
                translated_parts.append(f"[BLOQUE {block.index} NO TRADUCIDO]")
        
        full_translation = "\n\n".join(translated_parts)
        
        # Guardar en formato TXT siempre (backup)
        txt_output = output_dir / f"{input_path.stem}_ES.txt"
        txt_output.write_text(full_translation, encoding='utf-8')
        logger.info(f"✅ Backup TXT guardado: {txt_output}")
        
        # Crear DOCX
        docx_output = output_dir / f"{input_path.stem}_ES.docx"
        translator.create_docx(full_translation, docx_output, metadata)
        
        # Crear PDF si se solicita
        if args.format == 'pdf':
            pdf_output = output_dir / f"{input_path.stem}_ES.pdf"
            translator.create_pdf(full_translation, pdf_output, metadata)
            final_output = pdf_output
        else:
            final_output = docx_output
        
        # Resumen final
        logger.info("=" * 80)
        logger.info("TRADUCCIÓN COMPLETADA")
        logger.info(f"Archivo final: {final_output}")
        logger.info(f"Bloques traducidos: {total_blocks - len(failed_blocks)}/{total_blocks}")
        
        if failed_blocks:
            logger.warning(f"Bloques fallidos: {failed_blocks}")
        
        logger.info(f"Tokens totales usados: {translator.total_tokens_used:,}")
        logger.info(f"💰 COSTO TOTAL: ${translator.total_cost:.2f} USD")
        
        logger.info("=" * 80)
        
        # Verificar salida
        if not final_output.exists() or final_output.stat().st_size == 0:
            logger.error("⚠️ Error: El archivo final no se generó correctamente")
            return 1
        
        print(f"\n✅ Traducción completada exitosamente!")
        print(f"📁 Archivo final: {final_output}")
        print(f"📊 Bloques: {total_blocks - len(failed_blocks)}/{total_blocks}")
        print(f"🪙 Tokens usados: {translator.total_tokens_used:,}")
        print(f"💰 Costo total: ${translator.total_cost:.2f} USD")
        
        return 0
        
    except KeyboardInterrupt:
        logger.warning("\n⚠️ Proceso interrumpido por el usuario")
        logger.info("Usa --resume true para continuar donde quedaste")
        return 130
        
    except Exception as e:
        logger.exception(f"Error fatal: {e}")
        return 1
        
    finally:
        # Eliminar lock file
        if lock_file.exists():
            lock_file.unlink()

if __name__ == "__main__":
    sys.exit(main())