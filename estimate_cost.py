#!/usr/bin/env python3
"""
ESTIMADOR DE COSTOS DE TRADUCCIÓN CON CLAUDE
Calcula el costo aproximado antes de traducir
"""

import sys
import os
from pathlib import Path
import argparse
import pdfplumber
from docx import Document
import tiktoken

# Precios de Claude Sonnet 4 (por millón de tokens)
# Actualiza estos precios según la página oficial de Anthropic
CLAUDE_PRICING = {
    "claude-sonnet-4-20250514": {  # Claude Sonnet 4
        "input": 3.00,   # $3.00 por millón de tokens de entrada
        "output": 15.00  # $15.00 por millón de tokens de salida
    }
}

class CostEstimator:
    def __init__(self):
        # Usar tokenizador cl100k_base (aproximado para Claude)
        try:
            self.tokenizer = tiktoken.get_encoding("cl100k_base")
        except:
            print("Instalando tiktoken...")
            import subprocess
            subprocess.check_call([sys.executable, "-m", "pip", "install", "tiktoken"])
            self.tokenizer = tiktoken.get_encoding("cl100k_base")
    
    def count_tokens(self, text: str) -> int:
        """Cuenta tokens en un texto"""
        return len(self.tokenizer.encode(text))
    
    def extract_text_from_pdf(self, pdf_path: str) -> tuple[str, dict]:
        """Extrae texto de PDF"""
        text_blocks = []
        metadata = {"pages": 0, "characters": 0}
        
        try:
            with pdfplumber.open(pdf_path) as pdf:
                metadata["pages"] = len(pdf.pages)
                
                for page_num, page in enumerate(pdf.pages):
                    page_text = page.extract_text()
                    if page_text:
                        text_blocks.append(page_text)
                
                full_text = "\n".join(text_blocks)
                metadata["characters"] = len(full_text)
                return full_text, metadata
        except Exception as e:
            print(f"Error extrayendo PDF: {e}")
            # Fallback con PyPDF2
            try:
                import PyPDF2
                with open(pdf_path, 'rb') as file:
                    reader = PyPDF2.PdfReader(file)
                    text_blocks = []
                    metadata["pages"] = len(reader.pages)
                    
                    for page in reader.pages:
                        text_blocks.append(page.extract_text())
                    
                    full_text = "\n".join(text_blocks)
                    metadata["characters"] = len(full_text)
                    return full_text, metadata
            except:
                raise
    
    def extract_text_from_docx(self, docx_path: str) -> tuple[str, dict]:
        """Extrae texto de DOCX"""
        doc = Document(docx_path)
        text_blocks = []
        metadata = {"paragraphs": 0, "characters": 0}
        
        for para in doc.paragraphs:
            if para.text.strip():
                text_blocks.append(para.text)
                metadata["paragraphs"] += 1
        
        for table in doc.tables:
            for row in table.rows:
                row_text = " | ".join([cell.text.strip() for cell in row.cells])
                text_blocks.append(row_text)
        
        full_text = "\n\n".join(text_blocks)
        metadata["characters"] = len(full_text)
        return full_text, metadata
    
    def extract_text_from_txt(self, txt_path: str) -> tuple[str, dict]:
        """Extrae texto de TXT"""
        with open(txt_path, 'r', encoding='utf-8', errors='ignore') as file:
            text = file.read()
        
        return text, {"lines": len(text.splitlines()), "characters": len(text)}
    
    def estimate_cost(self, file_path: str, model: str = "claude-sonnet-4-20250514"):
        """Estima el costo de traducción"""
        path = Path(file_path)
        
        if not path.exists():
            print(f"❌ Archivo no encontrado: {file_path}")
            return
        
        print(f"\n📄 Analizando: {path.name}")
        print("=" * 60)
        
        # Extraer texto según formato
        if path.suffix.lower() == '.pdf':
            text, metadata = self.extract_text_from_pdf(str(path))
            print(f"📚 Tipo: PDF")
            print(f"📄 Páginas: {metadata.get('pages', 'N/A')}")
        elif path.suffix.lower() == '.docx':
            text, metadata = self.extract_text_from_docx(str(path))
            print(f"📚 Tipo: DOCX")
            print(f"📝 Párrafos: {metadata.get('paragraphs', 'N/A')}")
        elif path.suffix.lower() == '.txt':
            text, metadata = self.extract_text_from_txt(str(path))
            print(f"📚 Tipo: TXT")
            print(f"📝 Líneas: {metadata.get('lines', 'N/A')}")
        else:
            print(f"❌ Formato no soportado: {path.suffix}")
            return
        
        # Contar tokens
        total_tokens = self.count_tokens(text)
        total_characters = len(text)
        
        # Estimar tokens de salida (asumiendo traducción 1:1)
        # En realidad, español suele ser ~20% más largo que inglés
        output_tokens_estimated = int(total_tokens * 1.2)
        
        # Agregar overhead por contexto, system prompt, etc.
        # ~500 tokens por bloque, estimando bloques de 30k tokens
        num_blocks = max(1, total_tokens // 25000)  # Bloques más pequeños por seguridad
        context_overhead = num_blocks * 500
        
        # Totales
        total_input_tokens = total_tokens + context_overhead
        total_output_tokens = output_tokens_estimated + context_overhead
        
        # Calcular costos
        pricing = CLAUDE_PRICING[model]
        input_cost = (total_input_tokens / 1_000_000) * pricing["input"]
        output_cost = (total_output_tokens / 1_000_000) * pricing["output"]
        total_cost = input_cost + output_cost
        
        # Mostrar resultados
        print(f"\n📊 ANÁLISIS DEL DOCUMENTO:")
        print(f"   Caracteres: {total_characters:,}")
        print(f"   Tokens originales: {total_tokens:,}")
        print(f"   Bloques necesarios: ~{num_blocks}")
        
        print(f"\n💰 ESTIMACIÓN DE TOKENS:")
        print(f"   Tokens de entrada: {total_input_tokens:,}")
        print(f"   Tokens de salida (estimado): {total_output_tokens:,}")
        print(f"   TOTAL DE TOKENS: {total_input_tokens + total_output_tokens:,}")
        
        print(f"\n💵 ESTIMACIÓN DE COSTOS (Claude Sonnet 4):")
        print(f"   Costo entrada: ${input_cost:.2f} USD")
        print(f"   Costo salida: ${output_cost:.2f} USD")
        print(f"   ➜ COSTO TOTAL ESTIMADO: ${total_cost:.2f} USD")
        
        print(f"\n⚠️  NOTAS IMPORTANTES:")
        print(f"   • Este es un estimado. El costo real puede variar ±20%")
        print(f"   • El español suele ser ~20% más largo que el inglés")
        print(f"   • Se incluye overhead por contexto y system prompts")
        print(f"   • Precios basados en tarifas de Anthropic (Nov 2024)")
        
        # Advertencia si es muy costoso
        if total_cost > 50:
            print(f"\n⚠️  ADVERTENCIA: El costo estimado es alto (>${50:.0f} USD)")
            print(f"   Considera dividir el documento o usar un modelo más económico")
        
        print("\n" + "=" * 60)
        
        return {
            "tokens_input": total_input_tokens,
            "tokens_output": total_output_tokens,
            "cost_usd": total_cost,
            "blocks": num_blocks
        }

def main():
    parser = argparse.ArgumentParser(description="Estimador de costos de traducción con Claude")
    parser.add_argument("--input", required=True, help="Archivo a analizar (PDF, DOCX, TXT)")
    parser.add_argument("--model", default="claude-sonnet-4-20250514", help="Modelo de Claude")

    args = parser.parse_args()
    
    # Verificar dependencias
    try:
        import pdfplumber
        import tiktoken
    except ImportError as e:
        print(f"Instalando dependencias necesarias...")
        import subprocess
        subprocess.check_call([sys.executable, "-m", "pip", "install", "pdfplumber", "tiktoken", "python-docx", "PyPDF2"])
    
    estimator = CostEstimator()
    estimator.estimate_cost(args.input, args.model)

if __name__ == "__main__":
    main()