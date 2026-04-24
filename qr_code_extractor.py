#!/usr/bin/env python3
"""
QR Code PDF Extractor and Linker

Diese Anwendung extrahiert QR-Codes aus einer PDF-Datei, liest die Zieladressen aus,
erstellt eine CSV/Excel/DOCX-Liste und verlinkt die QR-Codes im PDF direkt mit den Zieladressen.
"""

import fitz  # PyMuPDF
import cv2
import numpy as np
from pyzbar import pyzbar
from PIL import Image
import pandas as pd
import argparse
import os
from datetime import datetime
import io


def extract_qr_codes_from_pdf(pdf_path, min_size=50):
    """
    Extrahiert QR-Codes aus einer PDF-Datei.
    
    Args:
        pdf_path: Pfad zur PDF-Datei
        min_size: Minimale Größe des QR-Codes in Pixeln
    
    Returns:
        Liste von Dictionaries mit QR-Code Informationen
    """
    qr_codes = []
    
    print(f"Öffne PDF-Datei: {pdf_path}")
    doc = fitz.open(pdf_path)
    total_pages = len(doc)
    print(f"Gesamtseiten: {total_pages}")
    
    for page_num in range(total_pages):
        print(f"Verarbeite Seite {page_num + 1}/{total_pages}...")
        page = doc[page_num]
        
        # Render page with high resolution for small QR codes
        # 300 DPI für bessere Erkennung kleiner QR-Codes (2.5cm x 2.5cm)
        zoom = 3.0
        mat = fitz.Matrix(zoom, zoom)
        pix = page.get_pixmap(matrix=mat)
        
        # Convert to numpy array
        img_data = np.frombuffer(pix.samples, dtype=np.uint8).reshape(pix.height, pix.width, pix.n)
        
        # Convert to grayscale if needed
        if pix.n == 4:  # RGBA
            gray = cv2.cvtColor(img_data, cv2.COLOR_RGBA2GRAY)
        elif pix.n == 3:  # RGB
            gray = cv2.cvtColor(img_data, cv2.COLOR_RGB2GRAY)
        else:
            gray = img_data
        
        # Apply adaptive thresholding for better QR code detection
        binary = cv2.adaptiveThreshold(
            gray, 255, cv2.ADAPTIVE_THRESH_GAUSSIAN_C, cv2.THRESH_BINARY, 11, 2
        )
        
        # Try multiple methods for QR code detection
        detected_codes = []
        
        # Method 1: Direct detection on grayscale
        codes_gray = pyzbar.decode(gray)
        detected_codes.extend(codes_gray)
        
        # Method 2: Detection on binary image
        codes_binary = pyzbar.decode(binary)
        detected_codes.extend(codes_binary)
        
        # Method 3: Inverted binary
        binary_inv = cv2.bitwise_not(binary)
        codes_inv = pyzbar.decode(binary_inv)
        detected_codes.extend(codes_inv)
        
        # Remove duplicates based on data and position
        seen = set()
        unique_codes = []
        for code in detected_codes:
            key = (code.data.decode('utf-8', errors='ignore'), code.rect.left, code.rect.top)
            if key not in seen:
                seen.add(key)
                unique_codes.append(code)
        
        # Process each unique QR code
        for i, code in enumerate(unique_codes):
            if code.type == 'QRCODE':
                data = code.data.decode('utf-8', errors='ignore')
                
                # Calculate actual position in original page coordinates
                rect = code.rect
                x = rect.left / zoom
                y = rect.top / zoom
                width = rect.width / zoom
                height = rect.height / zoom
                
                qr_info = {
                    'page': page_num + 1,
                    'qr_index': len([q for q in qr_codes if q['page'] == page_num + 1]) + 1,
                    'data': data,
                    'x': x,
                    'y': y,
                    'width': width,
                    'height': height,
                    'rect_zoomed': [rect.left, rect.top, rect.left + rect.width, rect.top + rect.height],
                    'zoom': zoom
                }
                
                qr_codes.append(qr_info)
                print(f"  ✓ QR-Code gefunden auf Seite {page_num + 1}: {data[:50]}{'...' if len(data) > 50 else ''}")
    
    doc.close()
    return qr_codes


def create_output_files(qr_codes, output_dir, base_name):
    """
    Erstellt Ausgabe-Dateien (CSV, Excel, DOCX) mit den QR-Code Daten.
    
    Args:
        qr_codes: Liste von QR-Code Informationen
        output_dir: Ausgabeverzeichnis
        base_name: Basisname für die Ausgabedateien
    """
    os.makedirs(output_dir, exist_ok=True)
    
    # Prepare data for export
    data = []
    for qr in qr_codes:
        data.append({
            'Seite': qr['page'],
            'QR-Code Nr.': qr['qr_index'],
            'Zieladresse': qr['data'],
            'Position X': round(qr['x'], 2),
            'Position Y': round(qr['y'], 2),
            'Breite (mm)': round(qr['width'] * 25.4 / 72, 2),  # Approximate conversion
            'Höhe (mm)': round(qr['height'] * 25.4 / 72, 2)
        })
    
    df = pd.DataFrame(data)
    
    # Create CSV
    csv_path = os.path.join(output_dir, f"{base_name}_qr_codes.csv")
    df.to_csv(csv_path, index=False, encoding='utf-8-sig', sep=';')
    print(f"✓ CSV-Datei erstellt: {csv_path}")
    
    # Create Excel
    excel_path = os.path.join(output_dir, f"{base_name}_qr_codes.xlsx")
    df.to_excel(excel_path, index=False, sheet_name='QR-Codes')
    print(f"✓ Excel-Datei erstellt: {excel_path}")
    
    # Create DOCX
    try:
        from docx import Document
        from docx.shared import Inches, Pt
        from docx.enum.text import WD_ALIGN_PARAGRAPH
        
        doc = Document()
        
        # Title
        title = doc.add_heading('QR-Code Extraktion Report', 0)
        title.alignment = WD_ALIGN_PARAGRAPH.CENTER
        
        # Metadata
        doc.add_paragraph(f'Erstellt am: {datetime.now().strftime("%d.%m.%Y %H:%M:%S")}')
        doc.add_paragraph(f'Quelle: {base_name}.pdf')
        doc.add_paragraph(f'Anzahl gefundener QR-Codes: {len(qr_codes)}')
        
        # Table
        table = doc.add_table(rows=1, cols=6)
        table.style = 'Table Grid'
        
        # Header row
        hdr_cells = table.rows[0].cells
        headers = ['Seite', 'QR-Code Nr.', 'Zieladresse', 'Position X', 'Position Y', 'Größe (mm)']
        for i, header in enumerate(headers):
            hdr_cells[i].text = header
            hdr_cells[i].paragraphs[0].runs[0].bold = True
        
        # Data rows
        for qr in qr_codes:
            row_cells = table.add_row().cells
            row_cells[0].text = str(qr['page'])
            row_cells[1].text = str(qr['qr_index'])
            row_cells[2].text = qr['data']
            row_cells[3].text = str(round(qr['x'], 2))
            row_cells[4].text = str(round(qr['y'], 2))
            size_mm = f"{round(qr['width'] * 25.4 / 72, 1)} x {round(qr['height'] * 25.4 / 72, 1)}"
            row_cells[5].text = size_mm
        
        docx_path = os.path.join(output_dir, f"{base_name}_qr_codes.docx")
        doc.save(docx_path)
        print(f"✓ DOCX-Datei erstellt: {docx_path}")
    except Exception as e:
        print(f"⚠ DOCX-Erstellung fehlgeschlagen: {e}")
    
    return csv_path, excel_path


def add_links_to_pdf(pdf_path, qr_codes, output_path):
    """
    Fügt anklickbare Links zu den QR-Codes im PDF hinzu.
    
    Args:
        pdf_path: Pfad zur Original-PDF
        qr_codes: Liste von QR-Code Informationen
        output_path: Pfad für die Ausgabe-PDF
    """
    print(f"Erstelle verlinkte PDF: {output_path}")
    
    doc = fitz.open(pdf_path)
    links_added = 0
    
    for qr in qr_codes:
        page_num = qr['page'] - 1  # 0-indexed
        page = doc[page_num]
        
        # Get the rectangle in original page coordinates
        rect_zoomed = qr['rect_zoomed']
        zoom = qr['zoom']
        
        # Convert back to original coordinates
        rect = fitz.Rect(
            rect_zoomed[0] / zoom,
            rect_zoomed[1] / zoom,
            rect_zoomed[2] / zoom,
            rect_zoomed[3] / zoom
        )
        
        # Add a small margin around the QR code
        rect = rect + (-2, -2, 2, 2)
        
        # Create link annotation
        target_url = qr['data']
        
        # Validate URL
        if not target_url.startswith(('http://', 'https://', 'mailto:', 'tel:')):
            # Try to detect if it's a URL without protocol
            if '.' in target_url and not target_url.startswith('/'):
                target_url = 'https://' + target_url
        
        # Create link
        link = {
            'kind': fitz.LINK_URI,
            'from': rect,
            'uri': target_url
        }
        
        page.insert_link(link)
        links_added += 1
    
    # Save the modified PDF
    doc.save(output_path)
    doc.close()
    
    print(f"✓ {links_added} Links zur PDF hinzugefügt")
    print(f"✓ Verlinkte PDF gespeichert: {output_path}")
    
    return output_path


def main():
    parser = argparse.ArgumentParser(
        description='QR-Codes aus PDF extrahieren und verlinken',
        formatter_class=argparse.RawDescriptionHelpFormatter,
        epilog="""
Beispiele:
  %(prog)s input.pdf                    # Standardverarbeitung
  %(prog)s input.pdf -o ./output        # Mit Ausgabezeichnis
  %(prog)s input.pdf --no-link          # Ohne PDF-Verlinkung
  %(prog)s input.pdf --formats csv      # Nur CSV erstellen
        """
    )
    
    parser.add_argument('pdf_file', help='Pfad zur PDF-Datei')
    parser.add_argument('-o', '--output-dir', default='./output',
                       help='Ausgabeverzeichnis (Standard: ./output)')
    parser.add_argument('--no-link', action='store_true',
                       help='Keine Links zur PDF hinzufügen')
    parser.add_argument('--formats', nargs='+', choices=['csv', 'xlsx', 'docx', 'all'],
                       default=['all'], help='Ausgabeformate (Standard: all)')
    parser.add_argument('--min-size', type=int, default=50,
                       help='Minimale QR-Code Größe in Pixeln (Standard: 50)')
    
    args = parser.parse_args()
    
    # Check if file exists
    if not os.path.exists(args.pdf_file):
        print(f"Fehler: Datei '{args.pdf_file}' nicht gefunden!")
        return 1
    
    # Generate base name
    base_name = os.path.splitext(os.path.basename(args.pdf_file))[0]
    
    print("=" * 60)
    print("QR-Code PDF Extractor and Linker")
    print("=" * 60)
    print(f"Eingabedatei: {args.pdf_file}")
    print(f"Ausgabeverzeichnis: {args.output_dir}")
    print("=" * 60)
    
    # Step 1: Extract QR codes
    print("\n[1/3] Extrahiere QR-Codes...")
    qr_codes = extract_qr_codes_from_pdf(args.pdf_file, args.min_size)
    
    if not qr_codes:
        print("\n⚠ Keine QR-Codes gefunden!")
        return 0
    
    print(f"\n✓ Insgesamt {len(qr_codes)} QR-Code(s) gefunden")
    
    # Step 2: Create output files
    print("\n[2/3] Erstelle Ausgabedateien...")
    create_output_files(qr_codes, args.output_dir, base_name)
    
    # Step 3: Add links to PDF
    if not args.no_link:
        print("\n[3/3] Füge Links zur PDF hinzu...")
        output_pdf = os.path.join(args.output_dir, f"{base_name}_with_links.pdf")
        add_links_to_pdf(args.pdf_file, qr_codes, output_pdf)
    else:
        print("\n[3/3] Überspringe PDF-Verlinkung (--no-link)")
    
    print("\n" + "=" * 60)
    print("Fertig!")
    print("=" * 60)
    print(f"\nAusgabedateien:")
    print(f"  - {args.output_dir}/{base_name}_qr_codes.csv")
    print(f"  - {args.output_dir}/{base_name}_qr_codes.xlsx")
    print(f"  - {args.output_dir}/{base_name}_qr_codes.docx")
    if not args.no_link:
        print(f"  - {args.output_dir}/{base_name}_with_links.pdf")
    print("\nDie QR-Codes in der verlinkten PDF können jetzt angeklickt werden!")
    
    return 0


if __name__ == '__main__':
    exit(main())
