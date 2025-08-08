"""
PPTX Content Extraction Engine
Extracts content from PowerPoint files and converts to structured XML format.
"""

import os
import xml.etree.ElementTree as ET
from xml.dom import minidom
from pptx import Presentation
from pptx.enum.shapes import MSO_SHAPE_TYPE
from typing import List, Dict, Any
import re


class PPTXExtractor:
    """Main class for extracting content from PPTX files and converting to XML."""
    
    def __init__(self):
        self.presentation = None
        self.extracted_data = []
    
    def load_presentation(self, file_path: str) -> bool:
        """
        Load a PPTX presentation file.
        
        Args:
            file_path (str): Path to the PPTX file
            
        Returns:
            bool: True if successful, False otherwise
        """
        try:
            self.presentation = Presentation(file_path)
            return True
        except Exception as e:
            print(f"Error loading presentation: {e}")
            return False
    
    def extract_text_from_shape(self, shape) -> Dict[str, Any]:
        """
        Extract text content from a shape with formatting information.
        
        Args:
            shape: PowerPoint shape object
            
        Returns:
            dict: Extracted text with formatting details
        """
        text_data = {
            'text': '',
            'type': 'text',
            'formatting': {
                'bold': False,
                'italic': False,
                'font_size': None,
                'font_name': None
            },
            'bullets': []
        }
        
        if not hasattr(shape, 'text_frame') or not shape.text_frame:
            return text_data
        
        full_text = shape.text_frame.text.strip()
        if not full_text:
            return text_data
        
        text_data['text'] = full_text
        
        # Extract paragraph-level information
        for paragraph in shape.text_frame.paragraphs:
            if paragraph.text.strip():
                para_data = {
                    'text': paragraph.text.strip(),
                    'level': paragraph.level,
                    'formatting': {}
                }
                
                # Get formatting from first run if available
                if paragraph.runs:
                    first_run = paragraph.runs[0]
                    if hasattr(first_run, 'font'):
                        para_data['formatting'] = {
                            'bold': first_run.font.bold if first_run.font.bold is not None else False,
                            'italic': first_run.font.italic if first_run.font.italic is not None else False,
                            'font_size': first_run.font.size.pt if first_run.font.size else None,
                            'font_name': first_run.font.name if first_run.font.name else None
                        }
                
                text_data['bullets'].append(para_data)
        
        return text_data
    
    def classify_text_type(self, text: str, shape_top: float, shape_left: float) -> str:
        """
        Classify text as title, heading, subheading, or content based on position and content.
        
        Args:
            text (str): The text content
            shape_top (float): Vertical position of the shape
            shape_left (float): Horizontal position of the shape
            
        Returns:
            str: Classification of the text type
        """
        text_lower = text.lower().strip()
        
        # Simple heuristics for classification
        if shape_top < 1000000:  # Top area of slide (in EMUs)
            if len(text) < 100 and not text.endswith('.'):
                return 'title'
            elif len(text) < 150:
                return 'heading'
        
        # Check for heading patterns
        if (text.isupper() and len(text) < 80) or \
           (text.endswith(':') and len(text) < 100) or \
           (re.match(r'^\d+\.', text) and len(text) < 100):
            return 'subheading'
        
        return 'content'
    
    def extract_slide_content(self, slide, slide_number: int) -> Dict[str, Any]:
        """
        Extract all content from a single slide.
        
        Args:
            slide: PowerPoint slide object
            slide_number (int): Slide number (1-based)
            
        Returns:
            dict: Structured slide content
        """
        slide_data = {
            'slide_number': slide_number,
            'title': '',
            'headings': [],
            'subheadings': [],
            'content': [],
            'images': [],
            'tables': []
        }
        
        for shape in slide.shapes:
            if shape.shape_type == MSO_SHAPE_TYPE.TEXT_BOX or \
               shape.shape_type == MSO_SHAPE_TYPE.PLACEHOLDER:
                
                text_data = self.extract_text_from_shape(shape)
                if text_data['text']:
                    text_type = self.classify_text_type(
                        text_data['text'], 
                        shape.top, 
                        shape.left
                    )
                    
                    text_data['type'] = text_type
                    
                    if text_type == 'title' and not slide_data['title']:
                        slide_data['title'] = text_data
                    elif text_type == 'heading':
                        slide_data['headings'].append(text_data)
                    elif text_type == 'subheading':
                        slide_data['subheadings'].append(text_data)
                    else:
                        slide_data['content'].append(text_data)
            
            elif shape.shape_type == MSO_SHAPE_TYPE.PICTURE:
                slide_data['images'].append({
                    'type': 'image',
                    'description': f'Image at position ({shape.left}, {shape.top})'
                })
            
            elif shape.shape_type == MSO_SHAPE_TYPE.TABLE:
                table_data = self.extract_table_content(shape)
                if table_data:
                    slide_data['tables'].append(table_data)
        
        return slide_data
    
    def extract_table_content(self, shape) -> Dict[str, Any]:
        """
        Extract content from table shapes.
        
        Args:
            shape: Table shape object
            
        Returns:
            dict: Table content structure
        """
        if not hasattr(shape, 'table'):
            return None
        
        table = shape.table
        table_data = {
            'type': 'table',
            'rows': [],
            'columns': len(table.columns),
            'row_count': len(table.rows)
        }
        
        for row in table.rows:
            row_data = []
            for cell in row.cells:
                cell_text = cell.text.strip() if cell.text else ''
                row_data.append(cell_text)
            table_data['rows'].append(row_data)
        
        return table_data
    
    def extract_all_content(self) -> List[Dict[str, Any]]:
        """
        Extract content from all slides in the presentation.
        
        Returns:
            list: List of slide data dictionaries
        """
        if not self.presentation:
            return []
        
        self.extracted_data = []
        
        for i, slide in enumerate(self.presentation.slides, 1):
            slide_content = self.extract_slide_content(slide, i)
            self.extracted_data.append(slide_content)
        
        return self.extracted_data
    
    def generate_xml(self, output_path: str) -> bool:
        """
        Generate XML file from extracted content.
        
        Args:
            output_path (str): Path where XML file should be saved
            
        Returns:
            bool: True if successful, False otherwise
        """
        try:
            print(f"DEBUG: Starting XML generation for {len(self.extracted_data)} slides")
            print(f"DEBUG: Output path: {output_path}")
            
            # Check write permissions first
            try:
                import tempfile
                test_file = output_path + ".test"
                with open(test_file, 'w', encoding='utf-8') as f:
                    f.write("test")
                os.remove(test_file)
                print("DEBUG: Write permissions verified")
            except Exception as perm_e:
                print(f"DEBUG: Write permission error: {perm_e}")
                raise Exception(f"Cannot write to output path: {perm_e}")
            
            # Create root element
            root = ET.Element('presentation')
            root.set('total_slides', str(len(self.extracted_data)))
            print("DEBUG: Created root XML element")
            
            for slide_idx, slide_data in enumerate(self.extracted_data):
                print(f"DEBUG: Processing slide {slide_idx + 1}")
                slide_elem = ET.SubElement(root, 'slide')
                slide_elem.set('number', str(slide_data['slide_number']))
                
                # Add title
                if slide_data['title']:
                    print(f"DEBUG: Adding title: {slide_data['title']['text'][:50]}...")
                    title_elem = ET.SubElement(slide_elem, 'title')
                    # Clean text before adding to XML
                    clean_title = self._clean_xml_text(slide_data['title']['text'])
                    title_elem.text = clean_title
                    self._add_formatting_attributes(title_elem, slide_data['title']['formatting'])
                
                # Add headings
                if slide_data['headings']:
                    print(f"DEBUG: Adding {len(slide_data['headings'])} headings")
                    headings_elem = ET.SubElement(slide_elem, 'headings')
                    for heading in slide_data['headings']:
                        heading_elem = ET.SubElement(headings_elem, 'heading')
                        clean_heading = self._clean_xml_text(heading['text'])
                        heading_elem.text = clean_heading
                        self._add_formatting_attributes(heading_elem, heading['formatting'])
                
                # Add subheadings
                if slide_data['subheadings']:
                    print(f"DEBUG: Adding {len(slide_data['subheadings'])} subheadings")
                    subheadings_elem = ET.SubElement(slide_elem, 'subheadings')
                    for subheading in slide_data['subheadings']:
                        subheading_elem = ET.SubElement(subheadings_elem, 'subheading')
                        clean_subheading = self._clean_xml_text(subheading['text'])
                        subheading_elem.text = clean_subheading
                        self._add_formatting_attributes(subheading_elem, subheading['formatting'])
                
                # Add content with bullet points
                if slide_data['content']:
                    print(f"DEBUG: Adding {len(slide_data['content'])} content items")
                    content_elem = ET.SubElement(slide_elem, 'content')
                    for content_item in slide_data['content']:
                        item_elem = ET.SubElement(content_elem, 'text_block')
                        clean_content = self._clean_xml_text(content_item['text'])
                        item_elem.text = clean_content
                        self._add_formatting_attributes(item_elem, content_item['formatting'])
                        
                        # Add bullet points if any
                        if content_item['bullets']:
                            bullets_elem = ET.SubElement(item_elem, 'bullets')
                            for bullet in content_item['bullets']:
                                bullet_elem = ET.SubElement(bullets_elem, 'bullet')
                                bullet_elem.set('level', str(bullet['level']))
                                clean_bullet = self._clean_xml_text(bullet['text'])
                                bullet_elem.text = clean_bullet
                                self._add_formatting_attributes(bullet_elem, bullet['formatting'])
                
                # Add images
                if slide_data['images']:
                    print(f"DEBUG: Adding {len(slide_data['images'])} images")
                    images_elem = ET.SubElement(slide_elem, 'images')
                    for image in slide_data['images']:
                        image_elem = ET.SubElement(images_elem, 'image')
                        clean_desc = self._clean_xml_text(image['description'])
                        image_elem.text = clean_desc
                
                # Add tables
                if slide_data['tables']:
                    print(f"DEBUG: Adding {len(slide_data['tables'])} tables")
                    tables_elem = ET.SubElement(slide_elem, 'tables')
                    for table in slide_data['tables']:
                        table_elem = ET.SubElement(tables_elem, 'table')
                        table_elem.set('rows', str(table['row_count']))
                        table_elem.set('columns', str(table['columns']))
                        
                        for row_idx, row in enumerate(table['rows']):
                            row_elem = ET.SubElement(table_elem, 'row')
                            row_elem.set('index', str(row_idx))
                            for col_idx, cell in enumerate(row):
                                cell_elem = ET.SubElement(row_elem, 'cell')
                                cell_elem.set('column', str(col_idx))
                                clean_cell = self._clean_xml_text(cell)
                                cell_elem.text = clean_cell
            
            print("DEBUG: XML tree structure created successfully")
            
            # Convert to string first to catch XML serialization errors
            try:
                xml_bytes = ET.tostring(root, encoding='utf-8')
                print("DEBUG: XML serialization successful")
            except Exception as xml_e:
                print(f"DEBUG: XML serialization error: {xml_e}")
                raise Exception(f"XML serialization failed: {xml_e}")
            
            # Pretty print XML
            try:
                xml_str = minidom.parseString(xml_bytes).toprettyxml(indent="  ")
                print("DEBUG: XML pretty printing successful")
            except Exception as pretty_e:
                print(f"DEBUG: XML pretty printing error: {pretty_e}")
                # Fallback to basic XML without pretty printing
                xml_str = xml_bytes.decode('utf-8')
            
            # Write to file
            try:
                with open(output_path, 'w', encoding='utf-8') as f:
                    f.write(xml_str)
                print(f"DEBUG: XML file written successfully to {output_path}")
            except Exception as write_e:
                print(f"DEBUG: File write error: {write_e}")
                raise Exception(f"Failed to write XML file: {write_e}")
            
            return True
            
        except Exception as e:
            print(f"ERROR: XML generation failed: {e}")
            print(f"ERROR: Exception type: {type(e).__name__}")
            import traceback
            print(f"ERROR: Full traceback:\n{traceback.format_exc()}")
            return False
    
    def _clean_xml_text(self, text: str) -> str:
        """
        Clean text to ensure it's valid for XML serialization.
        
        Args:
            text: Raw text that may contain invalid XML characters
            
        Returns:
            str: Cleaned text safe for XML
        """
        if not text:
            return ""
        
        # Remove or replace invalid XML characters
        # XML 1.0 valid characters: #x9 | #xA | #xD | [#x20-#xD7FF] | [#xE000-#xFFFD] | [#x10000-#x10FFFF]
        valid_chars = []
        for char in text:
            code = ord(char)
            if (code == 0x09 or code == 0x0A or code == 0x0D or
                (0x20 <= code <= 0xD7FF) or
                (0xE000 <= code <= 0xFFFD) or
                (0x10000 <= code <= 0x10FFFF)):
                valid_chars.append(char)
            else:
                # Replace invalid characters with a space or remove them
                print(f"DEBUG: Removing invalid XML character: U+{code:04X}")
                valid_chars.append(' ')
        
        cleaned_text = ''.join(valid_chars)
        
        # Remove excessive whitespace
        cleaned_text = re.sub(r'\s+', ' ', cleaned_text).strip()
        
        return cleaned_text

    def _add_formatting_attributes(self, element: ET.Element, formatting: Dict[str, Any]):
        """
        Add formatting attributes to XML element.
        
        Args:
            element: XML element to add attributes to
            formatting: Formatting dictionary
        """
        if formatting.get('bold'):
            element.set('bold', 'true')
        if formatting.get('italic'):
            element.set('italic', 'true')
        if formatting.get('font_size'):
            element.set('font_size', str(formatting['font_size']))
        if formatting.get('font_name'):
            # Clean font name as well since it goes into XML attributes
            clean_font_name = self._clean_xml_text(formatting['font_name'])
            element.set('font_name', clean_font_name)


def extract_pptx_to_xml(pptx_path: str, output_path: str) -> bool:
    """
    Convenience function to extract PPTX content to XML.
    
    Args:
        pptx_path (str): Path to input PPTX file
        output_path (str): Path for output XML file
        
    Returns:
        bool: True if successful, False otherwise
    """
    extractor = PPTXExtractor()
    
    if not extractor.load_presentation(pptx_path):
        return False
    
    extractor.extract_all_content()
    return extractor.generate_xml(output_path)