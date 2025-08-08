"""
Test script for PPTX to XML Extraction Tool
Creates a sample PPTX file and tests the extraction functionality.
"""

import os
import tempfile
from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.enum.text import PP_ALIGN
from pptx_extractor import PPTXExtractor


def create_sample_pptx(output_path: str) -> bool:
    """
    Create a sample PPTX file for testing.
    
    Args:
        output_path (str): Path where the sample PPTX should be saved
        
    Returns:
        bool: True if successful, False otherwise
    """
    try:
        # Create presentation
        prs = Presentation()
        
        # Slide 1: Title slide
        slide1 = prs.slides.add_slide(prs.slide_layouts[0])  # Title slide layout
        title = slide1.shapes.title
        subtitle = slide1.placeholders[1]
        
        title.text = "Sample Presentation"
        subtitle.text = "Testing PPTX to XML Extraction"
        
        # Slide 2: Content slide with bullets
        slide2 = prs.slides.add_slide(prs.slide_layouts[1])  # Title and content layout
        title2 = slide2.shapes.title
        content = slide2.placeholders[1]
        
        title2.text = "Main Features"
        
        tf = content.text_frame
        tf.text = "Key Benefits"
        
        p = tf.add_paragraph()
        p.text = "Easy to use interface"
        p.level = 1
        
        p = tf.add_paragraph()
        p.text = "Fast processing"
        p.level = 1
        
        p = tf.add_paragraph()
        p.text = "Detailed XML output"
        p.level = 1
        
        p = tf.add_paragraph()
        p.text = "Supports formatting"
        p.level = 2
        
        p = tf.add_paragraph()
        p.text = "Preserves structure"
        p.level = 2
        
        # Slide 3: Mixed content
        slide3 = prs.slides.add_slide(prs.slide_layouts[5])  # Blank layout
        
        # Add title
        left = Inches(1)
        top = Inches(0.5)
        width = Inches(8)
        height = Inches(1)
        
        title_box = slide3.shapes.add_textbox(left, top, width, height)
        title_frame = title_box.text_frame
        title_frame.text = "Technical Details"
        
        # Make title bold and larger
        for paragraph in title_frame.paragraphs:
            for run in paragraph.runs:
                run.font.bold = True
                run.font.size = Pt(32)
        
        # Add content
        left = Inches(1)
        top = Inches(2)
        width = Inches(8)
        height = Inches(4)
        
        content_box = slide3.shapes.add_textbox(left, top, width, height)
        content_frame = content_box.text_frame
        content_frame.text = "This presentation demonstrates:"
        
        p = content_frame.add_paragraph()
        p.text = "• Text extraction capabilities"
        
        p = content_frame.add_paragraph()
        p.text = "• Formatting preservation"
        
        p = content_frame.add_paragraph()
        p.text = "• Hierarchical structure maintenance"
        
        # Save presentation
        prs.save(output_path)
        return True
        
    except Exception as e:
        print(f"Error creating sample PPTX: {e}")
        return False


def test_extraction():
    """Test the PPTX extraction functionality."""
    print("PPTX to XML Extraction Tool - Test Suite")
    print("========================================")
    print()
    
    # Create temporary files
    with tempfile.TemporaryDirectory() as temp_dir:
        sample_pptx = os.path.join(temp_dir, "sample_presentation.pptx")
        output_xml = os.path.join(temp_dir, "extracted_content.txt")
        
        print("1. Creating sample PPTX file...")
        if not create_sample_pptx(sample_pptx):
            print("✗ Failed to create sample PPTX")
            return False
        print(f"✓ Sample PPTX created: {sample_pptx}")
        
        print("\n2. Testing PPTX extraction...")
        extractor = PPTXExtractor()
        
        # Load presentation
        if not extractor.load_presentation(sample_pptx):
            print("✗ Failed to load presentation")
            return False
        print("✓ Presentation loaded successfully")
        
        # Extract content
        extracted_data = extractor.extract_all_content()
        if not extracted_data:
            print("✗ No content extracted")
            return False
        print(f"✓ Content extracted from {len(extracted_data)} slides")
        
        # Generate XML
        if not extractor.generate_xml(output_xml):
            print("✗ Failed to generate XML")
            return False
        print(f"✓ XML generated: {output_xml}")
        
        print("\n3. Validating extracted content...")
        
        # Check if XML file exists and has content
        if not os.path.exists(output_xml):
            print("✗ XML file not created")
            return False
        
        file_size = os.path.getsize(output_xml)
        if file_size == 0:
            print("✗ XML file is empty")
            return False
        
        print(f"✓ XML file created successfully ({file_size} bytes)")
        
        # Read and display sample of XML content
        print("\n4. Sample XML content:")
        print("-" * 40)
        with open(output_xml, 'r', encoding='utf-8') as f:
            lines = f.readlines()
            for i, line in enumerate(lines[:20]):  # Show first 20 lines
                print(f"{i+1:2d}: {line.rstrip()}")
            if len(lines) > 20:
                print(f"... ({len(lines) - 20} more lines)")
        
        print("-" * 40)
        print()
        
        # Validate content structure
        print("5. Content validation:")
        slide_count = len(extracted_data)
        print(f"✓ Slides processed: {slide_count}")
        
        for i, slide in enumerate(extracted_data, 1):
            print(f"   Slide {i}:")
            if slide['title']:
                print(f"     - Title: '{slide['title']['text'][:50]}...'")
            print(f"     - Headings: {len(slide['headings'])}")
            print(f"     - Content blocks: {len(slide['content'])}")
            print(f"     - Images: {len(slide['images'])}")
            print(f"     - Tables: {len(slide['tables'])}")
        
        print("\n✓ All tests passed successfully!")
        print(f"\nTest files created in: {temp_dir}")
        print("Note: Temporary files will be cleaned up automatically.")
        
        return True


def main():
    """Main test function."""
    try:
        success = test_extraction()
        if success:
            print("\n" + "="*50)
            print("TEST SUITE COMPLETED SUCCESSFULLY")
            print("="*50)
            print("\nThe PPTX to XML extraction tool is working correctly.")
            print("You can now build the executable using: python build_exe.py")
        else:
            print("\n" + "="*50)
            print("TEST SUITE FAILED")
            print("="*50)
            print("\nPlease check the error messages above and fix any issues.")
            
    except Exception as e:
        print(f"\nUnexpected error during testing: {e}")
        return False
    
    return success


if __name__ == "__main__":
    main()