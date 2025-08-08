# PPTX to XML Extraction Tool

A desktop application for extracting PowerPoint presentation content and converting it to structured XML format. Built with Python and PyQt6, this tool provides a clean, minimal interface for processing PPTX files.

## Features

- **Clean, Modern UI**: Minimal interface with intuitive file selection and progress indication
- **Comprehensive Content Extraction**: Extracts titles, headings, subheadings, content, bullet points, images, and tables
- **Detailed XML Structure**: Preserves text formatting, slide numbers, and hierarchical content organization
- **Progress Tracking**: Real-time progress updates and status information during extraction
- **Error Handling**: Robust error handling with user-friendly feedback
- **Standalone Executable**: Packaged as a single .exe file for easy distribution
- **Default Downloads Location**: Automatically sets Downloads folder as default output location

## XML Output Structure

The tool generates XML files with the following structure:

```xml
<?xml version="1.0" ?>
<presentation total_slides="3">
  <slide number="1">
    <title bold="true" font_size="44">Slide Title</title>
    <headings>
      <heading font_size="32">Main Heading</heading>
    </headings>
    <subheadings>
      <subheading font_size="24">Subheading Text</subheading>
    </subheadings>
    <content>
      <text_block>
        <bullets>
          <bullet level="0">First bullet point</bullet>
          <bullet level="1">Sub bullet point</bullet>
        </bullets>
      </text_block>
    </content>
    <images>
      <image>Image at position (1234567, 2345678)</image>
    </images>
    <tables>
      <table rows="3" columns="2">
        <row index="0">
          <cell column="0">Header 1</cell>
          <cell column="1">Header 2</cell>
        </row>
      </table>
    </tables>
  </slide>
</presentation>
```

## Installation

### Option 1: Use Pre-built Executable

1. Download the latest release containing:
   - `PPTX_XML_Extractor.exe`
   - `install.bat`

2. Run `install.bat` to install the application:
   - Creates installation directory on Desktop
   - Copies executable to installation location
   - Optionally creates desktop shortcut

3. Launch the application from the desktop shortcut or installation directory

### Option 2: Build from Source

#### Prerequisites

- Python 3.8 or higher
- pip package manager

#### Steps

1. Clone or download the project files
2. Open command prompt in the project directory
3. Run the build script:
   ```bash
   python build_exe.py
   ```
4. The executable will be created in the `dist` folder

#### Manual Installation

If you prefer to run from source:

1. Install dependencies:
   ```bash
   pip install -r requirements.txt
   ```

2. Run the application:
   ```bash
   python main_app.py
   ```

## Usage

1. **Launch the Application**: Double-click the executable or run from command line

2. **Select PPTX File**: 
   - Click "Browse" next to "Select PPTX File"
   - Choose your PowerPoint presentation file (.pptx)

3. **Choose Output Directory**:
   - The Downloads folder is selected by default
   - Click "Browse" to choose a different location

4. **Extract Content**:
   - Click "Extract to XML" to start the process
   - Monitor progress through the progress bar and status updates
   - View detailed logs in the status log area

5. **Access Results**:
   - The XML file will be saved as `[filename]_extracted.txt`
   - Success message will show the exact file location
   - Open the file with any text editor to view the structured XML

## File Structure

```
PPTX XML Extraction Tool/
├── main_app.py              # Main GUI application
├── pptx_extractor.py        # Core extraction engine
├── build_exe.py             # Build script for executable
├── requirements.txt         # Python dependencies
├── README.md               # This documentation
├── install.bat             # Windows installer script (generated)
├── pptx_extractor.spec     # PyInstaller configuration (generated)
└── dist/                   # Built executable (generated)
    └── PPTX_XML_Extractor.exe
```

## Technical Details

### Dependencies

- **PyQt6**: Modern GUI framework for the user interface
- **python-pptx**: Library for reading PowerPoint files
- **lxml**: XML processing and generation
- **PyInstaller**: Packaging tool for creating standalone executables

### Content Extraction Features

- **Text Classification**: Automatically classifies text as titles, headings, subheadings, or content
- **Formatting Preservation**: Maintains bold, italic, font size, and font name information
- **Bullet Point Hierarchy**: Preserves bullet point levels and structure
- **Image Detection**: Identifies and logs image locations within slides
- **Table Extraction**: Extracts table content with row and column structure
- **Error Recovery**: Continues processing even if individual elements fail

### XML Features

- **Well-formed XML**: Generates valid, properly formatted XML
- **Hierarchical Structure**: Maintains slide-based organization
- **Attribute-based Formatting**: Stores formatting as XML attributes
- **Pretty Printing**: Human-readable XML output with proper indentation

## Troubleshooting

### Common Issues

**"Failed to load PPTX file"**
- Ensure the file is a valid .pptx format
- Check that the file is not corrupted or password-protected
- Verify the file is not currently open in PowerPoint

**"No content found in presentation"**
- The presentation may contain only images or complex objects
- Try with a presentation that contains text content

**"Failed to generate XML file"**
- Check that the output directory has write permissions
- Ensure sufficient disk space is available
- Verify the output path is valid

**Application won't start**
- Ensure all dependencies are installed (if running from source)
- Check that PyQt6 is properly installed
- Try running from command line to see error messages

### Performance Notes

- Large presentations (100+ slides) may take several minutes to process
- Complex slides with many elements will take longer to extract
- Progress bar provides real-time updates during processing

## Development

### Building from Source

To modify and rebuild the application:

1. Make changes to the source files
2. Test with: `python main_app.py`
3. Build executable: `python build_exe.py`
4. Test the executable in the `dist` folder

### Customization

- **UI Styling**: Modify styles in `main_app.py` `setup_styles()` method
- **XML Structure**: Adjust XML generation in `pptx_extractor.py` `generate_xml()` method
- **Content Classification**: Update text classification logic in `classify_text_type()` method

## License

This project is provided as-is for educational and practical use. Feel free to modify and distribute according to your needs.

## Support

For issues or questions:
1. Check the troubleshooting section above
2. Review the status log in the application for detailed error information
3. Ensure you're using a valid PPTX file format

## Version History

- **v1.0.0**: Initial release with core extraction functionality
  - PyQt6-based GUI
  - Comprehensive PPTX content extraction
  - XML output with formatting preservation
  - Standalone executable packaging