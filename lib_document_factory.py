import pandas as pd
import numbers
from docx import Document
from docx.shared import Inches, Pt, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.section import WD_ORIENTATION, WD_SECTION
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.oxml.ns import qn
from docx.oxml import OxmlElement
import io

# ==============================================================================
# CONFIGURATION
# ==============================================================================
# Enterprise styling constants
vColourPrimary = (0, 51, 102)   # Navy Blue
vColourAccent  = (255, 0, 0)    # Red (for alerts/negatives)
vColourGrey    = (100, 100, 100)
vColourZebra   = "F2F2F2"       # Very light grey for table rows
vColourTotal   = "E0E0E0"       # Distinct grey for Total row (Footer style)

# ==============================================================================
# 1. CORE LAYOUT HELPERS (The "Grid" System)
# ==============================================================================

def create_document_core():
    """
    Creates a blank document with strict corporate margins.
    Sets default language to UK English.
    Returns: doc object
    """
    vDoc = Document()
    
    # Set Margins
    vSections = vDoc.sections
    for vSection in vSections:
        vSection.top_margin = Inches(1.0)
        vSection.bottom_margin = Inches(1.0)
        vSection.left_margin = Inches(1.0)
        vSection.right_margin = Inches(1.0)
        
    # Set Default Style Language to en-GB
    vStyles = vDoc.styles
    if 'Normal' in vStyles:
        vNormal = vStyles['Normal']
        vRPr = vNormal.element.get_or_add_rPr()
        vLang = OxmlElement('w:lang')
        vLang.set(qn('w:val'), 'en-GB')
        vRPr.append(vLang)
        
    return vDoc

def _set_corporate_font(vRun, vSize=11, vBold=False, vItalic=False, vColourRgb=(0, 0, 0)):
    """
    Private helper: Forces specific font style on a 'Run' (chunk of text).
    Includes XML hack to force 'Arial' over Word's default 'Calibri'.
    Enforces UK English language.
    """
    vFont = vRun.font
    vFont.name = 'Arial'
    vFont.size = Pt(vSize)
    vFont.bold = vBold
    vFont.italic = vItalic
    vFont.color.rgb = RGBColor(*vColourRgb)
    
    # XML Hacks
    vRPr = vRun._element.get_or_add_rPr()
    
    # 1. Enforce Font Family
    vRFonts = OxmlElement('w:rFonts')
    vRFonts.set(qn('w:ascii'), 'Arial')
    vRFonts.set(qn('w:hAnsi'), 'Arial')
    vRPr.append(vRFonts)
    
    # 2. Enforce UK English (en-GB)
    vLang = OxmlElement('w:lang')
    vLang.set(qn('w:val'), 'en-GB')
    vRPr.append(vLang)

def _set_cell_shading(vCell, vHexColor):
    """
    Private helper: Applies background shading to a table cell via XML.
    vHexColor: string like "F2F2F2" (no #)
    """
    vTcPr = vCell._element.get_or_add_tcPr()
    vShd = OxmlElement('w:shd')
    vShd.set(qn('w:fill'), vHexColor)
    vTcPr.append(vShd)

def _set_top_border(vCell):
    """
    Private helper: Adds a single top border to a cell (for Total rows).
    """
    vTcPr = vCell._element.get_or_add_tcPr()
    vTcBorders = OxmlElement('w:tcBorders')
    vTop = OxmlElement('w:top')
    vTop.set(qn('w:val'), 'single')
    vTop.set(qn('w:sz'), '4') # Line width (1/8 pt)
    vTop.set(qn('w:space'), '0')
    vTop.set(qn('w:color'), '000000')
    vTcBorders.append(vTop)
    vTcPr.append(vTcBorders)

def _render_table_cell(vCell, vVal, vTargetAlign, vIsTotalRow=False, vZebraColor=None):
    """
    Private helper: Renders a single table cell with logic for formatting/types.
    Moved out of add_styled_table to ensure clean scope and reliability.
    """
    vDisplayVal = str(vVal)
    vIsNegative = False
    vParagraph = vCell.paragraphs[0]
    
    # Default alignment
    vParagraph.alignment = WD_ALIGN_PARAGRAPH.LEFT
    
    # 1. Determine Display Value & Alignment
    if isinstance(vVal, numbers.Number) and vVal != "":
        vParagraph.alignment = vTargetAlign
        vIsNegative = vVal < 0
        
        # Integer vs Float formatting
        if float(vVal).is_integer():
            vDisplayVal = f"{int(vVal):,}" 
        else:
            vDisplayVal = f"{vVal:,.2f}" 
    
    # 2. Set Text
    vCell.text = vDisplayVal
    
    # 3. Capture/Create Run
    vParagraph = vCell.paragraphs[0] # Re-fetch after setting text
    if vParagraph.runs:
        vRun = vParagraph.runs[0]
    else:
        vRun = vParagraph.add_run(vDisplayVal)
    
    # 4. Re-apply Alignment (Word sometimes resets this after text set)
    if isinstance(vVal, numbers.Number) and vVal != "":
        vParagraph.alignment = vTargetAlign
        
    # 5. Apply Base Font
    _set_corporate_font(vRun)

    # 6. Apply Styling Overrides
    if vIsTotalRow:
        # Total Row: Bold + Top Border + Specific Shading
        _set_top_border(vCell)
        _set_cell_shading(vCell, vColourTotal)
        _set_corporate_font(vRun, vBold=True)
    elif vZebraColor:
        # Zebra Shading (only if not Total row)
        _set_cell_shading(vCell, vZebraColor)
        
    # Negative Number Styling (only if not Total row, to avoid clashing with Bold)
    if vIsNegative and not vIsTotalRow:
        _set_corporate_font(vRun, vColourRgb=vColourAccent)


def add_page_break(vDoc):
    """Inserts a hard page break."""
    vDoc.add_page_break()

def add_vertical_spacer(vDoc, vLines=1):
    """
    Adds manual vertical space (return characters).
    vLines: Number of empty lines to add.
    """
    for _ in range(vLines):
        vDoc.add_paragraph()

def switch_orientation(vDoc, vOrientation='LANDSCAPE'):
    """
    Inserts a NEW SECTION and switches the page orientation.
    vOrientation: 'LANDSCAPE' or 'PORTRAIT'
    """
    vSection = vDoc.add_section(WD_SECTION.NEW_PAGE)
    vCurrentWidth = vSection.page_width
    vCurrentHeight = vSection.page_height
    
    if vOrientation.upper() == 'LANDSCAPE':
        vSection.orientation = WD_ORIENTATION.LANDSCAPE
        # If currently portrait (Width < Height), swap them
        if vCurrentWidth < vCurrentHeight:
            vSection.page_width = vCurrentHeight
            vSection.page_height = vCurrentWidth
    else:
        vSection.orientation = WD_ORIENTATION.PORTRAIT
        # If currently landscape (Width > Height), swap them
        if vCurrentWidth > vCurrentHeight:
            vSection.page_width = vCurrentHeight
            vSection.page_height = vCurrentWidth

def add_footer(vDoc, vText):
    """
    Adds a standardized footer.
    UPDATED: Now targets only the first section to prevent duplication
    in documents with linked sections (e.g. Landscape pages).
    """
    # We only write to the first section.
    # Subsequent sections (like Landscape pages) link to this by default.
    vSection = vDoc.sections[0]
    vFooter = vSection.footer
    vParagraph = vFooter.paragraphs[0]
    vParagraph.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    vRun = vParagraph.add_run(vText)
    _set_corporate_font(vRun, vSize=8, vColourRgb=vColourGrey)

# ==============================================================================
# 2. COMPONENT BUILDERS (The "Pixel Perfect" Logic)
# ==============================================================================

def add_header_with_logo(vDoc, vTitleText, vSubtitleText, vLogoPath=None):
    """
    Creates a 2-column invisible table. Left col: Logo. Right col: Title aligned right.
    """
    vTable = vDoc.add_table(rows=1, cols=2)
    vTable.autofit = False 
    vTable.allow_autofit = False
    
    vTable.columns[0].width = Inches(1.5) # Logo area
    vTable.columns[1].width = Inches(5.0) # Text area

    # Cell 1: Logo
    vCellLogo = vTable.cell(0, 0)
    if vLogoPath:
        try:
            vParagraph = vCellLogo.paragraphs[0]
            vRun = vParagraph.add_run()
            vRun.add_picture(vLogoPath, width=Inches(1.2))
        except FileNotFoundError:
            vCellLogo.text = "[LOGO MISSING]"

    # Cell 2: Title (Right Aligned)
    vCellText = vTable.cell(0, 1)
    vParTitle = vCellText.paragraphs[0]
    vParTitle.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    
    vRunTitle = vParTitle.add_run(vTitleText + "\n")
    _set_corporate_font(vRunTitle, vSize=24, vBold=True, vColourRgb=vColourPrimary)
    
    vRunSub = vParTitle.add_run(vSubtitleText)
    _set_corporate_font(vRunSub, vSize=12, vColourRgb=vColourGrey)

def add_table_of_contents(vDoc):
    """
    Inserts a TOC field code. 
    NOTE: User must right-click > 'Update Field' in Word to generate the numbers.
    """
    vDoc.add_paragraph("\n")
    vPar = vDoc.add_paragraph()
    vRun = vPar.add_run()
    
    # XML Magic to insert Field Code { TOC \o "1-3" \h \z \u }
    vFldChar = OxmlElement('w:fldChar')
    vFldChar.set(qn('w:fldCharType'), 'begin')
    vRun._element.append(vFldChar)
    
    vInstrText = OxmlElement('w:instrText')
    vInstrText.set(qn('xml:space'), 'preserve')
    vInstrText.text = 'TOC \\o "1-3" \\h \\z \\u'
    vRun._element.append(vInstrText)
    
    vFldChar = OxmlElement('w:fldChar')
    vFldChar.set(qn('w:fldCharType'), 'separate')
    vRun._element.append(vFldChar)
    
    vFldChar = OxmlElement('w:fldChar')
    vFldChar.set(qn('w:fldCharType'), 'end')
    vRun._element.append(vFldChar)

def add_section_header(vDoc, vText):
    """
    Adds a standard H1 style header that appears in TOC.
    """
    vPar = vDoc.add_paragraph()
    vPar.style = 'Heading 1' # Required for TOC to pick it up
    vRun = vPar.add_run(vText)
    _set_corporate_font(vRun, vSize=16, vBold=True, vColourRgb=vColourPrimary)

def add_paragraph_text(vDoc, vText):
    """Adds standard body text"""
    vPar = vDoc.add_paragraph()
    vRun = vPar.add_run(vText)
    _set_corporate_font(vRun, vSize=11, vColourRgb=(0,0,0))

def add_list_item(vDoc, vText, vStyle='List Bullet'):
    """
    Adds a list item.
    vStyle: 'List Bullet' (default) or 'List Number'
    """
    vPar = vDoc.add_paragraph(style=vStyle)
    vRun = vPar.add_run(vText)
    _set_corporate_font(vRun, vSize=11, vColourRgb=(0,0,0))

def add_caption(vDoc, vText):
    """
    Adds a figure/table caption.
    Style: Centered, Small, Italic, Grey.
    """
    vPar = vDoc.add_paragraph()
    vPar.alignment = WD_ALIGN_PARAGRAPH.CENTER
    vRun = vPar.add_run(vText)
    _set_corporate_font(vRun, vSize=9, vItalic=True, vColourRgb=vColourGrey)

def add_callout_box(vDoc, vTitle, vText, vColor='BLUE'):
    """
    Draws a shaded box with a border to highlight specific text.
    vColor: 'BLUE', 'RED', 'GREEN', 'GREY' (Defaults to GREY)
    """
    # Define colour map (Pastel backgrounds for readability)
    vColourMap = {
        'BLUE': 'E6F3FF',  # Light Blue
        'RED': 'FFE6E6',   # Light Red
        'GREEN': 'E6FFE6', # Light Green
        'GREY': 'F2F2F2'   # Light Grey
    }
    vHexColor = vColourMap.get(vColor.upper(), 'F2F2F2')
    
    # Use a single-cell table for the box effect
    vTable = vDoc.add_table(rows=1, cols=1)
    vTable.style = 'Table Grid' # Adds the border
    vTable.autofit = False
    vTable.alignment = WD_TABLE_ALIGNMENT.CENTER
    # Width roughly matching the text area (6.0 - 6.5 inches)
    vTable.columns[0].width = Inches(6.0)
    
    vCell = vTable.cell(0, 0)
    _set_cell_shading(vCell, vHexColor)
    
    # Add Content to the cell
    vPar = vCell.paragraphs[0]
    
    if vTitle:
        vRunTitle = vPar.add_run(vTitle + "\n")
        _set_corporate_font(vRunTitle, vSize=12, vBold=True, vColourRgb=vColourPrimary)
    
    vRunText = vPar.add_run(vText)
    _set_corporate_font(vRunText, vSize=11)

def add_two_column_content(vDoc, vLeftContent, vRightContent):
    """
    Creates a 2-column invisible table to place text or charts side-by-side.
    vLeftContent/vRightContent: Can be a string (text) or a Matplotlib Figure.
    """
    vTable = vDoc.add_table(rows=1, cols=2)
    vTable.autofit = False 
    vTable.allow_autofit = False
    
    # Set Column Widths (Equal split of ~6.5 inches)
    vTable.columns[0].width = Inches(3.25)
    vTable.columns[1].width = Inches(3.25)

    def _render_content(vCell, vContent):
        # We access the first paragraph in the cell
        vParagraph = vCell.paragraphs[0]
        
        # Check if content is a string (Text)
        if isinstance(vContent, str):
            vRun = vParagraph.add_run(vContent)
            _set_corporate_font(vRun, vSize=11, vColourRgb=(0,0,0))
            
        # Check if content looks like a Matplotlib Figure (Duck typing)
        elif hasattr(vContent, 'savefig'):
            vImageStream = io.BytesIO()
            vContent.savefig(vImageStream, format='png', dpi=300, bbox_inches='tight')
            vImageStream.seek(0)
            vRun = vParagraph.add_run()
            # Width is set slightly less than column width to prevent overflow
            vRun.add_picture(vImageStream, width=Inches(3.1))
            
    _render_content(vTable.cell(0, 0), vLeftContent)
    _render_content(vTable.cell(0, 1), vRightContent)

def add_styled_table(vDoc, dfData, vRenameDict=None, vNumericAlign='LEFT', 
                     vColWidths=None, vAddTotalRow=False, vZebraStripe=False):
    """
    Converts a Pandas DataFrame into a styled Word table.
    vRenameDict: Optional dict {'old_col': 'New Name'}
    vNumericAlign: 'LEFT', 'RIGHT', 'CENTER' (Default: 'LEFT')
    vColWidths: Optional dict {'ColName': 0.5} (Percentage of ~6.5inch page width)
    vAddTotalRow: Bool - Adds a Bold + Top Border row summing numeric cols
    vZebraStripe: Bool - Adds light grey background to alternating rows
    """
    # Calculate Total Row Data if requested
    dfTable = dfData.copy()
    vTotalDict = {}
    
    if vAddTotalRow:
        for vCol in dfTable.columns:
            if pd.api.types.is_numeric_dtype(dfTable[vCol]):
                vTotalDict[vCol] = dfTable[vCol].sum()
            else:
                vTotalDict[vCol] = "" 
        # Set first column to "Total" label if empty
        if list(dfTable.columns)[0] in vTotalDict and vTotalDict[list(dfTable.columns)[0]] == "":
             vTotalDict[list(dfTable.columns)[0]] = "Total"
    
    # Create Table
    vRowCount = dfTable.shape[0] + 1
    if vAddTotalRow:
        vRowCount += 1
        
    vTable = vDoc.add_table(vRowCount, dfTable.shape[1])
    vTable.style = 'Table Grid'
    
    # Handle Column Widths (Disable autofit to respect widths)
    if vColWidths:
        vTable.autofit = False
        vTable.allow_autofit = False
    
    # Map input string to WD_ALIGN_PARAGRAPH enum
    vAlignMap = {
        'LEFT': WD_ALIGN_PARAGRAPH.LEFT,
        'RIGHT': WD_ALIGN_PARAGRAPH.RIGHT,
        'CENTER': WD_ALIGN_PARAGRAPH.CENTER
    }
    vTargetAlign = vAlignMap.get(vNumericAlign.upper(), WD_ALIGN_PARAGRAPH.LEFT)

    # 1. Header Row
    for j, vColName in enumerate(dfTable.columns):
        vCell = vTable.cell(0, j)
        
        # Apply renaming if dict provided
        vHeaderText = str(vColName)
        if vRenameDict and vColName in vRenameDict:
            vHeaderText = vRenameDict[vColName]
            
        vCell.text = vHeaderText
        
        # Apply Width if specified
        if vColWidths and vColName in vColWidths:
            # Assume 6.5 inches total printable width for A4/Letter
            vTable.columns[j].width = Inches(6.5 * vColWidths[vColName])

        # Style Header
        vParagraph = vCell.paragraphs[0]
        if vParagraph.runs:
            _set_corporate_font(vParagraph.runs[0], vBold=True)
        else:
            vRun = vParagraph.add_run(vHeaderText)
            _set_corporate_font(vRun, vBold=True)

    # 2. Data Rows
    for i in range(dfTable.shape[0]):
        # Zebra Striping (Even rows get background)
        vApplyShading = vZebraStripe and (i % 2 == 1)
        vZebraColor = vColourZebra if vApplyShading else None
        
        for j in range(dfTable.shape[1]):
            vCell = vTable.cell(i + 1, j)
            vVal = dfTable.iat[i, j]
            _render_table_cell(vCell, vVal, vTargetAlign, vIsTotalRow=False, vZebraColor=vZebraColor)
            
    # 3. Total Row (Optional)
    if vAddTotalRow:
        vRowIdx = dfTable.shape[0] + 1
        for j, vColName in enumerate(dfTable.columns):
            vCell = vTable.cell(vRowIdx, j)
            vVal = vTotalDict.get(vColName, "")
            _render_table_cell(vCell, vVal, vTargetAlign, vIsTotalRow=True)

def add_matplotlib_figure(vDoc, vFig):
    """Inserts Matplotlib figure"""
    vImageStream = io.BytesIO()
    vFig.savefig(vImageStream, format='png', dpi=300, bbox_inches='tight')
    vImageStream.seek(0)
    vDoc.add_picture(vImageStream, width=Inches(6.0))