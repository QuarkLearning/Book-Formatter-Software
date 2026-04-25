import os
import io
import re # Added for robust heading/list detection
from PIL import Image, ImageEnhance, ImageFilter
from docx import Document
from docx.shared import Inches, Pt, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_TAB_ALIGNMENT
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.oxml import OxmlElement, ns
from docx.oxml.ns import qn
from docx.shared import RGBColor
from docx.enum.style import WD_STYLE_TYPE
from docx.text.paragraph import Paragraph
from docx.enum.section import WD_SECTION


class DocxFormatter:
    def __init__(self, input_path, output_path, book_title="Book Title", chapter_title="Chapter Title", config=None):
        self.doc = Document(input_path)
        self.output_path = output_path
        self.book_title = book_title
        self.chapter_title = chapter_title
        
        # --- CRITICAL UPDATE ---
        # We store the config dictionary here so all other methods can read it.
        # If no config is passed, we create an empty dict {} to prevent errors.
        self.config = config if config else {} 
        # -----------------------

        # Initialize default, will be updated in add_chapter_opening
        self.chapter_num = "1" 
        self.tables_to_skip = 0
        

    # --- IMAGE PROCESSING ENGINE (FIXED) ---
    def process_images(self):
        """
        Applies specific logic to clean images:
        1. Fixes transparency (white background).
        2. Converts to Grayscale.
        3. Sharpens.
        4. Boosts Contrast.
        5. Cleans background (Light Thresholding).
        """
        print("Processing images (Transparency Fix -> Gray -> Sharpen -> Contrast -> Clean)...")
        
        # Iterate through all parts of the document to find images
        for rel in self.doc.part.rels.values():
            # ERROR FIX: Skip external links (like hyperlinks) which crash the script
            if rel.is_external:
                continue

            # Safe to access target_part now
            if "image" in rel.target_part.content_type:
                try:
                    # Load the image from memory
                    image_blob = rel.target_part.blob
                    image_stream = io.BytesIO(image_blob)
                    image = Image.open(image_stream)

                    # 1. FIX: Handle Palette ('P') Transparency
                    if image.mode == 'P' and 'transparency' in image.info:
                        image = image.convert('RGBA')

                    # 2. FIX: Handle Standard Transparency -> White Background
                    if image.mode in ('RGBA', 'LA'):
                        background = Image.new('RGB', image.size, (255, 255, 255))
                        # Use the alpha channel as mask
                        background.paste(image, mask=image.split()[-1])
                        image = background
                    elif image.mode != 'RGB':
                        image = image.convert('RGB')

                    # 3. Grayscale (Clean Look)
                    image = image.convert('L') 

                    # 4. Sharpen (Defines edges/text inside diagrams)
                    image = image.filter(ImageFilter.SHARPEN)
                    
                    # 5. Moderate Contrast (1.5x) 
                    # Makes text darker and background whiter without deleting thin lines
                    enhancer = ImageEnhance.Contrast(image)
                    image = enhancer.enhance(1.5)
                    
                    # 6. Light Thresholding (Cleans dirty gray backgrounds, preserves text)
                    threshold = 190 
                    image = image.point(lambda x: 255 if x > threshold else x, 'L')
                    
                    # Save processed image back to memory stream
                    output_stream = io.BytesIO()
                    image.save(output_stream, format="PNG", dpi=(300, 300))
                    
                    # Overwrite the image blob in the Word document
                    rel.target_part._blob = output_stream.getvalue()

                except Exception as e:
                    print(f"Skipped an image due to error: {e}")

    # --- XML HELPERS ---
    def _set_font(self, run, font_name, size, bold=False, all_caps=False, color=None):
        run.font.name = font_name
        run.font.size = Pt(size)
        run.bold = bold
        run.font.all_caps = all_caps
        if color:
            run.font.color.rgb = color

    def _set_cell_shading(self, cell, color_hex):
        tcPr = cell._tc.get_or_add_tcPr()
        shd = OxmlElement('w:shd')
        shd.set(qn('w:val'), 'clear')
        shd.set(qn('w:color'), 'auto')
        shd.set(qn('w:fill'), color_hex)
        tcPr.append(shd)

    def _set_cell_border(self, cell, **kwargs):
        tcPr = cell._tc.get_or_add_tcPr()
        tcBorders = OxmlElement('w:tcBorders')
        for side, settings in kwargs.items():
            border = OxmlElement(f'w:{side}')
            border.set(qn('w:val'), settings.get("val", "single"))
            border.set(qn('w:sz'), str(settings.get("sz", 12)))
            border.set(qn('w:color'), settings.get("color", "000000"))
            tcBorders.append(border)
        tcPr.append(tcBorders)

    def _set_paragraph_border(self, para, **kwargs):
        pPr = para._p.get_or_add_pPr()
        pbdr = OxmlElement('w:pBdr')
        for side, settings in kwargs.items():
            border = OxmlElement(f'w:{side}')
            border.set(qn('w:val'), settings.get("val", "single"))
            border.set(qn('w:sz'), str(settings.get("sz", 12)))
            border.set(qn('w:space'), str(settings.get("space", 0)))
            border.set(qn('w:color'), settings.get("color", "000000"))
            pbdr.append(border)
        pPr.append(pbdr)

    def _set_letter_spacing(self, run, spacing_pt):
        val = str(int(spacing_pt * 20))
        rPr = run._r.get_or_add_rPr()
        spacing = OxmlElement('w:spacing')
        spacing.set(qn('w:val'), val)
        rPr.append(spacing)

    # --- LAYOUT & FOLIO ---
    def apply_layout_specs(self):
        """
        Applies page dimensions and margins based on the configuration.
        Supports:
        1. Crown (7.25" x 9.5") - The default 'Standard'
        2. Demi  (5.5" x 8.5")  - The 'Compact' option
        3. Custom - User defined width/height/margins
        """
        print("Applying Layout Specifications...")

        # 1. Get Layout Config
        layout_cfg = self.config.get("layout", {})
        layout_type = layout_cfg.get("type", "crown").lower()

        # 2. Define Specs based on Type
        if layout_type == "demi":
            # Demi / Statement (5.5" x 8.5")
            # Margins 0.75" for a 4" x 7" Print Area
            width = 5.5
            height = 8.5
            margin_l = margin_r = margin_t = margin_b = 0.75

        elif layout_type == "custom":
            # Fully Customizable via Frontend
            width = layout_cfg.get("custom_width", 7.25)
            height = layout_cfg.get("custom_height", 9.5)
            
            # Handle individual or unified margins
            margin_l = layout_cfg.get("custom_margin_left", layout_cfg.get("custom_margin", 0.833))
            margin_r = layout_cfg.get("custom_margin_right", layout_cfg.get("custom_margin", 0.833))
            margin_t = layout_cfg.get("custom_margin_top", layout_cfg.get("custom_margin", 0.833))
            margin_b = layout_cfg.get("custom_margin_bottom", layout_cfg.get("custom_margin", 0.833))

        else:
            # Default: Crown Quarto (7.25" x 9.5")
            # Margins 0.833"
            width = 7.25
            height = 9.50
            margin_l = margin_r = margin_t = margin_b = 0.833

        # 3. Apply to All Sections
        for section in self.doc.sections:
            section.page_width = Inches(width)
            section.page_height = Inches(height)
            section.left_margin = Inches(margin_l)
            section.right_margin = Inches(margin_r)
            section.top_margin = Inches(margin_t)
            section.bottom_margin = Inches(margin_b)
            
        print(f" -> Applied Layout: {layout_type.capitalize()} ({width}x{height})")

    def snap_tables_to_margins(self):
        print("Snapping tables to page margins (Recursive + Deep Clean)...")
        
        # 1. Calculate the Exact Printable Width
        section = self.doc.sections[0]
        available_width_emu = section.page_width - section.left_margin - section.right_margin
        total_width_twips = int(available_width_emu / 635)
        
        # 2. FIND ALL TABLES (RECURSIVE)
        # self.doc.tables only sees top-level tables. 
        # This XPath finds EVERY table, even if it's inside another table.
        all_tables = self.doc.element.xpath('//w:tbl')
        
        # We need to skip the first few tables (Banner/Chapter Num) if requested
        # Since we are iterating XML elements directly, we manually track the index.
        start_index = getattr(self, 'tables_to_skip', 0)

        for i, tbl_element in enumerate(all_tables):
            if i < start_index: continue
            
            # Skip equation tables (m:oMath)
            if tbl_element.xpath('.//m:oMath'): continue

            # Get the Table Properties (tblPr)
            tblPr = tbl_element.tblPr
            if tblPr is None:
                tblPr = OxmlElement('w:tblPr')
                tbl_element.insert(0, tblPr)

            # =========================================================
            # FIX 1: KILL THE "SUPER OVERRIDE" (tblPrEx)
            # This hidden tag forces old formatting to persist. Delete it.
            # =========================================================
            tblPrEx = tblPr.find(qn('w:tblPrEx'))
            if tblPrEx is not None:
                tblPr.remove(tblPrEx)

            # =========================================================
            # FIX 2: NEUTRALIZE TABLE STYLE
            # =========================================================
            # Force style to 'TableGrid'
            tblStyle = tblPr.find(qn('w:tblStyle'))
            if tblStyle is None:
                tblStyle = OxmlElement('w:tblStyle')
                tblPr.append(tblStyle)
            tblStyle.set(qn('w:val'), 'TableGrid')

            # Disable "Look" (Conditional Formatting)
            tblLook = tblPr.find(qn('w:tblLook'))
            if tblLook is None:
                tblLook = OxmlElement('w:tblLook')
                tblPr.append(tblLook)
            tblLook.set(qn('w:val'), '0000')

            # =========================================================
            # FIX 3: DEEP CLEAN CELLS (Double Scrubbing)
            # =========================================================
            # Since we are in XML land, we iterate rows/cells via XML children
            for tr in tbl_element.xpath('.//w:tr'):
                for tc in tr.xpath('.//w:tc'):
                    tcPr = tc.get_or_add_tcPr()
                    
                    # A. Kill Cell Borders (tcBorders)
                    tcBorders = tcPr.find(qn('w:tcBorders'))
                    if tcBorders is not None:
                        tcPr.remove(tcBorders)
                    
                    # B. Kill Paragraph Borders (pBdr) inside the cell
                    for p in tc.xpath('.//w:p'):
                        pPr = p.get_or_add_pPr()
                        pBdr = pPr.find(qn('w:pBdr'))
                        if pBdr is not None:
                            pPr.remove(pBdr)

            # ---------------------------------------------------------
            # STEP A: FORCE WIDTH TO "PAGE WIDTH"
            # ---------------------------------------------------------
            tblW = tblPr.find(qn('w:tblW'))
            if tblW is None:
                tblW = OxmlElement('w:tblW')
                tblPr.append(tblW)
            tblW.set(qn('w:w'), str(total_width_twips))
            tblW.set(qn('w:type'), 'dxa')

            # ---------------------------------------------------------
            # STEP B: REMOVE INDENTATION
            # ---------------------------------------------------------
            tblInd = tblPr.find(qn('w:tblInd'))
            if tblInd is None:
                tblInd = OxmlElement('w:tblInd')
                tblPr.append(tblInd)
            tblInd.set(qn('w:w'), '0')
            tblInd.set(qn('w:type'), 'dxa')

            # ---------------------------------------------------------
            # STEP C: FORCE ALIGNMENT LEFT
            # ---------------------------------------------------------
            jc = tblPr.find(qn('w:jc'))
            if jc is None:
                jc = OxmlElement('w:jc')
                tblPr.append(jc)
            jc.set(qn('w:val'), 'left')

            # ---------------------------------------------------------
            # STEP D: SET GLOBAL TABLE BORDERS TO 0.5 PT
            # ---------------------------------------------------------
            tblBorders = OxmlElement('w:tblBorders')
            
            for border_name in ['top', 'left', 'bottom', 'right', 'insideH', 'insideV']:
                border = OxmlElement(f'w:{border_name}')
                border.set(qn('w:val'), 'single')
                border.set(qn('w:sz'), '4')       # 0.5pt
                border.set(qn('w:space'), '0')
                border.set(qn('w:color'), '000000') 
                tblBorders.append(border)
            
            existing_borders = tblPr.find(qn('w:tblBorders'))
            if existing_borders is not None:
                tblPr.remove(existing_borders)
            tblPr.append(tblBorders)

            # ---------------------------------------------------------
            # STEP E: FORCE PADDING (MARGINS)
            # ---------------------------------------------------------
            tblCellMar = OxmlElement('w:tblCellMar')
            for side in ['top', 'bottom', 'left', 'right']:
                mar = OxmlElement(f'w:{side}')
                mar.set(qn('w:w'), '100') 
                mar.set(qn('w:type'), 'dxa')
                tblCellMar.append(mar)
            
            existing_mar = tblPr.find(qn('w:tblCellMar'))
            if existing_mar is not None:
                tblPr.remove(existing_mar)
            tblPr.append(tblCellMar)

            # ---------------------------------------------------------
            # STEP F: ROW HEIGHT (Via XML Loop)
            # ---------------------------------------------------------
            for tr in tbl_element.xpath('.//w:tr'):
                trPr = tr.get_or_add_trPr()
                trHeight = trPr.find(qn('w:trHeight'))
                if trHeight is None:
                    trHeight = OxmlElement('w:trHeight')
                    trPr.append(trHeight)
                trHeight.set(qn('w:val'), '284') 
                trHeight.set(qn('w:hRule'), 'atLeast')


    

    def setup_folio_lines(self):
        # 1. Enable Different Odd/Even Headers
        self.doc.settings.odd_and_even_pages_header_footer = True

        # --- CONFIGURATION (Frontend Hooks) ---
        # Get folio settings from config, with fallbacks to your original hardcoded defaults
        folio_cfg = self.config.get("fonts", {}).get("folio", {})
        
        f_name = folio_cfg.get("name", "Times New Roman")
        f_size = folio_cfg.get("size", 9)
        f_bold = folio_cfg.get("bold", True)
        # --------------------------------------

        # Helper: Uses Complex Fields to guarantee Bold + Size
        def add_styled_page_number(paragraph):
            # A. Start Field
            run_start = paragraph.add_run()
            fld_char_start = OxmlElement('w:fldChar')
            fld_char_start.set(ns.qn('w:fldCharType'), 'begin')
            run_start._r.append(fld_char_start)

            # B. Field Instruction (Apply Font/Bold HERE)
            run_instr = paragraph.add_run()
            run_instr.font.name = f_name
            run_instr.font.size = Pt(f_size)
            # --- UPDATE: Force bold for the page number field ---
            run_instr.bold = f_bold 
            
            instr_text = OxmlElement('w:instrText')
            instr_text.set(ns.qn('xml:space'), 'preserve')
            instr_text.text = 'PAGE \\* CHARFORMAT'
            run_instr._r.append(instr_text)

            # C. Separator
            run_sep = paragraph.add_run()
            fld_char_sep = OxmlElement('w:fldChar')
            fld_char_sep.set(ns.qn('w:fldCharType'), 'separate')
            run_sep._r.append(fld_char_sep)

            # D. Dummy Result (Visual placeholder)
            run_res = paragraph.add_run("1")
            run_res.font.name = f_name
            run_res.font.size = Pt(f_size)
            # --- UPDATE: Force bold for the placeholder ---
            run_res.bold = f_bold

            # E. End Field
            run_end = paragraph.add_run()
            fld_char_end = OxmlElement('w:fldChar')
            fld_char_end.set(ns.qn('w:fldCharType'), 'end')
            run_end._r.append(fld_char_end)

        for section in self.doc.sections:
            # Clear existing headers
            for area in [section.header, 
                section.even_page_header,
                section.first_page_header, # Good practice to clean this too
                section.footer, 
                section.even_page_footer,
                section.first_page_footer]:
                for p in area.paragraphs:
                    p.text = ""; p.paragraph_format.tab_stops.clear_all()

            # Calculate Dynamic Width for Header Table (Page Width - Margins)
            # This ensures headers fit whether it's Crown, Demi, or Custom layout.
            header_width = section.page_width - section.left_margin - section.right_margin

            # ==========================================
            # EVEN PAGE (Left Side) -> [Page No] + [Book Title]
            # ==========================================
            table_even = section.even_page_header.add_table(rows=1, cols=1, width=header_width)
            p_even = table_even.cell(0, 0).paragraphs[0]
            
            # FIX 1: Align LEFT (To put it on the outside edge of the left page)
            p_even.alignment = WD_ALIGN_PARAGRAPH.LEFT 
            p_even.paragraph_format.space_after = Pt(12)

            # FIX 2: Page Number FIRST (Will be BOLD via helper)
            add_styled_page_number(p_even)

            formatted_book_title = self.smart_title_case(self.book_title)

            # FIX 3: Book Title SECOND
            run_even = p_even.add_run(f"\u2003{formatted_book_title}")
            run_even.font.name = f_name
            run_even.font.size = Pt(f_size)
            # --- UPDATE: Force un-bold for title ---
            run_even.bold = False

            # ==========================================
            # ODD PAGE (Right Side) -> [Page No] + [Chapter Title]
            # ==========================================
            table_odd = section.header.add_table(rows=1, cols=1, width=header_width)
            p_odd = table_odd.cell(0, 0).paragraphs[0]
            
            # FIX 4: Align RIGHT (To put it on the outside edge of the right page)
            p_odd.alignment = WD_ALIGN_PARAGRAPH.RIGHT 
            p_odd.paragraph_format.space_after = Pt(12)

            formatted_chap_title = self.smart_title_case(self.chapter_title)

            # FIX 5: Chapter Title SECOND
            run_odd = p_odd.add_run(f"{formatted_chap_title}\u2003")
            run_odd.font.name = f_name
            run_odd.font.size = Pt(f_size)
            # --- UPDATE: Force un-bold for title ---
            run_odd.bold = False

            # FIX 6: Page Number FIRST (Matches your requirement)
            add_styled_page_number(p_odd)

    def add_chapter_opening(self, title_text, chapter_num): 
        # --- CONFIGURATION ---
        chap_cfg = self.config.get("chapter_opening", {})
        style_choice = chap_cfg.get("style_choice", 2)
        
        # Font Config
        title_font = chap_cfg.get("title_font", "Franklin Gothic Book")
        title_size = chap_cfg.get("title_size", 16)
        title_bold = chap_cfg.get("title_bold", True)
        title_case = chap_cfg.get("title_case", "UPPER").upper() 
        
        num_font = chap_cfg.get("number_font", "Arial")
        num_size = chap_cfg.get("number_size", 20)
        num_bold = chap_cfg.get("number_bold", True)

        # Alignment & Text Case
        align_map = { "LEFT": WD_ALIGN_PARAGRAPH.LEFT, "CENTER": WD_ALIGN_PARAGRAPH.CENTER, "RIGHT": WD_ALIGN_PARAGRAPH.RIGHT, "JUSTIFY": WD_ALIGN_PARAGRAPH.JUSTIFY }
        user_align = chap_cfg.get("alignment", "CENTER").upper()
        title_align = align_map.get(user_align, WD_ALIGN_PARAGRAPH.CENTER)

        final_title_text = title_text
        if title_case == "UPPER": final_title_text = title_text.upper()
        elif title_case == "LOWER": final_title_text = title_text.lower()
        elif title_case == "TITLE": final_title_text = title_text.title()
        is_all_caps = (title_case == "UPPER")

        self.chapter_num = str(chapter_num)
        
        # === 1. DYNAMIC PAGE MATH ===
        section = self.doc.sections[0]
        page_width_emu = section.page_width
        # Calculate exactly how much space exists between margins
        available_width_emu = page_width_emu - section.left_margin - section.right_margin
        
        # XML Units (Twips)
        total_width_twips = int(available_width_emu / 635)

        # Hide Header/Folio on First Page
        section.different_first_page_header_footer = True
        first_p = self.doc.paragraphs[0]

        # --- STYLE 1: REBUILT WITH XML GRID (The "Style 2" Method) ---
        if style_choice == 1:
            # --- STYLE 2: BANNER (Unchanged) ---
            self.tables_to_skip = 2
            banner_width = Inches(1.25)   
            square_size = Inches(0.55)    
            gap_size = Pt(2)              
            
            # 1. Top Banner
            banner_tbl = self.doc.add_table(rows=1, cols=1)
            first_p._p.addprevious(banner_tbl._tbl)
            banner_tbl.autofit = False; banner_tbl.allow_autofit = False
            banner_tbl.alignment = WD_TABLE_ALIGNMENT.LEFT
            banner_tbl.columns[0].width = banner_width

            tblPr = banner_tbl._tbl.tblPr
            tblW = OxmlElement('w:tblW')
            tblW.set(qn('w:w'), str(int(banner_width.inches * 1440)))
            tblW.set(qn('w:type'), 'dxa')
            tblPr.append(tblW)

            cell = banner_tbl.cell(0, 0)
            self._set_cell_shading(cell, "333333") 
            tcPr = cell._tc.get_or_add_tcPr()
            tcMar = OxmlElement('w:tcMar')
            for side in ['top', 'bottom']:
                el = OxmlElement(f'w:{side}')
                el.set(qn('w:w'), '80')
                el.set(qn('w:type'), 'dxa'); tcMar.append(el)
            tcPr.append(tcMar)
            self._set_cell_border(cell, top={"val": "nil"}, bottom={"val": "nil"}, left={"val": "nil"}, right={"val": "nil"})
            
            p_banner = cell.paragraphs[0]
            p_banner._element.set("custom_heading", "1")
            p_banner.alignment = WD_ALIGN_PARAGRAPH.CENTER
            run_banner = p_banner.add_run("CHAPTER")
            self._set_font(run_banner, "Times New Roman", 10, bold=True, all_caps=True, color=RGBColor(255, 255, 255))
            self._set_letter_spacing(run_banner, 2)

            # 2. Spacer
            spacer = first_p.insert_paragraph_before()
            spacer.paragraph_format.space_before = Pt(0)
            spacer.paragraph_format.space_after = Pt(0)
            spacer.paragraph_format.line_spacing = gap_size
            from docx.enum.text import WD_LINE_SPACING
            spacer.paragraph_format.line_spacing_rule = WD_LINE_SPACING.EXACTLY

            # 3. Number Box
            num_tbl = self.doc.add_table(rows=1, cols=1)
            first_p._p.addprevious(num_tbl._tbl)
            num_tbl.autofit = False; num_tbl.allow_autofit = False
            num_tbl.alignment = WD_TABLE_ALIGNMENT.LEFT
            num_tbl.columns[0].width = square_size

            tblPr_num = num_tbl._tbl.tblPr
            tblW_num = OxmlElement('w:tblW')
            tblW_num.set(qn('w:w'), str(int(square_size.inches * 1440)))
            tblW_num.set(qn('w:type'), 'dxa')
            tblPr_num.append(tblW_num)
            
            indent_twips = int((banner_width.inches - square_size.inches) / 2 * 1440)
            tblInd = OxmlElement('w:tblInd')
            tblInd.set(qn('w:w'), str(indent_twips))
            tblInd.set(qn('w:type'), 'dxa')
            tblPr_num.append(tblInd)

            num_cell = num_tbl.cell(0, 0)
            self._set_cell_border(num_cell, top={"sz": 18, "val": "single"}, bottom={"sz": 18, "val": "single"}, left={"sz": 18, "val": "single"}, right={"sz": 18, "val": "single"})
            p_num = num_cell.paragraphs[0]
            p_num._element.set("custom_heading", "1")
            p_num.alignment = WD_ALIGN_PARAGRAPH.CENTER
            p_num.paragraph_format.space_after = Pt(0)
            
            run_num = p_num.add_run(str(chapter_num))
            self._set_font(run_num, num_font, 24, bold=num_bold) 

            # 4. Title
            p_title = first_p.insert_paragraph_before()
            p_title._element.set("custom_heading", "1")
            
            p_title.alignment = title_align
            p_title.paragraph_format.space_before = Pt(24)
            
            run_title = p_title.add_run(final_title_text)
            self._set_font(run_title, title_font, title_size, bold=title_bold, all_caps=is_all_caps)
            
            self._set_paragraph_border(p_title, bottom={"sz": 6, "space": 4})


        elif style_choice == 2:
            # --- STYLE 2: BANNER (Unchanged) ---
            self.tables_to_skip = 2
            banner_width = Inches(1.25)   
            square_size = Inches(0.55)    
            gap_size = Pt(2)              
            
            # 1. Top Banner
            banner_tbl = self.doc.add_table(rows=1, cols=1)
            first_p._p.addprevious(banner_tbl._tbl)
            banner_tbl.autofit = False; banner_tbl.allow_autofit = False
            banner_tbl.alignment = WD_TABLE_ALIGNMENT.LEFT
            banner_tbl.columns[0].width = banner_width

            tblPr = banner_tbl._tbl.tblPr
            tblW = OxmlElement('w:tblW')
            tblW.set(qn('w:w'), str(int(banner_width.inches * 1440)))
            tblW.set(qn('w:type'), 'dxa')
            tblPr.append(tblW)

            cell = banner_tbl.cell(0, 0)
            self._set_cell_shading(cell, "333333") 
            tcPr = cell._tc.get_or_add_tcPr()
            tcMar = OxmlElement('w:tcMar')
            for side in ['top', 'bottom']:
                el = OxmlElement(f'w:{side}')
                el.set(qn('w:w'), '80')
                el.set(qn('w:type'), 'dxa'); tcMar.append(el)
            tcPr.append(tcMar)
            self._set_cell_border(cell, top={"val": "nil"}, bottom={"val": "nil"}, left={"val": "nil"}, right={"val": "nil"})
            
            p_banner = cell.paragraphs[0]
            p_banner._element.set("custom_heading", "1")
            p_banner.alignment = WD_ALIGN_PARAGRAPH.CENTER
            run_banner = p_banner.add_run("CHAPTER")
            self._set_font(run_banner, "Times New Roman", 10, bold=True, all_caps=True, color=RGBColor(255, 255, 255))
            self._set_letter_spacing(run_banner, 2)

            # 2. Spacer
            spacer = first_p.insert_paragraph_before()
            spacer.paragraph_format.space_before = Pt(0)
            spacer.paragraph_format.space_after = Pt(0)
            spacer.paragraph_format.line_spacing = gap_size
            from docx.enum.text import WD_LINE_SPACING
            spacer.paragraph_format.line_spacing_rule = WD_LINE_SPACING.EXACTLY

            # 3. Number Box
            num_tbl = self.doc.add_table(rows=1, cols=1)
            first_p._p.addprevious(num_tbl._tbl)
            num_tbl.autofit = False; num_tbl.allow_autofit = False
            num_tbl.alignment = WD_TABLE_ALIGNMENT.LEFT
            num_tbl.columns[0].width = square_size

            tblPr_num = num_tbl._tbl.tblPr
            tblW_num = OxmlElement('w:tblW')
            tblW_num.set(qn('w:w'), str(int(square_size.inches * 1440)))
            tblW_num.set(qn('w:type'), 'dxa')
            tblPr_num.append(tblW_num)
            
            indent_twips = int((banner_width.inches - square_size.inches) / 2 * 1440)
            tblInd = OxmlElement('w:tblInd')
            tblInd.set(qn('w:w'), str(indent_twips))
            tblInd.set(qn('w:type'), 'dxa')
            tblPr_num.append(tblInd)

            num_cell = num_tbl.cell(0, 0)
            self._set_cell_border(num_cell, top={"sz": 18, "val": "single"}, bottom={"sz": 18, "val": "single"}, left={"sz": 18, "val": "single"}, right={"sz": 18, "val": "single"})
            p_num = num_cell.paragraphs[0]
            p_num._element.set("custom_heading", "1")
            p_num.alignment = WD_ALIGN_PARAGRAPH.CENTER
            p_num.paragraph_format.space_after = Pt(0)
            
            run_num = p_num.add_run(str(chapter_num))
            self._set_font(run_num, num_font, 24, bold=num_bold) 

            # 4. Title
            p_title = first_p.insert_paragraph_before()
            p_title._element.set("custom_heading", "1")
            
            p_title.alignment = title_align
            p_title.paragraph_format.space_before = Pt(24)
            
            run_title = p_title.add_run(final_title_text)
            self._set_font(run_title, title_font, title_size, bold=title_bold, all_caps=is_all_caps)
            
            self._set_paragraph_border(p_title, bottom={"sz": 6, "space": 4})


        elif style_choice == 3:
            # ---------------------------------------------------------------
            # STYLE 3 (Sample 2):
            # LEFT  — Number in thick-bordered box (circle look) stacked above
            #         solid black "UNIT" bar
            # RIGHT — Thick horizontal rule line at mid-height
            # BELOW — Full-width centered chapter title
            # ---------------------------------------------------------------
            self.tables_to_skip = 1

            left_col_inches = 0.85
            left_col_twips  = int(left_col_inches * 1440)
            right_col_twips = total_width_twips - left_col_twips

            # === MAIN TABLE (2-col, no borders) ===
            tbl3 = self.doc.add_table(rows=1, cols=2)
            first_p._p.addprevious(tbl3._tbl)
            tbl3.autofit = False
            tbl3.allow_autofit = False

            # Full-width tblW
            tblPr3 = tbl3._tbl.tblPr
            tblW3 = OxmlElement('w:tblW')
            tblW3.set(qn('w:w'), str(total_width_twips))
            tblW3.set(qn('w:type'), 'dxa')
            tblPr3.append(tblW3)

            # Kill table-level borders
            tblBdr3 = OxmlElement('w:tblBorders')
            for bn3 in ['top', 'left', 'bottom', 'right', 'insideH', 'insideV']:
                be3 = OxmlElement(f'w:{bn3}')
                be3.set(qn('w:val'), 'nil')
                tblBdr3.append(be3)
            ex_bdr3 = tblPr3.find(qn('w:tblBorders'))
            if ex_bdr3 is not None:
                tblPr3.remove(ex_bdr3)
            tblPr3.append(tblBdr3)

            # Column widths
            tbl3.columns[0].width = Inches(left_col_inches)
            tbl3.columns[1].width = available_width_emu - Inches(left_col_inches)

            # Kill cell borders
            for cell3 in tbl3.rows[0].cells:
                self._set_cell_border(cell3,
                    top={"val": "nil"}, bottom={"val": "nil"},
                    left={"val": "nil"}, right={"val": "nil"})

            # ---- LEFT CELL: Number box + UNIT dark bar ----
            lc3 = tbl3.cell(0, 0)

            # Number paragraph – thick all-sides border simulates circle outline
            p_n3 = lc3.paragraphs[0]
            p_n3._element.set("custom_heading", "1")
            p_n3.alignment = WD_ALIGN_PARAGRAPH.CENTER
            p_n3.paragraph_format.space_before = Pt(0)
            p_n3.paragraph_format.space_after  = Pt(0)
            rn3 = p_n3.add_run(str(chapter_num))
            self._set_font(rn3, num_font, 22, bold=True)
            self._set_paragraph_border(p_n3,
                top={"val": "single", "sz": 18, "color": "000000"},
                bottom={"val": "single", "sz": 18, "color": "000000"},
                left={"val": "single", "sz": 18, "color": "000000"},
                right={"val": "single", "sz": 18, "color": "000000"})

            # UNIT dark bar (black fill, white spaced text)
            p_u3 = lc3.add_paragraph()
            p_u3._element.set("custom_heading", "1")
            p_u3.alignment = WD_ALIGN_PARAGRAPH.CENTER
            p_u3.paragraph_format.space_before = Pt(0)
            p_u3.paragraph_format.space_after  = Pt(0)
            pPr_u3 = p_u3._p.get_or_add_pPr()
            shd_u3 = OxmlElement('w:shd')
            shd_u3.set(qn('w:val'), 'clear')
            shd_u3.set(qn('w:color'), 'auto')
            shd_u3.set(qn('w:fill'), '000000')
            pPr_u3.append(shd_u3)
            ru3 = p_u3.add_run("UNIT")
            self._set_font(ru3, "Times New Roman", 9, bold=True,
                           all_caps=True, color=RGBColor(255, 255, 255))
            self._set_letter_spacing(ru3, 1)

            # ---- RIGHT CELL: Thick horizontal rule at vertical mid-point ----
            rc3 = tbl3.cell(0, 1)
            p_rl3 = rc3.paragraphs[0]
            p_rl3._element.set("custom_heading", "1")
            p_rl3.paragraph_format.space_before = Pt(18)   # vertically centers rule
            p_rl3.paragraph_format.space_after  = Pt(0)
            self._set_paragraph_border(p_rl3,
                bottom={"val": "single", "sz": 18, "color": "000000"})

            # ---- FULL-WIDTH CENTERED TITLE (inserted after table) ----
            p_title3 = first_p.insert_paragraph_before()
            p_title3._element.set("custom_heading", "1")
            p_title3.alignment = WD_ALIGN_PARAGRAPH.CENTER
            p_title3.paragraph_format.space_before = Pt(14)
            p_title3.paragraph_format.space_after  = Pt(0)
            rt3 = p_title3.add_run(final_title_text)
            self._set_font(rt3, title_font, title_size, bold=title_bold, all_caps=is_all_caps)


        elif style_choice == 4:
            # ---------------------------------------------------------------
            # STYLE 4 (Sample 3):
            # Minimalist centered stack:
            #   "Chapter"  (label word, medium bold)
            #   "1"        (very large number, bold)
            #   Title text (user font, bold)
            #   ══════════ (double horizontal rule underneath title)
            # ---------------------------------------------------------------
            self.tables_to_skip = 0

            # "Chapter" word — centered, slightly smaller than title
            p_lbl4 = first_p.insert_paragraph_before()
            p_lbl4._element.set("custom_heading", "1")
            p_lbl4.alignment = WD_ALIGN_PARAGRAPH.CENTER
            p_lbl4.paragraph_format.space_before = Pt(24)
            p_lbl4.paragraph_format.space_after  = Pt(0)
            rl4 = p_lbl4.add_run("Chapter")
            self._set_font(rl4, title_font, max(title_size - 2, 12), bold=True)

            # Large chapter number
            p_num4 = first_p.insert_paragraph_before()
            p_num4._element.set("custom_heading", "1")
            p_num4.alignment = WD_ALIGN_PARAGRAPH.CENTER
            p_num4.paragraph_format.space_before = Pt(4)
            p_num4.paragraph_format.space_after  = Pt(0)
            rn4 = p_num4.add_run(str(chapter_num))
            self._set_font(rn4, num_font, num_size + 10, bold=True)

            # Title with double bottom rule
            p_title4 = first_p.insert_paragraph_before()
            p_title4._element.set("custom_heading", "1")
            p_title4.alignment = WD_ALIGN_PARAGRAPH.CENTER
            p_title4.paragraph_format.space_before = Pt(12)
            p_title4.paragraph_format.space_after  = Pt(0)
            rt4 = p_title4.add_run(final_title_text)
            self._set_font(rt4, title_font, title_size, bold=title_bold, all_caps=is_all_caps)
            self._set_paragraph_border(p_title4,
                bottom={"val": "double", "sz": 6, "color": "000000", "space": 4})


        elif style_choice == 5:
            # ---------------------------------------------------------------
            # STYLE 5 (Sample 4):
            # TOP-LEFT — "CHAPTER" in a white-fill outlined rectangle box
            # BELOW BOX — Chapter number in a solid black filled box
            # BELOW    — Centered chapter title
            #            ───────────── single underline rule
            # ---------------------------------------------------------------
            self.tables_to_skip = 2

            label_box_twips = int(0.9 * 1440)   # 0.9-inch wide boxes

            # === TABLE 1: "CHAPTER" label — outlined box, white fill ===
            chap_tbl5 = self.doc.add_table(rows=1, cols=1)
            first_p._p.addprevious(chap_tbl5._tbl)
            chap_tbl5.autofit = False
            chap_tbl5.allow_autofit = False

            tblPr5a = chap_tbl5._tbl.tblPr
            tblW5a = OxmlElement('w:tblW')
            tblW5a.set(qn('w:w'), str(label_box_twips))
            tblW5a.set(qn('w:type'), 'dxa')
            tblPr5a.append(tblW5a)

            chap_cell5 = chap_tbl5.cell(0, 0)
            self._set_cell_border(chap_cell5,
                top={"val": "single", "sz": 18, "color": "000000"},
                bottom={"val": "single", "sz": 18, "color": "000000"},
                left={"val": "single", "sz": 18, "color": "000000"},
                right={"val": "single", "sz": 18, "color": "000000"})

            tcPr5a = chap_cell5._tc.get_or_add_tcPr()
            tcMar5a = OxmlElement('w:tcMar')
            for s5a in ['top', 'bottom', 'left', 'right']:
                m5a = OxmlElement(f'w:{s5a}')
                m5a.set(qn('w:w'), '60'); m5a.set(qn('w:type'), 'dxa')
                tcMar5a.append(m5a)
            tcPr5a.append(tcMar5a)

            p_chap5 = chap_cell5.paragraphs[0]
            p_chap5._element.set("custom_heading", "1")
            p_chap5.alignment = WD_ALIGN_PARAGRAPH.CENTER
            p_chap5.paragraph_format.space_after = Pt(0)
            rc5a = p_chap5.add_run("CHAPTER")
            self._set_font(rc5a, "Times New Roman", 9, bold=True, all_caps=True)
            self._set_letter_spacing(rc5a, 2)

            # === TABLE 2: Number in solid dark filled box (hexagon approximation) ===
            num_tbl5 = self.doc.add_table(rows=1, cols=1)
            first_p._p.addprevious(num_tbl5._tbl)
            num_tbl5.autofit = False
            num_tbl5.allow_autofit = False

            tblPr5b = num_tbl5._tbl.tblPr
            tblW5b = OxmlElement('w:tblW')
            tblW5b.set(qn('w:w'), str(label_box_twips))
            tblW5b.set(qn('w:type'), 'dxa')
            tblPr5b.append(tblW5b)

            num_cell5 = num_tbl5.cell(0, 0)
            self._set_cell_shading(num_cell5, "000000")
            self._set_cell_border(num_cell5,
                top={"val": "nil"}, bottom={"val": "nil"},
                left={"val": "nil"}, right={"val": "nil"})

            tcPr5b = num_cell5._tc.get_or_add_tcPr()
            tcMar5b = OxmlElement('w:tcMar')
            for s5b in ['top', 'bottom']:
                m5b = OxmlElement(f'w:{s5b}')
                m5b.set(qn('w:w'), '80'); m5b.set(qn('w:type'), 'dxa')
                tcMar5b.append(m5b)
            tcPr5b.append(tcMar5b)

            p_num5 = num_cell5.paragraphs[0]
            p_num5._element.set("custom_heading", "1")
            p_num5.alignment = WD_ALIGN_PARAGRAPH.CENTER
            p_num5.paragraph_format.space_after = Pt(0)
            rn5 = p_num5.add_run(str(chapter_num))
            self._set_font(rn5, num_font, 22, bold=True, color=RGBColor(255, 255, 255))

            # === CENTERED TITLE with single bottom rule ===
            p_title5 = first_p.insert_paragraph_before()
            p_title5._element.set("custom_heading", "1")
            p_title5.alignment = WD_ALIGN_PARAGRAPH.CENTER
            p_title5.paragraph_format.space_before = Pt(18)
            p_title5.paragraph_format.space_after  = Pt(0)
            rt5 = p_title5.add_run(final_title_text)
            self._set_font(rt5, title_font, title_size, bold=title_bold, all_caps=is_all_caps)
            self._set_paragraph_border(p_title5,
                bottom={"val": "single", "sz": 8, "color": "000000", "space": 4})


        elif style_choice == 6:
            # ---------------------------------------------------------------
            # STYLE 6 (Sample 5):
            # TOP-RIGHT   — Very large chapter number (right-aligned paragraph)
            # BELOW-RIGHT — Solid black "CHAPTER" banner (right-aligned table)
            # BELOW       — Very large bold chapter title (left-aligned)
            #               ──── thin single bottom rule
            # ---------------------------------------------------------------
            self.tables_to_skip = 1

            banner_w6_inches = 1.5
            banner_w6_twips  = int(banner_w6_inches * 1440)
            indent6_twips    = total_width_twips - banner_w6_twips   # right-edge offset

            # === Large number — right-aligned paragraph ===
            p_num6 = first_p.insert_paragraph_before()
            p_num6._element.set("custom_heading", "1")
            p_num6.alignment = WD_ALIGN_PARAGRAPH.RIGHT
            p_num6.paragraph_format.space_before = Pt(0)
            p_num6.paragraph_format.space_after  = Pt(0)
            rn6 = p_num6.add_run(str(chapter_num))
            self._set_font(rn6, num_font, 36, bold=True)

            # === Dark "CHAPTER" banner table — pushed to right via tblInd ===
            banner_tbl6 = self.doc.add_table(rows=1, cols=1)
            first_p._p.addprevious(banner_tbl6._tbl)
            banner_tbl6.autofit = False
            banner_tbl6.allow_autofit = False

            tblPr6 = banner_tbl6._tbl.tblPr
            tblW6 = OxmlElement('w:tblW')
            tblW6.set(qn('w:w'), str(banner_w6_twips))
            tblW6.set(qn('w:type'), 'dxa')
            tblPr6.append(tblW6)

            tblInd6 = OxmlElement('w:tblInd')
            tblInd6.set(qn('w:w'), str(indent6_twips))
            tblInd6.set(qn('w:type'), 'dxa')
            tblPr6.append(tblInd6)

            banner_cell6 = banner_tbl6.cell(0, 0)
            self._set_cell_shading(banner_cell6, "000000")
            self._set_cell_border(banner_cell6,
                top={"val": "nil"}, bottom={"val": "nil"},
                left={"val": "nil"}, right={"val": "nil"})

            tcPr6 = banner_cell6._tc.get_or_add_tcPr()
            tcMar6 = OxmlElement('w:tcMar')
            for s6 in ['top', 'bottom']:
                m6 = OxmlElement(f'w:{s6}')
                m6.set(qn('w:w'), '80'); m6.set(qn('w:type'), 'dxa')
                tcMar6.append(m6)
            tcPr6.append(tcMar6)

            p_banner6 = banner_cell6.paragraphs[0]
            p_banner6._element.set("custom_heading", "1")
            p_banner6.alignment = WD_ALIGN_PARAGRAPH.CENTER
            p_banner6.paragraph_format.space_after = Pt(0)
            rb6 = p_banner6.add_run("CHAPTER")
            self._set_font(rb6, "Times New Roman", 10, bold=True,
                           all_caps=True, color=RGBColor(255, 255, 255))
            self._set_letter_spacing(rb6, 2)

            # === Very large title — left-aligned, with thin bottom rule ===
            p_title6 = first_p.insert_paragraph_before()
            p_title6._element.set("custom_heading", "1")
            p_title6.alignment = WD_ALIGN_PARAGRAPH.LEFT
            p_title6.paragraph_format.space_before = Pt(24)
            p_title6.paragraph_format.space_after  = Pt(0)
            rt6 = p_title6.add_run(final_title_text)
            self._set_font(rt6, title_font, title_size + 4, bold=title_bold, all_caps=is_all_caps)
            self._set_paragraph_border(p_title6,
                bottom={"val": "single", "sz": 4, "color": "000000", "space": 6})


        elif style_choice == 7:
            # ---------------------------------------------------------------
            # STYLE 7 (Sample 6):
            # TOP-LEFT — "UNIT" in thick all-sides outlined rectangle (white fill)
            # BELOW    — Very large bold chapter number (left-aligned)
            # BELOW    — Very large bold chapter title (left-aligned)
            #            ════════════════ double horizontal rule
            # ---------------------------------------------------------------
            self.tables_to_skip = 1

            unit_box_twips = int(0.85 * 1440)   # 0.85-inch wide outlined box

            # === TABLE: "UNIT" label in thick outlined white box ===
            unit_tbl7 = self.doc.add_table(rows=1, cols=1)
            first_p._p.addprevious(unit_tbl7._tbl)
            unit_tbl7.autofit = False
            unit_tbl7.allow_autofit = False

            tblPr7 = unit_tbl7._tbl.tblPr
            tblW7 = OxmlElement('w:tblW')
            tblW7.set(qn('w:w'), str(unit_box_twips))
            tblW7.set(qn('w:type'), 'dxa')
            tblPr7.append(tblW7)

            unit_cell7 = unit_tbl7.cell(0, 0)
            self._set_cell_border(unit_cell7,
                top={"val": "single", "sz": 18, "color": "000000"},
                bottom={"val": "single", "sz": 18, "color": "000000"},
                left={"val": "single", "sz": 18, "color": "000000"},
                right={"val": "single", "sz": 18, "color": "000000"})

            tcPr7 = unit_cell7._tc.get_or_add_tcPr()
            tcMar7 = OxmlElement('w:tcMar')
            for s7 in ['top', 'bottom', 'left', 'right']:
                m7 = OxmlElement(f'w:{s7}')
                m7.set(qn('w:w'), '60'); m7.set(qn('w:type'), 'dxa')
                tcMar7.append(m7)
            tcPr7.append(tcMar7)

            p_unit7 = unit_cell7.paragraphs[0]
            p_unit7._element.set("custom_heading", "1")
            p_unit7.alignment = WD_ALIGN_PARAGRAPH.CENTER
            p_unit7.paragraph_format.space_after = Pt(0)
            ru7 = p_unit7.add_run("UNIT")
            self._set_font(ru7, "Times New Roman", 9, bold=True, all_caps=True)
            self._set_letter_spacing(ru7, 2)

            # === Very large number — left-aligned ===
            p_num7 = first_p.insert_paragraph_before()
            p_num7._element.set("custom_heading", "1")
            p_num7.alignment = WD_ALIGN_PARAGRAPH.LEFT
            p_num7.paragraph_format.space_before = Pt(0)
            p_num7.paragraph_format.space_after  = Pt(0)
            rn7 = p_num7.add_run(str(chapter_num))
            self._set_font(rn7, num_font, num_size + 14, bold=True)

            # === Very large bold title — left-aligned, double bottom rule ===
            p_title7 = first_p.insert_paragraph_before()
            p_title7._element.set("custom_heading", "1")
            p_title7.alignment = WD_ALIGN_PARAGRAPH.LEFT
            p_title7.paragraph_format.space_before = Pt(4)
            p_title7.paragraph_format.space_after  = Pt(0)
            rt7 = p_title7.add_run(final_title_text)
            self._set_font(rt7, title_font, title_size + 4, bold=title_bold, all_caps=is_all_caps)
            self._set_paragraph_border(p_title7,
                bottom={"val": "double", "sz": 12, "color": "000000", "space": 4})


        first_p.insert_paragraph_before().paragraph_format.space_after = Pt(24)

    def apply_paragraph_styling(self, strip_numbers=False):
        # --- CONFIGURATION (Frontend Hooks) ---
        fonts_cfg = self.config.get("fonts", {})
        spacing_cfg = self.config.get("spacing", {})
        
        # Body Config
        body_cfg = fonts_cfg.get("body", {})
        body_name = body_cfg.get("name", "Times New Roman")
        body_size = body_cfg.get("size", 11)
        
        # Spacing Config (Global Defaults)
        sb_val = spacing_cfg.get("before", 2)
        sa_val = spacing_cfg.get("after", 5)

        # Helper to get Heading Config by Level
        def get_h_cfg(level):
            key = f"heading{level}"
            return fonts_cfg.get(key, fonts_cfg.get("heading1", {}))

        in_mcq_zone = False

        # --- ALLOWED HEADINGS LIST (Strict Matches) ---
        allowed_headings = ( 
            "multiple choice question", "multiple choice questions",
            "review question", "review questions",
            "further reading", "further readings",
            "short answer", "short answers", "short answer questions",
            "long answer", "long answers", "long answer questions",
            "bibliography", "references", "works cited",
            "discussion question", "discussion questions",
            "summary", "conclusion", "introduction",
            "key terms", "glossary", "student activities", "activities", "caselets"
        )

        # --- STATE TRACKER ---
        previous_was_long_paragraph = False 
        
        for para in list(self.doc.paragraphs):
            # Guards
            if para._element.getparent().tag.endswith('tc'): continue

            if para._element.get("custom_heading") == "1": 

                continue

            if para.style is None:
                style_name = "Normal" # Fallback to Normal if style is missing
            else:
                style_name = para.style.name
            

            text_lower = para.text.strip().lower()
            text = para.text.strip()
            
            if not text: continue

            # --- LIVE ZONE DETECTION ---
            if re.search(r'(multiple choice|mcq)', text_lower):
                in_mcq_zone = True
            if "answer key" in text_lower:
                in_mcq_zone = False
            
            # GUARD: Skip "Source" lines
            if text_lower.startswith("source:") or text_lower.startswith("source :"):
                continue

            # --- 1. CLEANUP LOGIC ---
            
            # A. Title Match
            clean_text = re.sub(r'[^a-zA-Z0-9]', '', text_lower)
            clean_title = re.sub(r'[^a-zA-Z0-9]', '', self.chapter_title.lower())

            if clean_text == clean_title:
                p = para._element; p.getparent().remove(p); continue
            
            if clean_title in clean_text and len(text) < len(self.chapter_title) + 15:
                 p = para._element; p.getparent().remove(p); continue

            # B. "Chapter X" Variants
            if re.match(r'^chapter\s*[\-\–]?\s*[0-9ivx]+$', text_lower):
                p = para._element; p.getparent().remove(p); continue

            # C. Structural Artifacts
            if re.match(r'^(unit|module|block)\s*[\-\–]?\s*([0-9]+|[ivx]+|[a-z])$', text_lower):
                p = para._element; p.getparent().remove(p); continue

            # --- 2. HEADING DETECTION ---
            
            is_heading = False
            heading_level = 0 
            is_bold = any(run.bold for run in para.runs)

            # PRIORITY 1: ALLOWED TITLES (Strict Match)
            # Only triggers if the paragraph IS the title (or very close), not just contains it.
            clean_check = re.sub(r'[0-9\.\s\:]', '', text_lower) # remove nums, dots, spaces, colons
            
            # Check exact matches against allowed list
            for k in allowed_headings:
                k_clean = k.replace(" ", "")
                # Match if text IS the keyword (e.g. "Summary") 
                # OR starts with it (e.g. "Summary:") AND is short (< 40 chars)
                if clean_check == k_clean:
                    is_heading = True; heading_level = 1; break
                elif clean_check.startswith(k_clean) and len(text) < len(k) + 10:
                    is_heading = True; heading_level = 1; break

            # PRIORITY 2: NUMBERED SYSTEMS (1.2, 1.2.1)
            # Regex enforces: Start of line -> Number -> Dot/Space -> Text
            if not is_heading and len(text) < 120 and not re.search(r'[+=]', text):
                # Captures "1." or "1.2" or "Unit 1"
                heading_regex = r'^((?:(?:\d+(?:\.\d+)*)|(?:[IVX]+)|(?:UNIT|PART|SECTION)\s+\d+)[\.:]?)\s+(.*)'
                match = re.match(heading_regex, text, re.IGNORECASE)
                
                # STRICTER CHECK: Must look like a header (not a list item like "1)")
                # We exclude lines ending in punctuation unless it's obviously a title
                if match:
                    # Exclude labels ending in colon (e.g. "Figure 1:")
                    if not text.strip().endswith(':'): 
                        is_heading = True
                        number_part = match.group(1).strip()
                        
                        clean_num = number_part[:-1] if number_part.endswith('.') else number_part
                        dot_count = clean_num.count('.')
                        
                        if dot_count == 0: heading_level = 1
                        elif dot_count == 1: heading_level = 1
                        elif dot_count >= 2: heading_level = 2
                        else: heading_level = 3

            # --- REMOVED PRIORITY 3 (Visual Formatting) ---
            # We no longer detect headings based on "Bold" alone. 
            # This fixes the issue with "THE PLATFORM CONTINUOUSLY..." becoming a heading.

            # --- GUARDS ---
            if is_heading:
                forbidden_prefixes = ('table', 'fig', 'chart', 'figure', 'diagram', 'image', 'answer', 'ans')
                if any(text_lower.startswith(x) for x in forbidden_prefixes): is_heading = False
                # Double check length - real headings are rarely > 2 lines
                if len(text) > 150: is_heading = False

            # --- 3. APPLY TYPOGRAPHY (DYNAMIC) ---
            if is_heading:
                para._element.set("custom_heading", "1")

                match_regex = re.compile(r'^((?:(?:\d+(?:\.\d+)*)|(?:[IVX]+)|(?:UNIT|PART|SECTION)\s+\d+)[\.:]?)\s+(.*)', re.IGNORECASE)
                
                # --- UPDATED: REMOVED HANGING INDENT LOGIC ---
                match = match_regex.match(text)
                
                if strip_numbers and match:
                    # Option A: Remove Number completely
                    para.text = match.group(2).strip()
                elif match:
                    # Option B: Keep Number, but remove Hanging Indent/Tab gap
                    number_part = match.group(1).strip()
                    text_body = match.group(2).strip()
                    
                    # 1. Use SPACE instead of TAB
                    para.text = f"{number_part} {text_body}"
                    
                    # 2. Force ZERO Indentation (Flush Left)
                    para.paragraph_format.left_indent = Pt(0)
                    para.paragraph_format.first_line_indent = Pt(0)
                    para.paragraph_format.tab_stops.clear_all()
                else:
                    # Standard Heading (No number detected)
                    para.paragraph_format.left_indent = Pt(0)
                    para.paragraph_format.first_line_indent = Pt(0)

                # Apply Font Styles
                h_cfg = get_h_cfg(heading_level)
                h_name = h_cfg.get("name", "Univers 47 CondensedLight")
                h_size = h_cfg.get("size", 12)
                h_bold = h_cfg.get("bold", True)
                h_case = h_cfg.get("case", "TITLE").upper()

                user_italic = h_cfg.get("italic", False)

                if heading_level < 3:
                    para.alignment = WD_ALIGN_PARAGRAPH.LEFT
                
                para.paragraph_format.keep_with_next = True
                
                for run in para.runs:
                    run.font.name = h_name
                    run.font.size = Pt(h_size)
                    run.font.color.rgb = RGBColor(0, 0, 0)
                    run.bold = h_bold
                    
                    if heading_level == 3:
                        run.italic = user_italic
                    else:
                        run.italic = False
                    
                    if h_case == "UPPER": run.font.all_caps = True
                    elif h_case == "LOWER": run.font.all_caps = False; run.text = run.text.lower()
                    else: run.font.all_caps = False

                previous_was_long_paragraph = False 

            else:
                # BODY / LIST / CAPTION / LABEL
                is_real_list = False    
                is_caption = False 
                
                is_bold_label = (is_bold and text.strip().endswith(':'))
                is_short_bold = (is_bold and len(text) < 60 and not text.endswith('.'))
                detect_list_regex = r'^(\(?[\w\d]+\)?[\.\)]|[\-\*\•])\s+'

                if len(text) < 120 and re.match(r'^(table|fig|figure|chart)\s*[\.]?\s*\d+', text, re.IGNORECASE):
                    is_caption = True
                elif para._element.xpath('./w:pPr/w:numPr'):
                    is_real_list = True
                elif re.match(detect_list_regex, text):
                    is_real_list = True
                elif 'List' in style_name or 'Bullet' in style_name:
                    is_real_list = True

                # --- APPLY FONT ---
                for run in para.runs:
                    run.font.name = body_name
                    run.font.size = Pt(body_size)
                    run.font.all_caps = False 
                    run.font.color.rgb = RGBColor(0, 0, 0)
                    # Note: We DO NOT force run.bold = False here. 
                    # This ensures the bold text in your image STAYS bold.

                if is_caption:
                    para.alignment = WD_ALIGN_PARAGRAPH.CENTER
                    para.paragraph_format.first_line_indent = Pt(0)
                    para.paragraph_format.left_indent = Pt(0)
                    for run in para.runs: run.bold = True
                    previous_was_long_paragraph = False

                elif in_mcq_zone:
                    previous_was_long_paragraph = False

                elif is_real_list:
                    para.alignment = WD_ALIGN_PARAGRAPH.LEFT
                    para.paragraph_format.left_indent = Inches(0.5)         
                    para.paragraph_format.first_line_indent = Inches(-0.25)
                    para.paragraph_format.tab_stops.clear_all()
                    para.paragraph_format.tab_stops.add_tab_stop(Inches(0.5))
                    
                    # Fix Bullet Color
                    pPr = para._element.get_or_add_pPr()
                    rPr = pPr.find(qn('w:rPr'))
                    if rPr is None: rPr = OxmlElement('w:rPr'); pPr.append(rPr)
                    color_tag = rPr.find(qn('w:color'))
                    if color_tag is None: color_tag = OxmlElement('w:color'); rPr.append(color_tag)
                    color_tag.set(qn('w:val'), '000000')
                    
                    previous_was_long_paragraph = False

                elif is_bold_label or is_short_bold:
                    # Bold labels ("Note:") are body text, just bold.
                    previous_was_long_paragraph = False

                else:
                    # STANDARD BODY PARAGRAPH

                    # === THE FIX: FORCE "BODY TEXT" STYLE ===
                    # This prevents InDesign from overriding "Normal" with "Basic Paragraph" (Arial 12)
                    try:
                        para.style = 'Body Text'
                    except KeyError:
                        # Fallback if the template is weird and lacks "Body Text"
                        pass

                    para.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
                    para.paragraph_format.left_indent = Pt(0)

                    if previous_was_long_paragraph:
                        para.paragraph_format.first_line_indent = Pt(18)
                    else:
                        para.paragraph_format.first_line_indent = Pt(0)
                    
                    word_count = len(text.split())
                    if word_count > 30: previous_was_long_paragraph = True
                    else: previous_was_long_paragraph = False

            # Global Spacing
            para.paragraph_format.space_before = Pt(sb_val) 
            para.paragraph_format.space_after = Pt(sa_val)
    
    

    def process_equations(self):
        print("Resizing ALL equations (Body + Tables) to Dynamic Size...")
        
        # --- CONFIGURATION (Frontend Hooks) ---
        # Look for 'equation' settings in fonts, default to 11pt if missing
        eq_cfg = self.config.get("fonts", {}).get("equation", {})
        target_size_pt = eq_cfg.get("size", 11) 
        
        # Word XML requires size in half-points (e.g., 12pt = "24")
        half_pt_val = str(int(target_size_pt * 2))
        # --------------------------------------

        # Helper function to apply the size to a list of runs
        def apply_size_to_runs(runs):
            for run_xml in runs:
                rPr = run_xml.find(qn('w:rPr'))
                if rPr is None:
                    rPr = OxmlElement('w:rPr')
                    run_xml.insert(0, rPr)
                
                # Clear old sizes
                for tag in ['w:sz', 'w:szCs']:
                    existing = rPr.find(qn(tag))
                    if existing is not None:
                        rPr.remove(existing)

                # Force New Size (Dynamic)
                sz = OxmlElement('w:sz')
                sz.set(qn('w:val'), half_pt_val) # <--- UPDATED
                rPr.append(sz)
                
                szCs = OxmlElement('w:szCs')
                szCs.set(qn('w:val'), half_pt_val) # <--- UPDATED
                rPr.append(szCs)

        # 1. Process Main Body Paragraphs
        for para in self.doc.paragraphs:
            math_runs = para._element.xpath('.//*[local-name()="oMath" or local-name()="oMathPara"]//*[local-name()="r"]')
            apply_size_to_runs(math_runs)

        # 2. Process Tables
        for table in self.doc.tables:
            for row in table.rows:
                for cell in row.cells:
                    for para in cell.paragraphs:
                        math_runs = para._element.xpath('.//*[local-name()="oMath" or local-name()="oMathPara"]//*[local-name()="r"]')
                        apply_size_to_runs(math_runs)


    def flatten_overlapped_captions(self):
        print("Flattening overlapping captions (Smart Filter)...")
        
        # --- CONFIGURATION (Dynamic with Body Fallback) ---
        fonts_cfg = self.config.get("fonts", {})
        body_cfg = fonts_cfg.get("body", {})
        
        # Fallback Chain: Caption Config -> Body Config -> Default
        # Note: We prioritize Body Config for name/size if caption specific keys are missing
        cap_name = body_cfg.get("name", "Times New Roman")
        cap_size = body_cfg.get("size", 10) 
        
        # You can still allow a specific override if 'caption' exists in config, 
        # but defaulting strictly to body settings first as requested.
        if "caption" in fonts_cfg:
            cap_name = fonts_cfg["caption"].get("name", cap_name)
            cap_size = fonts_cfg["caption"].get("size", cap_size)
            
        # Captions usually default to Bold, but we can make this configurable or hardcoded
        cap_bold = fonts_cfg.get("caption", {}).get("bold", True) 
        # --------------------------------------------------

        # Define what a "Caption" looks like to avoid flattening lists/diagrams
        # Matches: "Figure 1", "Fig. 2", "Table 4", "Plate", "Chart"
        caption_pattern = re.compile(r'^\s*(figure|fig|table|chart|graph|plate)\b', re.IGNORECASE)

        for para in self.doc.paragraphs:
            # 1. CHECK: Does this paragraph have an image?
            has_image = para._element.xpath('.//*[local-name()="inline"] or .//*[local-name()="anchor"]')
            if not has_image: continue

            # 2. CHECK: Does this paragraph have text boxes?
            textboxes = para._element.xpath('.//*[local-name()="txbxContent"]')
            if not textboxes: continue

            # 3. COLLECT FIRST (Don't insert yet)
            valid_captions = []
            boxes_to_remove = []

            for tbox in textboxes:
                # Extract text
                t_nodes = tbox.xpath('.//*[local-name()="t"]')
                text_content = "".join([node.text for node in t_nodes if node.text]).strip()
                
                # --- ROBUST FILTER ---
                # A. Must not be empty
                # B. Must match Caption Pattern (Fixes the "Shape Format" issue)
                if text_content and caption_pattern.match(text_content):
                    valid_captions.append(text_content)
                    boxes_to_remove.append(tbox)
            
            # 4. PROCESS ONCE (Fixes the "Duplicate" issue)
            if valid_captions:
                # Remove exact duplicates using set()
                unique_captions = sorted(list(set(valid_captions)), key=valid_captions.index)
                final_text = " ".join(unique_captions)

                # Insert ONE paragraph
                new_para = para.insert_paragraph_before(final_text)
                new_para.alignment = WD_ALIGN_PARAGRAPH.CENTER
                
                # --- APPLY DYNAMIC FONT ---
                for run in new_para.runs:
                    run.bold = cap_bold
                    run.font.name = cap_name
                    run.font.size = Pt(cap_size)
                    run.font.color.rgb = RGBColor(0, 0, 0)

                # 5. CLEANUP (Only remove the boxes we used)
                for tbox in boxes_to_remove:
                    parent = tbox.getparent()
                    while parent is not None:
                        # Stop at the shape wrapper
                        if parent.tag.endswith(('pict', 'drawing', 'shape')):
                            grandparent = parent.getparent()
                            if grandparent is not None:
                                grandparent.remove(parent)
                            break
                        parent = parent.getparent()
    def smart_title_case(self, text):
        # List of words to keep lowercase (unless they are the first word)
        small_words = {'a', 'an', 'and', 'as', 'at', 'but', 'by', 'for', 'if', 'in', 'nor', 'of', 'on', 'or', 'the', 'to', 'up', 'yet'}
        
        words = text.split()
        result = []
        
        for i, word in enumerate(words):
            # Always capitalize first and last word
            if i == 0 or i == len(words) - 1:
                result.append(word.title())
            # Lowercase small words
            elif word.lower() in small_words:
                result.append(word.lower())
            # Capitalize everything else
            else:
                result.append(word.title())
        
        return " ".join(result)

    def process_captions(self):
        print("Formatting captions (Preserving Italics, Enforcing Body Style)...")
        
        # --- CONFIGURATION ---
        fonts_cfg = self.config.get("fonts", {})
        body_cfg = fonts_cfg.get("body", {})
        cap_cfg = fonts_cfg.get("caption", {}) 

        # USER REQUEST: "Always inherit body font and size"
        # We pull Name and Size directly from Body Config to ensure consistency
        target_name = body_cfg.get("name", "Times New Roman")
        target_size = body_cfg.get("size", 11)
        
        # We only look at Caption Config for the BOLD setting (Default to True)
        target_bold = cap_cfg.get("bold", True) 
        # ---------------------

        # Regex to find captions
        caption_pattern = re.compile(r'^\s*(Figure|Table|Fig\.?|Chart|Plate)\s+\d+', re.IGNORECASE)

        for para in self.doc.paragraphs:
            text = para.text.strip()
            
            # Guards
            if not text or len(text) > 200: continue
            if para._element.xpath('.//*[local-name()="inline"] or .//*[local-name()="anchor"]'): continue
            if text.lower().startswith(("source:", "source :")): continue

            if caption_pattern.match(text):
                # 1. Apply Center Alignment
                para.alignment = WD_ALIGN_PARAGRAPH.CENTER
                para.paragraph_format.first_line_indent = Pt(0)
                para.paragraph_format.left_indent = Pt(0)

                # 2. UPDATE RUNS (Do NOT clear/flatten)
                # Iterating through runs allows us to update font properties 
                # without destroying the underlying structure (like existing italics).
                for run in para.runs:
                    # Enforce Body Font Name
                    if target_name:
                        run.font.name = target_name
                    
                    # Enforce Body Font Size
                    if target_size:
                        run.font.size = Pt(target_size)
                    
                    # Apply Caption Bold Setting
                    run.bold = target_bold
                    
                    # Force Black
                    run.font.color.rgb = RGBColor(0, 0, 0)

                    # CRITICAL: We do NOT set run.italic
                    # If the text was italic in the original document (e.g., scientific names), 
                    # it stays italic. If it was normal, it stays normal.
    def fix_paragraph_endings(self):
        print("Enforcing full stops (Smart MCQ & List Handling)...")

        # --- 1. PRE-CALCULATE MCQ ZONE ---
        # We need to know where MCQs start/end to handle invisible auto-lists
        mcq_start = -1
        mcq_end = -1
        
        # Simple scan to find the boundaries
        for i, p in enumerate(self.doc.paragraphs):
            txt = p.text.strip()
            if re.search(r'(Multiple Choice|MCQ)', txt, re.IGNORECASE):
                mcq_start = i
            # If we found start, look for the next Heading/Section
            elif mcq_start != -1 and mcq_end == -1:
                # Stops at Heading styles OR specific keywords
                if p.style.name.startswith('Heading') or re.match(r'^(Chapter|Unit|PART|Two Marks)', txt, re.IGNORECASE):
                    mcq_end = i
        
        if mcq_end == -1: mcq_end = len(self.doc.paragraphs)


        # --- 2. SETUP PATTERNS ---
        skip_pattern = re.compile(r'^\s*(Chapter|Figure|Table|Fig|Unit|Module|Section)\b', re.IGNORECASE)
        # Detects MANUAL lists (e.g., "1. text", "a) text")
        manual_list_regex = re.compile(r'^\s*(?:\(?[a-z0-9][\)\.]|[a-z0-9]\))\s+', re.IGNORECASE)
        
        valid_endings = ('.', '?', '!', ':', ';', '"', "'", '”', '’')


        # --- 3. MAIN LOOP ---
        for i, para in enumerate(self.doc.paragraphs):
            text = para.text.strip()
            if not text: continue
            
            # A. SKIP: Headings/Captions/Source
            if skip_pattern.match(text): continue
            if text.lower().startswith("source"): continue
            
            # B. SKIP: Already has punctuation
            if text.endswith(valid_endings): continue
            
            # C. SKIP: Custom Headings (Your specific check)
            if para._element.get("custom_heading") == "1": continue

            # --- D. THE FIX: SMART MCQ SKIP ---
            # Check 1: Is it a manual list? (Regex)
            # Check 2: Is it an Auto-List in the MCQ Zone? (Zone + Length)
            is_in_zone = (mcq_start != -1) and (mcq_start < i < mcq_end)
            is_short = len(text.split()) < 25 # Options are usually short
            
            if manual_list_regex.match(text) or (is_in_zone and is_short):
                continue # Safely skip auto-list options
            
            # E. SKIP: Generic Bullet Points (Manual bullets like -, *)
            if len(text) < 50 and re.match(r'^[\•\-\*]', text):
                continue

            # --- F. ACTION: Add Full Stop (Length & Punctuation Guard) ---
            
            # 1. Check if it ALREADY has a full stop (or other valid ending)
            if text.endswith(valid_endings):
                continue
            
            # 2. Calculate if the paragraph is 2-3 lines or more.
            # We use 180 characters as the threshold for "Equal or greater than 2 lines"
            char_count = len(text)
            
            if char_count >= 200:
                # 3. Clean trailing spaces to ensure the dot attaches correctly
                if text.endswith(" "):
                    para.text = text.rstrip()
                
                # 4. Final Action: Add the period
                para.add_run('.')

    def fix_floating_shapes_layout(self):
        print("Fixing layout for floating shapes (Auto-Resize & Pagination)...")
        
        # --- 1. DYNAMIC WIDTH CALCULATION ---
        # We read the current section properties set by apply_layout_specs()
        section = self.doc.sections[0]
        
        # Calculate Safe Limit: Page Width - Left Margin - Right Margin
        # This automatically adapts to Crown, Demi, or Custom layouts.
        MAX_WIDTH_EMU = section.page_width - section.left_margin - section.right_margin
        # ------------------------------------
        
        # Define Height Threshold for Wrapping (approx 0.5 inch)
        HEIGHT_THRESHOLD = 500000

        for para in self.doc.paragraphs:
            # FIX 1: Prevent text attached to shapes from splitting across pages
            anchors = para._element.xpath('.//*[local-name()="anchor"]')
            if anchors:
                para.paragraph_format.keep_lines_together = False
            
            for anchor in anchors:
                # Get the current dimensions (Width: cx, Height: cy)
                extent = anchor.find(qn('wp:extent'))
                
                # Safety check: some anchors might lack dimensions
                if extent is None: continue

                current_cx = int(extent.get('cx', 0))
                current_cy = int(extent.get('cy', 0))

                # =========================================================
                # PART A: SMART RESIZING (If wider than margins)
                # =========================================================
                if current_cx > MAX_WIDTH_EMU:
                    print(f"  -> Shrinking oversized diagram: {current_cx} -> {MAX_WIDTH_EMU} EMUs")
                    
                    # Calculate Aspect Ratio to keep structure intact
                    ratio = MAX_WIDTH_EMU / float(current_cx)
                    
                    new_cx = MAX_WIDTH_EMU
                    new_cy = int(current_cy * ratio)
                    
                    # Apply new dimensions
                    extent.set('cx', str(new_cx))
                    extent.set('cy', str(new_cy))
                    
                    # Update 'cy' variable for the next check (Part B)
                    current_cy = new_cy

                    # Optional: Reset Effect Extents (Ghost Margins) that often cause offset issues
                    effect_extent = anchor.find(qn('wp:effectExtent'))
                    if effect_extent:
                        effect_extent.set('l', '0')
                        effect_extent.set('t', '0')
                        effect_extent.set('r', '0')
                        effect_extent.set('b', '0')

                # =========================================================
                # PART B: LAYOUT FIX (Prevent Buried Shapes)
                # =========================================================
                # Only apply to "Tall" shapes. Small icons shouldn't break text flow.
                if current_cy > HEIGHT_THRESHOLD:
                    
                    # 1. Remove ANY existing wrapping mode (Square, Tight, Behind, etc.)
                    # This clears the slate so our new rule applies cleanly.
                    for wrap_tag in ['wrapNone', 'wrapSquare', 'wrapTight', 'wrapThrough', 'wrapTopAndBottom']:
                        existing = anchor.find(qn(f'wp:{wrap_tag}'))
                        if existing is not None:
                            anchor.remove(existing)
                    
                    # 2. Create the "Top and Bottom" wrapper
                    # This forces Word to push text below the shape, preventing cut-offs.
                    new_wrap = OxmlElement('wp:wrapTopAndBottom')
                    
                    # 3. Insert it safely (Schema Compliance)
                    # We find 'docPr' (Document Properties) which is always at the end.
                    # Inserting BEFORE docPr ensures the file doesn't get corrupted.
                    docPr = anchor.find(qn('wp:docPr'))
                    
                    if docPr is not None:
                        docPr.addprevious(new_wrap)
                    else:
                        # Fallback for rare edge cases
                        anchor.append(new_wrap)

    def convert_floating_shapes_to_inline(self):
        print("Converting floating shapes to inline (Pictures ONLY)...")
        
        for para in self.doc.paragraphs:
            anchors = para._element.xpath('.//*[local-name()="anchor"]')
            
            for anchor in anchors:
                # ====================================================
                # FIX: CHECK CONTENT TYPE BEFORE CONVERTING
                # ====================================================
                # We only want to inline actual PICTURES (<pic:pic>).
                # We must leave Shapes/Textboxes (<wps:wsp>) floating, 
                # otherwise diagrams/flowcharts will collapse.
                
                is_picture = anchor.xpath('.//*[local-name()="pic"]')
                
                if not is_picture:
                    # It's a text box, arrow, or shape -> SKIP IT
                    continue
                # ====================================================

                # Safe to convert (It's just a photo)
                anchor.tag = anchor.tag.replace('anchor', 'inline')
                
                simple_pos = anchor.xpath('.//*[local-name()="simplePos"]')
                for sp in simple_pos:
                    sp.getparent().remove(sp)

    

    def prevent_page_breaks(self):
        print("Applying 'Keep With Next' to Headings and Captions...")
        
        # We need to peek at the previous paragraph for image-caption pairs
        previous_para = None

        for i, para in enumerate(self.doc.paragraphs):
            text = para.text.strip()
            
            # --- A. FIX HEADINGS ---
            # We reuse your existing detection logic logic briefly here
            is_heading = False
            
            # 1. Check Styles
            if para.style and para.style.name.startswith('Heading'):
                is_heading = True
            
            # 2. Check Visuals (Short + Bold/Caps + No Dot)
            # (Simplified check: if it looks like a title, glue it)
            elif len(text) > 0 and len(text) < 80 and not text.endswith('.'):
                if any(run.bold for run in para.runs) or text.isupper():
                    # Double check it's not a list item
                    if not re.match(r'^[\-\•]', text):
                        is_heading = True

            # ACTION: Glue Heading to the content below it
            if is_heading:
                para.paragraph_format.keep_with_next = True
            
            
            # --- B. FIX CAPTIONS (TABLES & FIGURES) ---
            # Use your regex to detect if THIS paragraph is a caption
            is_caption = re.match(r'^\s*(Figure|Table|Fig\.?|Chart|Plate)\s+\d+', text, re.IGNORECASE)
            
            if is_caption:
                # SCENARIO 1: Table Caption (Caption is ABOVE)
                # If this says "Table 1.1", we glue it to the *next* item (the table)
                if text.lower().startswith(('table', 'chart')):
                    para.paragraph_format.keep_with_next = True
                
                # SCENARIO 2: Figure Caption (Caption is BELOW)
                # If this says "Figure 1.1", the IMAGE is in the PREVIOUS paragraph.
                # We need to go back and glue the *Image* to *This Caption*.
                elif text.lower().startswith(('figure', 'fig', 'plate')):
                    if previous_para is not None:
                        # Check if previous paragraph actually had an image
                        if previous_para._element.xpath('.//*[local-name()="inline"] or .//*[local-name()="anchor"]'):
                            previous_para.paragraph_format.keep_with_next = True

            # Update tracker
            previous_para = para
    
    def process_table_fonts(self):
        print("Formatting Tables: Header (Title Case, Bold, Center) + Body (Dynamic)...")
        
        # --- CONFIGURATION (Frontend Hooks) ---
        fonts_cfg = self.config.get("fonts", {})
        body_cfg = fonts_cfg.get("body", {})
        
        # Default to Times New Roman, 11pt if config is missing
        body_name = body_cfg.get("name", "Times New Roman")
        body_size = body_cfg.get("size", 11)
        # --------------------------------------
        
        start_index = getattr(self, 'tables_to_skip', 0)
        
        for i, table in enumerate(self.doc.tables):
            if i < start_index: continue 

            for row_idx, row in enumerate(table.rows):
                for cell in row.cells:
                    
                    # === TARGET: FIRST ROW ONLY (HEADER) ===
                    if row_idx == 0:
                        for para in cell.paragraphs:
                            # 1. Force Center Alignment
                            para.alignment = WD_ALIGN_PARAGRAPH.CENTER
                            
                            # 2. Apply Smart Title Case
                            text = para.text.strip()
                            if text:
                                new_text = self.smart_title_case(text)
                                if new_text != text:
                                    para.text = new_text

                    # === GENERAL FONT LOGIC (ALL ROWS) ===
                    for para in cell.paragraphs:
                        for run in para.runs:
                            # 1. Cap size at Body Font Size (Dynamic)
                            # If font is undefined OR larger than body text, clamp it down.
                            if run.font.size is None or run.font.size > Pt(body_size):
                                run.font.size = Pt(body_size)
                            
                            # 2. Force Black
                            run.font.color.rgb = RGBColor(0, 0, 0)
                            
                            # 3. Ensure Font Family (Dynamic)
                            run.font.name = body_name
                            
                            # 4. FORCE BOLD FOR HEADER ROW ONLY
                            if row_idx == 0:
                                run.bold = True


    def process_boxed_sections(self):
        print("Boxing 'Chapter Objectives' (Heading Style + Bullets)...")
        
        # --- CONFIGURATION (Inheritance) ---
        fonts_cfg = self.config.get("fonts", {})
        
        # 1. Title inherits from Heading 1
        h1_cfg = fonts_cfg.get("heading1", {})
        title_name = h1_cfg.get("name", "Univers 47 CondensedLight")
        title_size = h1_cfg.get("size", 12)
        title_bold = h1_cfg.get("bold", True)
        title_case = h1_cfg.get("case", "UPPER").upper() 
        
        # 2. Content inherits from Body
        body_cfg = fonts_cfg.get("body", {})
        body_name = body_cfg.get("name", "Times New Roman")
        body_size = body_cfg.get("size", 11)
        # -----------------------------------

        # Regex to find the title
        box_titles = re.compile(r'(Chapter Objective|Learning Objective|Chapter Outcome|Learning Outcome)', re.IGNORECASE)
        
        paragraphs = list(self.doc.paragraphs)
        i = 0
        while i < len(paragraphs):
            para = paragraphs[i]
            text = para.text.strip()
            
            # Check if this paragraph is a Target Title
            if box_titles.search(text) and len(text) < 100:
                
                # 1. CREATE TABLE
                table = self.doc.add_table(rows=1, cols=1)
                table.autofit = False
                table.allow_autofit = False
                
                # Insert table *before* the title
                para._p.addprevious(table._tbl)
                
                cell = table.cell(0, 0)
                # Apply Borders
                if hasattr(self, '_set_cell_border'):
                    self._set_cell_border(cell, top={"sz": 12, "val": "single"}, 
                                                bottom={"sz": 12, "val": "single"}, 
                                                left={"sz": 12, "val": "single"}, 
                                                right={"sz": 12, "val": "single"})
                
                # 2. MOVE TITLE INSIDE & FORMAT AS HEADING (Heading 1 Style)
                p_title = cell.paragraphs[0]
                p_title.alignment = WD_ALIGN_PARAGRAPH.CENTER

                # === THE FIX: Add Vertical Gap Here ===
                # Pt(12) = 1 line. Pt(24) = Double line gap. Adjust as needed.
                p_title.paragraph_format.space_after = Pt(12)
                
                # === FIX 1: Apply Heading 1 Style Object ===
                p_title.style = 'Heading 1' 
                p_title.text = "" # Clear existing
                
                # Handle Text Case
                final_title = text
                if title_case == "UPPER":
                    final_title = text.upper()
                elif title_case == "LOWER":
                    final_title = text.lower()
                elif title_case == "TITLE":
                    final_title = self.smart_title_case(text)

                run = p_title.add_run(final_title)
                
                # Apply Heading 1 Font Settings
                run.bold = title_bold
                run.font.name = title_name
                run.font.size = Pt(title_size)
                run.font.color.rgb = RGBColor(0, 0, 0)
                run.font.all_caps = (title_case == "UPPER")
                
                # Remove original title from page
                para._element.getparent().remove(para._element)
                
                # 3. MOVE CONTENT INSIDE
                j = i + 1
                while j < len(paragraphs):
                    next_para = paragraphs[j]
                    next_text = next_para.text.strip()
                    
                    # Stop if we hit a new Heading or Chapter
                    is_stop = (len(next_text) < 60 and any(r.bold for r in next_para.runs) and j > i+1)
                    if is_stop: break
                    
                    if next_text:
                        # Add paragraph to box
                        new_p = cell.add_paragraph()
                        # FIX: Force Left Alignment for list items
                        new_p.alignment = WD_ALIGN_PARAGRAPH.LEFT
                        
                        # ... inside your loop ...

                        # === SAFE BULLET POINTS WITH PERFECT ALIGNMENT ===
                        try:
                            new_p.style = 'List Bullet'
                            
                            # 1. Indentation
                            new_p.paragraph_format.left_indent = Inches(0.5)
                            new_p.paragraph_format.first_line_indent = Inches(-0.25)
                            
                            # 2. Tab Stop (Critical for alignment)
                            new_p.paragraph_format.tab_stops.clear_all()
                            new_p.paragraph_format.tab_stops.add_tab_stop(Inches(0.5))
                            
                            run_content = new_p.add_run(next_text)
                            
                        except KeyError:
                            # === THE FIX IS HERE ===
                            # Use "\t" (Tab) instead of " " (Space)
                            run_content = new_p.add_run("•\t" + next_text)
                            
                            new_p.paragraph_format.left_indent = Inches(0.5)
                            new_p.paragraph_format.first_line_indent = Inches(-0.25)
                            
                            new_p.paragraph_format.tab_stops.clear_all()
                            new_p.paragraph_format.tab_stops.add_tab_stop(Inches(0.5))
                        
                        # === APPLY BODY FONT TO CONTENT ===
                        run_content.font.name = body_name
                        run_content.font.size = Pt(body_size)
                        run_content.font.color.rgb = RGBColor(0, 0, 0)
                        
                        # === FIX 2: EXPLICITLY DISABLE BOLD ===
                        # This prevents the content from inheriting 'Bold' from the title or previous runs
                        run_content.bold = False
                        run_content.italic = False
                        # ==================================

                    # Remove original paragraph
                    p_element = next_para._element
                    p_element.getparent().remove(p_element)
                    
                    j += 1

                # === ADD THE GAP HERE ===
                # This code runs once after all bullets are moved into the box
                spacer = self.doc.add_paragraph()
                
                # Move the spacer to just after the table
                table._tbl.addnext(spacer._p)
                
                # Set the height of the gap
                # Pt(12) is roughly one standard line of space. 
                # Increase this number if you want a larger gap.
                spacer.paragraph_format.space_before = Pt(12)
                spacer.paragraph_format.line_spacing = Pt(1) 
                # ========================
                
                i = j 
            else:
                i += 1
    def process_mcq_sections(self):
        print("--- Refactoring MCQs: Perfected Answer Key & Formatting ---")
        
        # --- CONFIGURATION (Inheritance) ---
        fonts_cfg = self.config.get("fonts", {})
        
        # 1. Answer Key Title -> Inherits Heading 1
        h1_cfg = fonts_cfg.get("heading1", {})
        title_font = h1_cfg.get("name", "Univers 47 CondensedLight")
        title_size = h1_cfg.get("size", 12)
        title_bold = h1_cfg.get("bold", True)
        title_case = h1_cfg.get("case", "UPPER").upper()
        
        # 2. Answer Body -> Inherits Body Text
        body_cfg = fonts_cfg.get("body", {})
        body_font = body_cfg.get("name", "Times New Roman")
        body_size = body_cfg.get("size", 11)
        # -----------------------------------

        # 1. SETUP PATTERNS
        # MAIN REGEX (Finds the line in the doc):
        # Strict logic: Must be followed by a letter (a-d)
        answer_pattern = re.compile(r'([\n\r\t\v\s]*(?:Answer|Ans|Key)[:\-\s\.]*[a-d][\)\.].*$)', re.IGNORECASE | re.DOTALL)
        
        # KEY CLEANUP REGEX (Fixes the "wer" bug):
        # We put "Answer" BEFORE "Ans" so it matches the full word first.
        prefix_strip = re.compile(r'^(?:Answer|Ans|Key)[:\-\s\.]*', re.IGNORECASE)
        
        # 2. FIND START
        start_index = -1
        header_regex = re.compile(r'(Multiple Choice|MCQ)', re.IGNORECASE)
        
        for i, p in enumerate(self.doc.paragraphs):
            if header_regex.search(p.text) and len(p.text) < 100:
                start_index = i
                break
        
        if start_index == -1: return

        # 3. SCAN & TRACK
        collected_answers = []
        last_answer_index = -1
        hard_stop_regex = re.compile(r'^(Chapter|Unit|PART)\b', re.IGNORECASE)

        for i in range(start_index + 1, len(self.doc.paragraphs)):
            p = self.doc.paragraphs[i]
            
            # Safety Break (Stop at next Chapter)
            if p.style.name.startswith('Heading 1') and hard_stop_regex.match(p.text.strip()):
                break

            match = answer_pattern.search(p.text)
            if match:
                # A. Capture and Clean for Key
                raw_ans = match.group(1).strip()
                flat_ans = re.sub(r'[\n\r\t\v]+', ' ', raw_ans).strip()
                
                # --- THE FIX IS HERE ---
                # This now removes "Answer:" or "Ans." correctly
                final_ans = prefix_strip.sub('', flat_ans).strip()
                collected_answers.append(final_ans)
                
                # B. Remove from Document (Preserving Bold)
                self._surgical_strip(p, match)
                last_answer_index = i

        # 4. INSERT KEY
        if collected_answers and last_answer_index != -1:
            insert_target_idx = last_answer_index + 1
            
            # Helper to insert paragraphs safely
            def add_p(txt=""):
                if insert_target_idx < len(self.doc.paragraphs):
                    p = self.doc.paragraphs[insert_target_idx].insert_paragraph_before(txt)
                else:
                    p = self.doc.add_paragraph(txt)
                return p

            # =================================================================
            # FIX: REVERSE INSERTION ORDER (Stacking Effect)
            # To get [Spacer -> Title -> Body], we insert: Body -> Title -> Spacer
            # =================================================================

            # --- STEP A: INSERT BODY (Bottom of the stack) ---
            p_body = add_p("") # Start empty to add styled runs
            p_body.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
            
            for k, ans in enumerate(collected_answers):
                # 1. Add Separator (if not first item)
                if k > 0:
                    r_sep = p_body.add_run(",  ")
                    r_sep.font.name = body_font
                    r_sep.font.size = Pt(body_size)
                    r_sep.bold = False
                
                # 2. Add Label (BOLD) -> "Q1:"
                r_lbl = p_body.add_run(f"{k+1}.")
                r_lbl.font.name = body_font
                r_lbl.font.size = Pt(body_size)
                r_lbl.bold = True  # <--- BOLD APPLIED HERE
                r_lbl.font.color.rgb = RGBColor(0, 0, 0)

                # 3. Add Answer (NORMAL) -> " a"
                r_ans = p_body.add_run(f" {ans}")
                r_ans.font.name = body_font
                r_ans.font.size = Pt(body_size)
                r_ans.bold = False # <--- NORMAL APPLIED HERE
                r_ans.font.color.rgb = RGBColor(0, 0, 0)

            # --- STEP B: INSERT TITLE (Pushes Body down) ---
            p_title = add_p("ANSWER KEY")
            p_title.alignment = WD_ALIGN_PARAGRAPH.CENTER
            
            for run in p_title.runs:
                run.font.name = title_font
                run.font.size = Pt(title_size)
                run.bold = title_bold
                run.font.color.rgb = RGBColor(0, 0, 0)
                run.font.all_caps = (title_case == "UPPER")

            # --- STEP C: INSERT SPACER (Pushes Title down) ---
            # This ends up at the visual top
            sp = add_p("")
            sp.alignment = WD_ALIGN_PARAGRAPH.CENTER

        # --- STEP 5: ROBUST DOUBLE COLUMN FORMATTING (FORCED) ---
        # We use a "Buffer" strategy to handle blank lines between options
        option_buffer = [] 
        
        # 1. Regex to catch options. Matches: "a)", "A.", "(a)", "1."
        # Matches start of line only.
        opt_re = re.compile(r'^[\(]?[a-dA-D1-4][\.\)]\s+')

        # 2. Iterate ONLY through the MCQ zone (start -> Answer Key)
        # Create a snapshot so we can modify the document safely
        scan_paras = list(self.doc.paragraphs)[start_index:last_answer_index]

        for p in scan_paras:
            text = p.text.strip()
            if not text: continue # Skip blank lines safely!

            # Check if this paragraph is an option
            if opt_re.match(text):
                option_buffer.append(p)
                
                # TRIGGER: We found 4 options! Process them immediately.
                if len(option_buffer) == 4:
                    print("Formatting Double Column Table (Forced)...")
                    
                    # --- REMOVED LENGTH CHECK to force formatting ---
                    
                    # A. Create Table BEFORE the first option
                    first_opt = option_buffer[0]
                    tbl = self.doc.add_table(rows=2, cols=2)
                    tbl.autofit = False 
                    tbl.allow_autofit = False
                    
                    # Insert table in the document flow
                    first_opt._p.addprevious(tbl._tbl)
                    
                    # B. Fill Table (Row-Major Order: A, B, C, D)
                    # A -> (0,0), B -> (0,1), C -> (1,0), D -> (1,1)
                    coords = [(0,0), (0,1), (1,0), (1,1)]
                    
                    for idx, (row, col) in enumerate(coords):
                        cell = tbl.cell(row, col)
                        # Ensure cell has a paragraph (it usually does by default)
                        if len(cell.paragraphs) == 0: cell.add_paragraph()
                        cell_p = cell.paragraphs[0]
                        
                        # Transfer text
                        original_text = option_buffer[idx].text.strip()
                        cell_p.text = original_text
                        
                        # Remove Borders (Visual Cleanliness)
                        if hasattr(self, '_set_cell_border'):
                            self._set_cell_border(cell, top={"sz":0}, bottom={"sz":0}, left={"sz":0}, right={"sz":0})

                        # Apply Body Styling
                        for run in cell_p.runs:
                            run.font.name = body_font
                            run.font.size = Pt(body_size)
                            run.bold = False
                            run.font.color.rgb = RGBColor(0,0,0)

                    # C. DELETE Original Paragraphs
                    for opt_p in option_buffer:
                        try:
                            opt_p._element.getparent().remove(opt_p._element)
                        except:
                            pass # Already removed or detached

                    # D. Reset Buffer for the next question
                    option_buffer = []

            else:
                # If we hit text that is NOT an option (like "Q2..."), 
                # clear the buffer. This prevents Q1 options mixing with Q2.
                option_buffer = []


    def _surgical_strip(self, paragraph, match):
            """
            Removes the matched text from the end of the paragraph's runs 
            without destroying the formatting (bold, alignment) of the remaining text.
            """
            # 1. Calculate how many characters to remove from the end
            text_to_remove = match.group(0)
            chars_to_delete = len(text_to_remove)

            # 2. Iterate backwards through runs (Run-Nibbling)
            for run in reversed(paragraph.runs):
                if chars_to_delete == 0:
                    break
                
                run_len = len(run.text)
                
                if run_len <= chars_to_delete:
                    run.text = ""
                    chars_to_delete -= run_len
                else:
                    run.text = run.text[:-chars_to_delete]
                    chars_to_delete = 0

    def update_styles_defaults(self):
        print("Updating ALL Document Styles (Normal + Headings) to enforce Fonts...")
        
        fonts_cfg = self.config.get("fonts", {})

        # --- MAPPING: Which Word Style needs which Config? ---
        # Format: 'Word Style Name': 'Config Key'
        style_map = {
            'Normal': 'body',       # Body text
            'Body Text': 'body',
            'Heading 1': 'heading1',
            'Heading 2': 'heading2',
            'Heading 3': 'heading3',
            'Caption': 'caption'
        }

        for style_name, config_key in style_map.items():
            # 1. Get the config for this specific style (e.g., heading1 -> Franklin)
            # If config is missing, skip or fallback to body
            target_cfg = fonts_cfg.get(config_key)
            if not target_cfg and style_name in ['Normal', 'Body Text']:
                 # Fallback for Normal if completely missing
                 target_cfg = {'name': 'Times New Roman', 'size': 11}
            
            if not target_cfg: continue

            target_font = target_cfg.get("name")
            target_size = target_cfg.get("size")

            if not target_font: continue

            # 2. Access the Style in Word
            styles = self.doc.styles
            if style_name in styles:
                style = styles[style_name]

                # === ADD THESE TWO LINES HERE ===
                if style_name == 'Normal':
                    style.paragraph_format.widow_control = True
                
                # A. Update Standard Font Property
                if target_font:
                    style.font.name = target_font
                if target_size:
                    style.font.size = Pt(target_size)
                
                # B. XML FORCE (The InDesign Fix)
                # We must update the low-level XML definition for the style
                rPr = style.element.get_or_add_rPr()
                rFonts = rPr.find(qn('w:rFonts'))
                if rFonts is None:
                    rFonts = OxmlElement('w:rFonts')
                    rPr.append(rFonts)
                
                # Force the font on all region types (ASCII, High ANSI, Complex Script)
                rFonts.set(qn('w:ascii'), target_font)
                rFonts.set(qn('w:hAnsi'), target_font)
                rFonts.set(qn('w:cs'), target_font)
                rFonts.set(qn('w:eastAsia'), target_font)
                
                print(f" -> Style '{style_name}' updated to {target_font}")
    
    def ensure_custom_style(self, style_name, font_name, font_size):
        """
        Creates a dedicated style if it's missing.
        Forces the font definition so InDesign picks it up.
        """
        styles = self.doc.styles
        
        # 1. Create or Get Style
        if style_name not in styles:
            print(f" -> Creating missing style: '{style_name}'")
            style = styles.add_style(style_name, WD_STYLE_TYPE.PARAGRAPH)
            style.base_style = styles['Normal']
        else:
            style = styles[style_name]

        # 2. Force Font Settings on the Style itself
        style.font.name = font_name
        style.font.size = Pt(font_size)
        
        # 3. XML FORCE (The InDesign Guarantee)
        # This writes the font info into the deep XML that InDesign reads.
        rPr = style.element.get_or_add_rPr()
        rFonts = rPr.find(qn('w:rFonts'))
        if rFonts is None:
            rFonts = OxmlElement('w:rFonts')
            rPr.append(rFonts)
            
        # Set all region types to ensure it sticks
        rFonts.set(qn('w:ascii'), font_name)
        rFonts.set(qn('w:hAnsi'), font_name)
        rFonts.set(qn('w:cs'), font_name)

    def fit_content_to_margins(self):
        print("Fitting Images & SmartArt to Page Margins...")

        # 1. Calculate Safe Printable Width
        section = self.doc.sections[0]
        # Page Width - Left Margin - Right Margin (in EMUs)
        page_width = section.page_width
        margin_left = section.left_margin
        margin_right = section.right_margin
        
        # Max width allowed
        max_width_emu = page_width - margin_left - margin_right

        count_resized = 0

        # 2. Iterate through paragraphs
        for para in self.doc.paragraphs:
            # FIX 1: Remove 'namespaces' argument. 
            # python-docx automatically recognizes 'wp' (WordProcessing Drawing).
            drawings = para._element.xpath('.//wp:extent')
            
            for extent in drawings:
                # Get current dimensions
                curr_cx = int(extent.get('cx', 0))
                curr_cy = int(extent.get('cy', 0))

                # Logic: Only resize if it is WIDER than the margins
                if curr_cx > max_width_emu:
                    # Calculate Scale Ratio
                    ratio = max_width_emu / float(curr_cx)
                    
                    new_cx = int(max_width_emu)
                    new_cy = int(curr_cy * ratio)

                    # Apply new dimensions
                    extent.set('cx', str(new_cx))
                    extent.set('cy', str(new_cy))
                    
                    # FIX 2: Handle 'Effect Extent' using xpath without namespaces
                    # We use xpath again because .find() in python-docx behaves strictly
                    parent = extent.getparent()
                    effect_extents = parent.xpath('wp:effectExtent')
                    
                    if effect_extents:
                        effect_extent = effect_extents[0]
                        effect_extent.set('l', '0')
                        effect_extent.set('t', '0')
                        effect_extent.set('r', '0')
                        effect_extent.set('b', '0')
                    
                    count_resized += 1

        print(f" -> Resized {count_resized} images/objects to fit page width.")

    

    def save(self, strip_heading_numbers=False):
        print("Starting save pipeline...")

        # --- STEP 0: ENSURE STYLE EXISTS (The Fix) ---
        # Get config values
        body_cfg = self.config.get("fonts", {}).get("body", {})
        b_name = body_cfg.get("name", "Times New Roman")
        b_size = body_cfg.get("size", 11)
        
        # Force create "Body Text" with these settings
        self.ensure_custom_style("Body Text", b_name, b_size)
        

        self.apply_layout_specs() 
        self.update_styles_defaults()
        # 1. STRUCTURE & CLEANUP
        self.process_mcq_sections()
        self.fit_content_to_margins()
        self.process_images()
        self.convert_floating_shapes_to_inline()
        self.flatten_overlapped_captions() 

        # 2. GLOBAL LAYOUT (Sets Widths/Margins)
        

        # 3. FORMATTING (Styling the content)
        self.process_captions()
        self.snap_tables_to_margins()
        self.process_table_fonts()
        self.apply_paragraph_styling(strip_numbers=strip_heading_numbers)
        self.process_boxed_sections()
        self.fix_paragraph_endings()
        self.process_equations()
        
        # 4. FINAL LAYOUT GLUE (Must happen LAST)
        self.prevent_page_breaks()
        self.fix_floating_shapes_layout()
        self.setup_folio_lines()
        
        # Optional: Add self.minimize_page_gaps() here if needed later

        self.doc.save(self.output_path)
        print(f"File saved: {self.output_path}")